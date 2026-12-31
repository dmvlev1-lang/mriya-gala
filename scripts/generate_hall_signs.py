#!/usr/bin/env python3
"""Generate the two editable A3 hall-entry seating signs.

The layout is deliberately built from native PowerPoint shapes and text, not
from a flattened picture.  The PDF is drawn from the same coordinates so the
print version and the editable version stay in sync.

Run from the repository root:
    .venv/bin/python scripts/generate_hall_signs.py
"""
from __future__ import annotations

import math
import re
import zipfile
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

ROOT = Path(__file__).resolve().parents[1]
FONT_DIR = ROOT / "assets" / "fonts"
PPTX_OUT = ROOT / "mriya_gala_hall_signs_A3.pptx"
PDF_OUT = ROOT / "mriya_gala_hall_signs_A3.pdf"

# A3 landscape, in points.  Keeping points as the common unit makes the two
# output formats line up without any rasterization.
MM_TO_PT = 72 / 25.4
W = 420 * MM_TO_PT
H = 297 * MM_TO_PT
EMU_PER_PT = 12700

# Palette sampled/derived from the supplied presentation.
BG = "160C0F"
IVORY = "F5EEE3"
GOLD = "E3C584"
MUTED = "B9A98F"
BORDER = "5B4630"
BORD = "83283F"
YELLOW = "D9B45F"
GRAY = "9A9EA3"
DARK_TEXT = BG
LIGHT_BORDER = "F0D89A"
GRAY_BORDER = "D5D8DB"

SERIF = "PlayfairDisplay-Regular"
SERIF_SEMI = "PlayfairDisplay-SemiBold"
SANS = "Manrope-Regular"
SANS_SEMI = "Manrope-SemiBold"
# Names used by PowerPoint.  The font files are included for PDF generation;
# PowerPoint can use the corresponding installed families or substitute them.
PPT_SERIF = "Playfair Display"
PPT_SERIF_SEMI = "Playfair Display"
PPT_SANS = "Manrope"
PPT_SANS_SEMI = "Manrope"

# Positions from slide 6 of the supplied presentation (960 × 540 source
# coordinates).  They preserve the actual left/right arrangement of the hall.
POSITIONS = {
    1: (288.5, 174.0), 2: (317.8, 216.4), 3: (354.1, 243.7),
    4: (393.5, 274.4), 5: (432.7, 305.3), 6: (480.0, 323.1),
    7: (527.3, 305.3), 8: (566.5, 274.4), 9: (605.9, 243.7),
    10: (642.2, 216.4), 11: (671.5, 174.0), 12: (238.8, 220.8),
    13: (275.4, 245.1), 14: (305.8, 280.5), 15: (342.4, 308.5),
    16: (377.7, 335.3), 17: (414.2, 362.1), 18: (456.9, 375.5),
    19: (503.1, 375.5), 20: (545.8, 362.1), 21: (582.3, 335.3),
    22: (617.6, 308.5), 23: (654.2, 280.5), 24: (684.6, 245.1),
    25: (721.2, 220.8), 26: (224.2, 267.1), 27: (248.6, 308.5),
    28: (280.3, 340.1), 29: (314.4, 366.9), 30: (375.3, 388.9),
    31: (584.8, 388.9), 32: (645.7, 366.9), 33: (679.8, 340.1),
    34: (711.4, 308.5), 35: (735.8, 267.1),
}

SIGNS = [
    {
        "title": "Левая часть зала",
        "index": "01",
        "tables": [1, 2, 3, 4, 5, 12, 13, 14, 15, 16, 17, 18, 26, 27, 28, 29, 30],
        "range": "Столы 1–5 · 12–18 · 26–30",
        "side": "left",
        "colors": {
            "bord": [1, 3, 4, 5, 16, 17, 18],
            "yellow": [2, 14, 15, 30],
            "gray": [12, 13, 26, 27, 28, 29],
        },
    },
    {
        "title": "Правая часть зала",
        "index": "02",
        "tables": [6, 7, 8, 9, 10, 11, 19, 20, 21, 22, 23, 24, 25, 31, 32, 33, 34, 35],
        "range": "Столы 6–11 · 19–25 · 31–35",
        "side": "right",
        "colors": {
            # Table 20 occurs in both lists in the request.  It is kept yellow
            # here, giving six tables in each color on this sign and no
            # duplicates.  Change it to "bord" if that was the intended color.
            "bord": [6, 7, 8, 9, 19, 23],
            "yellow": [10, 11, 20, 21, 22, 31],
            "gray": [24, 25, 32, 33, 34, 35],
        },
    },
]

COLOR_HEX = {"bord": BORD, "yellow": YELLOW, "gray": GRAY}
COLOR_LABEL = {"bord": "БОРДОВЫЙ", "yellow": "ЖЁЛТЫЙ", "gray": "СЕРЫЙ"}
COLOR_BORDER = {"bord": GOLD, "yellow": LIGHT_BORDER, "gray": GRAY_BORDER}


def rgb(value: str) -> RGBColor:
    return RGBColor.from_string(value)


def emu(value: float) -> Emu:
    return Emu(round(value * EMU_PER_PT))


def validate_data() -> None:
    all_tables = set(POSITIONS)
    seen = []
    for sign in SIGNS:
        tables = sign["tables"]
        assert len(tables) == len(set(tables)), sign["title"]
        assert set(tables) <= all_tables
        colored = [n for group in sign["colors"].values() for n in group]
        assert len(colored) == len(set(colored)), f"Duplicate color in {sign['title']}"
        assert set(colored) == set(tables), f"Color/table mismatch in {sign['title']}"
        seen.extend(tables)
    assert len(seen) == 35 and set(seen) == all_tables


def register_fonts() -> None:
    pdfmetrics.registerFont(TTFont(SERIF, str(FONT_DIR / "PlayfairDisplay-Regular.ttf")))
    pdfmetrics.registerFont(TTFont(SERIF_SEMI, str(FONT_DIR / "PlayfairDisplay-SemiBold.ttf")))
    pdfmetrics.registerFont(TTFont(SANS, str(FONT_DIR / "Manrope-Regular.ttf")))
    pdfmetrics.registerFont(TTFont(SANS_SEMI, str(FONT_DIR / "Manrope-SemiBold.ttf")))


# ---------------------------------------------------------------------------
# PowerPoint helpers


def set_run_font(run, family: str, size: float, color: str, bold: bool = False,
                 charspace: float = 0) -> None:
    run.font.name = family
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(color)
    rpr = run._r.get_or_add_rPr()
    # python-pptx writes the Latin face.  Cyrillic is also covered by the CS
    # face in PowerPoint, so set all three explicitly for consistent editing.
    for tag in ("a:latin", "a:ea", "a:cs"):
        element = rpr.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            rpr.append(element)
        element.set("typeface", family)
    if charspace:
        rpr.set("spc", str(round(charspace * 100)))


def format_text_frame(tf, family: str, size: float, color: str,
                      align: str = "left", bold: bool = False,
                      charspace: float = 0) -> None:
    tf.clear()
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.word_wrap = False
    tf.auto_size = MSO_AUTO_SIZE.NONE
    p = tf.paragraphs[0]
    p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
                   "right": PP_ALIGN.RIGHT}[align]
    p.space_before = Pt(0)
    p.space_after = Pt(0)
    run = p.add_run()
    set_run_font(run, family, size, color, bold, charspace)


def add_text(slide, x: float, y: float, w: float, h: float, text: str,
             family: str, size: float, color: str, align: str = "left",
             bold: bool = False, charspace: float = 0):
    shape = slide.shapes.add_textbox(emu(x), emu(y), emu(w), emu(h))
    format_text_frame(shape.text_frame, family, size, color, align, bold, charspace)
    shape.text_frame.paragraphs[0].runs[0].text = text
    return shape


def add_shape(slide, kind, x: float, y: float, w: float, h: float,
              fill: str | None = None, line: str | None = None,
              line_width: float = 1):
    shape = slide.shapes.add_shape(kind, emu(x), emu(y), emu(w), emu(h))
    if fill is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(fill)
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = rgb(line)
        shape.line.width = Pt(line_width)
    return shape


def add_circle(slide, cx: float, cy: float, radius: float,
               fill: str | None = None, line: str | None = None,
               line_width: float = 1):
    return add_shape(slide, MSO_SHAPE.OVAL, cx - radius, cy - radius,
                     radius * 2, radius * 2, fill, line, line_width)


def add_star(slide, cx: float, cy: float, radius: float, fill: str):
    # A native four-point star keeps the logo editable in PowerPoint.
    return add_shape(slide, MSO_SHAPE.STAR_4_POINT, cx - radius, cy - radius,
                     radius * 2, radius * 2, fill, None)


def add_table(slide, cx: float, cy: float, radius: float, number: int,
              color_key: str) -> None:
    shape = add_circle(slide, cx, cy, radius, COLOR_HEX[color_key],
                       COLOR_BORDER[color_key], 1.4)
    text_color = IVORY if color_key == "bord" else DARK_TEXT
    format_text_frame(shape.text_frame, PPT_SANS_SEMI, 20, text_color,
                      "center", True)
    shape.text_frame.paragraphs[0].runs[0].text = str(number)


def table_position(sign: dict, number: int) -> tuple[float, float]:
    # Non-uniform scaling is intentional: it turns each half of the original
    # U-shaped plan into a wide, readable A3 landscape diagram while circles
    # themselves remain circular and editable.
    source_x, source_y = POSITIONS[number]
    diagram_x, diagram_w = 90, 1010
    diagram_y, diagram_h = 270, 370
    if sign["side"] == "left":
        x = diagram_x + (source_x - 210) * diagram_w / 270
    else:
        x = diagram_x + (source_x - 480) * diagram_w / 270
    y = diagram_y + (source_y - 150) * diagram_h / 260
    return x, y


def build_pptx() -> None:
    prs = Presentation()
    prs.slide_width = emu(W)
    prs.slide_height = emu(H)
    prs.core_properties.title = "Мрия — рассадка гостей, А3"
    prs.core_properties.subject = "Два щита для входа в бальный зал"
    prs.core_properties.author = "Курорт «Мрия»"
    prs.core_properties.comments = "Редактируемые фигуры и текст; формат A3 альбомный."
    blank = prs.slide_layouts[6]

    for sign in SIGNS:
        slide = prs.slides.add_slide(blank)
        # Background and a restrained art-deco border.
        add_shape(slide, MSO_SHAPE.RECTANGLE, 0, 0, W, H, BG, None)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 28, 28, W - 56, H - 56,
                  None, BORDER, 0.8)

        # Header / logo.
        add_star(slide, 65, 50, 12, GOLD)
        add_text(slide, 84, 34, 150, 34, "МРИЯ", PPT_SERIF_SEMI, 26,
                 IVORY, bold=True, charspace=1.2)
        add_text(slide, W - 354, 43, 300, 18, "НОВЫЙ ГОД · 2027",
                 PPT_SANS, 10, GOLD, "right", charspace=1.8)
        add_shape(slide, MSO_SHAPE.RECTANGLE, 54, 82, W - 108, 0.8,
                  BORDER, None)

        # Title block.
        add_text(slide, 54, 102, 600, 20, "БАЛЬНЫЙ ЗАЛ · ВИД ПРИ ВХОДЕ",
                 PPT_SANS, 11, GOLD, charspace=2.0)
        add_text(slide, 54, 126, 850, 58, sign["title"], PPT_SERIF, 44,
                 IVORY)
        add_text(slide, 54, 190, 700, 26, sign["range"], PPT_SANS, 18,
                 GOLD)
        add_text(slide, W - 110, 132, 56, 40, sign["index"], PPT_SERIF,
                 28, GOLD, "right")

        # Stage orientation marker: each sign is a half of the original plan.
        if sign["side"] == "left":
            stage_x, stage_text = 920, "К СЦЕНЕ  →"
        else:
            stage_x, stage_text = 54, "←  К СЦЕНЕ"
        add_shape(slide, MSO_SHAPE.RECTANGLE, stage_x, 224, 216, 38,
                  None, GOLD, 1.0)
        add_text(slide, stage_x, 224, 216, 38, stage_text, PPT_SANS,
                 11, GOLD, "center", charspace=1.4)

        # Tables only — no chairs or seat markers.
        for number in sign["tables"]:
            color_key = next(k for k, group in sign["colors"].items()
                             if number in group)
            x, y = table_position(sign, number)
            add_table(slide, x, y, 32, number, color_key)

        # Color key, including the table numbers for easy checking at entrance.
        add_text(slide, 54, 674, 400, 18, "ОБОЗНАЧЕНИЕ ЦВЕТОВ",
                 PPT_SANS, 11, GOLD, charspace=1.8)
        columns = [54, 420, 786]
        for column, key in zip(columns, ("bord", "yellow", "gray")):
            add_circle(slide, column + 10, 713, 9, COLOR_HEX[key],
                       COLOR_BORDER[key], 1.0)
            add_text(slide, column + 30, 703, 300, 20, COLOR_LABEL[key],
                     PPT_SANS_SEMI, 11.5, IVORY, bold=True, charspace=1.2)
            numbers = " · ".join(str(n) for n in sign["colors"][key])
            add_text(slide, column + 30, 729, 320, 22, numbers,
                     PPT_SANS, 15.5, COLOR_HEX[key] if key != "bord" else IVORY)
        add_text(slide, 54, 756, 700, 16,
                 "Схема без стульев · расположение столов соответствует залу",
                 PPT_SANS, 10, MUTED)

        # Footer.
        add_shape(slide, MSO_SHAPE.RECTANGLE, 54, 774, W - 108, 0.8,
                  BORDER, None)
        add_text(slide, 54, 792, 330, 18, "31 ДЕКАБРЯ 2027 · 20:30",
                 PPT_SANS, 10, GOLD, charspace=1.0)
        add_text(slide, 420, 792, 350, 18, "НОВОГОДНЯЯ ГАЛА-НОЧЬ",
                 PPT_SANS, 10, MUTED, "center", charspace=1.2)
        add_text(slide, W - 140, 792, 86, 18, f"{sign['index']} / 02",
                 PPT_SANS, 10, IVORY, "right", charspace=1.0)

    prs.save(PPTX_OUT)
    embed_pptx_fonts()


def embed_pptx_fonts() -> None:
    """Add whole EOT font faces using PresentationML's font-part graph.

    PowerPoint stores these as uncompressed Embedded OpenType parts.  The
    .eot files are derived from the OFL-licensed TTFs in assets/fonts; the
    TTFs remain the source used for the PDF.
    """
    faces = [
        ("Playfair Display", "regular", "PlayfairDisplay-Regular.eot"),
        ("Playfair Display", "bold", "PlayfairDisplay-SemiBold.eot"),
        ("Manrope", "regular", "Manrope-Regular.eot"),
        ("Manrope", "bold", "Manrope-SemiBold.eot"),
    ]
    with zipfile.ZipFile(PPTX_OUT, "r") as source:
        parts = {name: source.read(name) for name in source.namelist()}

    presentation_name = "ppt/presentation.xml"
    rels_name = "ppt/_rels/presentation.xml.rels"
    types_name = "[Content_Types].xml"
    presentation = parts[presentation_name].decode("utf-8")
    # python-pptx retains the template's screen4x3 label when only the
    # dimensions are changed.  Mark the custom A3 dimensions explicitly.
    presentation = re.sub(
        r'(<p:sldSz\b[^>]*\btype=")[^"]*(")',
        r'\1custom\2', presentation, count=1
    )
    rels = parts[rels_name].decode("utf-8")
    types = parts[types_name].decode("utf-8")

    existing_ids = [int(n) for n in re.findall(r'Id="rId(\d+)"', rels)]
    first_rid = max(existing_ids, default=0) + 1
    entries = []
    relationships = []
    font_parts = {}
    for index, (family, slot, filename) in enumerate(faces, start=1):
        rid = f"rId{first_rid + index - 1}"
        part_name = f"ppt/fonts/font{index}.fntdata"
        font_parts[part_name] = (FONT_DIR / filename).read_bytes()
        relationships.append(
            f'<Relationship Id="{rid}" '
            f'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" '
            f'Target="fonts/font{index}.fntdata"/>'
        )
        entries.append((family, slot, rid))

    # Group the four faces into two family entries, preserving the schema's
    # font → regular → bold child order.
    font_xml = []
    for family in ("Playfair Display", "Manrope"):
        family_faces = [entry for entry in entries if entry[0] == family]
        face_xml = "".join(
            f'<p:{slot} r:id="{rid}"/>' for _, slot, rid in family_faces
        )
        font_xml.append(
            f'<p:embeddedFont><p:font typeface="{family}"/>{face_xml}</p:embeddedFont>'
        )
    font_list = "<p:embeddedFontLst>" + "".join(font_xml) + "</p:embeddedFontLst>"

    if 'embedTrueTypeFonts=' not in presentation:
        presentation = presentation.replace(
            'saveSubsetFonts="1"', 'embedTrueTypeFonts="1" saveSubsetFonts="0"', 1
        )
    else:
        presentation = re.sub(r'saveSubsetFonts="[^"]*"', 'saveSubsetFonts="0"', presentation, count=1)
    presentation = presentation.replace(
        "<p:defaultTextStyle>", font_list + "<p:defaultTextStyle>", 1
    )
    rels = rels.replace("</Relationships>", "".join(relationships) + "</Relationships>")
    font_default = '<Default Extension="fntdata" ContentType="application/x-fontdata"/>'
    if "Extension=\"fntdata\"" not in types:
        if "<Override " in types:
            types = types.replace("<Override ", font_default + "<Override ", 1)
        else:
            types = types.replace("</Types>", font_default + "</Types>")

    parts[presentation_name] = presentation.encode("utf-8")
    parts[rels_name] = rels.encode("utf-8")
    parts[types_name] = types.encode("utf-8")
    parts.update(font_parts)

    temporary = PPTX_OUT.with_suffix(".tmp.pptx")
    with zipfile.ZipFile(temporary, "w", compression=zipfile.ZIP_DEFLATED) as target:
        for name, data in parts.items():
            target.writestr(name, data)
    temporary.replace(PPTX_OUT)


# ---------------------------------------------------------------------------
# PDF helpers (top-left coordinates, converted to ReportLab's bottom-left).


def pdf_color(c, value: str, stroke: bool = False) -> None:
    r = int(value[0:2], 16) / 255
    g = int(value[2:4], 16) / 255
    b = int(value[4:6], 16) / 255
    if stroke:
        c.setStrokeColorRGB(r, g, b)
    else:
        c.setFillColorRGB(r, g, b)


def pdf_rect(c, x: float, y: float, w: float, h: float,
             fill: str | None = None, line: str | None = None,
             line_width: float = 1) -> None:
    c.saveState()
    if fill is not None:
        pdf_color(c, fill)
    if line is not None:
        pdf_color(c, line, True)
        c.setLineWidth(line_width)
    c.rect(x, H - y - h, w, h, fill=1 if fill is not None else 0,
           stroke=1 if line is not None else 0)
    c.restoreState()


def pdf_circle(c, cx: float, cy: float, radius: float,
               fill: str | None = None, line: str | None = None,
               line_width: float = 1) -> None:
    c.saveState()
    if fill is not None:
        pdf_color(c, fill)
    if line is not None:
        pdf_color(c, line, True)
        c.setLineWidth(line_width)
    c.circle(cx, H - cy, radius, fill=1 if fill is not None else 0,
             stroke=1 if line is not None else 0)
    c.restoreState()


def pdf_star(c, cx: float, cy: float, radius: float, fill: str) -> None:
    # Four-point star in top-left coordinates.
    pts = []
    for i in range(8):
        angle = -math.pi / 2 + i * math.pi / 4
        r = radius if i % 2 == 0 else radius * 0.22
        pts.append((cx + math.cos(angle) * r, cy + math.sin(angle) * r))
    path = c.beginPath()
    path.moveTo(pts[0][0], H - pts[0][1])
    for x, y in pts[1:]:
        path.lineTo(x, H - y)
    path.close()
    c.saveState()
    pdf_color(c, fill)
    c.drawPath(path, fill=1, stroke=0)
    c.restoreState()


def pdf_text(c, x: float, y: float, w: float, h: float, text: str,
             family: str, size: float, color: str, align: str = "left",
             charspace: float = 0) -> None:
    # Vertical centering uses the actual font metrics, matching the PPT text
    # boxes closely enough for a faithful print preview.
    ascent, descent = pdfmetrics.getAscentDescent(family, size)
    text_height = ascent - descent
    baseline = H - y - (h - text_height) / 2 - ascent
    width = pdfmetrics.stringWidth(text, family, size)
    if charspace:
        width += charspace * max(0, len(text) - 1)
    if align == "right":
        x += w - width
    elif align == "center":
        x += (w - width) / 2
    c.saveState()
    pdf_color(c, color)
    text_obj = c.beginText()
    text_obj.setTextOrigin(x, baseline)
    text_obj.setFont(family, size)
    if charspace:
        text_obj.setCharSpace(charspace)
    text_obj.textOut(text)
    c.drawText(text_obj)
    c.restoreState()


def build_pdf() -> None:
    register_fonts()
    c = canvas.Canvas(str(PDF_OUT), pagesize=(W, H), pageCompression=1)
    c.setTitle("Мрия — рассадка гостей, А3")
    c.setAuthor("Курорт «Мрия»")
    c.setSubject("Два щита для входа в бальный зал")
    c.setKeywords("Мрия, бальный зал, рассадка, А3")

    for sign in SIGNS:
        pdf_rect(c, 0, 0, W, H, BG)
        pdf_rect(c, 28, 28, W - 56, H - 56, None, BORDER, 0.8)

        pdf_star(c, 65, 50, 12, GOLD)
        pdf_text(c, 84, 34, 150, 34, "МРИЯ", SERIF_SEMI, 26, IVORY,
                 charspace=1.2)
        pdf_text(c, W - 354, 43, 300, 18, "НОВЫЙ ГОД · 2027", SANS,
                 10, GOLD, "right", 1.8)
        pdf_rect(c, 54, 82, W - 108, 0.8, BORDER)

        pdf_text(c, 54, 102, 600, 20, "БАЛЬНЫЙ ЗАЛ · ВИД ПРИ ВХОДЕ",
                 SANS, 11, GOLD, charspace=2.0)
        pdf_text(c, 54, 126, 850, 58, sign["title"], SERIF, 44, IVORY)
        pdf_text(c, 54, 190, 700, 26, sign["range"], SANS, 18, GOLD)
        pdf_text(c, W - 110, 132, 56, 40, sign["index"], SERIF, 28,
                 GOLD, "right")

        if sign["side"] == "left":
            stage_x, stage_text = 920, "К СЦЕНЕ  →"
        else:
            stage_x, stage_text = 54, "←  К СЦЕНЕ"
        pdf_rect(c, stage_x, 224, 216, 38, None, GOLD, 1.0)
        pdf_text(c, stage_x, 224, 216, 38, stage_text, SANS, 11,
                 GOLD, "center", 1.4)

        for number in sign["tables"]:
            color_key = next(k for k, group in sign["colors"].items()
                             if number in group)
            x, y = table_position(sign, number)
            pdf_circle(c, x, y, 32, COLOR_HEX[color_key],
                       COLOR_BORDER[color_key], 1.4)
            text_color = IVORY if color_key == "bord" else DARK_TEXT
            pdf_text(c, x - 32, y - 32, 64, 64, str(number), SANS_SEMI,
                     20, text_color, "center")

        pdf_text(c, 54, 674, 400, 18, "ОБОЗНАЧЕНИЕ ЦВЕТОВ", SANS,
                 11, GOLD, charspace=1.8)
        columns = [54, 420, 786]
        for column, key in zip(columns, ("bord", "yellow", "gray")):
            pdf_circle(c, column + 10, 713, 9, COLOR_HEX[key],
                       COLOR_BORDER[key], 1.0)
            pdf_text(c, column + 30, 703, 300, 20, COLOR_LABEL[key],
                     SANS_SEMI, 11.5, IVORY, charspace=1.2)
            numbers = " · ".join(str(n) for n in sign["colors"][key])
            pdf_text(c, column + 30, 729, 320, 22, numbers, SANS, 15.5,
                     COLOR_HEX[key] if key != "bord" else IVORY)
        pdf_text(c, 54, 756, 700, 16,
                 "Схема без стульев · расположение столов соответствует залу",
                 SANS, 10, MUTED)

        pdf_rect(c, 54, 774, W - 108, 0.8, BORDER)
        pdf_text(c, 54, 792, 330, 18, "31 ДЕКАБРЯ 2027 · 20:30", SANS,
                 10, GOLD, charspace=1.0)
        pdf_text(c, 420, 792, 350, 18, "НОВОГОДНЯЯ ГАЛА-НОЧЬ", SANS,
                 10, MUTED, "center", 1.2)
        pdf_text(c, W - 140, 792, 86, 18, f"{sign['index']} / 02", SANS,
                 10, IVORY, "right", 1.0)
        c.showPage()

    c.save()


def main() -> None:
    validate_data()
    build_pptx()
    build_pdf()
    print(f"Created {PPTX_OUT.name}")
    print(f"Created {PDF_OUT.name}")
    print(f"A3 landscape: {W:.2f} × {H:.2f} pt (420 × 297 mm)")


if __name__ == "__main__":
    main()
