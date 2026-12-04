#!/usr/bin/env python3
"""Build the bilingual official letter templates.

Excel: one writing sheet, one print-ready letter, one short guide.
Word: the same letterhead, with fields that are typed in place.

The letterhead wording matches the office template this file is based on.
The emblem is an original geometric seal marked ۰۶۹, not a copy of a state emblem.
"""

from __future__ import annotations

import argparse
import math
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.units import pixels_to_EMU
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.page import PageMargins
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent
ASSET_DIR = ROOT / "assets"
EMBLEM_PATH = ASSET_DIR / "emblem-069.png"

FONT_NAME = "Traditional Arabic"
FONT_FILE = "/usr/share/fonts/truetype/noto/NotoNaskhArabic-Bold.ttf"

GREEN = "0E4D3A"
GREEN_MID = "3E5C52"
GOLD = "B8944A"
INK = "1C1C1C"
MUTED = "5E6A64"
CREAM = "F8F3E7"
MINT = "E7F2EC"
PAPER = "F7F6F2"
WHITE = "FFFFFF"
HAIR = "D5DDD8"

CONF_LEVELS = ("عادي", "محرم", "ډېر محرم", "۱۰۰٪")
URGENCY_LEVELS = ("عادي", "عاجل", "ډېر عاجل", "سمدستي")

DARI_1 = "امارت اسلامی افغانستان"
DARI_2 = "ریاست عمومی استخبارات"
DARI_3 = "ریاست ۰۶۹"
PS_1 = "د افغانستان اسلامي امارت"
PS_2 = "د استخباراتو لوی ریاست"
PS_3 = "۰۶۹ ریاست"

GREETING = "السلام علیکم ورحمة الله وبرکاته"
CLOSING = "والسلام"
BISMILLAH = "بسم الله الرحمن الرحیم"

SAMPLE = {
    "ConfLevel": "محرم",
    "Urgency": "عاجل",
    "RefNo": "۲۱۱",
    "LetterDate": "۱۴۰۵/۱/۲۹",
    "Addressee": "د ۰۶۹ محترم ریاست ۰۴ مدیریت ته!",
    "Subject": "اداري خبرتیا",
    "Greeting": GREETING,
    "Body": (
        "دا بېلګه یوازې د بڼې د کتنې لپاره ده.\n"
        "دلته د مکتوب اصلي متن راځي، ښي خوا ته برابر، له سلام وروسته او له والسلام مخکې.\n"
        "شمېره، نېټه، مخاطب او موضوع له لیکنې پاڼې پخپله دلته راځي.\n"
        "لوګو په سر کې دی، لاسلیک د پاڼې په پای کې، او کاپي تر هغه لاندې."
    ),
    "Closing": CLOSING,
    "Signer": "نوم او تخلص",
    "Rank": "دنده",
    "CopyTo": "۰۴ مدیریت",
}


def argb(hex_color: str) -> str:
    raw = hex_color.replace("#", "")
    return raw if len(raw) == 8 else "FF" + raw


def fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", fgColor=argb(hex_color))


def font(
    size: float,
    *,
    bold: bool = False,
    color: str = INK,
    name: str = FONT_NAME,
) -> Font:
    return Font(name=name, size=size, bold=bold, color=argb(color))


def align(
    horizontal: str = "right",
    vertical: str = "center",
    *,
    wrap: bool = True,
    indent: int = 0,
) -> Alignment:
    return Alignment(
        horizontal=horizontal,
        vertical=vertical,
        wrap_text=wrap,
        readingOrder=2,
        indent=indent,
    )


def side(style: str, color: str) -> Side:
    return Side(style=style, color=argb(color))


THIN_GREEN = Border(
    left=side("thin", GREEN),
    right=side("thin", GREEN),
    top=side("thin", GREEN),
    bottom=side("thin", GREEN),
)
BOTTOM_GREEN = Border(bottom=side("medium", GREEN))
BOTTOM_HAIR = Border(bottom=side("thin", HAIR))


def _digit_image(text: str, px: int, color: tuple[int, int, int, int]) -> Image.Image:
    glyph_font = ImageFont.truetype(FONT_FILE, px)
    probe = ImageDraw.Draw(Image.new("RGB", (4, 4)))
    box = probe.textbbox((0, 0), text, font=glyph_font)
    width = box[2] - box[0] + 4
    height = box[3] - box[1] + 4
    plate = Image.new("RGBA", (width, height), (0, 0, 0, 0))
    ImageDraw.Draw(plate).text((2 - box[0], 2 - box[1]), text, font=glyph_font, fill=color)
    return plate


def build_emblem(path: Path) -> None:
    """Geometric departmental seal. Digits are drawn as glyphs, left to right."""
    size = 2048
    image = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)
    cx = cy = size / 2.0

    def radius(fraction: float) -> float:
        return (size / 2.0) * fraction

    def disc(fraction: float, color: tuple[int, int, int, int]) -> None:
        reach = radius(fraction)
        draw.ellipse((cx - reach, cy - reach, cx + reach, cy + reach), fill=color)

    gold = (184, 148, 74, 255)
    green = (14, 77, 58, 255)
    cream = (247, 244, 236, 255)

    disc(0.98, gold)
    disc(0.93, green)
    disc(0.86, gold)
    disc(0.835, cream)

    def square_points(fraction: float, rotation: float) -> list[tuple[float, float]]:
        reach = radius(fraction)
        return [
            (
                cx + reach * math.cos(rotation + i * math.pi / 2),
                cy + reach * math.sin(rotation + i * math.pi / 2),
            )
            for i in range(4)
        ]

    def stroke(points: list[tuple[float, float]], width: int) -> None:
        draw.line(points + [points[0]], fill=green, width=width, joint="curve")
        cap = width / 2
        for x, y in points:
            draw.ellipse((x - cap, y - cap, x + cap, y + cap), fill=green)

    stroke_width = int(size * 0.014)
    stroke(square_points(0.56, math.pi / 4), stroke_width)
    stroke(square_points(0.56, 0), stroke_width)

    disc(0.30, gold)
    disc(0.275, cream)

    dot_reach = radius(0.895)
    dot_rad = size * 0.012
    for step in range(8):
        angle = step * math.pi / 4
        dx = cx + dot_reach * math.cos(angle)
        dy = cy + dot_reach * math.sin(angle)
        draw.ellipse((dx - dot_rad, dy - dot_rad, dx + dot_rad, dy + dot_rad), fill=gold)

    # Naskh draws ۰ as a speck. A ring of the same weight reads clearly as zero beside ۶۹.
    six_nine = _digit_image("۶۹", int(size * 0.155), green)
    zero_d = max(8, int(six_nine.height * 0.62))
    zero = Image.new("RGBA", (zero_d, zero_d), (0, 0, 0, 0))
    zero_stroke = max(4, int(zero_d * 0.16))
    ImageDraw.Draw(zero).ellipse(
        (zero_stroke / 2, zero_stroke / 2, zero_d - zero_stroke / 2, zero_d - zero_stroke / 2),
        outline=green,
        width=zero_stroke,
    )
    gap = int(size * 0.02)
    total_w = zero.width + gap + six_nine.width
    total_h = max(zero.height, six_nine.height)
    block = Image.new("RGBA", (total_w, total_h), (0, 0, 0, 0))
    block.alpha_composite(six_nine, (zero.width + gap, (total_h - six_nine.height) // 2))
    block.alpha_composite(zero, (0, (total_h - zero.height) // 2 + int(total_h * 0.06)))
    image.alpha_composite(block, (int(cx - total_w / 2), int(cy - total_h / 2 + size * 0.012)))

    path.parent.mkdir(parents=True, exist_ok=True)
    image.resize((640, 640), Image.Resampling.LANCZOS).save(path, "PNG")


def define_name(wb: Workbook, name: str, sheet: str, cell: str) -> None:
    wb.defined_names.add(DefinedName(name=name, attr_text=f"'{sheet}'!{cell}"))


def style_range(ws, start_row, end_row, start_col, end_col, **styles) -> None:
    for row in ws.iter_rows(
        min_row=start_row,
        max_row=end_row,
        min_col=start_col,
        max_col=end_col,
    ):
        for cell in row:
            if "font" in styles:
                cell.font = styles["font"]
            if "fill" in styles:
                cell.fill = styles["fill"]
            if "alignment" in styles:
                cell.alignment = styles["alignment"]
            if "border" in styles:
                cell.border = styles["border"]
            cell.protection = Protection(locked=styles.get("locked", True))
            if "format" in styles:
                cell.number_format = styles["format"]


def merge(ws, r1, c1, r2, c2, value=None, **styles):
    if r1 != r2 or c1 != c2:
        ws.merge_cells(
            start_row=r1, start_column=c1, end_row=r2, end_column=c2
        )
    style_range(ws, r1, r2, c1, c2, **styles)
    cell = ws.cell(r1, c1, value)
    if "font" in styles:
        cell.font = styles["font"]
    if "alignment" in styles:
        cell.alignment = styles["alignment"]
    if "format" in styles:
        cell.number_format = styles["format"]
    cell.protection = Protection(locked=styles.get("locked", True))
    return cell


def comment(cell, text: str) -> None:
    note = Comment(text, "ټیمپلېټ")
    note.width = 280
    note.height = 78
    cell.comment = note


def protect_sheet(ws) -> None:
    sheet = ws.protection
    sheet.sheet = True
    sheet.selectLockedCells = True
    sheet.selectUnlockedCells = True
    sheet.formatCells = False
    sheet.formatColumns = False
    sheet.formatRows = False
    sheet.insertColumns = False
    sheet.insertRows = False
    sheet.insertHyperlinks = False
    sheet.deleteColumns = False
    sheet.deleteRows = False
    sheet.sort = False
    sheet.autoFilter = False
    sheet.objects = False
    sheet.scenarios = True
    sheet.enable()


def page_a4(ws, *, fit_height: int, center_vertical: bool) -> None:
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_height
    ws.page_setup.horizontalCentered = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_options.horizontalCentered = True
    ws.print_options.verticalCentered = center_vertical
    ws.page_margins = PageMargins(
        left=0.55, right=0.55, top=0.48, bottom=0.42, header=0.16, footer=0.16
    )
    ws.sheet_view.showGridLines = False
    ws.sheet_view.view = "pageLayout"
    ws.sheet_view.zoomScale = 110
    ws.print_options.gridLines = False
    ws.sheet_properties.tabColor = argb(GREEN)
    ws.page_setup.scale = 100


def build_lists(wb: Workbook):
    ws = wb.create_sheet("لستونه")
    for index, value in enumerate(CONF_LEVELS, start=1):
        ws.cell(index, 1, value).font = font(12)
    for index, value in enumerate(URGENCY_LEVELS, start=1):
        ws.cell(index, 2, value).font = font(12)
    define_name(wb, "ConfList", "لستونه", f"$A$1:$A${len(CONF_LEVELS)}")
    define_name(wb, "UrgList", "لستونه", f"$B$1:$B${len(URGENCY_LEVELS)}")
    ws.sheet_state = "hidden"
    return ws


def add_validation(ws, cell, formula: str, title: str, prompt: str) -> None:
    rule = DataValidation(
        type="list",
        formula1=formula,
        allow_blank=True,
        showErrorMessage=True,
        showInputMessage=True,
        promptTitle=title,
        prompt=prompt,
        errorTitle=title,
        error="مهرباني وکړئ له لیست څخه یوه درجه وټاکئ.",
    )
    ws.add_data_validation(rule)
    rule.add(cell)


def build_input_sheet(wb: Workbook, sample: dict | None) -> None:
    ws = wb.create_sheet("لیکنه", 0)
    ws.sheet_properties.tabColor = argb(GREEN)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 120
    ws.sheet_view.rightToLeft = False
    ws.freeze_panes = "A4"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 2
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.horizontalCentered = True
    ws.print_options.horizontalCentered = True
    ws.page_margins = PageMargins(
        left=0.45, right=0.45, top=0.45, bottom=0.4, header=0.15, footer=0.15
    )
    ws.page_setup.scale = 100
    ws.oddHeader.right.text = ""
    ws.print_title_rows = "1:2"

    ws.column_dimensions["A"].width = 78
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 3

    label_font = font(13, bold=True, color=GREEN)
    section_font = font(14, bold=True, color=WHITE)
    hint_align = align("right", "center")

    def values_for(key: str, default: str) -> str:
        if sample is not None:
            return sample.get(key, default)
        return default

    row = 1
    merge(
        ws, row, 1, row, 2,
        "د رسمي مکتوب ټیمپلېټ",
        font=font(20, bold=True, color=WHITE),
        fill=fill(GREEN),
        alignment=align("center", "center"),
        locked=True,
    )
    ws.row_dimensions[row].height = 36
    row = 2
    merge(
        ws, row, 1, row, 2,
        "شنه خانې د هر مکتوب لپاره ډکې کړئ. کریمې خانې مخکې ډکې دي؛ یوازې که اړتیا وي بدلې یې کړئ. بیا د «مکتوب» پاڼه چاپ کړئ.",
        font=font(11, color=GREEN_MID),
        fill=fill(MINT),
        alignment=align("right", "center"),
        locked=True,
    )
    ws.row_dimensions[row].height = 28
    row = 3
    ws.row_dimensions[row].height = 10

    def section(title: str, color: str = GREEN) -> None:
        nonlocal row
        row += 1
        merge(
            ws, row, 1, row, 2, title,
            font=section_font,
            fill=fill(color),
            alignment=align("right", "center", indent=1),
            locked=True,
        )
        ws.row_dimensions[row].height = 24

    def field(
        key: str,
        label: str,
        *,
        default: str = "",
        kind: str = "write",
        rows: int = 1,
        note_text: str | None = None,
        validation: tuple[str, str, str] | None = None,
        vertical: str = "center",
    ) -> None:
        nonlocal row
        row += 1
        end = row + rows - 1
        box = MINT if kind == "write" else CREAM
        ink = INK
        cell_align = align("right", vertical)
        cell = merge(
            ws, row, 1, end, 1,
            values_for(key, default),
            font=font(14, color=ink),
            fill=fill(box),
            alignment=cell_align,
            border=THIN_GREEN,
            locked=False,
            format="@",
        )
        merge(
            ws, row, 2, end, 2, label,
            font=label_font,
            fill=fill(PAPER),
            alignment=hint_align,
            locked=True,
        )
        for cursor in range(row, end + 1):
            ws.row_dimensions[cursor].height = 28 if rows == 1 else 20
        define_name(wb, key, "لیکنه", f"${cell.column_letter}${cell.row}")
        if note_text:
            comment(cell, note_text)
        if validation:
            formula, title, prompt = validation
            add_validation(ws, cell, formula, title, prompt)
        row = end

    section("۱. مشخصات")
    field(
        "ConfLevel",
        "د محرمیت درجه",
        default="محرم",
        validation=("=ConfList", "د محرمیت درجه", "له لیست څخه یوه درجه وټاکئ."),
    )
    field(
        "Urgency",
        "د استعجالیت درجه",
        default="عادي",
        validation=("=UrgList", "د استعجالیت درجه", "له لیست څخه یوه درجه وټاکئ."),
    )
    field(
        "RefNo",
        "شمېره",
        note_text="د مکتوب شمېره، لکه ۲۱۱. ختیځ عددونه وکاروئ.",
    )
    field(
        "LetterDate",
        "نېټه",
        note_text="لمریزه نېټه ولیکئ، لکه ۱۴۰۵/۱/۲۹.",
    )

    section("۲. مخاطب")
    field(
        "Addressee",
        "مخاطب",
        note_text="لکه: د ۰۶۹ محترم ریاست ۰۴ مدیریت ته!",
    )
    field("Subject", "موضوع", note_text="موضوع په لنډو ټکو ولیکئ.")

    section("۳. متن")
    field("Greeting", "سلام", default=GREETING, kind="set")
    field(
        "Body",
        "د مکتوب متن",
        rows=10,
        vertical="top",
        note_text="اصلي متن دلته ولیکئ. نوې کرښه: Alt+Enter. اوږد مکتوب په ورډ کې ولیکئ.",
    )
    field("Closing", "پای", default=CLOSING, kind="set")

    section("۴. لاسلیک")
    field("Signer", "لاسلیک کوونکی", note_text="د لاسلیک کوونکي نوم.")
    field("Rank", "دنده (اختیاري)", note_text="که دنده نه لیکئ، تش یې پرېږدئ.")
    field("CopyTo", "کاپي (اختیاري)", note_text="چا ته کاپي ځي. که نه وي، تش یې پرېږدئ.")

    section("سرلیک، که بدلېږي", GREEN_MID)
    field("PsLine1", "پښتو — لومړۍ کرښه", default=PS_1, kind="set")
    field("PsLine2", "پښتو — دویمه کرښه", default=PS_2, kind="set")
    field("PsLine3", "پښتو — دریمه کرښه", default=PS_3, kind="set")
    field("DrLine1", "دري — لومړۍ کرښه", default=DARI_1, kind="set")
    field("DrLine2", "دري — دویمه کرښه", default=DARI_2, kind="set")
    field("DrLine3", "دري — دریمه کرښه", default=DARI_3, kind="set")

    row += 2
    merge(
        ws, row, 1, row + 2, 2,
        "د چاپ لپاره د «مکتوب» پاڼې ته لاړ شئ. هلته مه لیکئ. File → Print، یا PDF. "
        "که متن ډېر اوږد شي او لیک کوچنی ښکاره شي، همدا متن په ورډ ټیمپلېټ کې ولیکئ. "
        "د پاڼې د خلاصولو لپاره: Review → Unprotect Sheet. پاسورډ نشته.",
        font=font(11, color=MUTED),
        fill=fill(PAPER),
        alignment=align("right", "top"),
        locked=True,
    )
    for cursor in range(row, row + 3):
        ws.row_dimensions[cursor].height = 20

    ws.auto_filter.ref = None
    ws.print_area = f"A1:B{row + 2}"
    ws.sheet_view.selection[0].activeCell = "A5"
    ws.sheet_view.selection[0].sqref = "A5"
    protect_sheet(ws)


def place_emblem(ws, row: int, col: int, px: int, col_off: int, row_off: int) -> None:
    image = XLImage(str(EMBLEM_PATH))
    marker = AnchorMarker(
        col=col,
        colOff=pixels_to_EMU(col_off),
        row=row,
        rowOff=pixels_to_EMU(row_off),
    )
    image.anchor = OneCellAnchor(
        _from=marker,
        ext=XDRPositiveSize2D(pixels_to_EMU(px), pixels_to_EMU(px)),
    )
    ws.add_image(image)


def build_letter_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet("مکتوب", 1)
    ws.sheet_properties.tabColor = argb(GOLD)
    page_a4(ws, fit_height=1, center_vertical=False)
    ws.sheet_view.zoomScale = 120
    ws.print_options.verticalCentered = False

    # Sum stays near the A4 printable width so the page is not shrunk, and the
    # signature stays near the bottom instead of floating in a short page.
    widths = [8.7, 8.7, 8.7, 9.6, 7.5, 7.5, 9.6, 8.7, 8.7, 10.2]
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(index)].width = width

    heights = {
        1: 8,
        2: 20,
        3: 20,
        4: 18,
        5: 18,
        6: 22,
        7: 7,
        8: 26,
        9: 26,
        10: 8,
        11: 8,
        12: 26,
        13: 8,
        14: 26,
        15: 6,
        16: 26,
        17: 6,
        18: 26,
        19: 6,
    }
    for body_row in range(20, 37):
        heights[body_row] = 19.4
    heights.update({
        37: 8,
        38: 22,
        39: 6,
        40: 22,
        41: 18,
        42: 10,
        43: 7,
        44: 20,
        45: 16,
        46: 8,
    })
    for index, height in heights.items():
        ws.row_dimensions[index].height = height

    paper = dict(fill=fill(WHITE), locked=True)
    for row in range(1, 47):
        for col in range(1, 11):
            cell = ws.cell(row, col, None)
            cell.fill = fill(WHITE)
            cell.protection = Protection(locked=True)

    merge(ws, 1, 1, 1, 10, fill=fill(GREEN), font=font(8), alignment=align("center"), locked=True)
    merge(ws, 46, 1, 46, 10, fill=fill(GREEN), font=font(8), alignment=align("center"), locked=True)

    center = align("center", "center")
    right = align("right", "center")
    left_align = align("left", "center")
    body_align = align("right", "top")

    merge(ws, 2, 1, 3, 4, "=DrLine1", font=font(16, bold=True), alignment=center, **paper)
    merge(ws, 2, 7, 3, 10, "=PsLine1", font=font(16, bold=True), alignment=center, **paper)
    merge(ws, 4, 1, 5, 4, "=DrLine2", font=font(12, color=GREEN), alignment=center, **paper)
    merge(ws, 4, 7, 5, 10, "=PsLine2", font=font(12, color=GREEN), alignment=center, **paper)
    merge(ws, 6, 1, 6, 4, "=DrLine3", font=font(13, bold=True), alignment=center, **paper)
    merge(ws, 6, 7, 6, 10, "=PsLine3", font=font(13, bold=True), alignment=center, **paper)
    merge(ws, 2, 5, 6, 6, None, fill=fill(WHITE), alignment=center, locked=True)
    rule = Border(top=side("thin", GOLD), bottom=side("medium", GREEN))
    merge(ws, 7, 1, 7, 10, None, fill=fill(WHITE), border=rule, alignment=center, locked=True)

    meta = font(12, color=INK)
    merge(
        ws, 8, 1, 8, 4,
        '="د محرمیت درجه:  "&IF(ConfLevel="","",ConfLevel)',
        font=meta, alignment=left_align, **paper,
    )
    merge(
        ws, 8, 7, 8, 10,
        '="شمېره:  "&IF(RefNo="","",RefNo)',
        font=meta, alignment=right, **paper,
    )
    merge(
        ws, 9, 1, 9, 4,
        '="د استعجالیت درجه:  "&IF(Urgency="","",Urgency)',
        font=meta, alignment=left_align, **paper,
    )
    merge(
        ws, 9, 7, 9, 10,
        '="نېټه:  "&IF(LetterDate="","",LetterDate)',
        font=meta, alignment=right, **paper,
    )
    merge(ws, 10, 1, 10, 10, None, fill=fill(WHITE), border=BOTTOM_HAIR, alignment=center, locked=True)

    merge(
        ws, 12, 1, 12, 10, BISMILLAH,
        font=font(18, bold=True, color=GREEN),
        alignment=center,
        **paper,
    )
    merge(ws, 14, 1, 14, 10, "=Addressee", font=font(13, bold=True), alignment=right, **paper)
    merge(
        ws, 16, 1, 16, 10,
        '="موضوع:  "&IF(Subject="","",Subject)',
        font=font(13, bold=True),
        alignment=right,
        **paper,
    )
    merge(ws, 18, 1, 18, 10, "=Greeting", font=font(13), alignment=right, **paper)
    merge(ws, 20, 1, 36, 10, "=Body", font=font(13), alignment=body_align, **paper)
    merge(ws, 38, 1, 38, 10, "=Closing", font=font(13), alignment=center, **paper)
    merge(ws, 40, 1, 40, 10, "=Signer", font=font(14, bold=True), alignment=center, **paper)
    merge(ws, 41, 1, 41, 10, "=Rank", font=font(12, color=MUTED), alignment=center, **paper)
    merge(ws, 43, 1, 43, 10, None, fill=fill(WHITE), border=BOTTOM_GREEN, alignment=center, locked=True)
    merge(
        ws, 44, 1, 44, 10,
        '="کاپي:  "&IF(CopyTo="","",CopyTo)',
        font=font(11),
        alignment=right,
        **paper,
    )
    merge(
        ws, 45, 1, 45, 10,
        '=PsLine2&"   —   "&PsLine3',
        font=font(9, color=MUTED),
        alignment=center,
        **paper,
    )

    # Rows 2–6 are 94pt. The seal stays circular inside columns E:F.
    place_emblem(ws, row=1, col=4, px=102, col_off=6, row_off=12)
    ws.print_area = "A1:J46"
    ws.sheet_view.selection[0].activeCell = "A14"
    ws.sheet_view.selection[0].sqref = "A14"
    protect_sheet(ws)


def build_guide_sheet(wb: Workbook) -> None:
    ws = wb.create_sheet("لارښود", 2)
    ws.sheet_properties.tabColor = argb(GREEN_MID)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 120
    ws.column_dimensions["A"].width = 3
    ws.column_dimensions["B"].width = 92
    ws.column_dimensions["C"].width = 3
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.horizontalCentered = True
    ws.print_options.horizontalCentered = True
    ws.page_margins = PageMargins(
        left=0.55, right=0.55, top=0.5, bottom=0.45, header=0.16, footer=0.16
    )
    ws.sheet_view.view = "pageLayout"

    lines: list[tuple[str, str, float, float]] = [
        ("title", "څنګه کارېږي؟", 22, 34),
        (
            "lead",
            "دا د رسمي مکتوب منظم ټیمپلېټ دی. تاسو یوازې لیکنه کوئ. لوګو، سرلیک، بسم الله او د پاڼې بڼه چمتو ده.",
            13,
            32,
        ),
        ("section", "په اکسیل کې", 15, 26),
        ("body", "۱. د «لیکنه» پاڼې شنه خانې ډکې کړئ. کریمې خانې مخکې ډکې دي.", 13, 24),
        ("body", "۲. د محرمیت او استعجالیت درجه له ښکته لیست څخه وټاکئ.", 13, 24),
        ("body", "۳. نېټه د لمریزې تقویم په بڼه ولیکئ، لکه ۱۴۰۵/۱/۲۹.", 13, 24),
        ("body", "۴. مخاطب لکه داسې ولیکئ: د ۰۶۹ محترم ریاست ۰۴ مدیریت ته!", 13, 24),
        ("body", "۵. په متن کې نوې کرښه: Alt+Enter.", 13, 24),
        ("body", "۶. د «مکتوب» پاڼه یوازې د کتنې او چاپ لپاره ده. هلته مه لیکئ.", 13, 24),
        ("body", "۷. چاپ: هماغه پاڼه پرانیزئ، بیا File → Print، یا PDF.", 13, 24),
        ("body", "۸. که لیک په یوه پاڼه کې کوچنی شي، اوږد متن په ورډ کې ولیکئ.", 13, 24),
        ("section", "په ورډ کې", 15, 26),
        ("body", "۱. فایل templates/maktub-template.docx پرانیزئ.", 13, 24),
        ("body", "۲. پر خړ لیک کلیک وکړئ او ولیکئ. خړ لیک پخپله پاکېږي.", 13, 24),
        ("body", "۳. سلام او «والسلام» مخکې لیکل شوي دي. که اړتیا وه، بدل یې کړئ.", 13, 24),
        ("body", "۴. Save As سره نوې کاپي خوندي کړئ، چې اصلي ټیمپلېټ تش پاتې شي.", 13, 24),
        ("section", "لوګو او سرلیک", 15, 26),
        ("body", "لوګو د ۰۶۹ نښه ده او د لیک په سر کې ولاړه ده.", 13, 24),
        ("body", "که د ادارې نوم بدلېږي، د «لیکنه» پاڼې په پای کې د سرلیک کریمې خانې سمه کړئ.", 13, 28),
        ("body", "«بسم الله الرحمن الرحیم» ثابت دی او په هر مکتوب کې پاتې کېږي.", 13, 24),
        ("section", "ساتنه", 15, 26),
        ("body", "بڼه تړل شوې ده، چې خانې له خپله ځایه ونه خوځېږي.", 13, 24),
        ("body", "د خلاصولو لپاره: Review → Unprotect. پاسورډ نشته.", 13, 24),
        (
            "note",
            "اکسیل د یوې پاڼې مکتوب لپاره دی؛ لاسلیک د پاڼې په پای کې پاتې کېږي. ورډ د اوږد متن لپاره دی؛ لاسلیک تر متن وروسته راځي.",
            12,
            36,
        ),
    ]

    for index in range(1, len(lines) + 2):
        ws.cell(index, 1).fill = fill(GREEN)
        ws.cell(index, 3).fill = fill(WHITE)

    for index, (kind, text, size, height) in enumerate(lines, start=1):
        if kind == "title":
            cell_font = font(size, bold=True, color=WHITE)
            cell_fill = fill(GREEN)
            horizontal = "right"
        elif kind == "section":
            cell_font = font(size, bold=True, color=WHITE)
            cell_fill = fill(GREEN)
            horizontal = "right"
        elif kind == "lead":
            cell_font = font(size, color=GREEN)
            cell_fill = fill(MINT)
            horizontal = "right"
        elif kind == "note":
            cell_font = font(size, color=MUTED)
            cell_fill = fill(CREAM)
            horizontal = "right"
        else:
            cell_font = font(size, color=INK)
            cell_fill = fill(WHITE)
            horizontal = "right"
        cell = ws.cell(index, 2, text)
        cell.font = cell_font
        cell.fill = cell_fill
        cell.alignment = align(horizontal, "center")
        ws.row_dimensions[index].height = height

    ws.row_dimensions[len(lines) + 1].height = 10
    ws.print_area = f"A1:C{len(lines)}"
    protect_sheet(ws)


def build_workbook(path: Path, sample: dict | None) -> None:
    wb = Workbook()
    default = wb.active
    wb.remove(default)
    build_lists(wb)
    build_input_sheet(wb, sample)
    build_letter_sheet(wb)
    build_guide_sheet(wb)
    wb.active = wb["لیکنه"]
    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.calcOnSave = True
    wb.properties.title = "د رسمي مکتوب ټیمپلېټ"
    wb.properties.subject = "ریاست ۰۶۹"
    wb.properties.creator = "ریاست ۰۶۹"
    wb.properties.description = (
        "یوازې د «لیکنه» پاڼه ډکه کړئ. د «مکتوب» پاڼه د چاپ لپاره ده."
    )
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def _rfonts(rPr, name: str) -> None:
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), name)


def style_run(run, *, size: float, bold: bool = False, color: str = INK, lang: str = "ps-AF") -> None:
    run.font.name = FONT_NAME
    run.font.size = Pt(size)
    run.bold = bold
    run.font.color.rgb = RGBColor.from_string(color)
    rPr = run._element.get_or_add_rPr()
    _rfonts(rPr, FONT_NAME)
    for tag, value in (("w:sz", str(int(size * 2))), ("w:szCs", str(int(size * 2)))):
        node = rPr.find(qn(tag))
        if node is None:
            node = OxmlElement(tag)
            rPr.append(node)
        node.set(qn("w:val"), value)
    if bold:
        for tag in ("w:b", "w:bCs"):
            if rPr.find(qn(tag)) is None:
                rPr.append(OxmlElement(tag))
    if rPr.find(qn("w:rtl")) is None:
        rPr.append(OxmlElement("w:rtl"))
    lang_el = rPr.find(qn("w:lang"))
    if lang_el is None:
        lang_el = OxmlElement("w:lang")
        rPr.append(lang_el)
    lang_el.set(qn("w:val"), lang)
    lang_el.set(qn("w:bidi"), lang)


def set_paragraph_rtl(paragraph, where: str = "start", before: float = 0, after: float = 0, line: float | None = None) -> None:
    """where is start (right in RTL), end (left in RTL), or center."""
    pPr = paragraph._p.get_or_add_pPr()
    if pPr.find(qn("w:bidi")) is None:
        bidi = OxmlElement("w:bidi")
        bidi.set(qn("w:val"), "1")
        pPr.append(bidi)
    jc = pPr.find(qn("w:jc"))
    if jc is None:
        jc = OxmlElement("w:jc")
        pPr.append(jc)
    jc.set(qn("w:val"), where)
    fmt = paragraph.paragraph_format
    fmt.space_before = Pt(before)
    fmt.space_after = Pt(after)
    fmt.line_spacing = line if line is not None else 1.0


def shade_cell(cell, color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def set_cell_width(cell, twips: int) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = tcPr.find(qn("w:tcW"))
    if tcW is None:
        tcW = OxmlElement("w:tcW")
        tcPr.append(tcW)
    tcW.set(qn("w:w"), str(twips))
    tcW.set(qn("w:type"), "dxa")


def set_cell_valign(cell, value: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    valign = OxmlElement("w:vAlign")
    valign.set(qn("w:val"), value)
    tcPr.append(valign)


def set_table_fixed(table, widths_cm: list[float], bottom: tuple[str, str] | None = None) -> None:
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.allow_autofit = False
    tbl = table._tbl
    tblPr = tbl.tblPr
    total = sum(int(w * 567) for w in widths_cm)
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(total))
    tblW.set(qn("w:type"), "dxa")
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        node = OxmlElement(f"w:{edge}")
        if edge == "bottom" and bottom is not None:
            node.set(qn("w:val"), "single")
            node.set(qn("w:sz"), bottom[0])
            node.set(qn("w:space"), "0")
            node.set(qn("w:color"), bottom[1])
        else:
            node.set(qn("w:val"), "nil")
        borders.append(node)
    tblPr.append(borders)
    grid = tbl.find(qn("w:tblGrid"))
    for index, width in enumerate(widths_cm):
        twips = int(width * 567)
        grid[index].set(qn("w:w"), str(twips))
        for cell in table.columns[index].cells:
            set_cell_width(cell, twips)


def set_exact_row_height(row, twips: int) -> None:
    trPr = row._tr.get_or_add_trPr()
    trHeight = OxmlElement("w:trHeight")
    trHeight.set(qn("w:val"), str(twips))
    trHeight.set(qn("w:hRule"), "exact")
    trPr.append(trHeight)


def paragraph_bottom_border(paragraph, color: str, size: str) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), size)
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)
    pBdr.append(bottom)
    pPr.append(pBdr)


def add_text(paragraph, text: str, *, size: float, bold: bool = False, color: str = INK, lang: str = "ps-AF"):
    run = paragraph.add_run(text)
    style_run(run, size=size, bold=bold, color=color, lang=lang)
    return run


class SdtIds:
    def __init__(self) -> None:
        self.value = 100


SDT_IDS = SdtIds()


def _sdt_pr(tag: str, alias: str, *, placeholder: bool, multiline: bool = False, items: tuple[str, ...] | None = None):
    sdtPr = OxmlElement("w:sdtPr")
    ident = OxmlElement("w:id")
    ident.set(qn("w:val"), str(SDT_IDS.value))
    SDT_IDS.value += 1
    sdtPr.append(ident)
    alias_el = OxmlElement("w:alias")
    alias_el.set(qn("w:val"), alias)
    sdtPr.append(alias_el)
    tag_el = OxmlElement("w:tag")
    tag_el.set(qn("w:val"), tag)
    sdtPr.append(tag_el)
    lock = OxmlElement("w:lock")
    lock.set(qn("w:val"), "sdtLocked")
    sdtPr.append(lock)
    if items:
        dropdown = OxmlElement("w:dropDownList")
        for item in items:
            node = OxmlElement("w:listItem")
            node.set(qn("w:displayText"), item)
            node.set(qn("w:value"), item)
            dropdown.append(node)
        sdtPr.append(dropdown)
    else:
        text = OxmlElement("w:text")
        if multiline:
            text.set(qn("w:multiLine"), "1")
        sdtPr.append(text)
    if placeholder:
        showing = OxmlElement("w:showingPlcHdr")
        sdtPr.append(showing)
    return sdtPr


def add_inline_sdt(
    paragraph,
    tag: str,
    alias: str,
    text: str,
    *,
    size: float,
    bold: bool = False,
    placeholder: bool = False,
    items: tuple[str, ...] | None = None,
    multiline: bool = False,
    lang: str = "ps-AF",
) -> None:
    sdt = OxmlElement("w:sdt")
    sdt.append(_sdt_pr(tag, alias, placeholder=placeholder, multiline=multiline, items=items))
    content = OxmlElement("w:sdtContent")
    run = paragraph.add_run(text)
    color = "7A8680" if placeholder else INK
    style_run(run, size=size, bold=bold, color=color, lang=lang)
    content.append(run._element)
    sdt.append(content)
    paragraph._p.append(sdt)


def configure_styles(document: Document) -> None:
    normal = document.styles["Normal"]
    normal.font.name = FONT_NAME
    normal.font.size = Pt(13)
    normal.font.color.rgb = RGBColor.from_string(INK)
    rPr = normal.element.get_or_add_rPr()
    _rfonts(rPr, FONT_NAME)
    pPr = normal.element.get_or_add_pPr()
    if pPr.find(qn("w:bidi")) is None:
        bidi = OxmlElement("w:bidi")
        bidi.set(qn("w:val"), "1")
        pPr.append(bidi)
    fmt = normal.paragraph_format
    fmt.space_before = Pt(0)
    fmt.space_after = Pt(0)
    fmt.line_spacing = 1.0


def add_field_run(paragraph, instruction: str, size: float = 9) -> None:
    def make_run():
        run = paragraph.add_run()
        style_run(run, size=size, color=MUTED)
        return run._r

    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    make_run().append(begin)
    instr = OxmlElement("w:instrText")
    instr.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instr.text = instruction
    make_run().append(instr)
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    make_run().append(separate)
    shown = paragraph.add_run("1")
    style_run(shown, size=size, color=MUTED)
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    make_run().append(end)


def build_header_table(document: Document, widths: list[float]) -> None:
    table = document.add_table(rows=1, cols=3)
    set_table_fixed(table, widths, bottom=("18", GREEN))
    dari, mark, pashto = table.rows[0].cells
    for cell in (dari, mark, pashto):
        set_cell_valign(cell, "center")
    pairs = (
        (dari, (DARI_1, DARI_2, DARI_3), "fa-AF"),
        (pashto, (PS_1, PS_2, PS_3), "ps-AF"),
    )
    for cell, lines, lang in pairs:
        first = cell.paragraphs[0]
        set_paragraph_rtl(first, "center", 0, 0)
        add_text(first, lines[0], size=15, bold=True, lang=lang)
        for text, size, bold in ((lines[1], 11, False), (lines[2], 12, True)):
            paragraph = cell.add_paragraph()
            set_paragraph_rtl(paragraph, "center", 1, 0)
            color = GREEN if not bold else INK
            add_text(paragraph, text, size=size, bold=bold, color=color, lang=lang)
    logo_p = mark.paragraphs[0]
    set_paragraph_rtl(logo_p, "center")
    run = logo_p.add_run()
    run.add_picture(str(EMBLEM_PATH), width=Cm(3.15))


def build_meta_table(document: Document, width: float, sample: dict | None) -> None:
    table = document.add_table(rows=2, cols=2)
    set_table_fixed(table, [width / 2, width / 2])
    left_items = (
        ("د محرمیت درجه:", "ConfLevel", CONF_LEVELS, "محرم"),
        ("د استعجالیت درجه:", "Urgency", URGENCY_LEVELS, "عادي"),
    )
    right_items = (
        ("شمېره:", "RefNo", None, "۰۰۰"),
        ("نېټه:", "LetterDate", None, "۱۴۰۵/۱/۱"),
    )
    for index, ((left_label, left_key, left_items_list, left_default), (right_label, right_key, _, right_default)) in enumerate(
        zip(left_items, right_items)
    ):
        left, right = table.rows[index].cells
        for cell, label, key, items, default, side_name in (
            (left, left_label, left_key, left_items_list, left_default, "left"),
            (right, right_label, right_key, None, right_default, "right"),
        ):
            paragraph = cell.paragraphs[0]
            # RTL start sits on the right edge; end sits on the left edge.
            set_paragraph_rtl(paragraph, "end" if side_name == "left" else "start", 2, 1)
            add_text(paragraph, label + "  ", size=12, bold=True, color=GREEN)
            if sample is not None:
                add_text(paragraph, sample[key], size=12, bold=False)
            elif items:
                add_inline_sdt(
                    paragraph, key, label, default,
                    size=12, items=items, placeholder=False,
                )
            else:
                add_inline_sdt(
                    paragraph, key, label, default,
                    size=12, placeholder=True,
                )


def filled_or_placeholder(sample: dict | None, key: str, placeholder: str) -> tuple[str, bool]:
    if sample is not None:
        return sample[key], False
    return placeholder, True


def build_document(path: Path, sample: dict | None) -> None:
    document = Document()
    configure_styles(document)
    section = document.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(1.55)
    section.right_margin = Cm(1.55)
    section.top_margin = Cm(1.25)
    section.bottom_margin = Cm(1.55)
    section.header_distance = Cm(0.4)
    section.footer_distance = Cm(0.35)
    section.different_first_page_header_footer = True

    content_width = 17.9
    body = document.element.body
    first = body.find(qn("w:p"))
    if first is not None:
        body.remove(first)

    bar = document.add_table(rows=1, cols=1)
    set_table_fixed(bar, [content_width])
    shade_cell(bar.cell(0, 0), GREEN)
    set_exact_row_height(bar.rows[0], 120)
    set_paragraph_rtl(bar.cell(0, 0).paragraphs[0], "center")

    build_header_table(document, [6.75, 4.4, 6.75])
    gold = document.add_paragraph()
    set_paragraph_rtl(gold, "center", 0, 2)
    paragraph_bottom_border(gold, GOLD, "12")
    add_text(gold, "", size=2)

    build_meta_table(document, content_width, sample)
    hair = document.add_paragraph()
    set_paragraph_rtl(hair, "center", 0, 4)
    paragraph_bottom_border(hair, "D5DDD8", "6")

    bismillah = document.add_paragraph()
    set_paragraph_rtl(bismillah, "center", 8, 8)
    add_text(bismillah, BISMILLAH, size=18, bold=True, color=GREEN, lang="ar-SA")

    addressee = document.add_paragraph()
    set_paragraph_rtl(addressee, "start", 8, 2)
    text, is_placeholder = filled_or_placeholder(sample, "Addressee", "مخاطب دلته ولیکئ")
    if sample is None:
        add_inline_sdt(addressee, "Addressee", "مخاطب", text, size=13, bold=True, placeholder=is_placeholder, multiline=True)
    else:
        add_text(addressee, text, size=13, bold=True)

    subject = document.add_paragraph()
    set_paragraph_rtl(subject, "start", 4, 2)
    add_text(subject, "موضوع:  ", size=13, bold=True, color=GREEN)
    text, is_placeholder = filled_or_placeholder(sample, "Subject", "موضوع دلته ولیکئ")
    if sample is None:
        add_inline_sdt(subject, "Subject", "موضوع", text, size=13, bold=True, placeholder=is_placeholder)
    else:
        add_text(subject, text, size=13, bold=True)

    greeting = document.add_paragraph()
    set_paragraph_rtl(greeting, "start", 6, 2)
    if sample is None:
        add_inline_sdt(greeting, "Greeting", "سلام", GREETING, size=13, placeholder=False)
    else:
        add_text(greeting, sample["Greeting"], size=13)

    body_p = document.add_paragraph()
    set_paragraph_rtl(body_p, "start", 6, 6, 1.15)
    text, is_placeholder = filled_or_placeholder(sample, "Body", "د مکتوب متن دلته ولیکئ.")
    if sample is None:
        add_inline_sdt(
            body_p, "Body", "د مکتوب متن", text,
            size=13, placeholder=True, multiline=True,
        )
    else:
        add_text(body_p, text, size=13)

    closing = document.add_paragraph()
    set_paragraph_rtl(closing, "center", 10, 2)
    if sample is None:
        add_inline_sdt(closing, "Closing", "پای", CLOSING, size=13, placeholder=False)
    else:
        add_text(closing, sample["Closing"], size=13)

    signer = document.add_paragraph()
    set_paragraph_rtl(signer, "center", 8, 0)
    text, is_placeholder = filled_or_placeholder(sample, "Signer", "نوم او تخلص")
    if sample is None:
        add_inline_sdt(signer, "Signer", "لاسلیک", text, size=14, bold=True, placeholder=True)
    else:
        add_text(signer, text, size=14, bold=True)

    rank = document.add_paragraph()
    set_paragraph_rtl(rank, "center", 0, 6)
    text, is_placeholder = filled_or_placeholder(sample, "Rank", "دنده")
    if sample is None:
        add_inline_sdt(rank, "Rank", "دنده", text, size=12, placeholder=True)
    else:
        add_text(rank, text, size=12, color=MUTED)

    rule = document.add_paragraph()
    set_paragraph_rtl(rule, "center", 4, 2)
    paragraph_bottom_border(rule, GREEN, "12")

    copy_line = document.add_paragraph()
    set_paragraph_rtl(copy_line, "start", 4, 0)
    add_text(copy_line, "کاپي:  ", size=11, bold=True, color=GREEN)
    text, is_placeholder = filled_or_placeholder(sample, "CopyTo", "—")
    if sample is None:
        add_inline_sdt(copy_line, "CopyTo", "کاپي", text, size=11, placeholder=True)
    else:
        add_text(copy_line, text, size=11)

    foot = section.footer.paragraphs[0]
    set_paragraph_rtl(foot, "center", 2, 0)
    paragraph_bottom_border(foot, GREEN, "12")
    # Border on the footer paragraph sits under the text. Draw the rule above via a top border.
    pPr = foot._p.get_or_add_pPr()
    pBdr = pPr.find(qn("w:pBdr"))
    if pBdr is None:
        pBdr = OxmlElement("w:pBdr")
        pPr.append(pBdr)
    top = OxmlElement("w:top")
    top.set(qn("w:val"), "single")
    top.set(qn("w:sz"), "12")
    top.set(qn("w:space"), "8")
    top.set(qn("w:color"), GREEN)
    pBdr.append(top)
    add_text(foot, f"{PS_2}   —   {PS_3}      ", size=9, color=MUTED)
    add_text(foot, "پاڼه ", size=9, color=MUTED)
    add_field_run(foot, " PAGE ", 9)

    follow = section.header.paragraphs[0]
    set_paragraph_rtl(follow, "start", 0, 2)
    paragraph_bottom_border(follow, GREEN, "10")
    add_text(follow, f"{PS_2}  —  {PS_3}  —  د مکتوب دوام", size=10, bold=True, color=GREEN)

    first_footer = section.first_page_footer.paragraphs[0]
    set_paragraph_rtl(first_footer, "center", 2, 0)
    pPr = first_footer._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    top = OxmlElement("w:top")
    top.set(qn("w:val"), "single")
    top.set(qn("w:sz"), "12")
    top.set(qn("w:space"), "8")
    top.set(qn("w:color"), GREEN)
    pBdr.append(top)
    pPr.append(pBdr)
    add_text(first_footer, f"{PS_2}   —   {PS_3}      ", size=9, color=MUTED)
    add_text(first_footer, "پاڼه ", size=9, color=MUTED)
    add_field_run(first_footer, " PAGE ", 9)

    core = document.core_properties
    core.title = "د رسمي مکتوب ټیمپلېټ"
    core.subject = "ریاست ۰۶۹"
    core.category = "مکتوب"
    core.language = "ps-AF"
    core.comments = "پر خړ ځایونو کلیک وکړئ او ولیکئ. خړ لیک پخپله پاکېږي."

    settings = document.settings.element
    theme = OxmlElement("w:themeFontLang")
    theme.set(qn("w:val"), "ps-AF")
    theme.set(qn("w:bidi"), "ps-AF")
    settings.append(theme)
    if sample is None:
        protection = OxmlElement("w:documentProtection")
        protection.set(qn("w:edit"), "forms")
        protection.set(qn("w:enforcement"), "1")
        settings.append(protection)

    path.parent.mkdir(parents=True, exist_ok=True)
    document.save(path)


def build_all(preview_dir: Path | None) -> None:
    build_emblem(EMBLEM_PATH)
    build_workbook(ROOT / "maktub-template.xlsx", sample=None)
    build_document(ROOT / "maktub-template.docx", sample=None)
    if preview_dir is not None:
        preview_dir.mkdir(parents=True, exist_ok=True)
        build_workbook(preview_dir / "maktub-sample.xlsx", SAMPLE)
        build_document(preview_dir / "maktub-sample.docx", SAMPLE)


def main() -> None:
    parser = argparse.ArgumentParser(description="د مکتوب ټیمپلېټ جوړوي.")
    parser.add_argument("--preview", type=Path, default=None, help="همدلته د ډکې بېلګې فایلونه هم ولیکه")
    args = parser.parse_args()
    build_all(args.preview)
    print(f"emblem  {EMBLEM_PATH}")
    print(f"excel   {ROOT / 'maktub-template.xlsx'}")
    print(f"word    {ROOT / 'maktub-template.docx'}")


if __name__ == "__main__":
    main()
