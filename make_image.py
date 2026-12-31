"""Draw docs/result.png from the script's real output on made-up rows."""
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook
from PIL import Image, ImageDraw, ImageFont

from clean import clean_file, shown

HERE = Path(__file__).parent
ROWS = [
    ["Name", "Phone", "Amount", "Date"],
    ["  Sara   Khan ", "0300123", "1,200", "25/12/2026"],
    ["sara khan", "0300123", 1200, "25/12/2026"],
    ["Ali  Raza", "0301999", "50", "05/01/2026"],
    ["Bilal", None, "9", "13/02/2026"],
]


def font(size, bold=False):
    return ImageFont.truetype("arialbd.ttf" if bold else "arial.ttf", size)


def table(draw, y, title, rows, widths, colour):
    draw.text((70, y), title, font=font(32, True), fill=colour)
    y += 48
    for r, row in enumerate(rows):
        x = 70
        for value, width in zip(row, widths):
            draw.rectangle((x, y, x + width, y + 46), outline="#d5dbdb",
                           fill="#17202a" if r == 0 else "white")
            draw.text((x + 12, y + 10), shown(value), font=font(24, r == 0),
                      fill="white" if r == 0 else "#17202a")
            x += width
        y += 46
    return y + 28


with TemporaryDirectory() as folder:
    source, target = Path(folder) / "in.xlsx", Path(folder) / "out.xlsx"
    book = Workbook()
    for row in ROWS:
        book.active.append(row)
    book.save(source)
    clean_file(source, target)
    result = load_workbook(target)
    clean = [list(r) for r in result["Clean"].iter_rows(values_only=True)]
    problems = [list(r) for r in result["Problems"].iter_rows(values_only=True)]

image = Image.new("RGB", (1600, 1000), "#f5f7fa")
draw = ImageDraw.Draw(image)
draw.text((70, 40), "Excel sheet cleanup: Clean and Problems tabs", font=font(52, True), fill="#17202a")
draw.text((70, 112), "Python demo on made-up data", font=font(28), fill="#5d6d7e")
y = table(draw, 170, "Before", ROWS, (380, 220, 220, 260), "#5d6d7e")
y = table(draw, y, "Clean tab", clean, (380, 220, 220, 260), "#1e8449")
table(draw, y, "Problems tab", problems, (90, 260, 300, 220, 220, 260), "#c0392b")
(HERE / "docs").mkdir(exist_ok=True)
image.save(HERE / "docs" / "result.png")
