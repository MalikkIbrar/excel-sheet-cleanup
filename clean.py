"""Clean the first tab of an .xlsx into new 'Clean' and 'Problems' tabs.

The original tab is never edited. Usage: python clean.py input.xlsx output.xlsx
"""
import re
import sys
from datetime import datetime

from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


def tidy(value):
    """Trim and collapse spaces in text; leave numbers and dates alone."""
    if isinstance(value, str):
        # Invisible zero-width space and BOM are not whitespace to split().
        value = value.replace("\u200b", "").replace("\ufeff", "")
        return " ".join(value.split()) or None
    return value


# Two ways to write numbers: 1,234.5 (dot decimal) and 1.234,5 (comma decimal).
# Leading zeros never match.
DOT = re.compile(r"-?([1-9]\d{0,2}(,\d{3})+|[1-9]\d*|0)(\.\d+)?")
COMMA = re.compile(r"-?([1-9]\d{0,2}(\.\d{3})+|[1-9]\d*|0)(,\d+)?")


def number_style(texts):
    """DOT or COMMA, or None if the column does not say which one it uses."""
    dot = any(DOT.fullmatch(t) and not COMMA.fullmatch(t) for t in texts)
    comma = any(COMMA.fullmatch(t) and not DOT.fullmatch(t) for t in texts)
    if dot and comma:
        return None
    if comma:
        return COMMA
    if not dot and any("." in t for t in texts):  # 1.200 alone: 1.2 or 1200?
        return None
    return DOT


def as_number(value, style):
    """Return the number written in a text cell, or None if unsure."""
    if not style or not isinstance(value, str) or not style.fullmatch(value):
        return None
    if style is COMMA:
        plain = value.replace(".", "").replace(",", ".")
    else:
        plain = value.replace(",", "")
    if sum(ch.isdigit() for ch in plain) > 15:  # Excel would lose digits
        return None
    return float(plain) if "." in plain else int(plain)


def fix_text_numbers(rows):
    """Convert a column only when every filled cell in it is a number."""
    for column in zip(*rows):
        style = number_style([v for v in column if isinstance(v, str)])
        numbers = [as_number(v, style) if isinstance(v, str) else v for v in column]
        clear = all(v is None or isinstance(n, (int, float)) for v, n in zip(column, numbers))
        yield numbers if clear else list(column)


ISO = re.compile(r"(\d{4})-(\d{1,2})-(\d{1,2})")
SLASHED = re.compile(r"(\d{1,2})/(\d{1,2})/(\d{4})")


def as_date(value, day_first):
    """Return the date in a text cell, or None. day_first=None skips slashed dates."""
    if match := ISO.fullmatch(value):
        year, month, day = map(int, match.groups())
    elif day_first is not None and (match := SLASHED.fullmatch(value)):
        first, second, year = map(int, match.groups())
        day, month = (first, second) if day_first else (second, first)
    else:
        return None
    try:
        return datetime(year, month, day)
    except ValueError:  # e.g. 31/02/2026
        return None


def day_order(texts):
    """True = day/month, False = month/day, None = the column does not say."""
    pairs = [(int(m[1]), int(m[2])) for t in texts if (m := SLASHED.fullmatch(t))]
    day_first = any(a > 12 for a, _ in pairs)
    month_first = any(b > 12 for _, b in pairs)
    return day_first if day_first != month_first else None


def fix_text_dates(rows):
    """Convert a column only when every filled cell in it is a clear date."""
    for column in zip(*rows):
        order = day_order([v for v in column if isinstance(v, str)])
        dates = [as_date(v, order) if isinstance(v, str) else v for v in column]
        clear = all(v is None or isinstance(d, datetime) for v, d in zip(column, dates))
        yield dates if clear else list(column)


def split_rows(rows):
    """Return (clean_rows, problems). problems = (row_number, reason, values)."""
    clean, problems, seen = [], [], {}
    tidied = [[tidy(v) for v in raw] for raw in rows]
    fixed = [list(r) for r in zip(*fix_text_numbers(tidied))]
    fixed = [list(r) for r in zip(*fix_text_dates(fixed))]
    for number, row in enumerate(fixed, start=2):  # row 1 is the header
        if all(v is None for v in row):
            continue
        key = tuple(v.casefold() if isinstance(v, str) else v for v in row)
        if key in seen:
            problems.append((number, f"same as row {seen[key]}", row))
        elif any(v is None for v in row):
            seen[key] = number
            problems.append((number, "empty cell", row))
        else:
            seen[key] = number
            clean.append(row)
    return clean, problems


def shown(value):
    """Text roughly as Excel will display it, for column width."""
    if isinstance(value, datetime):
        return f"{value:%Y-%m-%d}"
    return "" if value is None else str(value)


def write_sheet(book, title, header, rows):
    sheet = book.create_sheet(title)
    for r, row in enumerate([header] + rows, start=1):
        for c, value in enumerate(row, start=1):
            cell = sheet.cell(r, c, value)
            if isinstance(value, str):
                cell.data_type = "s"  # text stays text, never a formula
            elif isinstance(value, datetime):
                cell.number_format = "yyyy-mm-dd"
    for c, name in enumerate(header, start=1):
        sheet.cell(1, c).font = Font(bold=True)
        width = max(len(shown(row[c - 1])) for row in [header] + rows)
        sheet.column_dimensions[get_column_letter(c)].width = min(width + 3, 60)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions


def read_values(source, sheet):
    """Rows of the first tab, with each formula replaced by its saved result."""
    results = load_workbook(source, data_only=True).worksheets[0]
    for row in sheet.iter_rows():
        for cell in row:
            if cell.data_type == "f" and results[cell.coordinate].value is None:
                raise ValueError(f"formula in {cell.coordinate} has no saved result; "
                                 "open the file in Excel, save it and run again")
    return [list(r) for r in results.iter_rows(values_only=True)]


def clean_file(source, target):
    book = load_workbook(source)
    values = read_values(source, book.worksheets[0])
    if not values:
        raise ValueError("first tab is empty")
    header = [tidy(v) for v in values[0]]
    clean, problems = split_rows(values[1:])
    write_sheet(book, "Clean", header, clean)
    write_sheet(book, "Problems", ["Row", "Reason"] + header,
                [[n, reason] + row for n, reason, row in problems])
    book.save(target)
    return len(clean), len(problems)


if __name__ == "__main__":
    if len(sys.argv) != 3 or sys.argv[1] == sys.argv[2]:
        sys.exit("usage: python clean.py input.xlsx output.xlsx (different files)")
    good, bad = clean_file(sys.argv[1], sys.argv[2])
    print(f"{good} clean rows, {bad} rows to check")
