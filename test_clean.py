from datetime import datetime

from openpyxl import Workbook, load_workbook

from clean import clean_file


def make(path):
    book = Workbook()
    sheet = book.active
    for row in [
        ["Name", "City", "Amount"],
        ["  Sara   Khan ", "Lahore", 120],
        ["sara khan", "lahore ", 120],
        ["Ali", None, 50],
        [None, None, None],
        ["x", "y", 1],
    ]:
        sheet.append(row)
    sheet["A6"].value = "=1+1"
    sheet["A6"].data_type = "s"
    book.save(path)


def test_clean_and_problem_tabs(tmp_path):
    source, target = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    make(source)
    assert clean_file(source, target) == (2, 2)
    book = load_workbook(target)
    assert book["Sheet"]["A2"].value == "  Sara   Khan "  # original untouched
    assert book["Clean"]["A2"].value == "Sara Khan"
    assert [book["Problems"].cell(r, 2).value for r in (2, 3)] == ["same as row 2", "empty cell"]
    assert [book["Problems"].cell(r, 1).value for r in (2, 3)] == [3, 4]


def test_text_is_never_turned_into_a_formula(tmp_path):
    source, target = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    make(source)
    clean_file(source, target)
    assert load_workbook(target)["Clean"]["A3"].data_type == "s"


def test_text_numbers_become_numbers_only_in_number_columns(tmp_path):
    source, target = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    book = Workbook()
    for row in [["Phone", "Amount", "Code"], ["0300", "1,200", "12"],
                ["0301", 1200.5, "A7"], ["0300", 1200, "12"]]:
        book.active.append(row)
    book.save(source)
    assert clean_file(source, target) == (2, 1)  # "1,200" and 1200 are the same row
    sheet = load_workbook(target)["Clean"]
    assert [c.value for c in sheet[2]] == ["0300", 1200, "12"]  # zero kept, mixed column untouched
    assert [c.value for c in sheet[3]] == ["0301", 1200.5, "A7"]


def test_text_dates_only_when_the_column_is_clear(tmp_path):
    source, target = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    book = Workbook()
    for row in [["Order", "Iso", "Unclear", "Bad"],
                ["25/12/2026", "2026-01-05", "01/02/2026", "31/02/2026"],
                ["05/01/2026", "2026-2-1", "03/04/2026", "13/01/2026"]]:
        book.active.append(row)
    book.save(source)
    clean_file(source, target)
    sheet = load_workbook(target)["Clean"]
    assert sheet["A3"].value == datetime(2026, 1, 5)  # 25/12 shows day comes first
    assert sheet["B3"].value == datetime(2026, 2, 1)
    assert sheet["A3"].number_format == "yyyy-mm-dd"
    assert sheet["C2"].value == "01/02/2026"  # could be either, left alone
    assert sheet["D2"].value == "31/02/2026"  # impossible date, column left alone


def test_comma_decimals_and_unclear_dots(tmp_path):
    source, target = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    book = Workbook()
    for row in [["Euro", "Unclear", "Mixed", "Small"],
                ["1.200", "1.200", "12,5", "0.125"],
                ["12,50", "3.500", "12.5", "1.125"]]:
        book.active.append(row)
    book.save(source)
    clean_file(source, target)
    sheet = load_workbook(target)["Clean"]
    assert [sheet["A2"].value, sheet["A3"].value] == [1200, 12.5]  # 12,50 shows comma decimals
    assert sheet["B2"].value == "1.200"  # could be 1.2 or 1200, left alone
    assert sheet["C2"].value == "12,5"  # both styles in one column, left alone
    assert [sheet["D2"].value, sheet["D3"].value] == [0.125, 1.125]
