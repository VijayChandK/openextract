"""Checks shared by the Excel save tests: a saved file must have iMazing's layout
(xlsx_out.py says what that is, measured from real iMazing exports)."""

import datetime as dt
import re
import zipfile

import openpyxl

import xlsx_out

DATE_FORMAT = "yyyy-MM-dd HH:mm:ss"
_NAME = {
    False: r"{start}_-_\d{{4}}-\d{{2}}-\d{{2}}_\d{{2}}_\d{{2}}_\d{{2}}( \(\d+\))?\.xlsx",
    True: r"{start}_-_\d+_chat_sessions( \(\d+\))?\.xlsx",
}


def load(path):
    """The file's one sheet, read back (values as Excel holds them)."""
    wb = openpyxl.load_workbook(path)
    assert wb.sheetnames == ["Sheet1"], wb.sheetnames
    return wb.active


def assert_imazing_layout(path, kind: str, expect_rows: int = None) -> list:
    """Name, sheet, header, cell types and formats are iMazing's; returns the data rows."""
    start, columns, by_chats = xlsx_out.SCHEMAS[kind]
    name = getattr(path, "name", str(path)).split("/")[-1]
    assert re.fullmatch(_NAME[by_chats].format(start=start), name), name
    ws = load(path)
    assert [c.value for c in ws[1]] == [h for h, _ in columns]
    assert ws.freeze_panes is None and ws.auto_filter.ref is None and not ws.column_dimensions
    assert not any(c.font.b for c in ws[1]), "iMazing's header isn't bold"
    rows = list(ws.iter_rows(min_row=2))
    if expect_rows is not None:
        assert len(rows) == expect_rows, (len(rows), expect_rows)
    for row in rows:
        assert len(row) == len(columns)
        for cell, (header, kind_of) in zip(row, columns):
            v = cell.value
            if kind_of == "date":
                ok = isinstance(v, dt.datetime) and cell.number_format == DATE_FORMAT
                ok = ok or v == ""  # a date we couldn't read
            elif kind_of == "date_or_blank":
                ok = (isinstance(v, dt.datetime) and cell.number_format == DATE_FORMAT) or v == ""
            elif kind_of == "int":
                ok = isinstance(v, int) and not isinstance(v, bool)
            else:
                ok = isinstance(v, str) and cell.data_type == "s"
            assert ok, (header, repr(v), cell.number_format, cell.data_type)
    with zipfile.ZipFile(path) as z:
        assert z.namelist() == [
            "[Content_Types].xml", "_rels/.rels", "xl/_rels/workbook.xml.rels", "xl/sharedStrings.xml",
            "xl/styles.xml", "xl/workbook.xml", "xl/worksheets/sheet1.xml"]
    return [[c.value for c in row] for row in rows]
