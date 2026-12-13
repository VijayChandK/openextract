"""
The Excel writer (xlsx_out.py): files laid out as iMazing's are, so anything that
reads iMazing's Excel files reads these.

Only made-up data lives in this repository. To also compare with real iMazing
files, set OPENEXTRACT_IMAZING_SAMPLES to a folder holding them (never commit them):
every Safari_History_*, Safari_Bookmarks_*, Voicemail_*, Call_History_*, Contacts_*,
Messages_* and WhatsApp_* file there is read and written back, and the two must agree
cell by cell.
"""

import datetime as dt
import glob
import os
import sys
import zipfile
from datetime import timezone

import pytest

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.dirname(__file__))
import xlsx_out as X  # noqa: E402
from xlsx_support import assert_imazing_layout, load  # noqa: E402

NOW = dt.datetime(2026, 12, 13, 7, 46, 57)


def _row(kind, **given):
    """A made-up row: text where text goes, a date where a date goes."""
    out = []
    for header, t in X.SCHEMAS[kind][1]:
        if header in given:
            out.append(given[header])
        elif t == "date":
            out.append(dt.datetime(2026, 5, 22, 0, 28, 20))
        elif t == "date_or_blank":
            out.append("")
        elif t == "int":
            out.append(1)
        else:
            out.append("")
    return out


@pytest.mark.parametrize("kind", sorted(X.SCHEMAS))
def test_every_kind_has_the_layout(tmp_path, kind):
    rows = [_row(kind), _row(kind)]
    path = X.write_xlsx(str(tmp_path), kind, rows, chats=3, now=NOW)
    assert_imazing_layout(path, kind, expect_rows=2)


def test_file_names():
    assert X.file_name("safari_history", now=NOW) == "Safari_History_-_2026-12-13_07_46_57.xlsx"
    assert X.file_name("safari_bookmarks", now=NOW) == "Safari_Bookmarks_-_2026-12-13_07_46_57.xlsx"
    assert X.file_name("voicemail", now=NOW) == "Voicemail_-_2026-12-13_07_46_57.xlsx"
    assert X.file_name("call_history", now=NOW) == "Call_History_-_2026-12-13_07_46_57.xlsx"
    assert X.file_name("contacts", now=NOW) == "Contacts_-_2026-12-13_07_46_57.xlsx"
    assert X.file_name("messages", chats=1613) == "Messages_-_1613_chat_sessions.xlsx"
    assert X.file_name("whatsapp", chats=29) == "WhatsApp_-_29_chat_sessions.xlsx"


def test_never_overwrites(tmp_path):
    a = X.write_xlsx(str(tmp_path), "messages", [_row("messages")], chats=2)
    b = X.write_xlsx(str(tmp_path), "messages", [_row("messages")], chats=2)
    assert os.path.basename(a) == "Messages_-_2_chat_sessions.xlsx"
    assert os.path.basename(b) == "Messages_-_2_chat_sessions (2).xlsx"


def test_an_empty_value_is_empty_text_not_a_missing_cell(tmp_path):
    path = X.write_xlsx(str(tmp_path), "safari_history", [_row("safari_history")], now=NOW)
    redirected = load(path)["D2"]
    assert redirected.value == "" and redirected.data_type == "s"


def test_a_value_that_looks_like_a_formula_stays_text(tmp_path):
    nasty = ["=1+1", "+44 20 7946 0958", "-5", "@SUM(A1)", " padded ", "line\nbreak", "a]]>b", "<b>&amp;</b>"]
    rows = [_row("voicemail", Transcript=t) for t in nasty]
    path = X.write_xlsx(str(tmp_path), "voicemail", rows, now=NOW)
    got = [r[4] for r in assert_imazing_layout(path, "voicemail")]
    assert got == nasty
    with zipfile.ZipFile(path) as z:
        assert b"<f>" not in z.read("xl/worksheets/sheet1.xml")


def test_characters_xml_cannot_hold_are_dropped_and_long_text_is_cut(tmp_path):
    rows = [_row("messages", Text="a\x00b\x0bc\x1fd￾e\ud800f"), _row("messages", Text="x" * 40000)]
    path = X.write_xlsx(str(tmp_path), "messages", rows, chats=1)
    texts = [r[14] for r in assert_imazing_layout(path, "messages")]
    assert texts[0] == "abcde�f" and len(texts[1]) == X.MAX_CELL_CHARS


def test_non_latin_names_and_emoji_survive(tmp_path):
    names = ["శ్రీనివాస్", "李小龍", "Zoë 👍", "‎WhatsApp Audio"]
    path = X.write_xlsx(str(tmp_path), "call_history", [_row("call_history", Contact=n) for n in names], now=NOW)
    assert [r[4] for r in assert_imazing_layout(path, "call_history")] == names


def test_dates_are_plain_local_times_down_to_the_second(tmp_path):
    # 2026-05-22T00:28:20.9 UTC shown in a zone 5h30 ahead: 05:58:20, no zone, no fraction
    ist = timezone(dt.timedelta(hours=5, minutes=30))
    when = X.local_naive("2026-05-22T00:28:20.900000+00:00", ist)
    assert when == dt.datetime(2026, 5, 22, 5, 58, 20) and when.tzinfo is None
    assert X.text_date("2026-05-22T00:28:20+00:00", ist) == "2026-05-22 05:58:20"
    assert X.local_naive("not a date") is None and X.text_date(None) == ""
    path = X.write_xlsx(str(tmp_path), "call_history", [_row("call_history", Date=when)], now=NOW)
    assert assert_imazing_layout(path, "call_history")[0][1] == when


def test_a_date_that_cannot_be_read_is_kept_as_the_text_it_came_as(tmp_path):
    path = X.write_xlsx(str(tmp_path), "call_history", [_row("call_history", Date="garbled")], now=NOW)
    assert load(path)["B2"].value == "garbled"


def test_clock():
    assert [X.clock(v) for v in (0, 1, 61, 3661, 85.6, None, "x", -4)] == \
        ["00:00:00", "00:00:01", "00:01:01", "01:01:01", "00:01:26", "00:00:00", "00:00:00", "00:00:00"]


def test_visit_count_is_a_whole_number(tmp_path):
    path = X.write_xlsx(str(tmp_path), "safari_history", [_row("safari_history", **{"Visit count": 7})], now=NOW)
    assert assert_imazing_layout(path, "safari_history")[0][4] == 7


def test_a_row_of_the_wrong_length_is_refused(tmp_path):
    with pytest.raises(ValueError):
        X.write_xlsx(str(tmp_path), "voicemail", [["only", "two"]])
    assert os.listdir(tmp_path) == []  # nothing half-written is left


def test_too_many_rows_is_refused_and_leaves_nothing(tmp_path, monkeypatch):
    monkeypatch.setattr(X, "MAX_ROWS", 5)
    with pytest.raises(ValueError, match="more than one Excel sheet"):
        X.write_xlsx(str(tmp_path), "voicemail", (_row("voicemail") for _ in range(10)))
    assert os.listdir(tmp_path) == []


def test_header_only_file_when_there_are_no_rows(tmp_path):
    path = X.write_xlsx(str(tmp_path), "contacts", [])
    assert assert_imazing_layout(path, "contacts", expect_rows=0) == []


_SAMPLES = os.environ.get("OPENEXTRACT_IMAZING_SAMPLES")
_KEYS = {"safari_history": "Safari_History_-_", "safari_bookmarks": "Safari_Bookmarks_-_",
         "voicemail": "Voicemail_-_", "call_history": "Call_History_-_", "contacts": "Contacts_-_",
         "messages": "Messages_-_", "whatsapp": "WhatsApp_-_"}


@pytest.mark.skipif(not _SAMPLES, reason="OPENEXTRACT_IMAZING_SAMPLES is not set (real iMazing files stay local)")
@pytest.mark.parametrize("kind", sorted(_KEYS))
def test_matches_real_imazing_files(tmp_path, kind):
    files = glob.glob(os.path.join(_SAMPLES, f"*{_KEYS[kind]}*.xlsx"))
    if not files:
        pytest.skip(f"no {kind} sample in {_SAMPLES}")
    import openpyxl
    real = openpyxl.load_workbook(files[0]).active
    rows = [list(r) for r in real.iter_rows(min_row=2, values_only=True)]
    path = X.write_xlsx(str(tmp_path), kind, rows, chats=7, now=NOW)
    mine = load(path)
    cells = lambda ws: [[(c.value, c.data_type, c.number_format) for c in r] for r in ws.iter_rows()]  # noqa: E731
    assert cells(mine) == cells(real)
