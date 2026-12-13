"""
Excel (.xlsx) saves laid out exactly like iMazing's.

Anything that already reads iMazing's Excel files (the same sheet name, the same
columns in the same order, the same cell types, the same file names) reads these
files too. The layout is measured from real iMazing exports:

* one sheet named "Sheet1", the header in row 1, the data from row 2;
* no styling at all: no bold, no frozen row, no filter, no column widths;
* dates are real Excel dates shown as "yyyy-MM-dd HH:mm:ss", in local time with
  no time zone, except where iMazing writes a date as text (Voicemail);
* everything else is text, so phone numbers keep their "+" and leading zeros;
* a value we don't have is an empty *text* cell (not a missing cell);
* file names are "<Kind>_-_YYYY-MM-DD_HH_MM_SS.xlsx", and "Messages_-_<N>_chat_sessions.xlsx"
  and "WhatsApp_-_<N>_chat_sessions.xlsx" for chats.

The file is written by hand (a zip of a few XML parts, the same parts iMazing
writes) because an Excel library writes an empty text cell as a missing cell,
which a reader sees as None instead of "". It also streams, so a million
messages don't sit in memory, and it needs nothing to install.

Column types: "date" a real date; "date_or_blank" a real date, or empty text when
there isn't one; "text"; "int" a whole number.
"""

import os
import re
import tempfile
import zipfile
from datetime import datetime, tzinfo
from typing import Iterable, Optional

from local_dates import local_datetime

# Excel's limits: rows per sheet, and characters in one cell
MAX_ROWS = 1_048_576
MAX_CELL_CHARS = 32_767

SHEET_NAME = "Sheet1"

# kind -> (file name start, [(header, type), ...], chat-count name)
SCHEMAS = {
    "safari_history": ("Safari_History", [
        ("Date", "date"), ("Website", "text"), ("Address", "text"),
        ("Redirected from", "text"), ("Visit count", "int"),
    ], False),
    "safari_bookmarks": ("Safari_Bookmarks", [
        ("Website", "text"), ("Parent", "text"), ("Address", "text"),
    ], False),
    "voicemail": ("Voicemail", [
        # iMazing writes these two as text: "2026-05-22 00:28:20" and "00:00:01"
        ("Date", "text"), ("Contact", "text"), ("Duration", "text"),
        ("Number", "text"), ("Transcript", "text"), ("Service", "text"),
    ], False),
    "call_history": ("Call_History", [
        ("Call type", "text"), ("Date", "date"), ("Duration", "text"),
        ("Number", "text"), ("Contact", "text"), ("Location", "text"), ("Service", "text"),
    ], False),
    "contacts": ("Contacts", [
        ("First Name", "text"), ("Middle Name", "text"), ("Last Name", "text"),
        ("Job Title", "text"), ("Company", "text"), ("Department", "text"),
        ("NickName", "text"), ("Birthday", "text"),
        ("Mobile Phone", "text"), ("Home Phone", "text"), ("Home Fax", "text"),
        ("Home Email", "text"), ("Home Web Page", "text"), ("Home Street", "text"),
        ("Home City", "text"), ("Home Postal Code", "text"), ("Home State", "text"),
        ("Home Country", "text"),
        ("Work Phone", "text"), ("Work Fax", "text"), ("Work Email", "text"),
        ("Work Web Page", "text"), ("Work Street", "text"), ("Work City", "text"),
        ("Work Postal Code", "text"), ("Work State", "text"), ("Work Country", "text"),
        ("Other Phone", "text"), ("Other Fax", "text"), ("Email (other)", "text"),
        ("Other Web Page", "text"), ("Other Street", "text"), ("Other City", "text"),
        ("Other Postal Code", "text"), ("Other State", "text"), ("Other Country", "text"),
        ("Date Created", "date"), ("Date Modified", "date"),
        ("Notes", "text"), ("Instant messages", "text"), ("Social profiles", "text"),
    ], False),
    "messages": ("Messages", [
        ("Chat Session", "text"), ("Message ID", "text"), ("Message Date", "date"),
        ("Delivered Date", "date_or_blank"), ("Read Date", "date_or_blank"),
        ("Edited Date", "text"), ("Deleted Date", "text"),
        ("Service", "text"), ("Type", "text"), ("Sender ID", "text"),
        ("Sender Name", "text"), ("Status", "text"), ("Replying to", "text"),
        ("Subject", "text"), ("Text", "text"), ("Reactions", "text"),
        ("Attachment", "text"), ("Attachment type", "text"),
    ], True),
    "whatsapp": ("WhatsApp", [
        ("Chat Session", "text"), ("Message ID", "text"), ("Message Date", "date"),
        ("Sent Date", "date_or_blank"), ("Type", "text"), ("Sender ID", "text"),
        ("Sender Name", "text"), ("Status", "text"), ("Forwarded", "text"),
        ("Replying to", "text"), ("Text", "text"), ("Reactions", "text"),
        ("Attachment", "text"), ("Attachment type", "text"), ("Attachment info", "text"),
    ], True),
}

_EPOCH = datetime(1899, 12, 30)

# Characters XML 1.0 can't hold at all
_XML_ILLEGAL = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f￾￿]")
# A lone surrogate half can't be written in UTF-8
_SURROGATE = re.compile("[\ud800-\udfff]")


def unused_path(output_dir: str, base: str, ext: str) -> str:
    """<output_dir>/<base><ext>, or "<base> (2)<ext>" and so on when that exists, as
    every save does (record_document.unused_path, which can't be imported here:
    messages.py imports this module, and record_document imports messages)."""
    name = f"{base}{ext}"
    n = 2
    while os.path.exists(os.path.join(output_dir, name)):
        name = f"{base} ({n}){ext}"
        n += 1
    return os.path.join(output_dir, name)


def headers(kind: str) -> list:
    return [h for h, _ in SCHEMAS[kind][1]]


def local_naive(iso, tz: Optional[tzinfo] = None) -> Optional[datetime]:
    """A date from the backup (UTC, ISO 8601) as the plain local date and time
    iMazing writes: no time zone, no fraction of a second. None when there is none."""
    dt = local_datetime(iso, tz)
    if dt is None:
        return None
    return dt.replace(tzinfo=None, microsecond=0)


def text_date(iso, tz: Optional[tzinfo] = None) -> str:
    """"2026-05-22 00:28:20", for the columns iMazing keeps as text; "" with no date."""
    dt = local_naive(iso, tz)
    return dt.strftime("%Y-%m-%d %H:%M:%S") if dt is not None else ""


def clock(seconds) -> str:
    """"00:00:01": a length of time as hours:minutes:seconds, as iMazing writes it."""
    try:
        total = max(0, int(round(float(seconds or 0))))
    except (TypeError, ValueError, OverflowError):
        total = 0
    h, rest = divmod(total, 3600)
    m, s = divmod(rest, 60)
    return f"{h:02d}:{m:02d}:{s:02d}"


def file_name(kind: str, chats: Optional[int] = None, now: Optional[datetime] = None) -> str:
    """"Safari_History_-_2026-12-13_07_46_57.xlsx"; for chats
    "Messages_-_1613_chat_sessions.xlsx" (``chats`` is how many chats are in the file)."""
    start, _, by_chats = SCHEMAS[kind]
    if by_chats:
        return f"{start}_-_{int(chats or 0)}_chat_sessions.xlsx"
    stamp = (now or datetime.now()).strftime("%Y-%m-%d_%H_%M_%S")
    return f"{start}_-_{stamp}.xlsx"


def _clean(value) -> str:
    text = "" if value is None else str(value)
    text = _SURROGATE.sub("�", _XML_ILLEGAL.sub("", text))
    return text[:MAX_CELL_CHARS]


def _serial(dt: datetime) -> str:
    delta = dt - _EPOCH
    return repr(delta.days + delta.seconds / 86400)


class _Strings:
    """The workbook's shared strings: each different text once, in first-seen order."""

    def __init__(self):
        self.index: dict = {}
        self.count = 0

    def add(self, text: str) -> int:
        self.count += 1
        found = self.index.get(text)
        if found is None:
            found = self.index[text] = len(self.index)
        return found


def _si(text: str) -> str:
    keep = ' xml:space="preserve"' if (text != text.strip() or "\n" in text or "\t" in text) else ""
    return f"<si><t{keep}><![CDATA[{text.replace(']]>', ']]]]><![CDATA[>')}]]></t></si>"


_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

_CONTENT_TYPES = _DECLARATION + (
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">\n'
    '    <Default ContentType="application/xml" Extension="xml" />\n'
    '    <Default ContentType="application/vnd.openxmlformats-package.relationships+xml" Extension="rels" />\n'
    '    <Override ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml" PartName="/xl/sharedStrings.xml" />\n'
    '    <Override ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml" PartName="/xl/styles.xml" />\n'
    '    <Override ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml" PartName="/xl/worksheets/sheet1.xml" />\n'
    '    <Override ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" PartName="/xl/workbook.xml" />\n'
    '</Types>\n')

_ROOT_RELS = _DECLARATION + (
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
    '    <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml" />\n'
    '</Relationships>\n')

_WORKBOOK_RELS = _DECLARATION + (
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
    '    <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml" />\n'
    '    <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml" />\n'
    '    <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml" />\n'
    '</Relationships>\n')

_STYLES = _DECLARATION + (
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">\n'
    '    <numFmts count="1">\n'
    '        <numFmt numFmtId="164" formatCode="yyyy-MM-dd HH:mm:ss" />\n'
    '    </numFmts>\n'
    '    <fonts count="2">\n'
    '        <font>\n'
    '            <sz val="10.0"/>\n'
    '            <color rgb="FF000000" />\n'
    '            <name val="Arial" />\n'
    '        </font>\n'
    '        <font/>\n'
    '    </fonts>\n'
    '    <fills count="2">\n'
    '        <fill>\n'
    '            <patternFill patternType="none" />\n'
    '        </fill>\n'
    '        <fill>\n'
    '            <patternFill patternType="lightGray" />\n'
    '        </fill>\n'
    '    </fills>\n'
    '    <borders count="1">\n'
    '        <border />\n'
    '    </borders>\n'
    '    <cellStyleXfs count="1">\n'
    '        <xf borderId="0" fillId="0" fontId="0" numFmtId="0" applyAlignment="1" applyFont="1" />\n'
    '    </cellStyleXfs>\n'
    '    <cellXfs count="3">\n'
    '        <xf borderId="0" fillId="0" fontId="0" numFmtId="0" xfId="0" applyAlignment="1" applyFont="1">\n'
    '            <alignment readingOrder="0" shrinkToFit="0" vertical="bottom" wrapText="0" />\n'
    '        </xf>\n'
    '        <xf borderId="0" fillId="0" fontId="1" numFmtId="164" xfId="0" applyAlignment="1" applyFont="1" applyNumberFormat="1">\n'
    '            <alignment readingOrder="0" />\n'
    '        </xf>\n'
    '        <xf borderId="0" fillId="0" fontId="1" numFmtId="0" xfId="0" applyAlignment="1" applyFont="1">\n'
    '            <alignment readingOrder="0" />\n'
    '        </xf>\n'
    '    </cellXfs>\n'
    '    <dxfs count="0" />\n'
    '</styleSheet>\n')

_WORKBOOK = _DECLARATION + (
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mx="http://schemas.microsoft.com/office/mac/excel/2008/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:mv="urn:schemas-microsoft-com:mac:vml" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">\n'
    '    <sheets>\n'
    f'        <sheet name="{SHEET_NAME}" sheetId="1" r:id="rId3" />\n'
    '    </sheets>\n'
    '</workbook>\n')

# iMazing ends these four parts without a final newline (and styles.xml with one)
_CONTENT_TYPES, _ROOT_RELS, _WORKBOOK_RELS, _WORKBOOK = (
    part.rstrip("\n") for part in (_CONTENT_TYPES, _ROOT_RELS, _WORKBOOK_RELS, _WORKBOOK))

_SHEET_OPEN = _DECLARATION + (
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mx="http://schemas.microsoft.com/office/mac/excel/2008/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:mv="urn:schemas-microsoft-com:mac:vml" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">\n'
    '    <sheetData>\n')
_SHEET_CLOSE = '    </sheetData>\n</worksheet>\n'


def _cell(kind_of: str, value, strings: _Strings) -> str:
    if kind_of == "date" or (kind_of == "date_or_blank" and isinstance(value, datetime)):
        if isinstance(value, datetime):
            return f'<c s="1"><v>{_serial(value)}</v></c>'
        # A date we can't read is written as the text it came as, never lost
        return f'<c t="s"><v>{strings.add(_clean(value))}</v></c>'
    if kind_of == "int":
        try:
            return f"<c><v>{int(value)}</v></c>"
        except (TypeError, ValueError, OverflowError):
            return f'<c t="s"><v>{strings.add("")}</v></c>'
    return f'<c t="s"><v>{strings.add(_clean(value))}</v></c>'


def write_xlsx(output_dir: str, kind: str, rows: Iterable, chats: Optional[int] = None,
               now: Optional[datetime] = None) -> str:
    """Save ``rows`` (each a list in the kind's column order) as a new iMazing-style
    .xlsx file in ``output_dir`` and return its path. A date column takes a
    ``datetime`` (see ``local_naive``); a "date_or_blank" one takes a ``datetime`` or
    "". Never overwrites: "<name> (2).xlsx" when the name is taken."""
    _, columns, _ = SCHEMAS[kind]
    types = [t for _, t in columns]
    os.makedirs(output_dir, exist_ok=True)
    base = file_name(kind, chats, now)[: -len(".xlsx")]
    path = unused_path(output_dir, base, ".xlsx")

    strings = _Strings()
    fd, sheet_tmp = tempfile.mkstemp(suffix=".xml")
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as sheet:
            sheet.write(_SHEET_OPEN)
            sheet.write('        <row r="1">\n')
            for name, _ in columns:
                sheet.write(f'            <c t="s"><v>{strings.add(name)}</v></c>\n')
            sheet.write("        </row>\n")
            for number, row in enumerate(rows, start=2):
                if number > MAX_ROWS:
                    raise ValueError(
                        f"There are more than {MAX_ROWS - 1:,} rows, more than one Excel sheet holds. "
                        "Save fewer chats at a time.")
                values = list(row)
                if len(values) != len(types):
                    raise ValueError(f"A {kind} row has {len(values)} values; expected {len(types)}.")
                sheet.write(f'        <row r="{number}">\n')
                for t, value in zip(types, values):
                    sheet.write("            " + _cell(t, value, strings) + "\n")
                sheet.write("        </row>\n")
            sheet.write(_SHEET_CLOSE)

        with zipfile.ZipFile(path, "x", zipfile.ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml", _CONTENT_TYPES)
            z.writestr("_rels/.rels", _ROOT_RELS)
            z.writestr("xl/_rels/workbook.xml.rels", _WORKBOOK_RELS)
            ordered = sorted(strings.index, key=strings.index.get)
            z.writestr("xl/sharedStrings.xml", (
                _DECLARATION
                + f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                  f'count="{strings.count}" uniqueCount="{len(ordered)}">\n    '
                + "\n    ".join(_si(s) for s in ordered) + "\n</sst>\n"))
            z.writestr("xl/styles.xml", _STYLES)
            z.writestr("xl/workbook.xml", _WORKBOOK)
            z.write(sheet_tmp, "xl/worksheets/sheet1.xml")
    except BaseException:
        if os.path.exists(path):
            os.remove(path)
        raise
    finally:
        if os.path.exists(sheet_tmp):
            os.remove(sheet_tmp)
    return path
