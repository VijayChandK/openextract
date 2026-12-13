"""
The address book as the Contacts file iMazing writes (Contacts_-_<date and time>.xlsx).

ios-backup-core's ``list_contacts`` gives names, organization, note and the
phone and email values, without the labels (Mobile, Home, Work...) the file
sorts them by, so this reads AddressBook.sqlitedb itself, read-only, with the
library's own helpers. One row per contact, 41 columns (xlsx_out.py).

A label has one column each. When a contact has two numbers (or emails) with the
same label, the first goes in the column and the others go in Notes as
"<label>: <value>; ", which is how iMazing's files show them.

Not read yet, so empty: Birthday, Instant messages and Social profiles.
"""

import os
import re
import sqlite3

from ios_backup_core.db import connect_readonly, get_database
from ios_backup_core.timestamps import apple_to_iso

from xlsx_out import headers, local_naive, write_xlsx

ADDRESS_BOOK_PATH = "Library/AddressBook/AddressBook.sqlitedb"

# ABMultiValue.property
_PHONE, _EMAIL, _ADDRESS, _URL = 3, 4, 5, 22

_COLUMNS = headers("contacts")


def _label(raw) -> str:
    """"_$!<Mobile>!$_" -> "Mobile"; a label the user typed stays as typed."""
    text = str(raw or "")
    m = re.fullmatch(r"_\$!<(.*)>!\$_", text)
    return m.group(1) if m else text


def _slot(prefix_by_label: dict, label: str, default: str) -> str:
    return prefix_by_label.get(label.lower(), default)


_PHONE_SLOTS = {
    "mobile": "Mobile Phone", "iphone": "Mobile Phone", "main": "Mobile Phone",
    "home": "Home Phone", "work": "Work Phone", "other": "Other Phone",
    "homefax": "Home Fax", "workfax": "Work Fax", "otherfax": "Other Fax",
    "home fax": "Home Fax", "work fax": "Work Fax", "other fax": "Other Fax",
}
_EMAIL_SLOTS = {"home": "Home Email", "work": "Work Email", "other": "Email (other)"}
_URL_SLOTS = {"home": "Home Web Page", "work": "Work Web Page", "other": "Other Web Page",
              "homepage": "Home Web Page"}
_ADDRESS_PREFIX = {"home": "Home", "work": "Work", "other": "Other"}
_ADDRESS_KEYS = {"Street": "Street", "City": "City", "ZIP": "Postal Code",
                 "State": "State", "Country": "Country"}


def read_contacts(backup, tz=None) -> list:
    """Every contact as a dict keyed by the 41 column names ("" where empty)."""
    db_path = get_database(backup, ADDRESS_BOOK_PATH, domain="HomeDomain")
    if not db_path:
        return []
    conn = connect_readonly(db_path, backup)
    try:
        conn.row_factory = sqlite3.Row
        person_cols = {r[1] for r in conn.execute("PRAGMA table_info('ABPerson')")}

        def col(name):
            return name if name in person_cols else "NULL"

        persons = conn.execute(f"""
            SELECT ROWID, {col('First')} AS first, {col('Middle')} AS middle, {col('Last')} AS last,
                   {col('Nickname')} AS nickname, {col('JobTitle')} AS job, {col('Organization')} AS org,
                   {col('Department')} AS dept, {col('Note')} AS note,
                   {col('CreationDate')} AS created, {col('ModificationDate')} AS modified
            FROM ABPerson ORDER BY ROWID
        """).fetchall()

        labels = {}
        try:
            labels = {r[0]: _label(r[1]) for r in conn.execute("SELECT ROWID, value FROM ABMultiValueLabel")}
        except sqlite3.Error:
            pass
        values: dict = {}
        try:
            for r in conn.execute("SELECT UID, record_id, property, label, value FROM ABMultiValue ORDER BY UID"):
                values.setdefault(r["record_id"], []).append(r)
        except sqlite3.Error:
            pass
        keys, parts = {}, {}
        try:
            keys = {r[0]: r[1] for r in conn.execute("SELECT ROWID, value FROM ABMultiValueEntryKey")}
            for r in conn.execute("SELECT parent_id, key, value FROM ABMultiValueEntry"):
                parts.setdefault(r["parent_id"], {})[keys.get(r["key"])] = r["value"]
        except sqlite3.Error:
            pass
    finally:
        conn.close()

    out = []
    for p in persons:
        row = {name: "" for name in _COLUMNS}
        row["_id"] = p["ROWID"]
        row.update({
            "First Name": p["first"] or "", "Middle Name": p["middle"] or "", "Last Name": p["last"] or "",
            "Job Title": p["job"] or "", "Company": p["org"] or "", "Department": p["dept"] or "",
            "NickName": p["nickname"] or "",
        })
        notes = [p["note"]] if p["note"] else []
        for v in values.get(p["ROWID"], []):
            label = labels.get(v["label"], "")
            prop = v["property"]
            if prop in (_PHONE, _EMAIL, _URL):
                slot = _slot({_PHONE: _PHONE_SLOTS, _EMAIL: _EMAIL_SLOTS, _URL: _URL_SLOTS}[prop], label,
                             {_PHONE: "Mobile Phone", _EMAIL: "Email (other)", _URL: "Other Web Page"}[prop])
                value = str(v["value"] or "")
                if not value:
                    continue
                if row[slot]:
                    notes.append(f"{label or slot}: {value}; ")
                else:
                    row[slot] = value
            elif prop == _ADDRESS:
                prefix = _ADDRESS_PREFIX.get(label.lower(), "Other")
                for key, name in _ADDRESS_KEYS.items():
                    text = (parts.get(v["UID"]) or {}).get(key)
                    if text and not row[f"{prefix} {name}"]:
                        row[f"{prefix} {name}"] = str(text)
        row["Notes"] = "\n".join(str(n) for n in notes if n)
        row["Date Created"] = local_naive(apple_to_iso(p["created"]), tz) if p["created"] else ""
        row["Date Modified"] = local_naive(apple_to_iso(p["modified"]), tz) if p["modified"] else ""
        out.append(row)
    return out


def export_contacts_xlsx(backup, output_dir: str, tz=None, contact_ids=None) -> dict:
    """Save the address book as Contacts_-_<date and time>.xlsx in ``output_dir``; with
    ``contact_ids``, just those cards (what the screen shows: a search)."""
    contacts = read_contacts(backup, tz)
    if contact_ids is not None:
        wanted = {str(i) for i in contact_ids}
        contacts = [c for c in contacts if str(c["_id"]) in wanted]
    if not contacts:
        return {"success": False, "error": "No contacts found to export."}
    rows = [[c[name] for name in _COLUMNS] for c in contacts]
    os.makedirs(output_dir, exist_ok=True)
    path = write_xlsx(output_dir, "contacts", rows)
    return {"success": True, "path": path, "file": path, "count": len(rows)}
