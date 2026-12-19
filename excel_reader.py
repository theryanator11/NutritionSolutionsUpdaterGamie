"""Read the master workbook and group validated deliveries by patient."""
from __future__ import annotations

import re
import zipfile
from collections import defaultdict
from pathlib import Path
from xml.etree.ElementTree import ParseError

import openpyxl as excel
import xlrd

from models import (
    MARKER, NOOP, Person, Problem, Progress, Snapshot, as_date, clean, digest,
    file_stamp, head, norm,
)

HEADERS = {
    "name": ("location", "locationname", "patientname", "clientname", "customername", "recipientname"),
    "meals": ("meals", "numberofmeals", "mealscount", "mealcount", "nummeals", "ofmeals", "qtymeals"),
    "date": ("date", "deliverydate", "scheduleddate", "servicedate", "orderdate"),
    "status": ("status", "deliverystatus", "orderstatus"),
    "address": ("address", "deliveryaddress", "streetaddress"),
    "type": ("ordertype", "stoptype"),
    "id": ("patientid", "clientid", "customerid", "recipientid", "patientnumber", "clientnumber"),
}
NEEDED = {"name", "meals", "date", "status"}
ERRORS = {"#N/A", "#DIV/0!", "#NAME?", "#NUM!", "#VALUE!", "#REF!", "#NULL!", "#CALC!", "#SPILL!"}


def columns(row):
    labels = [head(v) for v in row]
    fields = {}
    for key, aliases in HEADERS.items():
        for alias in aliases:
            if alias in labels:
                fields[key] = labels.index(alias)
                break
    return fields


def source_sheets(path):
    """Yield visible sheets only. All rows, including rows hidden by Excel filters, count."""
    ext = path.suffix.lower()
    if ext == ".xls":
        book = xlrd.open_workbook(str(path), on_demand=True)
        try:
            for i in range(book.nsheets):
                sheet = book.sheet_by_index(i)
                def values(s=sheet):
                    for r in range(s.nrows):
                        yield tuple("#VALUE!" if c.ctype == xlrd.XL_CELL_ERROR else c.value for c in s.row(r))
                yield sheet.name, bool(sheet.visibility), values(), bool(book.datemode)
                book.unload_sheet(i)
        finally:
            book.release_resources()
    elif ext in (".xlsx", ".xlsm"):
        with path.open("rb") as stream:
            if zipfile.is_zipfile(stream):
                with zipfile.ZipFile(stream) as z:
                    if z.comment.startswith(MARKER):
                        raise Problem("This is a patient file. Choose the full delivery workbook instead.")
            stream.seek(0)
            book = excel.load_workbook(stream, read_only=True, data_only=True, keep_links=False)
            try:
                for sheet in book.worksheets:
                    sheet.reset_dimensions()  # handle exports with stale dimensions
                    yield sheet.title, sheet.sheet_state != "visible", sheet.iter_rows(values_only=True), book.epoch.year == 1904
            finally:
                book.close()
    else:
        raise Problem("Choose an Excel workbook ending in .xlsx, .xlsm or .xls.")


def looks_like_address(name, address):
    if not name or not any(c.isalpha() for c in name):
        return True
    if norm(name) == norm(address) or re.match(r"^(?:\d+[A-Za-z]?(?:[ -]\d+)?\s+|p\.?\s*o\.?\s+box\b)", name, re.I):
        return True
    return bool(re.search(r",\s*[A-Z]{2}\s+\d{5}(?:-\d{4})?\b", name, re.I))


def scan_sheet(snap, title, source, mac):
    it = enumerate(source, start=1)
    near_match = None
    for n, row in it:
        fields = columns(row)
        if NEEDED <= fields.keys():
            labels = [head(v) for v in row]
            if any(labels.count(labels[i]) > 1 for k, i in fields.items() if k in NEEDED or k == "id"):
                raise Problem(f"Repeated column heading on “{title}”, row {n}. Please make each heading unique.")
            break
        if "name" in fields and len(NEEDED.intersection(fields)) >= 3:
            near_match = n
        if n >= 50:
            fields = {}
            break
    else:
        fields = {}
    if not fields:
        snap.ignored.append(title + " (no matching headings)")
        if near_match:
            snap.warn(f"{title}, row {near_match}", "Incomplete delivery headings. This tab was skipped.")
        return

    snap.sheets[title] = 0
    for n, row in it:
        def cell(key):
            i = fields.get(key)
            return row[i] if i is not None and i < len(row) else None

        name, meals, when, status = (cell(k) for k in ("name", "meals", "date", "status"))
        if not any(clean(v) for v in (name, meals, when, status)):
            continue
        if head(name) in HEADERS["name"] and head(when) in HEADERS["date"]:
            continue
        kind = head(cell("type"))
        if kind and kind not in ("delivery", "deliver", "dropoff", "deliveries"):
            snap.excluded["Non-delivery orders"] += 1
            if kind not in ("pickup", "collection", "depot", "start", "end", "break", "return", "service"):
                snap.warn(f"{title}, row {n}", "Unrecognized order type. Row skipped.")
            continue
        ref = f"{title}, row {n}"
        try:
            day = as_date(when, mac)
        except (ValueError, TypeError, OverflowError):
            day = None
        if day and ((snap.start and day < snap.start) or (snap.end and day > snap.end)):
            snap.excluded["Outside date range"] += 1
            continue
        name = re.sub(r"\s*,\s*", ", ", clean(name))
        address = clean(cell("address"))
        if looks_like_address(name, address) or name.upper() in ERRORS or norm(name) in {"n/a", "unknown", "none", "total", "grand total"}:
            snap.excluded["Missing name or address in Location"] += 1
            snap.warn(ref, "No usable patient name in Location. Row skipped.")
            continue
        pid = clean(cell("id"))
        if pid.upper() in ERRORS:
            pid = ""
        key = digest((("id:" + pid) if pid else ("name:" + norm(name))).encode("utf-8"))
        p = snap.people.setdefault(key, Person(name, key, bool(pid), ref))
        if norm(p.name) != norm(name):
            p.blocked = True
            snap.warn(ref, f"Same patient ID as {p.first_ref} with a different name. File held for review.")
        if address and address.upper() not in ERRORS:
            p.addresses.add(norm(address))
        if not day or any(clean(v).upper() in ERRORS for v in (meals, status)):
            p.blocked = True
            snap.warn(ref, "Missing or invalid date or Excel error. This patient's entire file was held.")
            continue
        m = clean(meals)
        if re.fullmatch(r"\d+(?:\.0+)?", m) and len(m.split(".")[0]) <= 15:
            m = int(m.split(".")[0])
        else:
            snap.warn(ref, "Meal count is blank or unusual. Check the original value retained in the table.")
        status = clean(status)
        if not status:
            snap.warn(ref, "Blank status retained in the table.")
        p.rows.append((None if m == "" else m, day, status or None))
        snap.sheets[title] += 1


def read_source(path, start=None, end=None, progress: Progress = NOOP):
    """Read visible delivery tabs, apply date limits and hold ambiguous records."""
    path = Path(path).absolute()
    if path.name.startswith("~$"):
        raise Problem("Select the saved workbook, not an Excel lock file.")
    if start and end and start > end:
        raise Problem("The start date must come before or on the end date.")
    snap = Snapshot(path, file_stamp(path), start, end)
    try:
        for title, hidden, rows, mac in source_sheets(path):
            progress(f"Reading {title}", 0, 0)
            if hidden or head(title).startswith("blankformat"):
                snap.ignored.append(title + (" (hidden)" if hidden else " (template)"))
                continue
            scan_sheet(snap, title, rows, mac)
    except (zipfile.BadZipFile, xlrd.XLRDError, ValueError, ParseError, KeyError, IndexError, EOFError, TypeError) as e:
        raise Problem("Excel could not be read. Open the original in Excel, save an unencrypted .xlsx copy, and try again.") from e
    if not snap.sheets:
        raise Problem("No delivery tab found. Choose the full workbook with Location, # Meals, Date and Status in the first 50 rows of a visible tab.")
    by_name = defaultdict(list)
    for p in snap.people.values():
        by_name[norm(p.name)].append(p)
    for people in by_name.values():
        if len(people) > 1 and any(not p.has_id for p in people):
            for p in people:
                p.blocked = True
            snap.warn(people[0].first_ref, "A name has both identified and unidentified deliveries. Files held until IDs are consistent.")
    for key, p in list(snap.people.items()):
        if not p.has_id and len(p.addresses) > 1:
            p.blocked = True
            snap.warn(p.first_ref, "One full name has multiple addresses and no patient ID. File held for review.")
        if p.blocked or not p.rows:
            snap.excluded["Held patient files"] += 1
            del snap.people[key]
            continue
        p.rows.sort(key=lambda r: r[1])
        repeats = len(p.rows) - len(set(p.rows))
        if repeats:
            snap.warn(p.first_ref, f"{repeats} repeated delivery row(s) for this patient. Preserved as entered. Check the source for duplicates.")
        snap.dates.update(row[1] for row in p.rows)
    if file_stamp(path) != snap.stamp:
        raise Problem("The workbook changed while it was being read. Save it and choose it again.")
    return snap
