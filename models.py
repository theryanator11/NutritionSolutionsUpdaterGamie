"""Shared patient records, delivery snapshots, date handling and file identifiers."""
from __future__ import annotations

import hashlib
import json
import re
import unicodedata
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Callable

TITLE = "Meal File Updater"
COLUMNS = ("Name", "# Meals", "Date", "Status")
MARKER = b"MealFileUpdater/1 "
ALL_DATES = "All dates"
Progress = Callable[[str, int, int], None]


def NOOP(*args):
    """Default progress callback when no graphical interface is attached."""


class Problem(Exception):
    """An issue which can be explained to the person running the update."""


def clean(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return " ".join(unicodedata.normalize("NFC", str(value)).split())


def norm(value):
    return re.sub(r"\s*,\s*", ", ", clean(value)).casefold()


def head(value):
    return re.sub(r"[^a-z0-9]", "", clean(value).lower())


def digest(data):
    return hashlib.sha256(data).hexdigest()


def as_date(value, mac=False):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    s = clean(value)
    if re.fullmatch(r"\d{4,5}(?:\.\d+)?", s):
        number = int(float(s))
        return date(1904, 1, 1) + timedelta(days=number) if mac else date(1899, 12, 30) + timedelta(days=number)
    s = re.split(r"[T ]\d{1,2}:", s, maxsplit=1)[0]
    s = s.replace("-", "/").replace(".", "/")
    for fmt in ("%m/%d/%Y", "%Y/%m/%d", "%m/%d/%y", "%Y%m%d"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    raise ValueError("Unrecognized date")


def date_text(d):
    return d.strftime("%m/%d/%Y") if d else ""


def range_text(start, end):
    if start and end:
        return f"{date_text(start)} – {date_text(end)}"
    if start:
        return "From " + date_text(start)
    return "Through " + date_text(end) if end else ALL_DATES


def parse_bound(s):
    if not s.strip():
        return None
    for fmt in ("%m/%d/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s.strip(), fmt).date()
        except ValueError:
            pass
    raise Problem("Enter a date like 10/18/2026, or leave the box empty.")


def file_stamp(path):
    st = path.stat()
    return st.st_size, st.st_mtime_ns, st.st_ino


def safe_filename(name, key, has_id=False):
    stem = re.sub(r'[<>:"/\\|?*\x00-\x1f\[\]\u202a-\u202e\u2066-\u2069]', "_", name)
    stem = stem.strip(". ")[:85].rstrip(". ") or "Patient"
    if re.match(r"^(?:con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)", stem, re.I) or stem.startswith("~$"):
        stem = "_" + stem
    if stem != name or has_id:
        stem += " - " + key[:10]
    return stem + ".xlsx"


@dataclass
class Person:
    name: str
    key: str
    has_id: bool
    first_ref: str
    rows: list = field(default_factory=list)
    addresses: set = field(default_factory=set)
    blocked: bool = False

    @property
    def filename(self):
        return safe_filename(self.name, self.key, self.has_id)

    def signature(self):
        values = [(self.name, m, d.isoformat(), s) for m, d, s in self.rows]
        return digest(json.dumps(values, ensure_ascii=False).encode("utf-8"))


@dataclass
class Snapshot:
    source: Path
    stamp: tuple
    start: date | None = None
    end: date | None = None
    people: dict = field(default_factory=dict)
    sheets: dict = field(default_factory=dict)
    ignored: list = field(default_factory=list)
    warnings: list = field(default_factory=list)
    excluded: Counter = field(default_factory=Counter)
    dates: set = field(default_factory=set)

    def warn(self, ref, reason):
        self.warnings.append(f"{ref}  —  {reason}")

    @property
    def count(self):
        return sum(len(p.rows) for p in self.people.values())

    @property
    def span(self):
        if not self.dates:
            return "No eligible dates"
        return range_text(min(self.dates), max(self.dates))
