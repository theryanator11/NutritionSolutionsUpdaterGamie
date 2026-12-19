"""Store only the source folder, patient folder and selected date limits."""
from __future__ import annotations

import json
import os
from pathlib import Path

from models import Problem, date_text, parse_bound


def settings_file():
    root = Path(os.environ.get("LOCALAPPDATA") or (Path.home() / ".config"))
    return root / "MealFileUpdater" / "preferences.json"


def preferences():
    try:
        obj = json.loads(settings_file().read_text(encoding="utf-8"))
        return (Path(obj["source_dir"]), Path(obj["output_dir"]), parse_bound(obj["start"]), parse_bound(obj["end"]))
    except (OSError, ValueError, TypeError, KeyError, Problem, AttributeError):
        downloads = Path.home() / "Downloads"
        return (downloads if downloads.is_dir() else Path.home(), None, None, None)


def remember(plan):
    f = settings_file()
    f.parent.mkdir(exist_ok=True, parents=True)
    prefs = dict(source_dir=str(plan.snap.source.parent), output_dir=str(plan.folder),
                 start=date_text(plan.snap.start), end=date_text(plan.snap.end))
    f.write_text(json.dumps(prefs, indent=2), encoding="utf-8")
