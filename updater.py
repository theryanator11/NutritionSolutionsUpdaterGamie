"""Plan file changes, protect user edits and save each patient's workbook."""
from __future__ import annotations

import os
import tempfile
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path

from excel_writer import inspect_file, render_person
from models import (
    NOOP, Person, Problem, Progress, Snapshot, digest, file_stamp, norm, range_text,
)


@dataclass
class Job:
    person: Person
    path: Path
    old: dict | None = None
    shorter: bool = False


@dataclass
class Plan:
    snap: Snapshot
    folder: Path
    jobs: list = field(default_factory=list)
    unchanged: int = 0
    absent: list = field(default_factory=list)
    blocked: list = field(default_factory=list)

    @property
    def new(self):
        return sum(job.old is None for job in self.jobs)

    @property
    def shorter(self):
        return sum(job.shorter for job in self.jobs)

    @property
    def changes(self):
        return len(self.jobs) - self.new

    def report(self):
        s = self.snap
        lines = ["DELIVERY WORKBOOK", str(s.source), "Patient folder", str(self.folder),
                 f"Date selection   {range_text(s.start, s.end)}", f"Eligible dates   {s.span}",
                 f"{len(s.people):,} patients    •    {s.count:,} delivery rows",
                 "", "VISIBLE DELIVERY TABS  ·  rows read before patient checks"]
        lines.extend(f"{tab}    {n:,}" for tab, n in s.sheets.items())
        if s.ignored:
            lines += ["", "SKIPPED TABS", *s.ignored]
        if s.excluded:
            lines += ["", "EXCLUSIONS", *[f"{k}    {v:,}" for k, v in s.excluded.items()]]
        if s.warnings:
            lines += ["", "SOURCE ROWS TO REVIEW", *s.warnings]
        if self.blocked:
            lines += ["", "PROTECTED FILES  ·  left alone", *self.blocked]
        if self.absent:
            lines += ["", "NO ELIGIBLE MATCH  ·  previous file left alone", *self.absent]
        if self.shorter:
            lines += ["", "SHORTER HISTORIES  ·  check the selected dates and workbook"]
            lines += [f"{j.path.name}    {j.old['rows']} → {len(j.person.rows)} rows" for j in self.jobs if j.shorter]
        lines += ["", "PREVIEW", f"{self.new:,} new    •    {self.changes:,} to update    •    {self.unchanged:,} already current"]
        return "\n".join(lines)


def prepare(snap, folder, progress: Progress = NOOP):
    """Compare the source snapshot with the destination without changing files."""
    folder = Path(folder).absolute()
    if folder.exists() and not folder.is_dir():
        raise Problem("The selected destination must be a folder.")
    plan = Plan(snap, folder)
    known, existing = defaultdict(list), {}
    progress("Checking the patient folder", 0, 0)
    if folder.is_dir():
        paths = [f for f in folder.iterdir() if f.suffix.lower() == ".xlsx"]
        for n, path in enumerate(paths, 1):
            if n % 40 == 0:
                progress("Checking existing files", n, len(paths))
            existing[norm(path.name)] = path
            if path.name.startswith("~$") or path == snap.source:
                continue
            try:
                meta = inspect_file(path)
            except OSError:
                meta = None
            if meta:
                known[meta["key"]].append((path, meta))
    claimed = set()
    for key, person in sorted(snap.people.items(), key=lambda pair: norm(pair[1].name)):
        expected = folder / person.filename
        if len(known[key]) > 1:
            plan.blocked.append(f"{person.filename}  —  Multiple copies in this folder. Keep one.")
            continue
        if known[key]:
            path, old = known[key][0]
            if old.get("name_check") != digest(norm(person.name).encode("utf-8")):
                plan.blocked.append(f"{path.name}  —  The saved ID now has a different name. Verify the ID.")
                continue
            if old["data"] == person.signature():
                plan.unchanged += 1
                continue
        else:
            path, old = expected, None
            if norm(path.name) in existing or path.is_symlink() or path.exists():
                plan.blocked.append(f"{path.name}  —  Existing or edited file. Move it aside or choose another folder.")
                continue
        if norm(path.name) in claimed or path.resolve() == snap.source.resolve():
            plan.blocked.append(f"{path.name}  —  Filename conflict. File protected.")
            continue
        if (folder / ("~$" + path.name)).exists():
            plan.blocked.append(f"{path.name}  —  Close this file in Excel and try again.")
            continue
        shorter = old is not None and (len(person.rows) < old["rows"] or
                    person.rows[0][1].isoformat() > old["first"] or person.rows[-1][1].isoformat() < old["last"])
        claimed.add(norm(path.name))
        plan.jobs.append(Job(person, path, old, shorter))
    plan.absent = sorted(path.name for k in known if k not in snap.people for path, _ in known[k])
    return plan


def commit(job, data):
    """Stage a complete workbook and recheck the destination before replacing it."""
    path = job.path
    tmp = None
    try:
        with tempfile.NamedTemporaryFile(mode="wb", prefix=".meal-", suffix=".tmp",
                                         dir=path.parent, delete=False) as f:
            tmp = Path(f.name)
            f.write(data)
            f.flush()
            os.fsync(f.fileno())
        if (path.parent / ("~$" + path.name)).exists():
            raise PermissionError
        if job.old is None:
            # Refuse to replace a file created after the preview.
            if os.name == "nt":
                os.rename(tmp, path)
            else:
                os.link(tmp, path)
        else:
            if inspect_file(path) != job.old:
                raise Problem("The file changed after the preview. Select the source again.")
            os.replace(tmp, path)
    finally:
        if tmp is not None:
            tmp.unlink(missing_ok=True)


@dataclass
class Results:
    made: int = 0
    updated: int = 0
    failed: list = field(default_factory=list)

    def summary(self, plan):
        return f"{self.made:,} created    •    {self.updated:,} updated    •    {plan.unchanged:,} unchanged"

    def report(self, plan):
        return "UPDATE RESULTS\n" + self.summary(plan) + "\n" + "\n".join(self.failed) + "\n\n" + plan.report()


def apply(plan, allow_shorter=False, progress: Progress = NOOP):
    """Run a reviewed plan and report the results for each attempted update."""
    if plan.shorter and not allow_shorter:
        raise Problem("This would shorten existing histories. Review the workbook and date range first.")
    if file_stamp(plan.snap.source) != plan.snap.stamp:
        raise Problem("The source changed after the preview. Choose the saved workbook again.")
    result = Results()
    if not plan.jobs:
        return result
    plan.folder.mkdir(parents=True, exist_ok=True)
    for i, job in enumerate(plan.jobs, 1):
        try:
            commit(job, render_person(job.person))
            if job.old is None:
                result.made += 1
            else:
                result.updated += 1
        except PermissionError:
            result.failed.append(f"{job.path.name}  —  Close the workbook in Excel and check folder permissions.")
        except FileExistsError:
            result.failed.append(f"{job.path.name}  —  File appeared after preview. Choose the workbook again.")
        except Problem as e:
            result.failed.append(f"{job.path.name}  —  {e}")
        except Exception as e:
            result.failed.append(f"{job.path.name}  —  Could not save ({type(e).__name__}). Check space and folder access.")
        progress("Saving patient files", i, len(plan.jobs))
    return result
