"""Check and build a batch.

``run_check`` and ``run_build`` share the same preparation:

1. Read the workbook.
2. Make sure every template and every Attachments-tab file exists, open each
   template once through the adapter and check its markers.
3. Plan every row.

Any problem in steps 1-2 stops the batch before anything is written. Problems
with a single row skip that row only. ``run_build`` then writes each planned
email into a new dated folder, plus ``report.txt``.
"""

from __future__ import annotations

from dataclasses import dataclass, field, replace
from datetime import datetime
from pathlib import Path
from typing import Callable, Literal, Protocol

from .fonts import FontError, parse_font
from .merge import find_sections
from .model import Batch, Problem, Resolver, RowPlan, TemplateInfo, resolve_path
from .rowplan import plan_row, template_problems, unused_columns
from .workbook import WorkbookError, read_workbook


class OutlookAdapter(Protocol):
    """What the engine needs from Outlook. ``outlook.ClassicOutlook`` is the real one."""

    def read_template(self, path: Path) -> TemplateInfo: ...

    def build(self, plan: RowPlan, out_path: Path, fmt: str, drop_template_attachments: bool) -> list[str]:
        """Write one email file; return names of template attachments it removed."""
        ...


@dataclass
class Report:
    workbook: Path
    saved_at: datetime | None
    mode: Literal["check", "build"]
    problems: list[Problem] = field(default_factory=list)
    built: list[Path] = field(default_factory=list)
    folder: Path | None = None
    rows_total: int = 0
    ready: int = 0
    stopped: bool = False

    @property
    def ok(self) -> bool:
        """True unless a batch-level problem stopped the run."""
        return not self.stopped

    @property
    def has_errors(self) -> bool:
        return any(p.level == "error" for p in self.problems)

    def to_text(self) -> str:
        saved = f" (saved {self.saved_at:%Y-%m-%d %H:%M})" if self.saved_at else ""
        lines = [f"Workbook: {self.workbook.name}{saved}"]
        if self.stopped:
            lines.append("Stopped before building anything: fix the errors below and run again.")
        elif self.rows_total == 0:
            lines.append("No rows to build on the Recipients tab.")
        elif self.mode == "check":
            lines.append(f"Checked: {self.ready} of {self.rows_total} rows ready to build.")
        else:
            lines.append(f"Built {len(self.built)} of {self.rows_total} emails into {self.folder}")

        for level, title in (("error", "Errors:"), ("warning", "Warnings:")):
            items = [p for p in self.problems if p.level == level]
            if items:
                lines.append("")
                lines.append(title)
                for p in sorted(items, key=lambda p: (p.row is not None, p.row or 0)):
                    lines.append(f"  Row {p.row}: {p.message}" if p.row is not None else f"  {p.message}")
        return "\n".join(lines) + "\n"


@dataclass
class _Prepared:
    report: Report
    batch: Batch | None = None
    plans: list[RowPlan] = field(default_factory=list)


def _row_template(batch: Batch, values: dict[str, str]) -> Path:
    text = values.get("template", "").strip()
    return batch.resolve(batch.workbook.parent, text) if text else batch.settings.template


def _prepare(workbook: Path, adapter: OutlookAdapter, mode: Literal["check", "build"],
             resolve: Resolver = resolve_path, font: str | None = None) -> _Prepared:
    workbook = Path(workbook)
    saved_at = datetime.fromtimestamp(workbook.stat().st_mtime) if workbook.exists() else None
    report = Report(workbook, saved_at, mode)
    prepared = _Prepared(report)

    def stop(message: str, row: int | None = None) -> None:
        report.problems.append(Problem("error", message, row))
        report.stopped = True

    try:
        batch = read_workbook(workbook, resolve)
    except WorkbookError as exc:
        stop(str(exc))
        return prepared
    if font is not None:  # the caller's choice (e.g. the website's batch page) beats the Settings tab
        try:
            chosen = parse_font(font)
        except FontError as exc:
            stop(f"Font: {exc}.")
            return prepared
        if chosen is not None:
            batch = replace(batch, settings=replace(batch.settings, font=chosen))
    prepared.batch = batch
    report.rows_total = len(batch.rows)

    # Which template each row uses.
    template_for_row = {row.number: _row_template(batch, row.values) for row in batch.rows}
    templates = [batch.settings.template]
    for path in template_for_row.values():
        if path not in templates:
            templates.append(path)

    for path in templates:
        if not path.is_file():
            rows = [n for n, p in template_for_row.items() if p == path]
            where = f" (used by row {', '.join(map(str, rows))})" if rows and path != batch.settings.template else ""
            stop(f"Template not found: {path}{where}")
    for path in batch.attachments:
        if not path.is_file():
            stop(f"Attachment on the Attachments tab not found: {path}")
    if report.stopped:
        return prepared

    infos: dict[Path, TemplateInfo] = {}
    for path in templates:
        try:
            infos[path] = adapter.read_template(path)
        except Exception as exc:  # noqa: BLE001 - any Outlook failure stops the batch
            stop(f"Couldn't open {path.name} in Outlook: {exc}")
            continue
        for problem in template_problems(infos[path], batch.headers):
            if problem.level == "error":
                stop(problem.message)
            else:
                report.problems.append(problem)
    if report.stopped:
        return prepared

    report.problems.extend(unused_columns(batch.headers, list(infos.values()), batch.settings.file_name))
    if batch.settings.template_attachments == "keep":
        for info in infos.values():
            if info.attachment_names:
                report.problems.append(Problem(
                    "warning",
                    f"{info.path.name} has its own attachment(s) {', '.join(info.attachment_names)}; every "
                    "email built from it includes them (set Template attachments to drop, or give a row "
                    "an Attachments value without +, to leave them out)."))
    batch_sections: set[str] = set()
    for info in infos.values():
        batch_sections |= find_sections(info.html)

    taken: set[str] = set()
    for row in batch.rows:
        plan, problems = plan_row(batch, row, infos[template_for_row[row.number]], taken=taken,
                                  batch_sections=batch_sections)
        report.problems.extend(problems)
        if plan is not None:
            prepared.plans.append(plan)
    report.ready = len(prepared.plans)
    return prepared


def run_check(workbook: Path, adapter: OutlookAdapter, *, resolve: Resolver = resolve_path,
              font: str | None = None) -> Report:
    """Check everything without writing any files.

    ``font`` (None: use the workbook's Font setting) replaces that setting for the batch.
    """
    return _prepare(workbook, adapter, "check", resolve, font).report


def _new_folder(output_folder: Path, now: datetime) -> Path:
    base = output_folder / f"{now:%Y-%m-%d %H%M}"
    folder, n = base, 2
    while folder.exists():
        folder = base.with_name(f"{base.name} ({n})")
        n += 1
    folder.mkdir(parents=True)
    return folder


def _format_for(setting: str, template: Path) -> str:
    """The file format for one email: forced by the setting, else its template's own."""
    if setting != "same as template":
        return setting
    return "msg" if template.suffix.lower() == ".msg" else "oft"


def run_build(workbook: Path, adapter: OutlookAdapter, now: datetime | None = None, *,
              resolve: Resolver = resolve_path, out_root: Path | None = None,
              progress: Callable[[int, int], None] | None = None, font: str | None = None) -> Report:
    """Check, then write every buildable email into a new dated folder.

    ``out_root`` replaces the workbook's Output folder; ``progress(done, total)`` is
    called with ``(0, total)`` first and again after each email, built or failed;
    ``font`` is as for ``run_check``.
    """
    prepared = _prepare(workbook, adapter, "build", resolve, font)
    report, batch = prepared.report, prepared.batch
    if report.stopped or batch is None or not prepared.plans:
        return report

    settings = batch.settings
    drop = settings.template_attachments == "drop"
    folder = _new_folder(out_root if out_root is not None else settings.output_folder, now or datetime.now())
    report.folder = folder

    removed: dict[Path, list[str]] = {}
    total = len(prepared.plans)
    if progress:
        progress(0, total)
    for done, plan in enumerate(prepared.plans, start=1):
        fmt = _format_for(settings.output_format, plan.template)
        out_path = folder / f"{plan.file_name}.{fmt}"
        try:
            names = adapter.build(plan, out_path, fmt, drop or plan.drop_template_attachments)
        except Exception as exc:  # noqa: BLE001 - one bad email shouldn't stop the rest
            report.problems.append(Problem("error", f"Couldn't save {out_path.name}: {exc}", plan.row))
            if progress:
                progress(done, total)
            continue
        report.built.append(out_path)
        if drop:  # rows that replace their attachments asked for this; no warning needed
            bucket = removed.setdefault(plan.template, [])
            bucket.extend(n for n in names if n not in bucket)
        if progress:
            progress(done, total)

    for template, names in removed.items():
        if names:
            report.problems.append(Problem(
                "warning",
                f"Removed {', '.join(names)} that came attached to {template.name} "
                "(Template attachments is set to drop)."))

    (folder / "report.txt").write_text(report.to_text(), encoding="utf-8")
    return report
