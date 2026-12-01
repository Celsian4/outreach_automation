"""A stand-in for Outlook so the engine can be tested anywhere."""

from __future__ import annotations

from pathlib import Path

from templatemerge.model import RowPlan, TemplateInfo


class FakeOutlook:
    def __init__(self, templates: dict[Path, TemplateInfo], *, removed: list[str] | None = None,
                 fail_on: set[str] | None = None, unreadable: set[Path] | None = None):
        self.templates = templates
        self.removed = removed or []
        self.fail_on = fail_on or set()
        self.unreadable = unreadable or set()
        self.calls: list[tuple[RowPlan, Path, str, bool]] = []
        self.reads: list[Path] = []

    def read_template(self, path: Path) -> TemplateInfo:
        self.reads.append(path)
        if path in self.unreadable or path not in self.templates:
            raise RuntimeError("The file couldn't be opened")
        return self.templates[path]

    def build(self, plan: RowPlan, out_path: Path, fmt: str, drop_template_attachments: bool) -> list[str]:
        if plan.file_name in self.fail_on:
            raise RuntimeError("Disk full")
        self.calls.append((plan, out_path, fmt, drop_template_attachments))
        out_path.write_text(f"To: {'; '.join(plan.to)}\nSubject: {plan.subject}\n\n{plan.html}", encoding="utf-8")
        return list(self.removed) if drop_template_attachments else []
