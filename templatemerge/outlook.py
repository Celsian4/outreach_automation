"""Drive classic Outlook on Windows (via pywin32) to read templates and save emails.

This is the only module that touches Outlook. ``win32com`` is imported inside
``ClassicOutlook.__init__`` so the rest of the program imports anywhere.

Nothing here ever sends a message: every item is closed with *discard* after it
has been saved to a file, so nothing is left behind in Outlook (not even in
Drafts).
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from .model import RowPlan, TemplateInfo
from .overrides import split_list

#: MAPI property tags read through ``Attachment.PropertyAccessor``.
CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"  # PR_ATTACH_CONTENT_ID
HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"  # PR_ATTACHMENT_HIDDEN

OL_DISCARD = 1
OL_FORMAT_HTML = 2
SAVE_TYPES = {"oft": 2, "msg": 9}  # olTemplate, olMSGUnicode


class OutlookNotAvailable(RuntimeError):
    """Classic Outlook (or pywin32) isn't available on this PC."""


def _prop(attachment: Any, name: str) -> Any:
    try:
        return attachment.PropertyAccessor.GetProperty(name)
    except Exception:  # noqa: BLE001 - "property not set" raises a COM error
        return None


def _is_inline(attachment: Any, html: str) -> bool:
    """Inline images are part of the body, never 'attachments' to drop or list."""
    if _prop(attachment, HIDDEN) is True:
        return True
    cid = _prop(attachment, CONTENT_ID)
    return bool(cid) and f"cid:{cid}".casefold() in html.casefold()


def _regular_attachments(item: Any) -> list[tuple[int, str]]:
    """``(index, file name)`` of every non-inline attachment (index is 1-based)."""
    html = item.HTMLBody or ""
    out = []
    for i in range(1, item.Attachments.Count + 1):
        attachment = item.Attachments.Item(i)
        if not _is_inline(attachment, html):
            out.append((i, attachment.FileName))
    return out


class ClassicOutlook:
    """The real Outlook adapter (see ``build.OutlookAdapter``)."""

    def __init__(self, app: Any = None):
        if app is None:
            try:
                import win32com.client  # type: ignore[import-not-found]
            except ImportError as exc:
                raise OutlookNotAvailable(
                    "pywin32 isn't installed. Run: python -m pip install pywin32"
                ) from exc
            try:
                app = win32com.client.Dispatch("Outlook.Application")
            except Exception as exc:  # noqa: BLE001 - pywintypes.com_error and friends
                raise OutlookNotAvailable(
                    "Classic Outlook is required and couldn't be started. New Outlook can't be "
                    f"automated; make sure classic Outlook is installed and signed in. ({exc})"
                ) from exc
        self.app = app

    def _open(self, path: Path) -> Any:
        try:
            return self.app.CreateItemFromTemplate(str(path))
        except Exception:  # noqa: BLE001 - some .msg files need OpenSharedItem instead
            return self.app.Session.OpenSharedItem(str(path))

    def read_template(self, path: Path) -> TemplateInfo:
        item = self._open(path)
        try:
            return TemplateInfo(
                path=path,
                subject=item.Subject or "",
                html=item.HTMLBody or "",
                is_html=item.BodyFormat == OL_FORMAT_HTML,
                to=split_list(item.To or ""),
                cc=split_list(item.CC or ""),
                bcc=split_list(item.BCC or ""),
                attachment_names=[name for _, name in _regular_attachments(item)],
            )
        finally:
            item.Close(OL_DISCARD)

    def build(self, plan: RowPlan, out_path: Path, fmt: str, drop_template_attachments: bool) -> list[str]:
        item = self._open(plan.template)
        try:
            removed: list[str] = []
            if drop_template_attachments:
                regular = _regular_attachments(item)
                for index, name in reversed(regular):  # delete from the end so indexes stay valid
                    item.Attachments.Item(index).Delete()
                removed = [name for _, name in regular]
            item.To = "; ".join(plan.to)
            item.CC = "; ".join(plan.cc)
            item.BCC = "; ".join(plan.bcc)
            item.Subject = plan.subject
            item.HTMLBody = plan.html
            for attachment in plan.attachments:
                item.Attachments.Add(str(attachment))
            item.SaveAs(str(out_path), SAVE_TYPES[fmt])
            return removed
        finally:
            item.Close(OL_DISCARD)
