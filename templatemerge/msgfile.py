"""Read and (later) write .oft/.msg files without Outlook.

This is the only module that imports ``extract_msg`` / ``msgforge``; they are
imported inside the methods so the rest of the program imports without them
(install the ``files`` extra to use this adapter).
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from .model import RowPlan, TemplateInfo

#: Recipient types in a message file (To, CC, BCC).
RECIPIENT_TYPES = {"to": 1, "cc": 2, "bcc": 3}


class TemplateFileError(RuntimeError):
    """A template file couldn't be read, or uses something we can't handle."""


def _recipient_address(recipient: Any) -> str:
    """Mirror ``outlook._smtp_address``: SMTP property, then a real address, then the name."""
    try:
        smtp = recipient.smtpAddress
    except Exception:  # noqa: BLE001 - property not set
        smtp = None
    if smtp:
        return str(smtp)
    email = getattr(recipient, "email", "") or ""
    if "@" in email:
        return str(email)
    return getattr(recipient, "name", "") or email


def _is_inline(attachment: Any, html: str) -> bool:
    """Same rule as ``outlook._is_inline``: hidden, or referenced as ``cid:<id>`` in the HTML."""
    if getattr(attachment, "hidden", False) is True:
        return True
    cid = getattr(attachment, "cid", None)
    return bool(cid) and f"cid:{cid}".casefold() in html.casefold()


class FileAdapter:
    """Template reader/writer that needs no Outlook (see ``build.OutlookAdapter``)."""

    def read_template(self, path: Path) -> TemplateInfo:
        import extract_msg

        path = Path(path)
        try:
            message = extract_msg.openMsg(str(path))
        except Exception as exc:  # noqa: BLE001 - extract-msg raises many types for bad files
            raise TemplateFileError(f"{path.name} couldn't be read as an Outlook template ({exc})") from exc
        try:
            raw = message.htmlBody
            if isinstance(raw, bytes):
                html = raw.decode("utf-8", errors="replace")
            else:
                html = raw or ""
            recipients: dict[str, list[str]] = {kind: [] for kind in RECIPIENT_TYPES}
            for recipient in message.recipients:
                for kind, number in RECIPIENT_TYPES.items():
                    if recipient.type == number:
                        recipients[kind].append(_recipient_address(recipient))
            names = []
            for attachment in message.attachments:
                if not isinstance(attachment.data, (bytes, bytearray)):
                    raise TemplateFileError(
                        f"{path.name} contains an attached email, which isn't supported; "
                        "remove it from the template."
                    )
                if not _is_inline(attachment, html):
                    names.append(attachment.longFilename or attachment.shortFilename or "")
            return TemplateInfo(
                path=path,
                subject=message.subject or "",
                html=html,
                is_html=bool(html.strip()),
                to=recipients["to"],
                cc=recipients["cc"],
                bcc=recipients["bcc"],
                attachment_names=names,
            )
        except TemplateFileError:
            raise
        except Exception as exc:  # noqa: BLE001
            raise TemplateFileError(f"{path.name} couldn't be read as an Outlook template ({exc})") from exc
        finally:
            try:
                message.close()
            except Exception:  # noqa: BLE001
                pass

    def build(self, plan: RowPlan, out_path: Path, fmt: str, drop_template_attachments: bool) -> list[str]:
        raise NotImplementedError("FileAdapter.build arrives in Web Task 4")
