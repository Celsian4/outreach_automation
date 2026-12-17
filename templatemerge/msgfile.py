"""Read and write .oft/.msg files without Outlook.

This is the only module that imports ``extract_msg`` / ``msgforge``; they are
imported inside the methods so the rest of the program imports without them
(install the ``files`` extra to use this adapter).
"""

from __future__ import annotations

import codecs
import re
from pathlib import Path
from typing import Any

from .model import RowPlan, TemplateInfo

#: Recipient types in a message file (To, CC, BCC).
RECIPIENT_TYPES = {"to": 1, "cc": 2, "bcc": 3}

#: Root-storage CLSIDs (as olefile prints them): a message (.msg) and an Outlook template (.oft).
MSG_CLSID = "00020D0B-0000-0000-C000-000000000046"
OFT_CLSID = "0006F046-0000-0000-C000-000000000046"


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


_META_CHARSET = re.compile(rb"<meta[^>]+charset\s*=\s*[\"']?\s*([\w.:-]+)", re.IGNORECASE)


def _decode_html(raw: bytes, message: Any) -> str:
    """Decode the HTML body: declared charset, message code page, strict UTF-8, then cp1252.

    Never inserts U+FFFD (cp1252 gaps fall back to latin-1).
    """
    candidates: list[str] = []
    found = _META_CHARSET.search(raw[:4096])
    if found:
        candidates.append(found.group(1).decode("ascii", "ignore"))
    try:  # PR_INTERNET_CPID
        cpid = message.getPropertyVal("3FDE0003") if message is not None else None
    except Exception:  # noqa: BLE001
        cpid = None
    if isinstance(cpid, int) and cpid > 0:
        candidates.append(f"cp{cpid}")
    candidates += ["utf-8", "cp1252", "latin-1"]
    for name in candidates:
        try:
            codecs.lookup(name)
            return raw.decode(name)
        except (LookupError, UnicodeDecodeError):
            continue
    return raw.decode("latin-1")  # unreachable: latin-1 decodes everything


def _is_inline(attachment: Any, html: str) -> bool:
    """Same rule as ``outlook._is_inline``: hidden, or referenced as ``cid:<id>`` in the HTML."""
    if getattr(attachment, "hidden", False) is True:
        return True
    cid = getattr(attachment, "cid", None)
    return bool(cid) and f"cid:{cid}".casefold() in html.casefold()


_HTML_STREAM = "__substg1.0_10130102"  # PidTagHtml (binary)
_HTML_STRING = "__substg1.0_1013"  # PidTagHtml written as a string property


def _has_html_body(message: Any) -> bool:
    """Whether the file really has an HTML body: a PidTagHtml stream, or an RTF body that
    de-encapsulates as HTML.

    extract-msg's ``htmlBody`` also makes HTML out of a plain-text (or plain RTF) body, which
    would let a plain-text template through; Outlook reports such a template's BodyFormat as
    plain/rich text, and the program refuses it.
    """
    if message.getStream(_HTML_STREAM) is not None:
        return True
    if message.getStringStream(_HTML_STRING) is not None:
        return True
    try:
        rtf = message.deencapsulatedRtf
    except Exception:  # noqa: BLE001 - malformed RTF: not an HTML body
        return False
    return rtf is not None and getattr(rtf, "content_type", None) == "html"


def _open(path: Path) -> Any:
    """Open a template; linked attachments load as data-less attachments instead of raising."""
    import extract_msg
    from extract_msg.enums import ErrorBehavior

    try:
        return extract_msg.openMsg(str(path), errorBehavior=ErrorBehavior.ATTACH_NOT_IMPLEMENTED)
    except Exception as exc:  # noqa: BLE001 - extract-msg raises many types for bad files
        raise TemplateFileError(f"{path.name} couldn't be read as an Outlook template ({exc})") from exc


def _attachment_bytes(attachment: Any, name: str) -> bytes:
    """An attachment's file contents; an attached email or a linked file is an error."""
    try:
        data = attachment.data
    except Exception:  # noqa: BLE001 - e.g. a web attachment has no data to get
        data = None
    if isinstance(data, (bytes, bytearray)):
        return bytes(data)
    if data is not None:  # an embedded message (an MSGFile object)
        raise TemplateFileError(f"{name} contains an attached email, which isn't supported; "
                                "remove it from the template.")
    raise TemplateFileError(f"{name} contains a linked attachment, which isn't supported; "
                            "remove it from the template (attach the file itself instead).")


class FileAdapter:
    """Template reader/writer that needs no Outlook (see ``build.OutlookAdapter``)."""

    def read_template(self, path: Path) -> TemplateInfo:
        path = Path(path)
        message = _open(path)
        try:
            html = ""
            if _has_html_body(message):
                raw = message.htmlBody
                html = _decode_html(raw, message) if isinstance(raw, bytes) else (raw or "")
            recipients: dict[str, list[str]] = {kind: [] for kind in RECIPIENT_TYPES}
            for recipient in message.recipients:
                for kind, number in RECIPIENT_TYPES.items():
                    if recipient.type == number:
                        recipients[kind].append(_recipient_address(recipient))
            names = []
            for attachment in message.attachments:
                _attachment_bytes(attachment, path.name)
                if not _is_inline(attachment, html):
                    names.append(attachment.longFilename or attachment.shortFilename or "")
            return TemplateInfo(
                path=path,
                subject=message.subject or "",
                html=html,
                is_html=bool(html.strip()),  # only a real HTML body (see _has_html_body)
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
        """Write one unsent email file; same contract as ``ClassicOutlook.build``.

        Returns the names of the template's regular attachments that were left out.
        The template file is only read.
        """
        from msgforge import Message

        if fmt not in ("msg", "oft"):
            raise ValueError(f"unknown output format {fmt!r}")
        template = Path(plan.template)
        source = _open(template)
        message = Message(subject=plan.subject, html_body=plan.html,
                          to=list(plan.to), cc=list(plan.cc), bcc=list(plan.bcc), sent=False)
        removed: list[str] = []
        try:
            raw = source.htmlBody
            template_html = _decode_html(raw, source) if isinstance(raw, bytes) else (raw or "")
            for attachment in source.attachments:
                data = _attachment_bytes(attachment, template.name)
                name = attachment.longFilename or attachment.shortFilename or ""
                mime = getattr(attachment, "mimetype", None) or None
                if _is_inline(attachment, template_html):
                    # msgforge hides an attachment only when it has a content id.
                    message.attach_bytes(name, bytes(data), mime_type=mime,
                                         content_id=getattr(attachment, "cid", None) or name)
                elif drop_template_attachments:
                    removed.append(name)
                else:
                    message.attach_bytes(name, bytes(data), mime_type=mime)
        finally:
            try:
                source.close()
            except Exception:  # noqa: BLE001
                pass
        for path in plan.attachments:
            message.attach(Path(path))
        data = message.as_bytes()
        if fmt == "oft":
            data = _with_root_clsid(data, OFT_CLSID)
        Path(out_path).write_bytes(data)
        return removed


def _with_root_clsid(data: bytes, clsid: str) -> bytes:
    """Return a compound file with its root directory entry's CLSID replaced.

    Header offset 30: sector shift (sector size 2**n); offset 48: first directory
    sector. Sector N starts at (N + 1) * sector size; directory entry 0 is the root
    and its CLSID is bytes 80-96 of the entry, in GUID little-endian field layout.
    """
    import struct
    import uuid

    if data[:8] != bytes.fromhex("D0CF11E0A1B11AE1"):
        raise ValueError("not a compound file")
    sector_size = 1 << struct.unpack_from("<H", data, 30)[0]
    dir_start = struct.unpack_from("<I", data, 48)[0]
    root = (dir_start + 1) * sector_size
    if data[root + 66] != 5:  # STGTY_ROOT
        raise ValueError("compound file's first directory entry isn't the root")
    out = bytearray(data)
    out[root + 80:root + 96] = uuid.UUID(clsid).bytes_le
    return bytes(out)
