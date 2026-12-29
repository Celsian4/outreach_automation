"""Test helper: write template files (.oft/.msg) without Outlook, using msgforge."""

from __future__ import annotations

from pathlib import Path

# Compound-file directory names are UTF-16LE; renaming a stream in place (same length) hides it.
_HTML_STREAM = "__substg1.0_10130102".encode("utf-16-le")
_ATTACH_DATA = "__substg1.0_37010102".encode("utf-16-le")
_UNUSED_STREAM = "__substg1.0_7FFE0102".encode("utf-16-le")
_ATTACH_METHOD_TAG = bytes.fromhex("03000537")  # PidTagAttachMethod (0x3705, PtypInteger32)


def make_template(path, *, subject="", html="", text_body="", rtf=None, to=(), cc=(), bcc=(),
                  attachments=(), inline=(), linked=None) -> Path:
    """``attachments`` is ``[(name, bytes)]``; ``inline`` is ``[(name, bytes, content_id)]``.

    ``text_body``: a plain-text body (with no ``html`` the file has no HTML or RTF body).
    ``rtf``: raw RTF bytes written as the file's only rich body; the HTML stream is hidden,
    so the file is RTF-only (needs a non-empty ``html`` to make msgforge write an RTF body).
    ``linked``: an attach method (2 by reference, 4 reference only, 7 web) for a template's
    single attachment; its data stream is hidden, as in a linked attachment.
    """
    from msgforge import Message, _builder

    path = Path(path)
    message = Message(subject=subject, html_body=html, text_body=text_body, to=list(to), cc=list(cc),
                      bcc=list(bcc), sent=False)
    for name, data in attachments:
        message.attach_bytes(name, data)
    for name, data, content_id in inline:
        message.attach_bytes(name, data, content_id=content_id)
    if rtf is None:
        data = message.as_bytes()
    else:
        original = _builder._encapsulate_html
        _builder._encapsulate_html = lambda _html: rtf
        try:
            data = message.as_bytes()
        finally:
            _builder._encapsulate_html = original
        assert data.count(_HTML_STREAM) == 1
        data = data.replace(_HTML_STREAM, _UNUSED_STREAM)
    if linked is not None:
        assert len(attachments) + len(inline) == 1 and data.count(_ATTACH_DATA) == 1
        at = data.find(_ATTACH_METHOD_TAG)
        assert at > 0 and data[at + 8] == 1  # afByValue
        data = data[:at + 8] + bytes([linked]) + data[at + 9:]
        data = data.replace(_ATTACH_DATA, _UNUSED_STREAM)
    path.write_bytes(data)
    return path
