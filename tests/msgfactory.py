"""Test helper: write template files (.oft/.msg) without Outlook, using msgforge."""

from __future__ import annotations

from pathlib import Path


def make_template(path, *, subject="", html="", to=(), cc=(), bcc=(), attachments=(), inline=()) -> Path:
    """``attachments`` is ``[(name, bytes)]``; ``inline`` is ``[(name, bytes, content_id)]``."""
    from msgforge import Message

    path = Path(path)
    message = Message(subject=subject, html_body=html, to=list(to), cc=list(cc), bcc=list(bcc), sent=False)
    for name, data in attachments:
        message.attach_bytes(name, data)
    for name, data, content_id in inline:
        message.attach_bytes(name, data, content_id=content_id)
    message.save(path)
    return path
