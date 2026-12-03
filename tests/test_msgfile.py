from types import SimpleNamespace

import pytest

from templatemerge import msgfile
from templatemerge.msgfile import FileAdapter, TemplateFileError
from tests.msgfactory import make_template


def test_reads_subject_html_recipients(tmp_path):
    p = make_template(tmp_path / "t.oft", subject="Hi {Name}", html="<p>Hello {Name}</p>",
                      to=["a@x.com"], cc=["b@y.org"])
    info = FileAdapter().read_template(p)
    assert (info.subject, info.is_html, info.to, info.cc, info.bcc) == ("Hi {Name}", True, ["a@x.com"], ["b@y.org"], [])
    assert "Hello {Name}" in info.html
    assert info.path == p


def test_bcc_recipients(tmp_path):
    p = make_template(tmp_path / "t.msg", subject="s", html="<p>x</p>", bcc=["c@z.com"])
    assert FileAdapter().read_template(p).bcc == ["c@z.com"]


def test_inline_images_are_not_attachments(tmp_path):
    p = make_template(tmp_path / "t.msg", html='<p><img src="cid:logo1"></p>',
                      attachments=[("Brochure.pdf", b"%PDF")], inline=[("logo.png", b"PNG", "logo1")])
    assert FileAdapter().read_template(p).attachment_names == ["Brochure.pdf"]


def test_cid_match_is_case_insensitive(tmp_path):
    p = make_template(tmp_path / "t.msg", html='<img src="CID:Logo1">',
                      inline=[("logo.png", b"PNG", "logo1")])
    assert FileAdapter().read_template(p).attachment_names == []


def test_is_inline_rule():
    att = lambda cid, hidden=False: SimpleNamespace(cid=cid, hidden=hidden)  # noqa: E731
    assert msgfile._is_inline(att("logo1"), '<img src="cid:logo1">')
    assert not msgfile._is_inline(att("logo1"), "<p>no image</p>")  # unreferenced cid is a regular attachment
    assert msgfile._is_inline(att(None, hidden=True), "")
    assert not msgfile._is_inline(att(None), "<p>x</p>")


def test_plain_text_template_is_not_html(tmp_path):
    p = make_template(tmp_path / "t.msg", subject="s", html="")
    info = FileAdapter().read_template(p)
    assert info.is_html is False
    assert info.html == ""


def test_unreadable_file_raises_template_file_error(tmp_path):
    p = tmp_path / "junk.oft"
    p.write_bytes(b"this is not a message file at all" * 20)
    with pytest.raises(TemplateFileError, match="junk.oft"):
        FileAdapter().read_template(p)


def test_missing_file_raises_template_file_error(tmp_path):
    with pytest.raises(TemplateFileError, match="nope.msg"):
        FileAdapter().read_template(tmp_path / "nope.msg")


def test_embedded_email_attachment_is_an_error(tmp_path, monkeypatch):
    # msgforge can't embed a message, so make the parsed attachment look like one
    # (extract-msg gives an embedded message's .data as a message object, not bytes).
    p = make_template(tmp_path / "t.msg", html="<p>x</p>", attachments=[("fwd.msg", b"abc")])
    import extract_msg

    real = extract_msg.openMsg

    def fake(path, **kw):
        msg = real(path, **kw)
        for a in msg.attachments:
            monkeypatch.setattr(type(a), "data", property(lambda self: object()), raising=False)
        return msg

    monkeypatch.setattr(extract_msg, "openMsg", fake)
    with pytest.raises(TemplateFileError, match="contains an attached email"):
        FileAdapter().read_template(p)


def _recipient(email="", smtp=None, name="Display Name"):
    return SimpleNamespace(email=email, smtpAddress=smtp, name=name)


def test_recipient_address_fallback_order():
    f = msgfile._recipient_address
    assert f(_recipient("a@x.com", smtp="b@y.com")) == "b@y.com"
    assert f(_recipient("/O=EX/CN=Bob", smtp="bob@x.com")) == "bob@x.com"
    assert f(_recipient("a@x.com")) == "a@x.com"
    assert f(_recipient("", name="Pat Lee")) == "Pat Lee"
    assert f(_recipient("/O=EX/CN=Bob", name="Bob")) == "Bob"


CP1252_TEXT = "Café “quoted” – dash"


def test_decode_html_declared_charset():
    raw = ('<html><head><meta charset=windows-1252></head><body>' + CP1252_TEXT + '</body></html>').encode("cp1252")
    assert CP1252_TEXT in msgfile._decode_html(raw, None)


def test_decode_html_http_equiv_charset():
    raw = ('<meta http-equiv="Content-Type" content="text/html; charset=iso-8859-1"><p>café</p>').encode("latin-1")
    assert "café" in msgfile._decode_html(raw, None)


def test_decode_html_undeclared_cp1252_falls_back():
    raw = ("<p>" + CP1252_TEXT + "</p>").encode("cp1252")
    out = msgfile._decode_html(raw, None)
    assert CP1252_TEXT in out and "�" not in out


def test_decode_html_undeclared_utf8_stays_utf8():
    assert "café –" in msgfile._decode_html("<p>café –</p>".encode("utf-8"), None)


def test_decode_html_uses_message_code_page():
    msg = SimpleNamespace(getPropertyVal=lambda tag, default=None: 1252 if tag == "3FDE0003" else default)
    raw = ("<p>" + CP1252_TEXT + "</p>").encode("cp1252")
    assert CP1252_TEXT in msgfile._decode_html(raw, msg)


def test_read_template_decodes_cp1252_body(tmp_path, monkeypatch):
    import extract_msg

    p = make_template(tmp_path / "t.msg", html="<p>x</p>")
    raw = ('<meta charset=windows-1252><p>' + CP1252_TEXT + '</p>').encode("cp1252")
    real = extract_msg.openMsg

    def fake(path, **kw):
        msg = real(path, **kw)
        monkeypatch.setattr(type(msg), "htmlBody", raw, raising=False)
        return msg

    monkeypatch.setattr(extract_msg, "openMsg", fake)
    assert CP1252_TEXT in FileAdapter().read_template(p).html
