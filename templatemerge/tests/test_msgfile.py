from pathlib import Path
from types import SimpleNamespace

import pytest

from templatemerge import msgfile
from templatemerge.model import RowPlan
from templatemerge.msgfile import OFT_CLSID, FileAdapter, TemplateFileError
from templatemerge.testing.msgfactory import make_template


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


def make_plan(*, template, to=(), cc=(), bcc=(), subject="s", html="<p>x</p>", attachments=()):
    return RowPlan(row=2, template=Path(template), to=list(to), cc=list(cc), bcc=list(bcc), subject=subject,
                   html=html, attachments=list(attachments), file_name="out")


def _open(path):
    import extract_msg

    return extract_msg.openMsg(str(path))


def test_build_round_trip(tmp_path):
    tpl = make_template(tmp_path / "t.msg", html='<p>x<img src="cid:logo1"></p>',
                        attachments=[("Old.pdf", b"%PDF")], inline=[("logo.png", b"PNG", "logo1")])
    (tmp_path / "new.pdf").write_bytes(b"%PDF2")
    plan = make_plan(template=tpl, to=["a@x.com"], cc=["c@x.com"], bcc=[], subject="H\u00e9 \u65e5\u672c",
                     html='<p>Hi Ann<img src="cid:logo1"></p>', attachments=[tmp_path / "new.pdf"])
    out = tmp_path / "Ann.msg"
    removed = FileAdapter().build(plan, out, "msg", drop_template_attachments=False)
    m = _open(out)
    assert removed == []
    assert m.subject == "H\u00e9 \u65e5\u672c"
    assert [(r.email, int(r.type)) for r in m.recipients] == [("a@x.com", 1), ("c@x.com", 2)]
    assert sorted(a.longFilename for a in m.attachments) == ["Old.pdf", "logo.png", "new.pdf"]
    assert m.getPropertyVal("0E070003") & 0x08  # MSGFLAG_UNSENT: opens as a draft
    data = {a.longFilename: bytes(a.data) for a in m.attachments}
    assert data == {"Old.pdf": b"%PDF", "logo.png": b"PNG", "new.pdf": b"%PDF2"}
    info = FileAdapter().read_template(out)
    assert "Hi Ann" in info.html and "cid:logo1" in info.html
    assert info.attachment_names == ["Old.pdf", "new.pdf"]


def test_build_bcc_recipients(tmp_path):
    tpl = make_template(tmp_path / "t.msg", html="<p>x</p>", to=["old@x.com"])
    out = tmp_path / "o.msg"
    FileAdapter().build(make_plan(template=tpl, to=["a@x.com"], bcc=["b@x.com"]), out, "msg", False)
    info = FileAdapter().read_template(out)
    assert (info.to, info.cc, info.bcc) == (["a@x.com"], [], ["b@x.com"])


def test_drop_returns_removed_names_and_keeps_inline(tmp_path):
    tpl = make_template(tmp_path / "t.msg", html='<p><img src="cid:logo1"></p>',
                        attachments=[("Old.pdf", b"%PDF")], inline=[("logo.png", b"PNG", "logo1")])
    out = tmp_path / "o.msg"
    plan = make_plan(template=tpl, html='<p>Hi<img src="cid:logo1"></p>')
    removed = FileAdapter().build(plan, out, "msg", drop_template_attachments=True)
    assert removed == ["Old.pdf"]
    m = _open(out)
    (logo,) = m.attachments
    assert (logo.longFilename, logo.cid, logo.hidden) == ("logo.png", "logo1", True)


def test_oft_output_has_template_clsid_and_still_reads(tmp_path):
    import olefile

    tpl = make_template(tmp_path / "t.oft", subject="s", html="<p>x</p>", attachments=[("A.pdf", b"%PDF")])
    out = tmp_path / "o.oft"
    FileAdapter().build(make_plan(template=tpl, to=["a@x.com"], subject="Hello"), out, "oft", False)
    assert OFT_CLSID == "0006F046-0000-0000-C000-000000000046"
    ole = olefile.OleFileIO(str(out))
    try:
        assert ole.root.clsid == OFT_CLSID
    finally:
        ole.close()
    info = FileAdapter().read_template(out)
    assert (info.subject, info.to, info.attachment_names) == ("Hello", ["a@x.com"], ["A.pdf"])


def test_msg_output_keeps_message_clsid(tmp_path):
    import olefile

    tpl = make_template(tmp_path / "t.oft", html="<p>x</p>")
    out = tmp_path / "o.msg"
    FileAdapter().build(make_plan(template=tpl), out, "msg", False)
    ole = olefile.OleFileIO(str(out))
    try:
        assert ole.root.clsid == msgfile.MSG_CLSID
    finally:
        ole.close()


def test_template_file_is_not_modified(tmp_path):
    tpl = make_template(tmp_path / "t.oft", html='<p><img src="cid:logo1"></p>',
                        attachments=[("Old.pdf", b"%PDF")], inline=[("logo.png", b"PNG", "logo1")])
    before = tpl.read_bytes()
    FileAdapter().build(make_plan(template=tpl), tmp_path / "o.oft", "oft", drop_template_attachments=True)
    assert tpl.read_bytes() == before


# --- final review: only a real HTML body counts as HTML ---------------------------------

PLAIN_RTF = rb"{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0 Arial;}}Hello {Name}\par}"
FROMTEXT_RTF = rb"{\rtf1\ansi\ansicpg1252\fromtext\deff0{\fonttbl{\f0 Arial;}}Hello {Name}\par}"


def test_text_only_template_is_not_html(tmp_path):
    # extract-msg's htmlBody makes HTML out of a plain-text body; that must not count.
    p = make_template(tmp_path / "t.msg", subject="s", text_body="Hello {Name}")
    info = FileAdapter().read_template(p)
    assert info.is_html is False and info.html == ""


@pytest.mark.parametrize("rtf", [PLAIN_RTF, FROMTEXT_RTF], ids=["plain-rtf", "rtf-from-text"])
def test_rtf_only_template_is_not_html(tmp_path, rtf):
    p = make_template(tmp_path / "t.msg", subject="s", html="<p>x</p>", rtf=rtf)
    import extract_msg
    m = extract_msg.openMsg(str(p))
    try:
        assert m.getStream("__substg1.0_10130102") is None and m.htmlBody  # the trap
    finally:
        m.close()
    info = FileAdapter().read_template(p)
    assert info.is_html is False and info.html == ""


def test_html_only_in_encapsulated_rtf_is_html(tmp_path):
    from msgforge import _builder

    html = "<html><body><p>Hello {Name}</p></body></html>"
    p = make_template(tmp_path / "t.msg", subject="s", html=html, rtf=_builder._encapsulate_html(html))
    info = FileAdapter().read_template(p)
    assert info.is_html is True and "Hello {Name}" in info.html


def test_text_only_template_stops_the_batch(tmp_path):
    from templatemerge.build import run_check
    from templatemerge.testing.helpers import make_wb

    make_template(tmp_path / "t.oft", subject="s", text_body="Hello")
    report = run_check(make_wb(tmp_path), FileAdapter())
    assert report.stopped and "t.oft isn't in HTML format" in report.to_text()


# --- final review: linked (reference/web) attachments vs attached emails ---------------

@pytest.mark.parametrize("method", [2, 4, 7], ids=["by-reference", "reference-only", "web"])
def test_linked_attachment_is_reported_as_linked(tmp_path, method):
    p = make_template(tmp_path / "t.msg", html="<p>x</p>", attachments=[("Doc.pdf", b"%PDF")],
                      linked=method)
    with pytest.raises(TemplateFileError, match="t.msg contains a linked attachment") as exc:
        FileAdapter().read_template(p)
    assert "attached email" not in str(exc.value)
    with pytest.raises(TemplateFileError, match="contains a linked attachment"):
        FileAdapter().build(make_plan(template=p), tmp_path / "o.msg", "msg", False)


def test_embedded_email_in_build_is_an_attached_email(tmp_path, monkeypatch):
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
        FileAdapter().build(make_plan(template=p), tmp_path / "o.msg", "msg", False)


def test_build_keeps_chosen_font(tmp_path):
    from templatemerge.fonts import apply_font

    tpl = make_template(tmp_path / "t.msg", html="<p style='font-family:Calibri'>x</p>")
    html = apply_font("<html><head></head><body><p style='font-family:Calibri'>Hi Ann</p></body></html>", "Georgia")
    out = tmp_path / "Ann.msg"
    FileAdapter().build(make_plan(template=tpl, to=["a@x.com"], html=html), out, "msg", drop_template_attachments=False)
    read = FileAdapter().read_template(out).html
    assert "Georgia" in read and "Calibri" not in read and "Hi Ann" in read
