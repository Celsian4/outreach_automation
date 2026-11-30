import sys
import types
from pathlib import Path

import pytest

from templatemerge.model import RowPlan
from templatemerge.outlook import CONTENT_ID, HIDDEN, ClassicOutlook, OutlookNotAvailable


class FakePropertyAccessor:
    def __init__(self, props, broken=False):
        self.props, self.broken = props, broken

    def GetProperty(self, name):
        if self.broken:
            raise RuntimeError("property not found")
        if name not in self.props:
            raise RuntimeError("property not found")
        return self.props[name]


class FakeAttachment:
    def __init__(self, parent, name, cid=None, hidden=None, broken=False):
        props = {}
        if cid is not None:
            props[CONTENT_ID] = cid
        if hidden is not None:
            props[HIDDEN] = hidden
        self.parent, self.FileName = parent, name
        self.PropertyAccessor = FakePropertyAccessor(props, broken)
        self.deleted = False

    def Delete(self):
        self.deleted = True
        self.parent.items.remove(self)


class FakeAttachments:
    def __init__(self):
        self.items = []
        self.added = []

    @property
    def Count(self):
        return len(self.items)

    def Item(self, i):
        return self.items[i - 1]

    def Add(self, path):
        self.added.append(path)


class FakeItem:
    def __init__(self, html='<p>x</p><img src="cid:img1">', body_format=2, to="", cc="team@us.com; b@us.com",
                 bcc="", subject="S", attachments=(), save_error=None):
        self.To, self.CC, self.BCC, self.Subject = to, cc, bcc, subject
        self.HTMLBody, self.BodyFormat = html, body_format
        self.Attachments = FakeAttachments()
        for a in attachments:
            self.Attachments.items.append(FakeAttachment(self.Attachments, **a))
        self.saved, self.closed, self.save_error = [], [], save_error

    def SaveAs(self, path, kind):
        if self.save_error:
            raise self.save_error
        self.saved.append((path, kind))

    def Close(self, mode):
        self.closed.append(mode)


class FakeSession:
    def __init__(self, app):
        self.app = app

    def OpenSharedItem(self, path):
        self.app.shared.append(path)
        return self.app.next_item


class FakeApp:
    def __init__(self, item, create_error=None):
        self.next_item, self.create_error = item, create_error
        self.created, self.shared = [], []
        self.Session = FakeSession(self)

    def CreateItemFromTemplate(self, path):
        self.created.append(path)
        if self.create_error:
            raise self.create_error
        return self.next_item


def make_plan(tmp_path, **kw):
    base = dict(row=2, template=tmp_path / "t.oft", to=["j@x.com"], cc=["a@us.com", "b@us.com"], bcc=[],
                subject="Hello Jane", html="<p>Hi Jane</p>", attachments=[tmp_path / "a.pdf"], file_name="j")
    base.update(kw)
    return RowPlan(**base)


ATTS = [dict(name="logo.png", cid="img1"), dict(name="old.pdf"), dict(name="other.png", cid="unused")]


def test_build_sets_fields_saves_and_discards(tmp_path):
    item = FakeItem(attachments=ATTS)
    plan = make_plan(tmp_path)
    removed = ClassicOutlook(FakeApp(item)).build(plan, tmp_path / "x.msg", "msg", drop_template_attachments=True)
    assert removed == ["old.pdf", "other.png"]
    assert [a.FileName for a in item.Attachments.items] == ["logo.png"]
    assert item.To == "j@x.com" and item.CC == "a@us.com; b@us.com" and item.BCC == ""
    assert item.Subject == "Hello Jane" and item.HTMLBody == "<p>Hi Jane</p>"
    assert item.Attachments.added == [str(tmp_path / "a.pdf")]
    assert item.saved == [(str(tmp_path / "x.msg"), 9)]
    assert item.closed == [1]


def test_keep_template_attachments_deletes_nothing(tmp_path):
    item = FakeItem(attachments=ATTS)
    removed = ClassicOutlook(FakeApp(item)).build(make_plan(tmp_path), tmp_path / "x.oft", "oft", False)
    assert removed == [] and len(item.Attachments.items) == 3


def test_oft_uses_type_2(tmp_path):
    item = FakeItem()
    ClassicOutlook(FakeApp(item)).build(make_plan(tmp_path), tmp_path / "x.oft", "oft", False)
    assert item.saved[0][1] == 2


def test_close_called_even_when_save_fails(tmp_path):
    item = FakeItem(save_error=RuntimeError("disk full"))
    with pytest.raises(RuntimeError, match="disk full"):
        ClassicOutlook(FakeApp(item)).build(make_plan(tmp_path), tmp_path / "x.oft", "oft", False)
    assert item.closed == [1]


def test_hidden_flag_counts_as_inline(tmp_path):
    item = FakeItem(attachments=[dict(name="sig.png", hidden=True), dict(name="broken.pdf", broken=True)])
    removed = ClassicOutlook(FakeApp(item)).build(make_plan(tmp_path), tmp_path / "x.oft", "oft", True)
    assert removed == ["broken.pdf"]


def test_read_template_excludes_inline_images(tmp_path):
    item = FakeItem(attachments=ATTS, to="x@y.com", bcc="")
    info = ClassicOutlook(FakeApp(item)).read_template(tmp_path / "t.oft")
    assert info.path == tmp_path / "t.oft"
    assert info.attachment_names == ["old.pdf", "other.png"]
    assert info.is_html and info.subject == "S" and info.html == item.HTMLBody
    assert info.to == ["x@y.com"] and info.cc == ["team@us.com", "b@us.com"] and info.bcc == []
    assert item.closed == [1] and item.saved == []


def test_read_template_reports_non_html(tmp_path):
    info = ClassicOutlook(FakeApp(FakeItem(body_format=3))).read_template(tmp_path / "t.oft")
    assert not info.is_html


def test_falls_back_to_open_shared_item(tmp_path):
    item = FakeItem()
    app = FakeApp(item, create_error=RuntimeError("not a template"))
    info = ClassicOutlook(app).read_template(tmp_path / "t.msg")
    assert app.shared == [str(tmp_path / "t.msg")] and info.subject == "S"


def test_dispatch_failure_is_outlook_not_available(monkeypatch):
    client = types.ModuleType("win32com.client")

    def dispatch(name):
        raise OSError("Server execution failed")

    client.Dispatch = dispatch
    pkg = types.ModuleType("win32com")
    pkg.client = client
    monkeypatch.setitem(sys.modules, "win32com", pkg)
    monkeypatch.setitem(sys.modules, "win32com.client", client)
    with pytest.raises(OutlookNotAvailable, match="Classic Outlook"):
        ClassicOutlook()


def test_missing_pywin32_is_outlook_not_available(monkeypatch):
    monkeypatch.setitem(sys.modules, "win32com", None)
    monkeypatch.setitem(sys.modules, "win32com.client", None)
    with pytest.raises(OutlookNotAvailable, match="pywin32"):
        ClassicOutlook()
