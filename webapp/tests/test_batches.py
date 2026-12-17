import io
import os
import stat
import zipfile
from datetime import datetime, timedelta, timezone
from pathlib import Path

import pytest

from templatemerge.workbook import read_workbook
from templatemerge.testing.helpers import BASE_SETTINGS, make_wb
from webapp.batches import (
    BatchStore,
    NotFound,
    UploadRejected,
    UploadResolver,
    file_status,
    save_upload,
)

MB = 1024 * 1024
T0 = datetime(2026, 12, 3, 9, 0, 0, tzinfo=timezone.utc)


@pytest.fixture
def store(tmp_path):
    return BatchStore(tmp_path / "batches")


@pytest.fixture
def batch(store):
    return store.get("alice", store.create("alice"))


def put(batch, rel, data=b"x"):
    path = batch / "files" / rel
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(data)
    return path


def upload(batch, name, data, *, max_file=50 * MB, max_batch=200 * MB):
    return save_upload(batch, name, io.BytesIO(data), max_file=max_file, max_batch=max_batch)


def zip_bytes(entries):
    """entries: list of (name, data) or ZipInfo/data pairs."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, data in entries:
            zf.writestr(name, data)
    return buf.getvalue()


def all_files(root):
    return sorted(p.relative_to(root).as_posix() for p in Path(root).rglob("*") if p.is_file())


# --- path matching ------------------------------------------------------------

def test_windows_absolute_path_matches_by_name_ignoring_case(batch):
    target = put(batch, "brochure.pdf")
    resolve = UploadResolver(batch / "files")
    assert resolve(batch, "C:\\Users\\c\\BROCHURE.pdf") == target
    assert resolve(batch, "\\\\server\\share\\Brochure.PDF") == target
    assert resolve(batch, "/Users/c/brochure.pdf") == target
    assert resolve.ambiguous == {}


def test_relative_path_wins_over_name(batch):
    put(batch, "x/a.oft")
    target = put(batch, "Templates/a.oft")
    resolve = UploadResolver(batch / "files")
    assert resolve(batch, "Templates\\a.oft") == target
    assert resolve(batch, "templates/A.oft") == target
    # The longest matching tail wins for absolute paths too.
    assert resolve(batch, "C:\\Work\\Templates\\a.oft") == target


def test_top_level_file_wins_for_a_bare_name(batch):
    put(batch, "x/a.oft")
    target = put(batch, "a.oft")
    assert UploadResolver(batch / "files")(batch, "a.oft") == target


def test_same_name_in_two_folders_is_ambiguous(batch):
    put(batch, "x/a.oft")
    put(batch, "y/a.oft")
    resolve = UploadResolver(batch / "files")
    got = resolve(batch, "a.oft")
    assert got == batch / "files" / "a.oft"
    assert not got.exists()
    assert resolve.ambiguous == {"a.oft": ["x/a.oft", "y/a.oft"]}


def test_ambiguous_result_never_points_at_an_existing_other_file(batch):
    put(batch, "a.oft", b"top")
    put(batch, "p/T/a.oft")
    put(batch, "q/T/a.oft")
    resolve = UploadResolver(batch / "files")
    got = resolve(batch, "C:\\T\\a.oft")
    assert not got.exists()
    assert resolve.ambiguous == {"C:\\T\\a.oft": ["p/T/a.oft", "q/T/a.oft"]}


def test_missing_file_returns_nonexistent_path_under_files(batch):
    put(batch, "other.pdf")
    resolve = UploadResolver(batch / "files")
    got = resolve(batch, "C:\\Users\\c\\gone.pdf")
    assert got == batch / "files" / "gone.pdf"
    assert not got.exists()
    assert resolve.ambiguous == {}


def test_already_resolved_upload_path_is_returned_unchanged(batch):
    target = put(batch, "x/a.pdf")
    put(batch, "y/a.pdf")
    resolve = UploadResolver(batch / "files")
    assert resolve(batch, str(target)) == target
    missing = batch / "files" / "gone.pdf"
    assert resolve(batch, str(missing)) == missing
    assert resolve.ambiguous == {}


def test_parent_parts_never_escape_files(batch):
    secret = batch / "batch.json"
    assert secret.exists()
    resolve = UploadResolver(batch / "files")
    got = resolve(batch, str(batch / "files" / ".." / "batch.json"))
    assert got.resolve().is_relative_to((batch / "files").resolve())
    got = resolve(batch, "..\\batch.json")
    assert got.resolve().is_relative_to((batch / "files").resolve())


def test_resolver_works_with_the_engine(batch, tmp_path):
    put(batch, "t.oft")
    tab = put(batch, "docs/a.pdf")
    wb = make_wb(tmp_path, settings={**BASE_SETTINGS, "Template": "C:\\x\\t.oft"}, files=["C:\\y\\A.pdf"],
                 headers=("To", "Attachments"), rows=[("x@y.com", "")])
    resolve = UploadResolver(batch / "files")
    b = read_workbook(wb, resolve)
    assert b.settings.template == batch / "files" / "t.oft"
    assert b.attachments == [tab]
    # rowplan re-resolves str(path) of the Attachments-tab files
    assert b.resolve(wb.parent, str(b.attachments[0])) == tab


def test_file_status(batch, tmp_path):
    put(batch, "t.oft")
    put(batch, "x/a.pdf")
    put(batch, "y/a.pdf")
    wb = make_wb(tmp_path, files=["a.pdf"], headers=("To", "Attachments"),
                 rows=[("x@y.com", "C:\\gone.pdf")])
    got = [(ref.text, ref.where, status) for ref, status in file_status(batch, wb)]
    assert got == [("t.oft", "Template setting", "found"),
                   ("a.pdf", "Attachments tab", "ambiguous"),
                   ("C:\\gone.pdf", "Attachments column", "missing")]


# --- uploads ------------------------------------------------------------------

def test_plain_upload_saved_and_directory_parts_stripped(batch):
    assert upload(batch, "C:\\fakepath\\docs\\a.pdf", b"hello") == ["a.pdf"]
    assert upload(batch, "../../b.pdf", b"b") == ["b.pdf"]
    assert (batch / "files" / "a.pdf").read_bytes() == b"hello"
    assert all_files(batch / "files") == ["a.pdf", "b.pdf"]


@pytest.mark.parametrize("name", ["", ".", "..", "dir/", "a\0b.pdf", "C:\\", "   "])
def test_bad_plain_names_rejected(batch, name):
    with pytest.raises(UploadRejected):
        upload(batch, name, b"x")
    assert all_files(batch / "files") == []


def test_plain_upload_over_file_limit_rejected_and_partial_deleted(batch):
    with pytest.raises(UploadRejected) as exc:
        upload(batch, "big.pdf", b"x" * 1001, max_file=1000)
    assert "big.pdf" in exc.value.message
    assert all_files(batch) == ["batch.json"]


def test_plain_upload_over_batch_limit_rejected(batch):
    upload(batch, "a.pdf", b"x" * 600, max_batch=1000)
    with pytest.raises(UploadRejected):
        upload(batch, "b.pdf", b"x" * 600, max_batch=1000)
    assert all_files(batch / "files") == ["a.pdf"]
    # replacing a file only counts the new size
    upload(batch, "a.pdf", b"y" * 900, max_batch=1000)
    assert (batch / "files" / "a.pdf").read_bytes() == b"y" * 900


def test_same_name_upload_replaces(batch):
    upload(batch, "a.pdf", b"one")
    upload(batch, "A.PDF", b"two")
    assert all_files(batch / "files") == ["A.PDF"]
    assert (batch / "files" / "A.PDF").read_bytes() == b"two"


def test_unicode_file_names_kept(batch):
    name = "Präsentation 日本.pdf"
    assert upload(batch, name, b"x") == [name]
    assert upload(batch, "z.zip", zip_bytes([("Ordner/Präsentation 日本 2.pdf", b"y")])) == [
        "Ordner/Präsentation 日本 2.pdf"]
    assert (batch / "files" / name).exists()
    assert (batch / "files" / "Ordner" / "Präsentation 日本 2.pdf").exists()
    assert UploadResolver(batch / "files")(batch, "C:\\x\\präsentation 日本.PDF") == batch / "files" / name


def test_zip_extracted_keeping_folders(batch):
    data = zip_bytes([("Templates/", b""), ("Templates/a.oft", b"a"), ("docs/b.pdf", b"b"),
                      ("__MACOSX/docs/._b.pdf", b"junk"), ("c.txt", b"c")])
    assert upload(batch, "Batch.ZIP", data) == ["Templates/a.oft", "docs/b.pdf", "c.txt"]
    assert all_files(batch / "files") == ["Templates/a.oft", "c.txt", "docs/b.pdf"]


def test_zip_folders_merge_case_insensitively_with_existing(batch):
    upload(batch, "one.zip", zip_bytes([("Templates/a.oft", b"a")]))
    assert upload(batch, "two.zip", zip_bytes([("templates/A.OFT", b"new"), ("templates/b.oft", b"b")])) == [
        "Templates/A.OFT", "Templates/b.oft"]
    assert all_files(batch / "files") == ["Templates/A.OFT", "Templates/b.oft"]


def _symlink_zip():
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as zf:
        zf.writestr("ok.txt", b"ok")
        info = zipfile.ZipInfo("link")
        info.external_attr = (stat.S_IFLNK | 0o777) << 16
        zf.writestr(info, "/etc/passwd")
    return buf.getvalue()


@pytest.mark.parametrize("entries", [
    [("ok.txt", b"ok"), ("../x", b"x")],
    [("ok.txt", b"ok"), ("a/../../x", b"x")],
    [("/etc/x", b"x")],
    [("C:\\x", b"x")],
    [("C:x", b"x")],
    [("\\\\server\\share\\x", b"x")],
    [("a\\..\\..\\x", b"x")],
    [("ok.txt", b"1"), ("OK.TXT", b"2")],
    [("a", b"1"), ("a/b", b"2")],
])
def test_zip_slip_and_absolute_entries_rejected(batch, entries):
    with pytest.raises(UploadRejected):
        upload(batch, "evil.zip", zip_bytes(entries))
    assert all_files(batch) == ["batch.json"]
    assert not (batch.parent / "x").exists()


def test_zip_symlink_entry_rejected(batch):
    with pytest.raises(UploadRejected):
        upload(batch, "evil.zip", _symlink_zip())
    assert all_files(batch) == ["batch.json"]
    assert not any(p.is_symlink() for p in batch.rglob("*"))


def test_zip_bigger_than_batch_limit_rejected(batch):
    data = zip_bytes([("a.bin", b"\0" * 600), ("b.bin", b"\0" * 600)])
    assert len(data) < 1000  # compresses small; uncompressed sizes are what count
    with pytest.raises(UploadRejected):
        upload(batch, "bomb.zip", data, max_batch=1000)
    assert all_files(batch) == ["batch.json"]


def test_zip_entry_bigger_than_file_limit_rejected(batch):
    with pytest.raises(UploadRejected):
        upload(batch, "z.zip", zip_bytes([("a.bin", b"\0" * 600)]), max_file=500)
    assert all_files(batch) == ["batch.json"]


def test_zip_with_lying_sizes_caps_bytes_written(batch):
    data = bytearray(zip_bytes([("a.bin", b"\0" * 5000)]))
    # Shrink the declared uncompressed size in the central directory (and local header).
    with zipfile.ZipFile(io.BytesIO(bytes(data))) as zf:
        info = zf.infolist()[0]
    real = (5000).to_bytes(4, "little")
    fake = (10).to_bytes(4, "little")
    assert data.count(real) == 2
    data = bytearray(bytes(data).replace(real, fake))
    with pytest.raises(UploadRejected):
        upload(batch, "z.zip", bytes(data), max_file=100)
    assert info.file_size == 5000
    assert all_files(batch) == ["batch.json"]


def test_bad_zip_rejected(batch):
    with pytest.raises(UploadRejected):
        upload(batch, "x.zip", b"not a zip")
    assert all_files(batch) == ["batch.json"]


# --- store ----------------------------------------------------------------------

def test_create_get_list_delete(store):
    a = store.create("alice", now=T0)
    b = store.create("alice", now=T0 + timedelta(minutes=1))
    assert len(a) >= 22 and a != b
    path = store.get("alice", a)
    assert path == store.root / a and (path / "files").is_dir()
    infos = store.list("alice")
    assert [i.id for i in infos] == [b, a]
    assert infos[1].created == T0.timestamp() and infos[1].last_used == T0.timestamp()
    assert store.list("bob") == []
    store.delete("alice", a)
    assert not path.exists()
    with pytest.raises(NotFound):
        store.get("alice", a)


def test_other_owner_gets_not_found(store):
    bid = store.create("alice")
    for call in (lambda: store.get("bob", bid), lambda: store.delete("bob", bid),
                 lambda: store.touch("bob", bid)):
        with pytest.raises(NotFound):
            call()
    assert store.get("alice", bid).exists()
    for bad in ("nope", "..", "../batches", "", bid + "/files", "a" * 22):
        with pytest.raises(NotFound):
            store.get("alice", bad)


def test_touch_updates_last_used(store):
    bid = store.create("alice", now=T0)
    store.touch("alice", bid, now=T0 + timedelta(hours=5))
    (info,) = store.list("alice")
    assert info.created == T0.timestamp()
    assert info.last_used == (T0 + timedelta(hours=5)).timestamp()


def test_cleanup_deletes_batches_idle_past_setting(store):
    store.create("alice", now=T0)  # idle since T0
    used = store.create("alice", now=T0)
    store.touch("alice", used, now=T0 + timedelta(hours=20))
    fresh = store.create("bob", now=T0 + timedelta(hours=23))
    stray = store.root / ("h" * 22)  # id-shaped folder whose create never finished
    stray.mkdir()
    os.utime(stray, (T0.timestamp(), T0.timestamp()))
    other = store.root / "not-a-batch"
    other.mkdir()
    os.utime(other, (T0.timestamp(), T0.timestamp()))
    assert store.cleanup(T0 + timedelta(hours=25), 24) == 2
    assert {i.id for i in store.list("alice")} == {used}
    assert [i.id for i in store.list("bob")] == [fresh]
    assert not stray.exists()
    assert other.exists()  # only id-shaped folders are batches
    assert store.cleanup((T0 + timedelta(hours=25)).timestamp(), 24) == 0


# --- review fixes -------------------------------------------------------------------

def test_ambiguous_fallback_cannot_be_an_uploaded_folder(batch):
    put(batch, "a.oft", b"top")
    put(batch, "p/T/a.oft")
    put(batch, "q/T/a.oft")
    put(batch, "(ambiguous)/a.oft", b"decoy")
    resolve = UploadResolver(batch / "files")
    got = resolve(batch, "C:\\T\\a.oft")
    assert not got.exists()
    assert "C:\\T\\a.oft" in resolve.ambiguous


def test_nameless_text_never_resolves_to_an_upload(batch):
    put(batch, "(no file name)", b"decoy")
    assert not UploadResolver(batch / "files")(batch, "").exists()
    assert not UploadResolver(batch / "files")(batch, "C:\\").exists()


def test_zip_paths_too_long_or_deep_rejected(batch):
    deep = "/".join(["d"] * 60) + "/a.txt"
    long = "/".join(["x" * 200] * 6) + "/a.txt"
    for entry in (deep, long):
        with pytest.raises(UploadRejected):
            upload(batch, "z.zip", zip_bytes([("ok.txt", b"ok"), (entry, b"x")]))
        assert all_files(batch) == ["batch.json"]
        assert [p.name for p in (batch / "files").iterdir()] == []


def test_os_error_while_installing_rolls_back(batch, monkeypatch):
    upload(batch, "keep.txt", b"old")
    real = os.replace
    calls = []

    def flaky(src, dst):
        calls.append(dst)
        if len(calls) == 2:
            raise OSError(36, "File name too long")
        return real(src, dst)

    monkeypatch.setattr(os, "replace", flaky)
    with pytest.raises(UploadRejected):
        upload(batch, "z.zip", zip_bytes([("new/a.txt", b"a"), ("new/b.txt", b"b")]))
    monkeypatch.setattr(os, "replace", real)
    assert all_files(batch / "files") == ["keep.txt"]
    assert sorted(p.name for p in (batch / "files").iterdir()) == ["keep.txt"]


def test_os_error_while_planning_becomes_rejection(batch, monkeypatch):
    monkeypatch.setattr(Path, "iterdir", lambda self: (_ for _ in ()).throw(OSError(36, "too long")))
    with pytest.raises(UploadRejected):
        upload(batch, "z.zip", zip_bytes([("a.txt", b"a")]))


def test_zip_entry_count_capped(batch):
    entries = [(f"e{i}.txt", b"") for i in range(11)]
    with pytest.raises(UploadRejected):
        save_upload(batch, "z.zip", io.BytesIO(zip_bytes(entries)), max_file=MB, max_batch=MB,
                    max_entries=10)
    assert all_files(batch) == ["batch.json"]
    assert len(save_upload(batch, "z.zip", io.BytesIO(zip_bytes(entries[:10])), max_file=MB,
                           max_batch=MB, max_entries=10)) == 10


def test_font_saved_per_batch_and_owner_checked(store):
    batch_id = store.create("alice")
    assert store.font("alice", batch_id) == ""
    store.set_font("alice", batch_id, "Times New Roman")
    assert store.font("alice", batch_id) == "Times New Roman"
    with pytest.raises(NotFound):
        store.set_font("bob", batch_id, "Arial")
    assert store.font("alice", batch_id) == "Times New Roman"
