import pytest

from templatemerge.references import file_references
from templatemerge.workbook import WorkbookError
from templatemerge.testing.helpers import make_wb


def test_file_references_lists_every_named_file(tmp_path):
    wb = make_wb(tmp_path, files=["a.pdf"], headers=("To", "Template", "Attachments"),
                 rows=[("x@y.com", "r.oft", "+b.pdf; c.pdf"), ("z@y.com", "", "(none)")])
    refs = file_references(wb)
    assert [(r.text, r.where, r.row) for r in refs] == [
        ("t.oft", "Template setting", None), ("a.pdf", "Attachments tab", None),
        ("r.oft", "Template column", 2), ("b.pdf", "Attachments column", 2), ("c.pdf", "Attachments column", 2)]


def test_file_references_raises_workbook_error_for_bad_workbook(tmp_path):
    wb = make_wb(tmp_path, skip_tabs=("Settings",))
    with pytest.raises(WorkbookError):
        file_references(wb)
