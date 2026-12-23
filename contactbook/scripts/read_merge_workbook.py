"""Check that templatemerge accepts the merge workbook the VBA tests exported."""
import sys
from pathlib import Path

from templatemerge.workbook import read_workbook

batch = read_workbook(Path(sys.argv[1]))
assert len(batch.rows) == 1, batch.rows
text = repr(batch.rows[0])
for expected in ("ann@example.org", "bo@example.org; cy@example.org", "Example Rights League", "A10001"):
    assert expected in text, (expected, text)
print("templatemerge reads the exported workbook")
