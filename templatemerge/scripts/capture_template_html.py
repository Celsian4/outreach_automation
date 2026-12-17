"""Save the HTML body of an Outlook template so the merge tests can run on it.

Usage (Windows, classic Outlook):

    python scripts\\capture_template_html.py "C:\\path\\Standard.oft"

Writes tests\\fixtures\\outlook_real.html. The template should contain the
fields {FirstName} and {Company}, an [Intro] ... [/Intro] section on its own
lines, and an inline [Why]...[/Why] section, like the sample in
tests\\fixtures\\outlook_sample.html.
"""

import sys
from pathlib import Path

from templatemerge.outlook import ClassicOutlook


def main() -> None:
    if len(sys.argv) != 2:
        sys.exit(__doc__)
    info = ClassicOutlook().read_template(Path(sys.argv[1]).resolve())
    out = Path(__file__).resolve().parent.parent / "tests" / "fixtures" / "outlook_real.html"
    out.write_text(info.html, encoding="utf-8")
    print(f"Saved {len(info.html):,} characters to {out}")


if __name__ == "__main__":
    main()
