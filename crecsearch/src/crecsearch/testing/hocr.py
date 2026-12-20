"""Build chOCR documents (Internet Archive's character-level hOCR) for tests."""
from __future__ import annotations

from html import escape

from crecsearch.columns import Page


def chocr(pages: list[Page]) -> str:
    out = ['<html><body>']
    for p in pages:
        bb = p.bbox or (0, 0, 2000, 3000)
        out.append(f'<div class="ocr_page" title="bbox {bb[0]} {bb[1]} {bb[2]} {bb[3]}">')
        for line in p.lines:
            x0 = min(w.x0 for w in line); y0 = min(w.y0 for w in line)
            x1 = max(w.x1 for w in line); y1 = max(w.y1 for w in line)
            out.append(f' <span class="ocr_line" title="bbox {x0} {y0} {x1} {y1}">')
            for w in line:
                chars = "\n   ".join(f'<span class="ocrx_cinfo">{escape(c)}</span>' for c in w.text)
                out.append(f'  <span class="ocrx_word" title="bbox {w.x0} {w.y0} {w.x1} {w.y1}">\n   {chars}\n  </span>')
            out.append(' </span>')
        out.append('</div>')
    out.append('</body></html>')
    return "\n".join(out)
