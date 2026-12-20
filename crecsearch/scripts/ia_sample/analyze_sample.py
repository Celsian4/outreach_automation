"""Phase-0 analysis of Internet Archive debate scans (stdlib only).

For each item in ia-sample/raw: parse chOCR/hOCR word boxes, detect column gutters per page,
rebuild text column by column, and report: pages, words, columns, share of lines that cross a
gutter in Tesseract's own segmentation, page-number coverage/sequence, and dictionary-ish word rate.
Writes ia-sample/out/<id>/page_<leaf>.txt (rebuilt) and ia-sample/out/report.json.
"""
import gzip, html, json, os, re, sys
from collections import Counter

BBOX = re.compile(r"bbox (\d+) (\d+) (\d+) (\d+)")
TAG = re.compile(r"<(/?)(\w+)([^>]*)>|([^<]+)")
CLS = re.compile(r"class=['\"]([^'\"]+)['\"]")
TITLE = re.compile(r"title=['\"]([^'\"]+)['\"]")

def parse_hocr(text):
    """Return list of pages: {'bbox':..., 'lines':[{'bbox':..., 'words':[(x0,y0,x1,y1,txt)]}]}."""
    pages, stack = [], []
    cur_page = cur_line = cur_word = None
    for m in TAG.finditer(text):
        close, name, attrs, data = m.groups()
        if data is not None:
            if cur_word is not None:
                cur_word[4].append(html.unescape(data))
            continue
        if close:
            if not stack:
                continue
            kind = stack.pop()
            if kind == "ocrx_word" and cur_word is not None:
                w = "".join(cur_word[4]).strip()
                if w and cur_line is not None:
                    cur_line["words"].append((*cur_word[:4], w))
                cur_word = None
            elif kind == "ocr_line":
                cur_line = None
            continue
        if attrs.rstrip().endswith("/"):
            continue
        c = CLS.search(attrs or "")
        cls = c.group(1) if c else ""
        t = TITLE.search(attrs or "")
        b = BBOX.search(t.group(1)) if t else None
        bb = tuple(map(int, b.groups())) if b else None
        if cls == "ocr_page":
            cur_page = {"bbox": bb, "lines": []}
            pages.append(cur_page)
        elif cls in ("ocr_line", "ocr_caption", "ocr_textfloat", "ocr_header") and cur_page is not None:
            cur_line = {"bbox": bb, "words": []}
            cur_page["lines"].append(cur_line)
            cls = "ocr_line"
        elif cls == "ocrx_word" and bb:
            cur_word = [*bb, []]
        stack.append(cls if cls in ("ocrx_word", "ocr_line") else name)
    return pages

def gutters(words, width, height):
    """Find vertical gutters: x-bands where almost no word box intersects, within the text area."""
    if len(words) < 50:
        return []
    xs0 = min(w[0] for w in words); xs1 = max(w[2] for w in words)
    span = xs1 - xs0
    if span <= 0:
        return []
    bins = 400
    cov = [0] * bins
    for x0, y0, x1, y1, _ in words:
        a = int((x0 - xs0) / span * (bins - 1)); b = int((x1 - xs0) / span * (bins - 1))
        for i in range(a, b + 1):
            cov[i] += 1
    peak = sorted(cov)[int(bins * 0.8)] or 1
    low = [c <= peak * 0.04 for c in cov]
    out, i = [], 0
    while i < bins:
        if low[i]:
            j = i
            while j < bins and low[j]:
                j += 1
            mid = (i + j) / 2
            if 0.12 * bins < mid < 0.88 * bins and j - i >= max(3, int(0.012 * bins)):
                out.append(xs0 + mid / (bins - 1) * span)
            i = j
        else:
            i += 1
    return out

def rebuild(page):
    words = [w for ln in page["lines"] for w in ln["words"]]
    if not words:
        return "", 0, 0, 0
    W = page["bbox"][2] if page["bbox"] else max(w[2] for w in words)
    H = page["bbox"][3] if page["bbox"] else max(w[3] for w in words)
    gs = gutters(words, W, H)
    crossing = sum(1 for ln in page["lines"] if ln["words"] and any(
        min(w[0] for w in ln["words"]) < g < max(w[2] for w in ln["words"]) for g in gs))
    nlines = sum(1 for ln in page["lines"] if ln["words"])
    # Build lines per column: split each Tesseract line at gutters, a piece goes to its column.
    edges = [-1e9] + gs + [1e9]
    pieces = []  # (col, y, x0, text) ; full-width pieces (a single word spanning a gutter) get col=-1
    for ln in page["lines"]:
        ws = sorted(ln["words"], key=lambda w: w[0])
        groups = {}
        for w in ws:
            cx = (w[0] + w[2]) / 2
            col = next(k for k in range(len(edges) - 1) if edges[k] <= cx < edges[k + 1])
            if any(w[0] < g < w[2] for g in gs):
                col = -1
            groups.setdefault(col, []).append(w)
        for col, g in groups.items():
            y = sum((w[1] + w[3]) / 2 for w in g) / len(g)
            pieces.append((col, y, g[0][0], " ".join(w[4] for w in g)))
    # Full-width rows split the page into bands; within a band read col 0, then 1, ...
    fw = sorted(p[1] for p in pieces if p[0] == -1)
    def band(y):
        return sum(1 for f in fw if f < y)
    out = []
    def key(p):
        col, y = p[0], p[1]
        if col == -1:
            return (sum(1 for f in fw if f < y) + 1, -1, y, p[2])
        return (sum(1 for f in fw if f < y), col, y, p[2])
    order = sorted(pieces, key=key)
    for p in order:
        out.append(p[3])
    return "\n".join(out), len(gs) + 1, crossing, nlines

WORD = re.compile(r"[A-Za-z]+")
def wordish(text, vocab):
    toks = [t.lower() for t in WORD.findall(text)]
    if not toks:
        return 0.0, 0
    return sum(1 for t in toks if t in vocab) / len(toks), len(toks)

def main(root):
    raw = os.path.join(root, "raw"); outdir = os.path.join(root, "out")
    vocab = set()
    for p in ("/usr/share/dict/words", "/usr/share/dict/web2"):
        if os.path.exists(p):
            vocab |= {l.strip().lower() for l in open(p, errors="ignore")}
    report = []
    for ident in sorted(os.listdir(raw)):
        d = os.path.join(raw, ident)
        meta = json.load(open(os.path.join(d, "meta.json")))
        hp = os.path.join(d, "chocr.html.gz")
        if not os.path.exists(hp):
            report.append({"id": ident, "error": "no chocr"}); continue
        with gzip.open(hp, "rt", errors="ignore") as f:
            pages = parse_hocr(f.read())
        pn = {}
        pnp = os.path.join(d, "page_numbers.json")
        if os.path.exists(pnp):
            for p in json.load(open(pnp)).get("pages", []):
                pn[p["leafNum"]] = p.get("pageNumber") or ""
        od = os.path.join(outdir, ident); os.makedirs(od, exist_ok=True)
        cols = Counter(); cross = lines = words = 0; rates = []
        for leaf, pg in enumerate(pages):
            txt, nc, cr, nl = rebuild(pg)
            cols[nc] += 1; cross += cr; lines += nl
            r, n = wordish(txt, vocab); words += n
            if n > 100: rates.append(r)
            with open(os.path.join(od, f"page_{leaf:04d}.txt"), "w") as f:
                f.write(f"# leaf {leaf} printed page {pn.get(leaf, '?')} columns {nc}\n{txt}\n")
        nums = [pn.get(i, "") for i in range(len(pages))]
        ints = [int(x) for x in nums if x.isdigit()]
        steps = sum(1 for a, b in zip(ints, ints[1:]) if b == a + 1)
        report.append({"id": ident, "source": meta["source"], "year": meta.get("year"), "pages": len(pages),
                       "words": words, "columns": dict(cols), "lines_crossing_gutter_pct": round(100 * cross / max(lines, 1), 1),
                       "dict_word_rate": round(sum(rates) / len(rates), 3) if rates else None,
                       "page_numbers_found_pct": round(100 * len(ints) / max(len(pages), 1), 1),
                       "page_steps_plus1_pct": round(100 * steps / max(len(ints) - 1, 1), 1),
                       "first_last_page": [ints[0], ints[-1]] if ints else None})
        print(json.dumps(report[-1]), flush=True)
    json.dump(report, open(os.path.join(outdir, "report.json"), "w"), indent=1)

if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else os.path.dirname(os.path.abspath(__file__)))
