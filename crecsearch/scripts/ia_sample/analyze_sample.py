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
                cur_word[4].append(re.sub(r"\s+", "", html.unescape(data)))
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
    """Order Tesseract's own lines by column: cluster line centres, drop edge slivers of the facing page,
    treat lines much wider than a column as full-width rows that split the page into bands."""
    lines = []
    for ln in page["lines"]:
        ws = ln["words"]
        if not ws:
            continue
        x0 = min(w[0] for w in ws); x1 = max(w[2] for w in ws)
        y0 = min(w[1] for w in ws); y1 = max(w[3] for w in ws)
        lines.append({"x0": x0, "x1": x1, "y": (y0 + y1) / 2, "y0": y0, "n": len(ws),
                      "text": " ".join(w[4] for w in sorted(ws, key=lambda w: w[0]))})
    if not lines:
        return "", 0, 0, 0, []
    widths = sorted(l["x1"] - l["x0"] for l in lines if l["n"] >= 4) or [1]
    colw = widths[int(len(widths) * 0.75)]  # typical full column line width
    solid = [l for l in lines if l["n"] >= 4] or lines
    left = sorted(l["x0"] for l in solid)[int(len(solid) * 0.03)]
    right = sorted(l["x1"] for l in solid)[int(len(solid) * 0.97) - 1 if len(solid) > 1 else 0]
    outside = [l for l in lines if l["x1"] < left + 0.05 * colw or l["x0"] > right - 0.05 * colw]
    sliver_words = sum(l["n"] for l in outside)
    lines = [l for l in lines if l not in outside]
    if not lines:
        return "", 0, 0, 100.0, []
    full = [l for l in lines if l["x1"] - l["x0"] > 1.4 * colw]
    body = [l for l in lines if l["x1"] - l["x0"] <= 1.4 * colw]
    # cluster by left edge: a new column starts where sorted left edges jump by > 0.5 column width
    body.sort(key=lambda l: l["x0"])
    clusters, cur = [], []
    for l in body:
        if cur and l["x0"] - cur[-1]["x0"] > 0.5 * colw:
            clusters.append(cur); cur = []
        cur.append(l)
    if cur:
        clusters.append(cur)
    total = sum(l["n"] for l in lines)
    keep, dropped = [], sliver_words
    for i, c in enumerate(clusters):
        words = sum(l["n"] for l in c)
        edge = i == 0 or i == len(clusters) - 1
        if edge and words < 0.08 * total and len(clusters) > 1:
            dropped += words  # sliver of the facing page or margin noise
            continue
        if words < 0.02 * total:
            # stray fragments: merge into nearest kept column rather than make a column
            pass
        keep.append(c)
    # merge tiny clusters into neighbour by x
    main = [c for c in keep if sum(l["n"] for l in c) >= 0.02 * total] or keep
    for c in keep:
        if c in main:
            continue
        cx = sum(l["x0"] for l in c) / len(c)
        tgt = min(main, key=lambda m: abs(sum(l["x0"] for l in m) / len(m) - cx))
        tgt.extend(c)
    main.sort(key=lambda c: sum(l["x0"] for l in c) / len(c))
    fy = sorted(l["y"] for l in full)
    def band(y):
        return sum(1 for f in fy if f < y)
    pieces = []
    for ci, c in enumerate(main):
        for l in c:
            pieces.append((band(l["y"]), ci, l["y"], l["text"]))
    for l in full:
        pieces.append((band(l["y"]) + 1, -1, l["y"], l["text"]))
    pieces.sort()
    # header numbers: digit tokens in the top 7% of the text area
    ytop = min(l["y0"] for l in lines); ybot = max(l["y"] for l in lines)
    head = [t for l in lines if l["y"] < ytop + 0.07 * (ybot - ytop) for t in l["text"].split() if re.fullmatch(r"\d{1,4}", t.strip(".,"))]
    return "\n".join(p[3] for p in pieces), len(main), len(full), round(100 * dropped / max(total, 1), 1), head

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
        cols = Counter(); fulls = 0; sliver = []; words = 0; rates = []; heads = Counter()
        for leaf, pg in enumerate(pages):
            txt, nc, nf, dr, head = rebuild(pg)
            cols[nc] += 1; fulls += nf; sliver.append(dr); heads[min(len(head), 2)] += 1
            r, n = wordish(txt, vocab); words += n
            if n > 100: rates.append(r)
            with open(os.path.join(od, f"page_{leaf:04d}.txt"), "w") as f:
                f.write(f"# leaf {leaf} printed page {pn.get(leaf, '?')} columns {nc} header numbers {head} sliver% {dr}\n{txt}\n")
        nums = [pn.get(i, "") for i in range(len(pages))]
        ints = [int(x) for x in nums if x.isdigit()]
        steps = sum(1 for a, b in zip(ints, ints[1:]) if b == a + 1)
        report.append({"id": ident, "source": meta["source"], "year": meta.get("year"), "pages": len(pages),
                       "words": words, "columns": dict(cols), "full_width_lines": fulls, "pages_with_sliver": sum(1 for d in sliver if d > 0),
                       "header_numbers_0_1_2plus": [heads[0], heads[1], heads[2]],
                       "dict_word_rate": round(sum(rates) / len(rates), 3) if rates else None,
                       "page_numbers_found_pct": round(100 * len(ints) / max(len(pages), 1), 1),
                       "page_steps_plus1_pct": round(100 * steps / max(len(ints) - 1, 1), 1),
                       "first_last_page": [ints[0], ints[-1]] if ints else None})
        print(json.dumps(report[-1]), flush=True)
    json.dump(report, open(os.path.join(outdir, "report.json"), "w"), indent=1)

if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else os.path.dirname(os.path.abspath(__file__)))
