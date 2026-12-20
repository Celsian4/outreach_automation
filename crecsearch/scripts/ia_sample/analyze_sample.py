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

def _pct(vals, q):
    vals = sorted(vals)
    return vals[min(len(vals) - 1, max(0, int(len(vals) * q)))]

def find_margins(lines, left, right):
    """Pick 1, 2 or 3 equal columns by how many line starts fall near each expected left margin."""
    W = right - left
    starts = [l["x0"] for l in lines if l["n"] >= 3]
    if len(starts) < 10:
        return [left]
    best, best_cov = [left], -1.0
    for k in (1, 2, 3):
        margins = []
        for i in range(k):
            exp = left + i * W / k
            near = [x for x in starts if exp - 0.04 * W <= x <= exp + 0.08 * W]
            margins.append(_pct(near, 0.2) if near else exp)
        cov = sum(1 for x in starts if any(m - 0.02 * W <= x <= m + 0.06 * W for m in margins)) / len(starts)
        # each extra column must have real support and add coverage
        support = min(sum(1 for x in starts if m - 0.02 * W <= x <= m + 0.06 * W) for m in margins) / len(starts)
        if support >= 0.12 / k and cov > best_cov + 0.10:
            best, best_cov = margins, cov
    return best

def rebuild(page):
    """Rebuild reading order from word boxes: find column margins from where lines start, split lines that
    Tesseract ran across a gutter, keep true full-width lines (headings) whole, drop facing-page slivers."""
    raw = []
    for ln in page["lines"]:
        ws = sorted(ln["words"], key=lambda w: w[0])
        if ws:
            raw.append(ws)
    if not raw:
        return "", 0, 0, 0.0, []
    # Column rules print as "|" / "||" glyphs. Strip them from words, remembering where they stood:
    # a rule between two words is a split point even when the word gap is small.
    marked = []
    for ws in raw:
        out = []
        for w in ws:
            t = w[4]
            rule = "|" in t or "¦" in t
            t2 = t.strip("|¦ ")
            if not t2:
                if out:
                    out[-1] = out[-1][:5] + (True,)
                continue
            # gutter rules also OCR as ! ) ] } at a word's end ("author-!", "not)")
            tail = t.rstrip().endswith(("|", "¦")) or (len(t2) > 1 and t2[-1] in "!)]}" and "(" not in t2 and "[" not in t2)
            out.append((w[0], w[1], w[2], w[3], t2, tail))
            if rule and t.lstrip().startswith(("|", "¦")) and len(out) > 1:
                out[-2] = out[-2][:5] + (True,)
        if out:
            marked.append(out)
    raw = marked
    if not raw:
        return "", 0, 0, 0.0, []
    total = sum(len(ws) for ws in raw)
    info = [{"x0": ws[0][0], "x1": max(w[2] for w in ws), "n": len(ws)} for ws in raw]
    solid = [i for i in info if i["n"] >= 4] or info
    lo = _pct([i["x0"] for i in solid], 0.01); hi = _pct([i["x1"] for i in solid], 0.99)
    W0 = max(hi - lo, 1)
    def mode(vals, a, b):
        bw = max(W0 * 0.004, 1); c = {}
        for v in vals:
            if a <= v <= b:
                c[int(v // bw)] = c.get(int(v // bw), 0) + 1
        if not c:
            return None
        k = max(c, key=c.get)
        support = c[k] + c.get(k - 1, 0) + c.get(k + 1, 0)
        return k * bw if support >= 0.10 * len(vals) else None
    # justified text makes the true outer edges the most common line start / end; slivers are ragged
    left = mode([i["x0"] for i in solid], lo, lo + 0.10 * W0) or lo
    right = hi
    W = max(right - left, 1)
    def trim(lft):
        k, d = [], 0
        for ws in raw:
            inside = [w for w in ws if w[2] > lft - 0.004 * W and w[0] < right + 0.004 * W]
            d += len(ws) - len(inside)
            if inside:
                k.append(inside)
        return k, d
    kept, dropped = trim(left)
    if dropped > 0.10 * total:  # a real column, not a sliver: fall back to the plain outer edge
        left = lo; W = max(right - left, 1)
        kept, dropped = trim(left)
    if not kept:
        return "", 0, 0, 100.0, []
    info = [{"x0": ws[0][0], "x1": max(w[2] for w in ws), "n": len(ws)} for ws in kept]
    margins = find_margins(info, left, right)
    k = len(margins)
    bounds = margins[1:]  # x where column i+1 begins
    ytop = min(w[1] for ws in kept for w in ws); ybot = max(w[3] for ws in kept for w in ws)
    H = max(ybot - ytop, 1)
    pieces, fulls, head = [], 0, []
    for ws in kept:
        y = sum((w[1] + w[3]) / 2 for w in ws) / len(ws)
        text = " ".join(w[4] for w in ws)
        if y < ytop + 0.02 * H:  # running head: page number, date, title
            head += [w[4] for w in ws]
            pieces.append((-1, -1, y, text)); continue
        # split at each column boundary the line crosses, if there is a gutter-sized gap there
        groups, cur = [], [ws[0]]
        for a, b in zip(ws, ws[1:]):
            crossing = any(a[2] < m + 0.01 * W and b[0] > m - 0.015 * W and a[0] < m - 0.02 * W for m in bounds)
            ruled = a[5] and any(a[2] < m + 0.06 * W and b[0] > m - 0.06 * W for m in bounds)
            if (crossing and b[0] - a[2] > 0.012 * W) or ruled:
                groups.append(cur); cur = []
            cur.append(b)
        groups.append(cur)
        for g in groups:
            gx0 = g[0][0]; gx1 = max(w[2] for w in g)
            spans = sum(1 for m in bounds if gx0 < m - 0.03 * W and gx1 > m + 0.03 * W)
            gt = " ".join(w[4] for w in g)
            if spans:
                fulls += 1
                pieces.append(("F", None, y, gt))
            else:
                col = sum(1 for m in bounds if gx0 >= m - 0.03 * W)
                pieces.append(("C", col, y, gt))
    fy = sorted(p[2] for p in pieces if p[0] == "F")
    def band(y):
        return sum(1 for f in fy if f < y)
    order = []
    for kind, col, y, t in pieces:
        if kind == -1:
            order.append(((-1, 0, y), t))
        elif kind == "F":
            order.append(((band(y) + 1, -1, y), t))
        else:
            order.append(((band(y), col, y), t))
    order.sort(key=lambda o: o[0])
    head = [t for t in head if re.fullmatch(r"\d{1,4}", t.strip(".,"))]
    return "\n".join(t for _, t in order), k, fulls, round(100 * dropped / max(total, 1), 1), head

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
