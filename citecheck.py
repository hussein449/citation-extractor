#!/usr/bin/env python3
"""
citecheck - citation evidence checker (single file).

Upload your paper and its reference files. For every citation in the paper this
works out which reference it points to, finds the supporting passage inside that
reference, and saves two screenshots: the matched text (highlighted) and the top
of that page.

    python citecheck.py                 start the web interface (default)
    python citecheck.py paper --paper mypaper.docx --refs refs/ --outdir results
    python citecheck.py run --manifest manifest.csv --outdir results
    python citecheck.py candidates --manifest manifest.csv --out candidates.json
    python citecheck.py render --manifest manifest.csv --decisions candidates.json

Needs: pdfplumber, Pillow  (pip install pdfplumber pillow python-docx)
       poppler (pdftoppm), and optionally tesseract (scanned PDFs)
       and LibreOffice (.docx sources).
"""

import argparse
import concurrent.futures as cf
import csv
import difflib
import hashlib
import html
import io
import json
import math
import os
import re
import shutil
import socketserver
import subprocess
import sys
import tempfile
import threading
import time
import traceback
import uuid
import zipfile
from collections import Counter
from http.server import BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs, unquote

import pdfplumber
from PIL import Image, ImageDraw

BANNER = "=" * 70

# ============================================================================
# PART 1 - ENGINE: text extraction, OCR, matching, screenshots
# ============================================================================

CONVERTIBLE = {".docx", ".doc", ".txt", ".rtf", ".odt", ".html", ".htm", ".pptx", ".md"}

# Pages with fewer than this many embedded words are treated as image-based and
# sent to OCR. Literature-review docs built from pasted screenshots hit this a lot.
OCR_MIN_WORDS = 25
OCR_DPI = 300
OCR_ENABLED = True

STOPWORDS = {
    "a", "an", "the", "and", "or", "but", "if", "of", "to", "in", "on", "at", "by",
    "for", "with", "from", "as", "is", "are", "was", "were", "be", "been", "being",
    "that", "this", "these", "those", "it", "its", "we", "our", "their", "there",
    "has", "have", "had", "not", "no", "can", "may", "which", "than", "then", "such",
    "also", "into", "between", "during", "will", "would", "when", "while", "after",
    "before", "both", "each", "more", "most", "other", "some", "only", "same", "so",
}

# Scoring: lexical recall carries paraphrases; sequence similarity rewards verbatim.
W_OVERLAP = 0.80
W_SEQUENCE = 0.20

WINDOW_RATIOS = [0.5, 0.7, 0.9, 1.1, 1.4, 1.8, 2.3]

# Thresholds are deliberately advisory. STRONG/EXACT are safe to trust; anything
# at REVIEW or below should go through stage-2 adjudication before you cite it.
LABELS = [(0.85, "EXACT"), (0.62, "STRONG"), (0.42, "REVIEW"), (0.25, "WEAK")]

DEFAULT_TOPN = 3


# ---------------------------------------------------------------- text handling

def normalize(text):
    text = text.lower()
    text = re.sub(r"\[\d+([,;–-]\s*\d+)*\]", " ", text)       # [12]  [3,4]  [5-7]
    text = re.sub(r"\(([^()]*\d{4}[^()]*)\)", " ", text)       # (Smith et al., 2019)
    text = re.sub(r"[^\w\s%.]", " ", text)
    return re.sub(r"\s+", " ", text).strip()


def stem(tok):
    """Suffix stripping so 'recycled'/'recycling', 'improve'/'improved' unify."""
    for suf in ("ations", "ation", "ingly", "edly", "ings", "ing", "edly", "ed",
                "ies", "ily", "ly", "es", "s"):
        if len(tok) > len(suf) + 3 and tok.endswith(suf):
            base = tok[: -len(suf)]
            if suf == "ies":
                return base + "y"
            return base
    return tok


def tokenize(text):
    return [t for t in normalize(text).split() if t]


def content_stems(tokens):
    return [stem(t) for t in tokens if t not in STOPWORDS and len(t) > 1]


# ------------------------------------------------------------ document loading

def ensure_pdf(path, workdir):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        return path
    if ext not in CONVERTIBLE:
        raise ValueError(f"unsupported file type: {ext}")
    subprocess.run(
        ["soffice", "--headless", "--convert-to", "pdf", "--outdir", workdir, path],
        check=True, capture_output=True, timeout=180,
    )
    out = os.path.join(workdir, os.path.splitext(os.path.basename(path))[0] + ".pdf")
    if not os.path.exists(out):
        raise RuntimeError(f"LibreOffice could not convert {path}")
    return out


class OcrCache:
    """
    Sidecar OCR cache: ~/.citecheck_cache/<sha1-of-file>.<dpi>.json
    Keyed by file content, so re-running over the same reference library is
    instant and moving/renaming a file doesn't invalidate it.
    """

    def __init__(self, pdf_path, dpi):
        h = hashlib.sha1()
        with open(pdf_path, "rb") as f:
            for blk in iter(lambda: f.read(1 << 20), b""):
                h.update(blk)
        self.dir = os.path.join(os.path.expanduser("~"), ".citecheck_cache")
        self.path = os.path.join(self.dir, f"{h.hexdigest()}.{dpi}.json")
        self.data = {}
        self.dirty = False
        try:
            with open(self.path, encoding="utf-8") as f:
                self.data = json.load(f)
        except Exception:
            pass

    def get(self, page_no):
        return self.data.get(str(page_no))

    def put(self, page_no, words):
        self.data[str(page_no)] = words
        self.dirty = True

    def save(self):
        if not self.dirty:
            return
        try:
            os.makedirs(self.dir, exist_ok=True)
            with open(self.path, "w", encoding="utf-8") as f:
                json.dump(self.data, f)
        except Exception:
            pass


def ocr_page_words(pdf_path, page_no, workdir, dpi=OCR_DPI):
    """
    OCR one page and return words with bboxes converted back to PDF points, so
    OCR output is interchangeable with pdfplumber output downstream.
    """
    img = render_page(pdf_path, page_no, dpi, workdir)
    base = os.path.join(workdir, f"ocr_p{page_no}")
    subprocess.run(["tesseract", img, base, "--psm", "3", "tsv"],
                   check=True, capture_output=True, timeout=300)
    tsv = base + ".tsv"
    if not os.path.exists(tsv):
        return []

    scale = 72.0 / dpi
    out = []
    with open(tsv, encoding="utf-8", errors="replace") as f:
        for row in csv.DictReader(f, delimiter="\t", quoting=csv.QUOTE_NONE):
            try:
                conf = float(row.get("conf", -1))
            except ValueError:
                conf = -1
            text = (row.get("text") or "").strip()
            if conf < 40 or not text:
                continue
            norm = normalize(text)
            if not norm:
                continue
            left, top = float(row["left"]) * scale, float(row["top"]) * scale
            w_, h_ = float(row["width"]) * scale, float(row["height"]) * scale
            out.append({
                "text": text, "norm": norm, "stem": stem(norm), "page": page_no,
                "x0": left, "x1": left + w_, "top": top, "bottom": top + h_,
                "ocr": True,
            })
    return out


def load_words(pdf_path, workdir=None, use_ocr=OCR_ENABLED, ocr_dpi=OCR_DPI,
               verbose=False):
    """
    Flatten the PDF to an ordered word stream carrying page + bbox.
    Pages with little or no embedded text fall back to OCR.
    """
    words, page_sizes, ocr_pages = [], {}, []
    with pdfplumber.open(pdf_path) as pdf:
        page_count = len(pdf.pages)
        for pno, page in enumerate(pdf.pages, start=1):
            page_sizes[pno] = (page.width, page.height)
            pw = []
            for w in page.extract_words(use_text_flow=True, keep_blank_chars=False):
                norm = normalize(w["text"])
                if not norm:
                    continue
                pw.append({
                    "text": w["text"], "norm": norm, "stem": stem(norm), "page": pno,
                    "x0": w["x0"], "x1": w["x1"], "top": w["top"], "bottom": w["bottom"],
                    "ocr": False,
                })
            if len(pw) < OCR_MIN_WORDS and use_ocr and workdir:
                ocr_pages.append(pno)
            else:
                words.extend(pw)

    # OCR is the slow step, so cache it per (file, dpi) and run pages in parallel.
    if ocr_pages:
        cache = OcrCache(pdf_path, ocr_dpi)
        todo = [p for p in ocr_pages if cache.get(p) is None]
        if verbose and todo:
            print(f"(ocr {len(todo)}p) ", end="", flush=True)

        if todo:
            def work(pno):
                try:
                    return pno, ocr_page_words(pdf_path, pno, workdir, ocr_dpi)
                except Exception:
                    return pno, []
            with cf.ThreadPoolExecutor(max_workers=min(4, len(todo))) as ex:
                for pno, res in ex.map(work, todo):
                    cache.put(pno, res)
            cache.save()

        for pno in ocr_pages:
            words.extend(cache.get(pno) or [])

    return order_reading(words), page_sizes


def order_reading(words):
    """
    Sort into human reading order. Words on one visual line vary by a pixel or two
    in `top` (badly so after OCR), which naive sorting scrambles — so cluster into
    lines with a tolerance first, then order left-to-right within each line.
    """
    out = []
    for page in sorted({w["page"] for w in words}):
        pw = sorted((w for w in words if w["page"] == page), key=lambda w: w["top"])
        if not pw:
            continue
        heights = sorted(w["bottom"] - w["top"] for w in pw)
        tol = max(2.0, heights[len(heights) // 2] * 0.6)

        lines, cur, ref = [], [pw[0]], pw[0]["top"]
        for w in pw[1:]:
            if abs(w["top"] - ref) <= tol:
                cur.append(w)
            else:
                lines.append(cur)
                cur, ref = [w], w["top"]
        lines.append(cur)

        for line in lines:
            out.extend(sorted(line, key=lambda w: w["x0"]))
    return out


def build_idf(words, chunk=40):
    """IDF over document chunks: distinctive terms outweigh boilerplate."""
    chunks = [words[i:i + chunk] for i in range(0, len(words), chunk)]
    df = Counter()
    for c in chunks:
        for tok in {w["stem"] for w in c}:
            df[tok] += 1
    n = max(len(chunks), 1)
    idf = {t: math.log((n + 1) / (d + 1)) + 1.0 for t, d in df.items()}
    return idf, math.log(n + 1) + 1.0


# -------------------------------------------------------------------- matching

def score_window(cit_counts, cit_norm, win, idf, default_idf):
    win_stems = Counter(w["stem"] for w in win)
    matched = sum(min(need, win_stems.get(t, 0)) * idf.get(t, default_idf)
                  for t, need in cit_counts.items())
    total = sum(need * idf.get(t, default_idf) for t, need in cit_counts.items())
    overlap = matched / total if total else 0.0
    # autojunk=False is essential: difflib's default treats frequent characters as
    # junk on sequences >200 long, which silently guts the ratio for real passages.
    sequence = difflib.SequenceMatcher(
        None, cit_norm, " ".join(w["norm"] for w in win), autojunk=False).ratio()
    return W_OVERLAP * overlap + W_SEQUENCE * sequence, overlap, sequence


def find_candidates(citation, words, idf, default_idf, topn=DEFAULT_TOPN):
    """Return the top-N non-overlapping candidate passages, best first."""
    cit_tokens = tokenize(citation)
    cit_counts = Counter(content_stems(cit_tokens))
    if not cit_counts:
        return []
    cit_norm = " ".join(cit_tokens)

    base = len(cit_tokens)
    sizes = sorted({max(5, int(base * r)) for r in WINDOW_RATIOS})

    scored = []
    for size in sizes:
        if size > len(words):
            continue
        step = max(1, size // 8)
        for start in range(0, len(words) - size + 1, step):
            s, ov, sq = score_window(cit_counts, cit_norm, words[start:start + size],
                                     idf, default_idf)
            scored.append((s, ov, sq, start, size))
    if not scored:
        return []
    scored.sort(reverse=True)

    # Pick DISTINCT peaks first, then refine each. Refining first would pull every
    # peak onto the same optimum and collapse the candidate list to one entry.
    peaks, taken = [], []
    for s, ov, sq, start, size in scored:
        span = (start, start + size)
        if any(span[0] < t[1] and t[0] < span[1] for t in taken):
            continue
        taken.append(span)
        peaks.append((s, ov, sq, start, size))
        if len(peaks) >= topn * 3:
            break

    # Refine near each peak to snap onto passage boundaries.
    refined = []
    for s, ov, sq, start, size in peaks:
        best = (s, ov, sq, start, size)
        lo, hi = max(0, start - size // 2), min(len(words), start + size + size // 2)
        for sz in sizes:
            for st in range(lo, max(lo + 1, hi - sz + 1)):
                if len(words[st:st + sz]) < 5:
                    continue
                s2, ov2, sq2 = score_window(cit_counts, cit_norm, words[st:st + sz],
                                            idf, default_idf)
                if s2 > best[0]:
                    best = (s2, ov2, sq2, st, sz)
        refined.append(best)
    refined.sort(reverse=True)

    # Greedily keep non-overlapping winners.
    chosen, used = [], []
    for s, ov, sq, start, size in refined:
        span = (start, start + size)
        if any(span[0] < u[1] and u[0] < span[1] for u in used):
            continue
        used.append(span)
        seg = words[start:start + size]
        page = Counter(w["page"] for w in seg).most_common(1)[0][0]
        chosen.append({
            "score": round(s, 4), "overlap": round(ov, 4), "sequence": round(sq, 4),
            "label": label_for(s), "page": page,
            "text": " ".join(w["text"] for w in seg),
            "start": start, "size": size,
            "words": [w for w in seg if w["page"] == page],
        })
        if len(chosen) >= topn:
            break
    return chosen


def label_for(score):
    for cutoff, name in LABELS:
        if score >= cutoff:
            return name
    return "NO_MATCH"


# ------------------------------------------------------------------- rendering

def render_page(pdf_path, page_no, dpi, workdir):
    prefix = os.path.join(workdir, f"pg{page_no}")
    subprocess.run(["pdftoppm", "-f", str(page_no), "-l", str(page_no), "-r", str(dpi),
                    "-png", pdf_path, prefix], check=True, capture_output=True, timeout=120)
    for f in sorted(os.listdir(workdir)):
        if f.startswith(f"pg{page_no}-") and f.endswith(".png"):
            return os.path.join(workdir, f)
    raise RuntimeError(f"pdftoppm produced no image for page {page_no}")


def crop_match(img_path, match_words, page_size, out_path, context_lines=2):
    img = Image.open(img_path).convert("RGB")
    pw, ph = page_size
    sx, sy = img.width / pw, img.height / ph

    top = min(w["top"] for w in match_words) * sy
    bottom = max(w["bottom"] for w in match_words) * sy
    line_h = max(8.0, max(w["bottom"] - w["top"] for w in match_words) * sy)
    pad = line_h * context_lines

    overlay = Image.new("RGBA", img.size, (0, 0, 0, 0))
    d = ImageDraw.Draw(overlay)
    for w in match_words:
        d.rectangle([w["x0"] * sx - 1, w["top"] * sy - 1,
                     w["x1"] * sx + 1, w["bottom"] * sy + 1], fill=(255, 226, 84, 95))
    out = Image.alpha_composite(img.convert("RGBA"), overlay).convert("RGB")
    out.crop((0, max(0, int(top - pad)), img.width,
              min(img.height, int(bottom + pad)))).save(out_path)
    return out_path


def trim_margins(img, pad=12, white=246):
    """Drop uniform white borders so the crop is tight around actual content."""
    gray = img.convert("L")
    w, h = gray.size
    px = gray.load()
    cols = [x for x in range(w) if any(px[x, y] < white for y in range(0, h, 4))]
    rows = [y for y in range(h) if any(px[x, y] < white for x in range(0, w, 4))]
    if not cols or not rows:
        return img
    return img.crop((max(0, cols[0] - pad), max(0, rows[0] - pad),
                     min(w, cols[-1] + pad), min(h, rows[-1] + pad)))


def crop_header(img_path, out_path, fraction=0.38):
    img = Image.open(img_path).convert("RGB")
    top = img.crop((0, 0, img.width, int(img.height * fraction)))
    trim_margins(top).save(out_path)
    return out_path


# -------------------------------------------------------------------- pipeline

def read_manifest(path):
    with open(path, newline="", encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    required = {"ref_id", "citation_text", "file_path"}
    if not rows or not required.issubset(rows[0].keys()):
        sys.exit(f"manifest needs columns: {', '.join(sorted(required))}")
    return rows


# (Smith et al., 2019) / (Young 2021) / [12] / [3,4] / [5-7]
CITE_MARKER = re.compile(
    r"\([^()]{0,120}\b(?:19|20)\d{2}[a-z]?\b[^()]{0,40}\)|\[\d+(?:\s*[,;–-]\s*\d+)*\]")

SENTENCE_SPLIT = re.compile(r"(?<=[.!?])\s+(?=[A-Z(\[])")


def read_text_any(path, workdir=None):
    """Plain text out of txt/md/docx/pdf/html, for pulling citations from a paper."""
    ext = os.path.splitext(path)[1].lower()
    if ext in (".txt", ".md", ".csv"):
        with open(path, encoding="utf-8", errors="replace") as f:
            return f.read()
    if ext == ".docx":
        import docx  # python-docx
        d = docx.Document(path)
        parts = [p.text for p in d.paragraphs]
        for t in d.tables:
            for row in t.rows:
                parts.extend(c.text for c in row.cells)
        return "\n".join(parts)
    # Everything else: convert to PDF if needed, then extract (with OCR fallback).
    wd = workdir or tempfile.mkdtemp(prefix="citecheck_txt_")
    pdf = ensure_pdf(path, wd)
    words, _ = load_words(pdf, wd, True, OCR_DPI)
    out, last_page = [], None
    for w in words:
        if last_page is not None and w["page"] != last_page:
            out.append("\n")
        out.append(w["text"])
        last_page = w["page"]
    return " ".join(out)


def extract_citations(path, workdir=None):
    """
    Turn a citation file into [{ref_id, citation_text, file_path}].

    Three accepted shapes, detected automatically:
      1. CSV manifest with ref_id/citation_text/file_path  -> used as-is
      2. A paper (docx/pdf/txt)  -> sentences carrying a citation marker
      3. A plain list            -> one citation per line
    """
    ext = os.path.splitext(path)[1].lower()

    if ext == ".csv":
        with open(path, newline="", encoding="utf-8-sig") as f:
            rows = list(csv.DictReader(f))
        if rows and {"ref_id", "citation_text"}.issubset(rows[0].keys()):
            out = []
            for i, r in enumerate(rows, 1):
                out.append({
                    "ref_id": (r.get("ref_id") or f"cite_{i:03d}").strip(),
                    "citation_text": (r.get("citation_text") or "").strip(),
                    "file_path": (r.get("file_path") or "").strip(),
                })
            return [r for r in out if r["citation_text"]]

    text = read_text_any(path, workdir)

    # Shape 2: sentences containing a citation marker.
    sentences = []
    for block in text.split("\n"):
        block = re.sub(r"\s+", " ", block).strip()
        if not block:
            continue
        sentences.extend(s.strip() for s in SENTENCE_SPLIT.split(block) if s.strip())

    cited = [s for s in sentences if CITE_MARKER.search(s) and len(s.split()) >= 6]

    # Shape 3: no markers found -> treat each substantial line as one citation.
    if not cited:
        cited = [s for s in sentences if len(s.split()) >= 6]

    return [{"ref_id": f"cite_{i:03d}", "citation_text": s, "file_path": ""}
            for i, s in enumerate(cited, 1)]


_DOC_CACHE = {}


def load_doc(path, workdir, use_ocr=True, ocr_dpi=OCR_DPI, verbose=False):
    """
    Parse + index a source document once per process. Without this, checking N
    citations against the same reference would re-OCR it N times.
    Returns (pdf_path, words, page_sizes, idf, default_idf).
    """
    key = (os.path.abspath(path), use_ocr, ocr_dpi)
    if key in _DOC_CACHE:
        return _DOC_CACHE[key]
    pdf = ensure_pdf(path, workdir)
    words, sizes = load_words(pdf, workdir, use_ocr, ocr_dpi, verbose=verbose)
    idf, default_idf = build_idf(words) if words else ({}, 1.0)
    _DOC_CACHE[key] = (pdf, words, sizes, idf, default_idf)
    return _DOC_CACHE[key]


def analyze(row, workdir, topn, use_ocr=True, ocr_dpi=OCR_DPI):
    """Retrieve candidates for one manifest row. Returns (candidates, pdf, sizes, err)."""
    src = row["file_path"].strip()
    if not os.path.exists(src):
        return [], None, None, "file not found"
    try:
        pdf, words, sizes, idf, default_idf = load_doc(
            src, workdir, use_ocr, ocr_dpi, verbose=True)
        if not words:
            return [], pdf, sizes, "no extractable text even after OCR"
        cands = find_candidates(row["citation_text"].strip(), words, idf, default_idf, topn)
        if not cands:
            return [], pdf, sizes, "citation had no usable content words"
        return cands, pdf, sizes, None
    except Exception as e:
        return [], None, None, f"{type(e).__name__}: {e}"


def parse_markers(citation_text):
    """
    Pull (surnames, year) out of a citation marker: '(Elkhrachy, 2015)',
    '(Elboshy et al. 2019; Abdrabo et al. 2023)' -> [(['elboshy'],'2019'), ...]
    Numeric markers like [12] carry no metadata, so they return nothing.
    """
    out = []
    for m in CITE_MARKER.finditer(citation_text):
        blob = m.group(0)
        if blob.startswith("["):
            continue
        for chunk in re.split(r"[;]", blob.strip("()")):
            year = re.search(r"\b((?:19|20)\d{2})[a-z]?\b", chunk)
            if not year:
                continue
            names = re.findall(r"\b([A-Z][a-zA-ZÀ-ɏ'-]{2,})\b", chunk)
            names = [n.lower() for n in names
                     if n.lower() not in {"and", "et", "al", "the", "in", "see"}]
            if names or year:
                out.append((names, year.group(1)))
    return out


def ref_fingerprint(path, workdir, use_ocr=True, ocr_dpi=OCR_DPI):
    """Lowercased text of a reference's first two pages — its title/author block."""
    _, words, _, _, _ = load_doc(path, workdir, use_ocr, ocr_dpi)
    return " ".join(w["norm"] for w in words if w["page"] <= 2)


def marker_affinity(markers, fingerprint):
    """
    How strongly a citation marker points at a given reference file.
    Surname hit is worth more than year hit; a surname+year pair is decisive.
    """
    if not markers or not fingerprint:
        return 0.0
    best = 0.0
    for names, year in markers:
        s = 0.0
        if any(re.search(r"\b" + re.escape(n) + r"\b", fingerprint) for n in names):
            s += 0.75
        if year and year in fingerprint:
            s += 0.25
        best = max(best, s)
    return best


def match_across(citation, file_paths, workdir, topn=DEFAULT_TOPN,
                 use_ocr=True, ocr_dpi=OCR_DPI, verbose=False, use_markers=True):
    """
    Work out which reference a citation belongs to, then locate the passage in it.

    Ranking = content score + a bonus when the citation's author/year marker matches
    that file's title block. Content leads; metadata breaks ties and rescues heavy
    paraphrases whose wording alone would be ambiguous.

    Returns (file_path, candidates, pdf_path, page_sizes, errors, diagnostics)
    """
    markers = parse_markers(citation) if use_markers else []
    ranked, errors = [], {}

    for fp in file_paths:
        try:
            pdf, words, sizes, idf, default_idf = load_doc(
                fp, workdir, use_ocr, ocr_dpi, verbose=verbose)
            if not words:
                errors[fp] = "no extractable text even after OCR"
                continue
            cands = find_candidates(citation, words, idf, default_idf, topn)
            if not cands:
                continue
            # Author/year on the title page is the strong signal. But a compiled
            # reference file can hold several papers, so a hit deeper in the
            # document still counts — at half weight.
            front = " ".join(w["norm"] for w in words if w["page"] <= 2)
            whole = " ".join(w["norm"] for w in words)
            aff = max(marker_affinity(markers, front),
                      0.5 * marker_affinity(markers, whole))
            ranked.append({
                "file": fp, "cands": cands, "pdf": pdf, "sizes": sizes,
                "content": cands[0]["score"], "affinity": aff,
                "combined": cands[0]["score"] + 0.30 * aff,
            })
        except Exception as e:
            errors[fp] = f"{type(e).__name__}: {e}"

    if not ranked:
        return None, [], None, None, errors, {"markers": markers, "ranking": []}

    ranked.sort(key=lambda r: r["combined"], reverse=True)
    top = ranked[0]
    diag = {
        "markers": [{"names": n, "year": y} for n, y in markers],
        "ranking": [{"file": os.path.basename(r["file"]),
                     "content": round(r["content"], 4),
                     "affinity": round(r["affinity"], 2),
                     "combined": round(r["combined"], 4)} for r in ranked[:5]],
    }
    return top["file"], top["cands"], top["pdf"], top["sizes"], errors, diag


def shoot(ref_id, cand, pdf, sizes, outdir, dpi, workdir, header_page="match"):
    """
    Render header + match screenshots for a chosen candidate.

    header_page="match" takes the top of the page the match was found on. That is
    the right default for compiled documents that paste several different papers
    into one file, where page 1 is not the cited paper's title page.
    """
    ref_dir = os.path.join(outdir, re.sub(r"[^\w.-]", "_", ref_id))
    os.makedirs(ref_dir, exist_ok=True)

    hp = cand["page"] if (cand and header_page == "match") else 1
    header = crop_header(render_page(pdf, hp, dpi, workdir),
                         os.path.join(ref_dir, "header.png"))
    match = ""
    if cand and cand.get("words"):
        pg = render_page(pdf, cand["page"], dpi, workdir)
        match = crop_match(pg, cand["words"], sizes[cand["page"]],
                           os.path.join(ref_dir, "match.png"))
    return match, header


def write_report(results, outdir):
    path = os.path.join(outdir, "results.csv")
    cols = ["ref_id", "citation_text", "status", "label", "score", "source_file",
            "page", "marker", "overlap", "sequence", "matched_text",
            "match_image", "header_image", "file_path"]
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=cols, extrasaction="ignore")
        w.writeheader()
        w.writerows(results)
    return path


def cmd_run(args):
    rows = read_manifest(args.manifest)
    os.makedirs(args.outdir, exist_ok=True)
    workdir = tempfile.mkdtemp(prefix="citecheck_")
    results = []
    try:
        for i, row in enumerate(rows, 1):
            rid = row["ref_id"].strip()
            print(f"[{i}/{len(rows)}] {rid} ... ", end="", flush=True)
            rec = {"ref_id": rid, "file_path": row["file_path"].strip(),
                   "citation_text": row["citation_text"].strip(), "status": "",
                   "label": "", "score": "", "overlap": "", "sequence": "",
                   "page": "", "matched_text": "", "match_image": "", "header_image": ""}
            cands, pdf, sizes, err = analyze(row, workdir, args.topn,
                                             not args.no_ocr, args.ocr_dpi)
            if err:
                rec["status"] = f"ERROR: {err}"
                print(rec["status"]); results.append(rec); continue

            best = cands[0]
            rec.update({"label": best["label"], "score": best["score"],
                        "overlap": best["overlap"], "sequence": best["sequence"],
                        "page": best["page"], "matched_text": best["text"][:600]})
            take = best["score"] >= args.threshold
            m, h = shoot(rid, best if take else None, pdf, sizes, args.outdir,
                         args.dpi, workdir, args.header_page)
            rec["match_image"], rec["header_image"] = m, h
            rec["status"] = "OK" if take else "BELOW_THRESHOLD"
            print(f"{rec['status']} {best['label']} {best['score']}")
            results.append(rec)
    finally:
        shutil.rmtree(workdir, ignore_errors=True)
    print(f"\n{sum(1 for r in results if r['status']=='OK')}/{len(results)} matched"
          f"  ->  {write_report(results, args.outdir)}")


SOURCE_EXTS = {".pdf"} | CONVERTIBLE


def collect_refs(paths):
    """Expand files and/or directories into a flat list of usable source files."""
    out = []
    for p in paths:
        if os.path.isdir(p):
            for root, _, files in os.walk(p):
                for f in sorted(files):
                    if os.path.splitext(f)[1].lower() in SOURCE_EXTS \
                            and not f.startswith("~$"):
                        out.append(os.path.join(root, f))
        elif os.path.isfile(p):
            out.append(p)
    return out


def run_paper(paper, ref_paths, outdir, dpi=200, threshold=0.42, topn=DEFAULT_TOPN,
              use_ocr=True, ocr_dpi=OCR_DPI, header_page="match",
              progress=None, workdir=None):
    """
    Full pipeline: paper in, evidence screenshots out.

      1. pull cited sentences out of the paper
      2. for each, decide which reference it points to (author/year + content)
      3. locate the supporting passage inside that reference
      4. save match.png + header.png

    `progress(done, total, message)` is called as it goes, for the web UI.
    Returns the list of result records.
    """
    own_wd = workdir is None
    workdir = workdir or tempfile.mkdtemp(prefix="citecheck_")
    os.makedirs(outdir, exist_ok=True)
    try:
        citations = extract_citations(paper, workdir)
        refs = collect_refs(ref_paths)
        results = []
        total = len(citations)

        for i, c in enumerate(citations, 1):
            if progress:
                progress(i - 1, total, f"Checking citation {i} of {total}")

            rec = {
                "ref_id": c["ref_id"], "citation_text": c["citation_text"],
                "status": "", "label": "", "score": "", "overlap": "", "sequence": "",
                "page": "", "matched_text": "", "match_image": "", "header_image": "",
                "file_path": "", "source_file": "", "marker": "", "alternatives": [],
            }

            # An explicit file_path in a CSV manifest wins over auto-detection.
            explicit = c.get("file_path") or ""
            try:
                if explicit and os.path.exists(explicit):
                    cands, pdf, sizes, err = analyze(
                        {"file_path": explicit, "citation_text": c["citation_text"]},
                        workdir, topn, use_ocr, ocr_dpi)
                    chosen_file, diag = explicit, {"markers": [], "ranking": []}
                    if err:
                        rec["status"] = f"ERROR: {err}"
                        results.append(rec); continue
                else:
                    chosen_file, cands, pdf, sizes, errs, diag = match_across(
                        c["citation_text"], refs, workdir, topn, use_ocr, ocr_dpi)
                    if not chosen_file:
                        rec["status"] = "NO_SOURCE_MATCH"
                        rec["matched_text"] = "; ".join(
                            f"{os.path.basename(k)}: {v}" for k, v in errs.items())[:400]
                        results.append(rec); continue

                best = cands[0]
                rec.update({
                    "file_path": chosen_file,
                    "source_file": os.path.basename(chosen_file),
                    "label": best["label"], "score": best["score"],
                    "overlap": best["overlap"], "sequence": best["sequence"],
                    "page": best["page"], "matched_text": best["text"][:800],
                    "marker": "; ".join(
                        f"{'/'.join(m['names'])} {m['year']}" for m in diag["markers"]),
                    "alternatives": diag["ranking"],
                    "other_candidates": [
                        {"page": x["page"], "score": x["score"], "text": x["text"][:400]}
                        for x in cands[1:topn]
                    ],
                })

                take = best["score"] >= threshold
                m, h = shoot(c["ref_id"], best if take else None, pdf, sizes,
                             outdir, dpi, workdir, header_page)
                rec["match_image"] = os.path.relpath(m, outdir) if m else ""
                rec["header_image"] = os.path.relpath(h, outdir) if h else ""
                rec["status"] = "OK" if take else "BELOW_THRESHOLD"

            except Exception as e:
                rec["status"] = f"ERROR: {type(e).__name__}: {e}"

            results.append(rec)

        if progress:
            progress(total, total, "Writing report")

        write_report(results, outdir)
        with open(os.path.join(outdir, "results.json"), "w", encoding="utf-8") as f:
            json.dump(results, f, indent=2, ensure_ascii=False)
        return results
    finally:
        if own_wd:
            shutil.rmtree(workdir, ignore_errors=True)


def cmd_paper(args):
    def prog(done, total, msg):
        print(f"\r  {done}/{total}  {msg}", end="", flush=True)

    results = run_paper(
        args.paper, args.refs, args.outdir, args.dpi, args.threshold, args.topn,
        not args.no_ocr, args.ocr_dpi, args.header_page, progress=prog)
    ok = sum(1 for r in results if r["status"] == "OK")
    print(f"\n\n{ok}/{len(results)} citations verified  ->  {args.outdir}/results.csv")
    for r in results:
        if r["status"] != "OK":
            print(f"  ! {r['ref_id']}: {r['status']}  {r['citation_text'][:70]}")


def cmd_candidates(args):
    """Stage 1: emit top-N candidate passages per citation for semantic review."""
    rows = read_manifest(args.manifest)
    workdir = tempfile.mkdtemp(prefix="citecheck_")
    payload = []
    try:
        for i, row in enumerate(rows, 1):
            rid = row["ref_id"].strip()
            print(f"[{i}/{len(rows)}] {rid} ... ", end="", flush=True)
            cands, _, _, err = analyze(row, workdir, args.topn,
                                       not args.no_ocr, args.ocr_dpi)
            entry = {"ref_id": rid, "file_path": row["file_path"].strip(),
                     "citation_text": row["citation_text"].strip(),
                     "error": err, "chosen": None, "verdict": None, "candidates": []}
            for idx, c in enumerate(cands):
                entry["candidates"].append({
                    "index": idx, "page": c["page"], "score": c["score"],
                    "overlap": c["overlap"], "sequence": c["sequence"],
                    "label": c["label"], "text": c["text"],
                })
            payload.append(entry)
            print(err if err else f"{len(cands)} candidates (best {cands[0]['score']})")
    finally:
        shutil.rmtree(workdir, ignore_errors=True)
    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2, ensure_ascii=False)
    print(f"\nWrote {args.out} — set \"chosen\" to a candidate index "
          f"(or null to reject), then run: citecheck.py render --decisions {args.out}")


def cmd_render(args):
    """Stage 2: screenshot the adjudicated candidate for each citation."""
    rows = {r["ref_id"].strip(): r for r in read_manifest(args.manifest)}
    with open(args.decisions, encoding="utf-8") as f:
        decisions = json.load(f)
    os.makedirs(args.outdir, exist_ok=True)
    workdir = tempfile.mkdtemp(prefix="citecheck_")
    results = []
    try:
        for i, d in enumerate(decisions, 1):
            rid = d["ref_id"]
            print(f"[{i}/{len(decisions)}] {rid} ... ", end="", flush=True)
            row = rows.get(rid)
            rec = {"ref_id": rid, "file_path": d.get("file_path", ""),
                   "citation_text": d.get("citation_text", ""), "status": "",
                   "label": d.get("verdict") or "", "score": "", "overlap": "",
                   "sequence": "", "page": "", "matched_text": "",
                   "match_image": "", "header_image": ""}
            if row is None:
                rec["status"] = "ERROR: ref_id not in manifest"
                print(rec["status"]); results.append(rec); continue

            # Re-derive candidates so we have bbox geometry for the chosen index.
            cands, pdf, sizes, err = analyze(row, workdir, args.topn,
                                             not args.no_ocr, args.ocr_dpi)
            if err:
                rec["status"] = f"ERROR: {err}"
                print(rec["status"]); results.append(rec); continue

            idx = d.get("chosen")
            pick = cands[idx] if isinstance(idx, int) and 0 <= idx < len(cands) else None
            if pick:
                rec.update({"score": pick["score"], "overlap": pick["overlap"],
                            "sequence": pick["sequence"], "page": pick["page"],
                            "matched_text": pick["text"][:600]})
                rec["label"] = rec["label"] or pick["label"]
            m, h = shoot(rid, pick, pdf, sizes, args.outdir, args.dpi, workdir,
                         args.header_page)
            rec["match_image"], rec["header_image"] = m, h
            rec["status"] = "OK" if pick else "REJECTED (header only)"
            print(rec["status"])
            results.append(rec)
    finally:
        shutil.rmtree(workdir, ignore_errors=True)
    print(f"\n{sum(1 for r in results if r['status']=='OK')}/{len(results)} rendered"
          f"  ->  {write_report(results, args.outdir)}")



# ============================================================================
# PART 2 - WEB INTERFACE
# ============================================================================

HOST, PORT = "127.0.0.1", 8000
BASE = os.path.dirname(os.path.abspath(__file__))
RUNS = os.path.join(BASE, "runs")
MAX_UPLOAD = 512 * 1024 * 1024      # 512 MB total per run

JOBS = {}
JOBS_LOCK = threading.Lock()


# --------------------------------------------------------------- multipart

def parse_multipart(body, boundary):
    """
    Minimal multipart/form-data parser (the stdlib cgi module is gone in 3.13).
    Returns {field_name: [(filename, bytes), ...]}.
    """
    out = {}
    sep = b"--" + boundary
    for part in body.split(sep):
        if not part or part in (b"--\r\n", b"--", b"\r\n"):
            continue
        if part.startswith(b"\r\n"):
            part = part[2:]
        head, sepfound, data = part.partition(b"\r\n\r\n")
        if not sepfound:
            continue
        if data.endswith(b"\r\n"):
            data = data[:-2]
        headers = head.decode("utf-8", "replace")
        m = re.search(r'name="([^"]*)"', headers)
        if not m:
            continue
        name = m.group(1)
        fn = re.search(r'filename="([^"]*)"', headers)
        filename = fn.group(1) if fn else None
        if filename is not None:
            filename = os.path.basename(filename.replace("\\", "/"))
        out.setdefault(name, []).append((filename, data))
    return out


# ------------------------------------------------------------------- job

def new_job():
    jid = uuid.uuid4().hex[:12]
    d = os.path.join(RUNS, jid)
    os.makedirs(os.path.join(d, "refs"), exist_ok=True)
    os.makedirs(os.path.join(d, "results"), exist_ok=True)
    with JOBS_LOCK:
        JOBS[jid] = {"id": jid, "state": "pending", "done": 0, "total": 0,
                     "message": "Starting", "started": time.time(),
                     "results": [], "error": "", "dir": d}
    return jid


def set_job(jid, **kw):
    with JOBS_LOCK:
        if jid in JOBS:
            JOBS[jid].update(kw)


def get_job(jid):
    with JOBS_LOCK:
        return dict(JOBS[jid]) if jid in JOBS else None


def run_job(jid, paper_path, ref_dir, opts):
    d = get_job(jid)["dir"]
    outdir = os.path.join(d, "results")
    try:
        set_job(jid, state="running", message="Reading paper and references")

        def progress(done, total, msg):
            set_job(jid, done=done, total=total, message=msg)

        results = run_paper(
            paper_path, [ref_dir], outdir,
            dpi=opts["dpi"], threshold=opts["threshold"], topn=3,
            use_ocr=opts["ocr"], header_page="match", progress=progress)

        set_job(jid, state="done", results=results,
                message=f"{sum(1 for r in results if r['status']=='OK')} of "
                        f"{len(results)} citations verified")
    except Exception:
        set_job(jid, state="error", error=traceback.format_exc(),
                message="Run failed")


# ------------------------------------------------------------------ views

CSS = """
*{box-sizing:border-box}
body{margin:0;font:15px/1.55 -apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif;
 background:#f6f7f9;color:#1b1d21}
.wrap{max-width:1080px;margin:0 auto;padding:32px 24px 72px}
h1{font-size:26px;margin:0 0 6px}
.sub{color:#666;margin:0 0 28px}
.card{background:#fff;border:1px solid #e3e6ea;border-radius:10px;padding:22px;margin-bottom:18px}
label.f{display:block;font-weight:600;margin:0 0 6px;font-size:14px}
.hint{color:#777;font-size:13px;margin:4px 0 0}
input[type=file]{width:100%;padding:14px;border:1.5px dashed #c3c8d0;border-radius:8px;
 background:#fafbfc;cursor:pointer}
input[type=number]{padding:7px 9px;border:1px solid #ccd2da;border-radius:6px;width:90px}
.row{display:flex;gap:26px;flex-wrap:wrap;align-items:flex-end}
button{background:#1b1d21;color:#fff;border:0;border-radius:8px;padding:12px 26px;
 font-size:15px;font-weight:600;cursor:pointer}
button:hover{background:#333}
button:disabled{background:#aaa;cursor:not-allowed}
a{color:#0b62d6}
.bar{height:9px;background:#e6e9ed;border-radius:6px;overflow:hidden;margin:14px 0 8px}
.bar>i{display:block;height:100%;background:#0b62d6;transition:width .4s}
.stats{display:flex;gap:12px;flex-wrap:wrap;margin:0 0 22px}
.stat{background:#fff;border:1px solid #e3e6ea;border-radius:9px;padding:13px 20px;min-width:104px}
.stat b{display:block;font-size:23px;line-height:1.25}
.stat span{color:#666;font-size:12.5px}
.pill{display:inline-block;padding:2px 9px;border-radius:11px;font-size:11.5px;
 font-weight:700;letter-spacing:.3px}
.EXACT{background:#d8f3e0;color:#12683a}
.STRONG{background:#dcefd9;color:#2b6b1f}
.REVIEW{background:#fdf0cf;color:#8a6100}
.WEAK{background:#fde3d4;color:#8f4415}
.NO_MATCH,.ERROR{background:#fadbdb;color:#95201f}
.cite{background:#fff;border:1px solid #e3e6ea;border-radius:10px;padding:20px;margin-bottom:16px}
.cite h3{margin:0 0 9px;font-size:15px;font-weight:600}
.quote{background:#f7f8fa;border-left:3px solid #ccd2da;padding:10px 14px;margin:0 0 12px;
 color:#333;font-size:14px}
.meta{color:#666;font-size:13px;margin:0 0 14px}
.meta code{background:#f1f3f5;padding:1px 6px;border-radius:4px;font-size:12.5px}
.shots{display:grid;grid-template-columns:1fr 1fr;gap:14px}
@media(max-width:820px){.shots{grid-template-columns:1fr}}
.shot{border:1px solid #e3e6ea;border-radius:8px;overflow:hidden;background:#fff}
.shot .cap{font-size:12px;color:#666;padding:7px 10px;border-bottom:1px solid #eef0f3;
 background:#fafbfc;font-weight:600}
.shot img{width:100%;display:block;cursor:zoom-in}
.err{background:#fdecec;border:1px solid #f5c2c0;color:#8a1f1d;padding:13px 16px;
 border-radius:8px;white-space:pre-wrap;font-size:13px}
.tools{display:flex;gap:12px;align-items:center;margin:0 0 22px;flex-wrap:wrap}
.tools select{padding:7px 9px;border:1px solid #ccd2da;border-radius:6px}
#lb{position:fixed;inset:0;background:rgba(0,0,0,.86);display:none;z-index:99;
 overflow:auto;text-align:center;padding:24px}
#lb img{max-width:100%;box-shadow:0 4px 30px rgba(0,0,0,.5)}
"""

LIGHTBOX_JS = """
document.addEventListener('click',function(e){
  if(e.target.tagName==='IMG'&&e.target.closest('.shot')){
    document.getElementById('lbi').src=e.target.src;
    document.getElementById('lb').style.display='block';
  }
});
"""


def page(title, body):
    return f"""<!doctype html><html><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{html.escape(title)}</title><style>{CSS}</style></head>
<body><div class="wrap">{body}</div>
<div id="lb" onclick="this.style.display='none'"><img id="lbi"></div>
<script>{LIGHTBOX_JS}</script></body></html>"""


def view_index():
    warn = ""
    if ENV_PROBLEMS:
        items = "".join(
            f"<li><b>{html.escape(n)}</b> &mdash; {html.escape(w)}<br>"
            f"<code>{html.escape(h)}</code></li>" for n, h, w in ENV_PROBLEMS)
        warn = (f"<div class='err'><b>Missing dependencies</b><ul>{items}</ul></div>")
    return page("citecheck", warn + """
<h1>Citation evidence checker</h1>
<p class="sub">Upload your paper and its reference files. For each citation, the tool
finds the supporting passage in the right reference and saves two screenshots:
the matched text, and the top of that page.</p>
<form method="post" action="/run" enctype="multipart/form-data" onsubmit="go()">
  <div class="card">
    <label class="f">1. Your paper</label>
    <input type="file" name="paper" required
           accept=".pdf,.docx,.txt,.md,.csv,.rtf,.odt,.html">
    <p class="hint">.docx, .pdf, .txt &mdash; sentences containing a citation marker
       like (Smith, 2019) or [12] are pulled out automatically.
       A CSV manifest (ref_id, citation_text, file_path) also works.</p>
  </div>
  <div class="card">
    <label class="f">2. Reference files</label>
    <input type="file" name="refs" multiple required
           accept=".pdf,.docx,.doc,.txt,.md,.rtf,.odt,.html,.pptx">
    <p class="hint">Select all of them at once (Ctrl/Cmd-A in the file dialog).
       Scanned or image-based PDFs are handled with OCR.</p>
  </div>
  <div class="card">
    <div class="row">
      <div>
        <label class="f">Match threshold</label>
        <input type="number" name="threshold" value="0.42" step="0.01" min="0" max="1">
        <p class="hint">Lower catches more paraphrases.</p>
      </div>
      <div>
        <label class="f">Screenshot DPI</label>
        <input type="number" name="dpi" value="200" step="50" min="100" max="400">
      </div>
      <div>
        <label class="f"><input type="checkbox" name="ocr" checked> OCR image PDFs</label>
        <p class="hint">Needed for scanned sources. Slower on the first run.</p>
      </div>
      <div><button type="submit" id="b">Run check</button></div>
    </div>
  </div>
</form>
<script>function go(){var b=document.getElementById('b');
b.disabled=true;b.textContent='Uploading...';}</script>
""")


def view_progress(jid):
    return page("Running", """
<h1>Checking citations</h1>
<p class="sub">OCR runs on the first pass over a scanned document, so the first
few citations can take a while. Results are cached afterwards.</p>
<div class="card">
  <div id="msg">Starting...</div>
  <div class="bar"><i id="bi" style="width:0%"></i></div>
  <div class="hint" id="cnt"></div>
</div>
<script>
const jid = "JOBID";
async function tick() {
  const r = await fetch('/status?id=' + jid);
  const j = await r.json();
  document.getElementById('msg').textContent = j.message || '';
  const pct = j.total ? Math.round(100 * j.done / j.total) : 5;
  document.getElementById('bi').style.width = pct + '%';
  document.getElementById('cnt').textContent =
      j.total ? (j.done + ' / ' + j.total + ' citations') : '';
  if (j.state === 'done' || j.state === 'error') {
    location.href = '/results?id=' + jid; return;
  }
  setTimeout(tick, 900);
}
tick();
</script>""".replace("JOBID", jid))


def view_results(jid):
    job = get_job(jid)
    if not job:
        return page("Not found", "<h1>Run not found</h1><p><a href='/'>Start over</a></p>")

    if job["state"] == "error":
        return page("Error", f"<h1>Run failed</h1><div class='err'>"
                             f"{html.escape(job['error'])}</div>"
                             f"<p><a href='/'>Start over</a></p>")

    res = job["results"]
    ok = sum(1 for r in res if r["status"] == "OK")
    low = sum(1 for r in res if r["status"] == "BELOW_THRESHOLD")
    bad = len(res) - ok - low
    srcs = len({r["source_file"] for r in res if r["source_file"]})
    secs = int(time.time() - job["started"])

    parts = [f"""
<h1>Results</h1>
<p class="sub">{ok} of {len(res)} citations verified with screenshots &middot;
   finished in {secs//60}m {secs%60}s</p>
<div class="stats">
  <div class="stat"><b>{len(res)}</b><span>citations</span></div>
  <div class="stat"><b>{ok}</b><span>verified</span></div>
  <div class="stat"><b>{low}</b><span>below threshold</span></div>
  <div class="stat"><b>{bad}</b><span>no match</span></div>
  <div class="stat"><b>{srcs}</b><span>sources used</span></div>
</div>
<div class="tools">
  <a href="/zip?id={jid}"><button type="button">Download all screenshots (.zip)</button></a>
  <a href="/file?id={jid}&p=results/results.csv">results.csv</a>
  <a href="/file?id={jid}&p=results/results.json">results.json</a>
  <select id="filt" onchange="filt()">
    <option value="">Show all</option>
    <option value="OK">Verified only</option>
    <option value="BELOW_THRESHOLD">Below threshold</option>
    <option value="NO">Problems only</option>
  </select>
  <a href="/">New run</a>
</div>"""]

    for r in res:
        lab = r["label"] or ("ERROR" if r["status"].startswith("ERROR")
                             else r["status"] or "NO_MATCH")
        cls = lab if lab in ("EXACT", "STRONG", "REVIEW", "WEAK") else "NO_MATCH"
        meta = []
        if r["source_file"]:
            meta.append(f"source <code>{html.escape(r['source_file'])}</code>")
        if r["page"]:
            meta.append(f"page {r['page']}")
        if r["score"] != "":
            meta.append(f"score {r['score']}")
        if r["marker"]:
            meta.append(f"marker <code>{html.escape(r['marker'])}</code>")
        if r["status"] != "OK":
            meta.append(f"<b>{html.escape(r['status'])}</b>")

        shots = ""
        if r.get("match_image") or r.get("header_image"):
            cells = ""
            if r.get("match_image"):
                cells += (f"<div class='shot'><div class='cap'>Matched passage</div>"
                          f"<img loading='lazy' src='/file?id={jid}"
                          f"&p=results/{html.escape(r['match_image'])}'></div>")
            if r.get("header_image"):
                cells += (f"<div class='shot'><div class='cap'>Top of page "
                          f"{r['page']}</div><img loading='lazy' src='/file?id={jid}"
                          f"&p=results/{html.escape(r['header_image'])}'></div>")
            shots = f"<div class='shots'>{cells}</div>"

        matched = ""
        if r.get("matched_text") and r["status"] in ("OK", "BELOW_THRESHOLD"):
            matched = (f"<p class='meta'>Matched text: "
                       f"{html.escape(r['matched_text'][:300])}...</p>")

        parts.append(f"""
<div class="cite" data-st="{html.escape(r['status'])}">
  <h3>{html.escape(r['ref_id'])} <span class="pill {cls}">{html.escape(lab)}</span></h3>
  <div class="quote">{html.escape(r['citation_text'][:600])}</div>
  <p class="meta">{' &middot; '.join(meta) if meta else 'no source identified'}</p>
  {matched}{shots}
</div>""")

    parts.append("""
<script>
function filt(){
  const v=document.getElementById('filt').value;
  document.querySelectorAll('.cite').forEach(function(c){
    const s=c.dataset.st;
    let show = !v || (v==='NO' ? (s!=='OK'&&s!=='BELOW_THRESHOLD') : s===v);
    c.style.display = show ? '' : 'none';
  });
}
</script>""")
    return page("Results", "".join(parts))


# --------------------------------------------------------------- handler

class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"

    def log_message(self, fmt, *a):
        sys.stderr.write("  %s\n" % (fmt % a))

    def handle_expect_100(self):
        """
        Some clients (curl, and browsers on large uploads) announce the body with
        `Expect: 100-continue` and wait for permission before sending it. Without
        an explicit continue the upload stalls, so acknowledge and flush it.
        """
        self.send_response_only(100)
        self.end_headers()
        self.wfile.flush()
        return True

    def _send(self, code, body, ctype="text/html; charset=utf-8", extra=None):
        if isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        u = urlparse(self.path)
        q = parse_qs(u.query)
        jid = (q.get("id") or [""])[0]

        if u.path == "/":
            return self._send(200, view_index())
        if u.path == "/progress":
            return self._send(200, view_progress(jid))
        if u.path == "/results":
            return self._send(200, view_results(jid))
        if u.path == "/status":
            job = get_job(jid) or {"state": "missing"}
            job.pop("results", None)
            return self._send(200, json.dumps(job), "application/json")
        if u.path == "/file":
            job = get_job(jid)
            if not job:
                return self._send(404, "no such run", "text/plain")
            rel = unquote((q.get("p") or [""])[0]).replace("\\", "/")
            path = os.path.normpath(os.path.join(job["dir"], rel))
            if not path.startswith(os.path.normpath(job["dir"])) \
                    or not os.path.isfile(path):
                return self._send(404, "not found", "text/plain")
            ct = ("image/png" if path.endswith(".png") else
                  "text/csv" if path.endswith(".csv") else
                  "application/json" if path.endswith(".json") else
                  "application/octet-stream")
            with open(path, "rb") as f:
                return self._send(200, f.read(), ct)
        if u.path == "/zip":
            job = get_job(jid)
            if not job:
                return self._send(404, "no such run", "text/plain")
            buf = io.BytesIO()
            root = os.path.join(job["dir"], "results")
            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
                for dp, _, fs in os.walk(root):
                    for f in fs:
                        full = os.path.join(dp, f)
                        z.write(full, os.path.relpath(full, root))
            return self._send(200, buf.getvalue(), "application/zip",
                              {"Content-Disposition":
                               f'attachment; filename="citecheck_{jid}.zip"'})
        return self._send(404, "not found", "text/plain")

    def do_POST(self):
        if urlparse(self.path).path != "/run":
            return self._send(404, "not found", "text/plain")

        ctype = self.headers.get("Content-Type", "")
        m = re.search(r"boundary=(?:\"([^\"]+)\"|([^;]+))", ctype)
        if not m:
            return self._send(400, "expected multipart form", "text/plain")
        boundary = (m.group(1) or m.group(2)).strip().encode()

        length = int(self.headers.get("Content-Length", 0))
        if length > MAX_UPLOAD:
            return self._send(413, "upload too large", "text/plain")

        body, remaining = b"", length
        while remaining > 0:
            chunk = self.rfile.read(min(1 << 20, remaining))
            if not chunk:
                break
            body += chunk
            remaining -= len(chunk)

        fields = parse_multipart(body, boundary)

        def val(name, default):
            v = fields.get(name)
            return v[0][1].decode("utf-8", "replace").strip() if v else default

        papers = [p for p in fields.get("paper", []) if p[0] and p[1]]
        refs = [p for p in fields.get("refs", []) if p[0] and p[1]]
        if not papers or not refs:
            return self._send(400, page("Missing files",
                              "<h1>Both a paper and at least one reference "
                              "are required</h1><p><a href='/'>Back</a></p>"))

        jid = new_job()
        d = get_job(jid)["dir"]

        paper_path = os.path.join(d, papers[0][0])
        with open(paper_path, "wb") as f:
            f.write(papers[0][1])
        for fn, data in refs:
            with open(os.path.join(d, "refs", fn), "wb") as f:
                f.write(data)

        try:
            threshold = float(val("threshold", "0.42"))
        except ValueError:
            threshold = 0.42
        try:
            dpi = int(val("dpi", "200"))
        except ValueError:
            dpi = 200
        opts = {"threshold": threshold, "dpi": dpi, "ocr": "ocr" in fields}

        threading.Thread(target=run_job, daemon=True,
                         args=(jid, paper_path, os.path.join(d, "refs"), opts)).start()

        return self._send(303, b"", "text/plain", {"Location": f"/progress?id={jid}"})


class Server(socketserver.ThreadingTCPServer):
    allow_reuse_address = True
    daemon_threads = True


def check_env():
    """Report missing pieces up front rather than failing mid-run."""
    problems = []
    try:
        import pdfplumber  # noqa: F401
    except ImportError:
        problems.append(("pdfplumber", "pip install pdfplumber", "required"))
    try:
        from PIL import Image  # noqa: F401
    except ImportError:
        problems.append(("Pillow", "pip install pillow", "required"))

    if not shutil.which("pdftoppm"):
        problems.append(("poppler (pdftoppm)",
                         "Windows: choco install poppler | Mac: brew install poppler "
                         "| Linux: apt install poppler-utils", "required"))
    if not shutil.which("tesseract"):
        problems.append(("tesseract",
                         "Windows: choco install tesseract | Mac: brew install tesseract "
                         "| Linux: apt install tesseract-ocr",
                         "needed for scanned/image PDFs"))
    if not (shutil.which("soffice") or shutil.which("libreoffice")):
        problems.append(("LibreOffice",
                         "https://www.libreoffice.org/download/",
                         "needed for .docx/.doc sources"))
    return problems


ENV_PROBLEMS = []


def serve_main():
    global ENV_PROBLEMS
    os.makedirs(RUNS, exist_ok=True)
    ENV_PROBLEMS = check_env()
    if ENV_PROBLEMS:
        print("\n  Missing dependencies:")
        for name, how, why in ENV_PROBLEMS:
            print(f"    - {name}  ({why})\n        {how}")
        blocking = [p for p in ENV_PROBLEMS if p[2] == "required"]
        if blocking:
            print("\n  Required components are missing; the tool cannot run yet.\n")
        else:
            print("\n  These are optional depending on your file types.\n")

    port = int(os.environ.get("PORT", PORT))
    host = os.environ.get("HOST", HOST)
    with Server((host, port), Handler) as srv:
        print(f"citecheck running at http://{host}:{port}")
        print("press ctrl-c to stop")
        try:
            srv.serve_forever()
        except KeyboardInterrupt:
            print("\nstopped")



def cli_main():
    ap = argparse.ArgumentParser(description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)

    p0 = sub.add_parser("paper", help="paper + reference files -> screenshots (main mode)")
    p0.add_argument("--paper", required=True, help="your paper (docx/pdf/txt/csv)")
    p0.add_argument("--refs", required=True, nargs="+",
                    help="reference files and/or folders containing them")
    p0.add_argument("--outdir", default="results")
    p0.add_argument("--dpi", type=int, default=200)
    p0.add_argument("--threshold", type=float, default=0.42)
    p0.add_argument("--topn", type=int, default=DEFAULT_TOPN)
    p0.set_defaults(func=cmd_paper)

    p1 = sub.add_parser("run", help="retrieve + screenshot from an explicit manifest")
    p1.add_argument("--manifest", required=True)
    p1.add_argument("--outdir", default="results")
    p1.add_argument("--dpi", type=int, default=200)
    p1.add_argument("--threshold", type=float, default=0.42)
    p1.add_argument("--topn", type=int, default=DEFAULT_TOPN)
    p1.set_defaults(func=cmd_run)

    p2 = sub.add_parser("candidates", help="stage 1: emit candidates for review")
    p2.add_argument("--manifest", required=True)
    p2.add_argument("--out", default="candidates.json")
    p2.add_argument("--topn", type=int, default=DEFAULT_TOPN)
    p2.set_defaults(func=cmd_candidates)

    p3 = sub.add_parser("render", help="stage 2: screenshot adjudicated matches")
    p3.add_argument("--manifest", required=True)
    p3.add_argument("--decisions", required=True)
    p3.add_argument("--outdir", default="results")
    p3.add_argument("--dpi", type=int, default=200)
    p3.add_argument("--topn", type=int, default=DEFAULT_TOPN)
    p3.set_defaults(func=cmd_render)

    # Shared options
    for p in (p0, p1, p2, p3):
        p.add_argument("--no-ocr", action="store_true",
                       help="skip OCR fallback on image-based pages")
        p.add_argument("--ocr-dpi", type=int, default=OCR_DPI)
    for p in (p0, p1, p3):
        p.add_argument("--header-page", choices=["match", "first"], default="match",
                       help="'match' = top of the matched page (right for compiled "
                            "docs holding several papers); 'first' = page 1")

    args = ap.parse_args()
    args.func(args)



# ============================================================================
# PART 3 - ENTRY POINT
# ============================================================================

CLI_COMMANDS = {"paper", "run", "candidates", "render"}


def main():
    """No arguments -> web interface. Otherwise fall through to the CLI."""
    argv = sys.argv[1:]
    if argv and argv[0] in CLI_COMMANDS:
        return cli_main()
    if argv and argv[0] in ("-h", "--help"):
        print(__doc__)
        return
    if argv and argv[0] not in ("serve", "web", "ui"):
        print(f"unknown command: {argv[0]}\n")
        print(__doc__)
        return sys.exit(2)
    return serve_main()


if __name__ == "__main__":
    main()
