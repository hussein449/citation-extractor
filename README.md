# citecheck

**Why:** checking that every citation in a paper actually says what you claim it says
means opening dozens of PDFs and hunting for one sentence in each. This does that
pass for you and produces the screenshot evidence.

Upload your paper and its reference files. For every citation, the tool works out
which reference it points to, finds the supporting passage inside it, and saves two
screenshots:

- **`match.png`** — the supporting passage, highlighted in yellow, with context
- **`header.png`** — the top of that page: journal, title, authors

---

## Quick start

```
python citecheck.py
```

Opens a web interface at <http://localhost:8000>. Everything runs on your own
machine — nothing is uploaded anywhere.

1. **Your paper** — the document containing the citations (`.docx`, `.pdf`, `.txt`)
2. **Reference files** — select all of them at once (Ctrl-A in the file dialog)
3. **Run check**

Results appear as one card per citation: label, source file, page number, and both
screenshots side by side. Click any image to enlarge. Filter to problems only, or
download everything as a zip.

Output lands in `runs/<id>/results/`:

```
cite_001/match.png     cite_001/header.png
cite_002/match.png     cite_002/header.png
results.csv            results.json
```

---

## Installing

**Python packages:**

```
python -m pip install pdfplumber pillow python-docx
```

**External programs** (ordinary apps, not Python packages):

| what | needed for | where |
|---|---|---|
| **Poppler** | required — renders PDF pages to images | [poppler-windows releases](https://github.com/oschwartz10612/poppler-windows/releases) · `brew install poppler` · `apt install poppler-utils` |
| **Tesseract** | scanned / image-based PDFs | [UB Mannheim build](https://github.com/UB-Mannheim/tesseract/wiki) · `brew install tesseract` · `apt install tesseract-ocr` |
| **LibreOffice** | reading `.doc` / `.docx` sources | [libreoffice.org](https://www.libreoffice.org/download/) |

On Windows these must be on your PATH. Add the folder containing the `.exe` to the
**Path** variable (select `Path` → Edit → New — don't create a new variable), then
restart your editor. Verify with `pdftoppm -h` and `tesseract --version`.

The tool checks all of this at startup and tells you exactly what's missing.

---

## How it works

**1. Pull the citations out of the paper.** Sentences containing a citation marker —
`(Smith, 2019)` or `[12]` — are extracted automatically. A CSV manifest with explicit
`ref_id, citation_text, file_path` columns also works if you'd rather map them by hand.

**2. Decide which reference each citation belongs to.** Two signals combine:

- *The marker.* `(Elkhrachy, 2015)` is parsed into author + year and matched against
  each reference's title block. A hit on the front page counts full weight; a hit
  deeper in counts half, so compiled files holding several papers still resolve.
- *The content.* The claim's wording is compared against every passage.

Content leads, metadata breaks ties — so numeric markers like `[12]` still work.

**3. Locate the passage.** A three-stage search, cheapest first:

1. coarse sweep across the document scoring word overlap only
2. dense re-scan around the leading peaks, still overlap only
3. full similarity scoring on the handful of finalists

**4. Screenshot it.** The page is rendered, the matched words highlighted, and the
region cropped with surrounding lines for context.

---

## Reading the scores

| label | score | meaning |
|---|---|---|
| EXACT | ≥ 0.85 | near-verbatim quote |
| STRONG | ≥ 0.62 | same claim, minor rewording |
| REVIEW | ≥ 0.42 | probably right — confirm it |
| WEAK | ≥ 0.25 | correct passage likely found, but reworded heavily |
| NO_MATCH | < 0.25 | nothing found |

**The score measures wording overlap, not truth.** Matching is lexical, so it cannot
know that "payments in kind" and "payment in goods" mean the same thing.

This matters in practice. On the bundled Rome test set, every one of ten citations was
routed to the correct reference and the correct passage — but the heavily paraphrased
ones scored 0.23–0.41, because nearly every distinctive word had been swapped for a
synonym. A deliberately fabricated claim scored 0.06.

So a low score means *"I found this but can't prove it"*, not *"this is wrong"*. If your
writing paraphrases a lot, set the threshold to **0.25–0.30** and glance at the WEAK
screenshots — the highlight is usually sitting exactly on the right sentence.

For heavy paraphrasing there's also a two-stage mode where the tool shortlists
candidate passages and you (or an LLM) pick the correct one before screenshots are
taken:

```
python citecheck.py candidates --manifest manifest.csv --out candidates.json
# set "chosen" to the index of the passage that really supports each claim
python citecheck.py render --manifest manifest.csv --decisions candidates.json --outdir results
```

---

## Scanned PDFs

Pages with almost no embedded text are sent to OCR automatically, and word positions
are mapped back to PDF coordinates so highlighting still lines up.

OCR results are cached in `~/.citecheck_cache/`, keyed by **file content** — the first
pass over a document is slow (~15s/page), later runs are instant, and renaming a file
doesn't invalidate its cache.

---

## Command line

```bash
# same as the web interface
python citecheck.py paper --paper mypaper.docx --refs refs/ --outdir results

# explicit citation -> file mapping
python citecheck.py run --manifest manifest.csv --outdir results
```

Flags: `--threshold 0.42` · `--dpi 200` · `--topn 3` · `--no-ocr` ·
`--header-page match|first`

---

## Tech used

| | |
|---|---|
| **Language** | Python 3.8+, single file, no framework |
| **PDF text + coordinates** | `pdfplumber` |
| **Page rendering** | Poppler (`pdftoppm`) |
| **Image crop / highlight** | `Pillow` |
| **OCR** | Tesseract, via TSV output for word bounding boxes |
| **Format conversion** | LibreOffice headless |
| **Word documents** | `python-docx` |
| **Matching** | IDF-weighted term overlap + `difflib` sequence similarity, with light suffix stemming |
| **Web interface** | Python standard library `http.server` — no Flask, no install |
| **Concurrency** | background worker thread, polled progress; OCR pages run in parallel |

---

## Design notes

Things that turned out to matter, recorded so they don't get undone:

- **`header.png` comes from the matched page, not page 1.** Compiled reference files
  often hold several papers, so page 1 belongs to a different study.
- **`difflib` runs only on finalists.** Scoring every candidate window with it made a
  small document take 2.8 seconds; a real library would have taken over an hour.
  Restricting it to the shortlist made this 67× faster with identical results.
- **`autojunk=False` on `SequenceMatcher`.** The default treats frequent characters as
  junk on sequences over 200 long, which silently destroys the ratio on real passages.
- **Words are grouped into lines before ordering.** OCR output varies by a pixel or two
  within a line; naive top-to-bottom sorting scrambles the reading order.
- **The web server acknowledges `Expect: 100-continue`.** Without it, uploads from some
  clients stall forever.
