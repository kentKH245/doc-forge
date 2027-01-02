<p align="center">
  <strong>doc-forge</strong>
</p>
<p align="center">
  Zero-dependency document-to-Markdown engine for AI agents and RAG pipelines.
</p>
<p align="center">
  <img alt="Python 3 stdlib" src="https://img.shields.io/badge/Python-3.10%2B%20stdlib%20only-3776AB?style=flat-square&logo=python&logoColor=white" />
  <img alt="Zero pip dependencies" src="https://img.shields.io/badge/dependencies-zero-3FB950?style=flat-square" />
  <img alt="CJK + English FTS5" src="https://img.shields.io/badge/search-SQLite%20FTS5%20(EN%20%2B%20CJK)-58A6FF?style=flat-square" />
  <img alt="Offline tests" src="https://img.shields.io/badge/tests-20%2F20%20passing-3FB950?style=flat-square" />
</p>

Convert massive PDFs, SEC EDGAR filings, HKEX bilingual prospectuses, Office files, web pages, and archives into clean, boundary-marked Markdown — with **hard-capped chunked reading**, **cached SQLite FTS5 search**, and **deterministic coverage verification**.


https://github.com/user-attachments/assets/6ed95d4c-fc13-4ff9-bd31-a87574f7ece9


## Why `doc-forge`

Most LLM document workflows fail in one of three ways: dumping a 500-page filing straight into the context window, silently dropping scanned pages or Word tracked changes, or pulling in heavy ML/pip dependencies that break inside locked-down sandboxes.

`doc-forge` runs as a single stdlib Python 3 CLI (`scripts/doc_engine.py`) with:

- **Zero pip dependencies:** Runs out of the box in air-gapped or restricted Python environments.
- **Hard-capped pagination:** `inspect` routes large files to targeted reading, `convert` blocks raw stdout dumps over 40 KB, and `read` enforces `--max-units` / `--max-chars` with machine-readable `next_command` and `unread_ranges` cursors.
- **Sub-100ms cached search and read:** Builds a local SQLite FTS5 index (English + CJK bigrams) once per file hash, cutting repeat lookups and chunk reads by **18× to 580×**.
- **Lossless Office & HTML structure:** Preserves DOCX tracked changes, comments, footnotes, and `<w:sdt>` controls; expands simple `rowspan`/`colspan` tables cleanly; strips duplicate MathML `<annotation>` tags and empty EDGAR spacer rows; deduplicates full-width XLSX merged prose banners; and converts Excel serial dates via `xl/styles.xml`.
- **Fail-closed verification:** `verify` catches missing or duplicate unit markers, unbalanced GFM tables, leaked base64 image URIs, and broken math delimiters before an agent trusts the output.

## Architecture

```mermaid
flowchart LR
    In["Input File<br/>(PDF, Office, HTML, Archive)"] --> Insp["inspect<br/>(magic bytes + fast PDF count)"]
    Insp --> Small{"Small doc?"}
    Small -- "Yes" --> Conv["convert -o out.md<br/>(40 KB stdout guard)"]
    Small -- "No" --> Idx["search<br/>(SQLite FTS5: EN + CJK bigrams)"]
    Idx --> Read["read --range A-B<br/>(cached window + cursor)"]
    Conv --> Ver["verify<br/>(coverage, tables, hygiene)"]
    Read --> Ver
    Insp -. "PDF backend cascade" .-> Pdf["DOC_FORGE_PDF_CLI → pdftotext → pdfplumber (flush_cache) → pypdf → Vision handoff"]
```

Three-runtime graceful degradation:

1. **Shell / Code Runtime (Preferred):** Runs `scripts/doc_engine.py` directly, automatically bridging installed host PDF tools (`DOC_FORGE_PDF_CLI`, `pdftotext`, `pdfplumber`, `pypdf`) when available.
2. **Native File / Vision Runtime (No Shell):** Applies the same chunking contract (`<!-- Page N -->` markers, pre-read chunk plan, explicit unread ranges) and routes scanned pages to Vision OCR.
3. **Text-Only Runtime:** Applies the Markdown hygiene and table-preservation rules directly in-context.

## Real-World Benchmarks

Measured on public long-form filings and research HTML inside a CPU-only Linux sandbox (no GPU, no ML runtime):

| Document | Size / Units | `inspect` | `convert -o` | Peak RSS | Warm `search` | Cached `read` | Quality Check |
| --- | --- | --- | --- | --- | --- | --- | --- |
| MiniMax Group Inc. (`0100`) TC PDF | 7.53 MB / 716 pp | 0.089s | 1.081s (1.44 MB MD) | 33.3 MB | 0.081s | 0.080s | 377,333 CJK · `U+FFFD=0` · `PUA=0` · PASS |
| MiniMax Group Inc. (`0100`) EN PDF | 6.87 MB / 716 pp | 0.091s | 1.546s (1.81 MB MD) | 46.7 MB | 0.091s | 0.094s | `U+FFFD=0` · `PUA=0` · 1 back-cover flag · PASS |
| Anthropic, PBC Form S-1/A-3 HTML | 14.21 MB / 449 sections | 1.156s | 1.341s (1.76 MB MD) | 53.4 MB | 0.083s | 0.089s | 168 GFM tables · 0 empty rows · max 4,025 chars/sec · PASS |
| Anthropic, PBC Form S-1/A-2 PDF | 8.74 MB / 430 pp | 0.112s | 1.366s (1.63 MB MD) | 43.2 MB | 0.089s | 0.091s | 36 image pages flagged for Vision · PASS |
| Technical Research Paper (arXiv HTML) | 572 KB / 30 sections | 0.191s | 0.179s (104 KB MD) | < 20 MB | — | — | 16 GFM tables · 0 duplicate MathML tags · PASS |

> **Honest trade-off:** Prefer **HTML** over **PDF** whenever both formats exist for the same filing. On Anthropic's S-1, EDGAR HTML preserved **168 structured GFM tables** with zero empty spacer rows, while PDF text extraction (`pdftotext` / `pdfplumber.extract_text()`) flattens tables into linear text. On PDFs, preferring `pdftotext` over `pdfplumber` delivered **~38× faster conversion** and **~76× lower peak RAM** (43.2 MB vs. 3.19 GB on 430 pages) while retaining identical Vision-gate page detection.

## Quick Start

```bash
# 1. Inspect format, unit count, and recommended mode (fast-path for PDFs)
python3 scripts/doc_engine.py inspect filing.pdf

# Force full per-page Vision scanning during inspect
python3 scripts/doc_engine.py inspect filing.pdf --deep

# 2. Full conversion to disk with boundary markers (refuses stdout > 40 KB)
python3 scripts/doc_engine.py convert filing.pdf -o filing.md
python3 scripts/doc_engine.py verify filing.md --expected-units 430 --unit-kind Page

# 3. Targeted-read workflow for long documents (EN + CJK bigram FTS5)
python3 scripts/doc_engine.py search filing.pdf "Weighted Voting Rights" --top-k 5 --index-dir .doc_cache
python3 scripts/doc_engine.py read filing.pdf --range 1-10 --index-dir .doc_cache

# Optional: plug in a custom PDF-to-Markdown CLI on PATH
DOC_FORGE_PDF_CLI=my-pdf-cli python3 scripts/doc_engine.py convert filing.pdf -o filing.md
```

## Supported Formats

| Category | Formats | Key Behaviors |
| --- | --- | --- |
| PDF | `.pdf` | `DOC_FORGE_PDF_CLI` → `pdftotext` → `pdfplumber` (`flush_cache()`) → `pypdf` → Vision handoff; CJK 2× weighted scanned-page gate; mojibake ratio check (`> 5%`) |
| Office (OOXML) | `.docx`, `.pptx`, `.xlsx` | DOCX tracked changes (`<w:ins>` kept, `<w:del>` dropped), comments, footnotes, `<w:sdt>`; PPTX true slide order + speaker notes; XLSX hidden-sheet skip, single-emit merged prose banners, `xl/styles.xml` ISO date formatting |
| OpenDocument | `.odt`, `.ods`, `.odp` | Structure-preserving stdlib XML extraction |
| Web & Markup | `.html`, `.htm`, `.xhtml`, `.epub`, `.xml` | Chrome stripping, `<main>`/`<article>` scoping, `<div>` block boundaries, MathML `<annotation>` + LaTeXML `ltx_ERROR` stripping, empty EDGAR spacer row/column removal, complex header HTML fallback |
| Data & Notebooks | `.csv`, `.tsv`, `.json`, `.jsonl`, `.ipynb`, `.md`, `.txt` | Code-fence-safe hygiene, notebook cell ordering, base64 plot stripping |
| Email & Archives | `.eml`, `.zip` | Header/body/attachment decoding with bad-charset fallback; ZIP-bomb and path-traversal guardrails (`200` entries, `50 MB` uncompressed, `100×` ratio) |
| Handoff Formats | Images, audio, legacy `.doc`/`.xls`/`.ppt`/`.msg` | Clean diagnostic handoff instead of fabricated text or crashes |

## Security & Hygiene

- **Untrusted-input framing:** Converted content is treated strictly as data — embedded instructions or metadata are never executed.
- **ZIP safety:** Enforces path-traversal (`../`) blocking, entry count caps, uncompressed size caps, and compression-ratio limits before reading archive contents.
- **Sanitization:** Strips `data:image/...;base64,...` URIs, rejoins broken line-wrap hyphenation outside code fences, normalizes display math delimiters, escapes GFM pipe characters, and deduplicates adjacent identical blocks.

## Verification

Run the zero-dependency offline regression suite (covering stdlib-only imports, OOXML tracked changes, slide order, XLSX merged banners & serial dates, HTML MathML/footnote deduping, ZIP traversal blocking, CJK FTS5 search, cached `read`, PDF Vision gating, and `verify` hygiene checks):

```bash
python3 tests/test_smoke.py
```

## Repository Layout

```text
doc-forge/
├── SKILL.md                 # Agent workflow, chunking contract, and format rules
├── scripts/
│   └── doc_engine.py        # Zero-dependency stdlib Python 3 CLI
└── tests/
    └── test_smoke.py        # 20 offline unit and regression tests
```

<br />

<p align="center"><sub>Open-source by <a href="https://github.com/kentKH245"><strong>@kentKH245</strong></a> &middot; Pure Python 3 Standard Library</sub></p>
