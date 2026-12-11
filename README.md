# doc-forge

Universal, zero-dependency document-to-Markdown conversion skill for AI agents, LLM workflows, and RAG pipelines.

`doc-forge` turns heterogeneous files, archives, and web pages into clean, token-efficient Markdown—without requiring external OCR servers, GPU weights, or proprietary SDKs. It adapts automatically to your agent's runtime (Python shell, native file/vision, or text-only chat).

## Key Capabilities

- **11+ Format Families with Two-Tier Priority Routing:** PDF, DOCX, PPTX, XLSX/XLS/CSV, HTML/URLs, Jupyter Notebooks (`.ipynb`), Images & embedded charts, Audio, EPUB/EML/MSG, JSON/XML, and recursive ZIP archives.
- **Complex Merged Tables:** Deterministically expands `rowspan` and `colspan` into balanced GFM tables (escaping `\` and `|`, preserving `<br>` line wraps) and supports a compact HTML `<table>` fallback when deeply nested multi-level financial or academic headers would lose structure.
- **Math & Scientific Hygiene:** Normalizes display formulas into clean `$$\n...\n$$` blocks (stripping accidental ` ```latex ` fences and nested inner `$` delimiters, keeping trailing equation numbers intact), formats chemical equations in LaTeX `mhchem` (`\ce{...}`), and emits molecular structures as portable ` ```smiles ` code blocks.
- **Layout-First Reading Order & CJK Support:** Handles multi-column academic papers, newspapers, sidebars, A3 spreads, handwriting, and right-to-left vertical CJK text with block-completeness checks and preserved `#`–`######` heading hierarchy.
- **Rich Document Taxonomy & Hygiene:** Standardizes captions (`*<caption>*`), footnotes (`[^n]: ...`), corporate stamps/seals (`[Stamp: <text>]`), opt-in running header/footer retention, cross-category duplicate suppression, and base64 data-URI stripping.
- **Security-First Defaults:** Treats all converted document text as untrusted data (prompt-injection resistant), rejects ZIP path traversal (`../`), strips active web chrome, and never routes private files to external OCR endpoints.

## Repository Layout

```text
doc-forge/
├── SKILL.md                 # Core pure-Markdown agent skill (drop-in portable)
├── README.md                # Documentation and usage guide
├── LICENSE                  # MIT License
└── tests/
    └── test_doc_forge.py    # 8-case standalone adversarial stress-test suite
```

## Installation & Usage

Drop `SKILL.md` into your agent's skill directory (e.g., Gemini Skills, Claude Code `.claude/skills/doc-forge/`, Cursor, or any Agent Skills-compatible runner).

Example prompts:
- `"Convert this quarterly filing PDF into clean Markdown, keeping the consolidated balance sheet table intact."`
- `"Ingest this ZIP archive of DOCX, XLSX, and scanned PNG contracts into Markdown for RAG."`
- `"Extract this research paper PDF with LaTeX formulas, captions, and footnotes preserved."`

## Running the Stress Tests

The bundled stress-test suite uses Python 3 standard library only (zero third-party dependencies):

```bash
python3 tests/test_doc_forge.py
```

It validates:
1. `SKILL.md` frontmatter, format coverage, upgraded rules, and negative regressions
2. Complex `rowspan`/`colspan` financial table -> rectangular GFM with pipe/backslash escaping
3. Deeply nested 3-tier merged header table -> compact HTML `<table>` fallback
4. Adversarial formula normalization (nested `$...$` + trailing equation numbers, `mhchem`, portable `smiles`)
5. Rich element taxonomy (default vs. opt-in headers/footers, captions, `[^n]:` footnotes, bilingual CJK stamps)
6. Layout-first reading order and exact block-completeness permutation
7. Cross-category duplicate suppression, base64 URI stripping, and whitespace normalization
8. Right-to-left vertical CJK ordering and English line-break hyphenation rejoining

## Acknowledgements & License

Inspired by the architecture of Microsoft MarkItDown and public document-parsing conventions from SoMark OXR (no external code copied). Released under the [MIT License](LICENSE).
