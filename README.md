# doc-forge

> Universal Zero-Dependency Document-to-Markdown Pipeline

Universal, zero-dependency document-to-Markdown conversion skill for LLM and RAG pipelines. Converts PDF, DOCX, PPTX, XLSX, HTML, CSV, JSON, XML, IPYNB, EPUB, EML/MSG, ZIP, images, audio, and web pages into clean, structure-preserving Markdown across Shell, Native Vision, and Text-Only runtimes.

## Video Explainer

Watch the 12-second animated walkthrough in [`assets/explainer.mp4`](assets/explainer.mp4):

<video src="assets/explainer.mp4" controls width="100%" poster="assets/architecture.png">
  Your browser or viewer does not support embedded video. Open <a href="assets/explainer.mp4">assets/explainer.mp4</a> directly.
</video>

## Architecture Pipeline

![doc-forge Architecture Pipeline](assets/architecture.png)

| Stage | Phase | Responsibility |
| :--- | :--- | :--- |
| **01. Magic-Byte & Type Sniffing** | `DETECT` | Identify true file format before routing — never trust extensions alone. |
| **02. Mode-Adaptive Extraction** | `EXTRACT` | Select optimal extraction path based on runtime capabilities and layout. |
| **03. Layout, Table & Formula Repair** | `STRUCTURE` | Reconstruct reading order, merged tables, and scientific notation. |
| **04. RAG-Ready Markdown Output** | `EMIT` | Output clean, token-efficient Markdown with preserved hierarchy. |

## Two-Tier Priority Routing & 3 Execution Modes

![doc-forge Capabilities & Taxonomy](assets/capabilities.png)

### Execution Modes & OCR Gate

- **`SHELL MODE` — Programmatic Extraction**: Deterministic stdlib/local parsing for Office OOXML, PDFs, HTML, notebooks, and structured data.
- **`VISION MODE` — Native Visual Inspection**: Triggered by the scanned-page OCR gate for image-heavy PDFs, charts, stamps, and handwritten notes.
- **`TEXT MODE` — Text-Only Normalization**: Clean structural repair for pasted text, transcripts, HTML fragments, and raw logs.
- **`SAFETY GATE` — Archive & Size Guardrails**: Enforces zip-bomb decompression ratios and file-count caps on nested ZIP containers.

### Converter Priority & Normalization Rules

| Capability | Feature | Description |
| :--- | :--- | :--- |
| `P0 OFFICE` | **PDF, DOCX, PPTX, XLSX** | Preserves headings, slide speaker notes, sheet boundaries, and cell formatting. |
| `P0 WEB+DATA` | **HTML, IPYNB, JSON, XML** | Strips chrome/nav clutter while preserving code cells, outputs, and schemas. |
| `P0 MEDIA` | **Images, Audio, EPUB, EML** | Extracts visual tables, transcripts, book chapters, and email headers/bodies. |
| `P10 FALLBACK` | **ZIP & Plain Text** | Safe recursive unpacking with guardrails and encoding-resilient text normalization. |
| `TABLES` | **Merged-Cell Expansion** | Expands rowspan/colspan into Markdown grids or falls back to clean HTML tables. |
| `STEM + CJK` | **Formulas & Vertical Text** | Normalizes LaTeX, mhchem, SMILES, and multi-column or vertical CJK layouts. |

## Quickstart

```bash
# Load SKILL.md in any agent runtime (Shell, Vision, or Text-Only)
1. Sniff magic bytes -> Priority 0 specific converter
2. Run scanned-page OCR gate & merged-table expansion
-> Clean, layout-preserved Markdown ready for LLM & RAG
```

## Execution Contract & Outputs

- **Architecture**: Pure-Markdown universal skill (SKILL.md) — zero mandatory external dependencies
- **Supported Formats**: PDF, DOCX, PPTX, XLSX, HTML, CSV, JSON, XML, IPYNB, EPUB, EML/MSG, ZIP, Images, Audio
- **Quality Guarantees**: Layout-first reading order | Scanned-page OCR gate | Lossless merged-table reconstruction

## Repository Structure

```text
doc-forge/
├── README.md
├── SKILL.md
├── assets/architecture.png
├── assets/capabilities.png
├── assets/explainer.mp4
```

See [`SKILL.md`](SKILL.md) for the complete operational specification and agent workflow instructions.
