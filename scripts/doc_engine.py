#!/usr/bin/env python3
"""doc-forge: Zero-dependency stdlib Python 3 document-to-Markdown engine (v2.0.0).

Pure Python 3 stdlib (zero pip dependencies required).
Provides 5 subcommands:
  inspect  - Magic-byte format detection, TOC/outline, unit count, backend probe
  read     - Hard-capped chunked reading with machine-readable next_command cursor
  convert  - Full conversion to disk with boundary markers and post-processing hygiene
  search   - Local SQLite FTS5 search (EN + CJK bigrams) returning exact locators
  verify   - Deterministic coverage, GFM table, math delimiter, and base64 verifier

Exit codes:
  0 - PASS / OK
  1 - FAIL / Verification or runtime error
  2 - SECURITY / UNSUPPORTED / HANDOFF REQUIRED
"""

from __future__ import annotations

import argparse
import os
from datetime import datetime, timedelta
import csv
import email
import email.parser
import email.policy
import hashlib
import html as html_mod
import importlib.util
import io
import json
import posixpath
import re
import shlex
import shutil
import sqlite3
import struct
import subprocess
import sys
import tempfile
import unicodedata
import wave
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

VERSION = "2.0.7"

# Hard defaults for pagination & security guardrails
DEFAULT_MAX_UNITS = 10
DEFAULT_MAX_CHARS = 15000
CHUNK_TRIGGER_UNITS = 15
CHUNK_TRIGGER_BYTES = 40_000
ZIP_MAX_ENTRIES = 200
ZIP_MAX_UNCOMPRESSED_BYTES = 50 * 1024 * 1024
ZIP_MAX_COMPRESSION_RATIO = 100.0
PDF_SCANNED_MIN_CHARS = 30
PDF_MOJIBAKE_RATIO = 0.05

CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")
BASE64_URI_RE = re.compile(r"data:image/[a-zA-Z0-9.+-]+;base64,[A-Za-z0-9+/=\s]{16,}")
UNIT_MARKER_RE = re.compile(r"<!--\s*(Page|Slide|Sheet|Chapter|Section|Entry|Chunk)\s+(\d+)\s*-->")

# XML Namespaces
NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_X = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_ODF_TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
NS_ODF_TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"


@dataclass
class DocUnit:
    unit_num: int
    unit_kind: str
    locator: str
    title: str
    markdown: str
    needs_vision: bool = False
    vision_reason: str = ""


@dataclass
class ParsedDoc:
    path: str
    fmt: str
    encoding: str
    size_bytes: int
    unit_kind: str
    units: list[DocUnit] = field(default_factory=list)
    metadata: dict[str, Any] = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)
    backend_used: str = "stdlib"


def emit(code: int, payload: dict[str, Any], pretty: bool = False) -> int:
    if pretty:
        print(json.dumps(payload, ensure_ascii=False, indent=2))
    else:
        print(json.dumps(payload, ensure_ascii=False, separators=(",", ":")))
    return code


# ---------------------------------------------------------------------------
# Backend Detection & Magic-Byte Format Sniffing
# ---------------------------------------------------------------------------

def detect_optional_backends() -> dict[str, bool]:
    return {
        "external_pdf_cli": bool(os.environ.get("DOC_FORGE_PDF_CLI") and shutil.which(os.environ["DOC_FORGE_PDF_CLI"])),
        "pdftotext": shutil.which("pdftotext") is not None,
        "pdfplumber": importlib.util.find_spec("pdfplumber") is not None,
        "pypdf": importlib.util.find_spec("pypdf") is not None,
        "pypdfium2": importlib.util.find_spec("pypdfium2") is not None,
    }


def detect_encoding(blob: bytes) -> str:
    if blob.startswith(b"\xef\xbb\xbf"):
        return "utf-8-sig"
    if blob.startswith((b"\xff\xfe", b"\xfe\xff")):
        return "utf-16"
    try:
        blob[:65536].decode("utf-8")
        return "utf-8"
    except UnicodeDecodeError:
        return "latin-1"


def decode_bytes(blob: bytes) -> tuple[str, str]:
    enc = detect_encoding(blob)
    return blob.decode(enc, errors="replace"), enc


def detect_format(path: Path) -> str:
    ext = path.suffix.lower()
    try:
        head = path.read_bytes()[:4096]
    except OSError:
        return "unknown"

    if head.startswith(b"%PDF-"):
        return "pdf"
    if head.startswith(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"):
        return "legacy_ole"
    if head.startswith(b"\x89PNG\r\n\x1a\n") or head.startswith(b"\xff\xd8\xff") or head.startswith((b"GIF87a", b"GIF89a")):
        return "image"
    if head.startswith(b"RIFF") and len(head) >= 12:
        if head[8:12] == b"WEBP":
            return "image"
        if head[8:12] == b"WAVE":
            return "audio"
    if head.startswith((b"ID3", b"fLaC", b"OggS")):
        return "audio"

    if head.startswith(b"PK\x03\x04"):
        try:
            with zipfile.ZipFile(path, "r") as zf:
                names = set(zf.namelist())
                if "word/document.xml" in names:
                    return "docx"
                if "ppt/presentation.xml" in names:
                    return "pptx"
                if "xl/workbook.xml" in names:
                    return "xlsx"
                if "mimetype" in names:
                    mt = zf.read("mimetype").decode("ascii", errors="ignore").strip()
                    if "opendocument.text" in mt:
                        return "odt"
                    if "opendocument.spreadsheet" in mt:
                        return "ods"
                    if "opendocument.presentation" in mt:
                        return "odp"
                    if "epub" in mt:
                        return "epub"
                if "META-INF/container.xml" in names:
                    return "epub"
                return "zip"
        except zipfile.BadZipFile:
            pass

    if ext == ".ipynb":
        return "ipynb"
    if ext == ".eml":
        return "eml"
    if ext in (".html", ".htm", ".xhtml"):
        return "html"
    if ext == ".csv":
        return "csv"
    if ext == ".tsv":
        return "tsv"
    if ext == ".json":
        return "json"
    if ext == ".xml":
        return "xml"
    if ext in (".md", ".markdown"):
        return "markdown"
    if ext in (".txt", ".log", ".rst", ".tex"):
        return "text"

    # Content heuristic for extensionless files
    txt = head.decode("utf-8", errors="ignore").lstrip()
    if txt.lower().startswith(("<!doctype html", "<html")):
        return "html"
    if txt.startswith("{") and '"cells"' in txt:
        return "ipynb"
    if txt.startswith(("{", "[")):
        return "json"
    if txt.startswith("<?xml"):
        return "xml"
    return "text"


# ---------------------------------------------------------------------------
# GFM Table & Post-Processing Hygiene Helpers
# ---------------------------------------------------------------------------

def escape_gfm_cell(text: str) -> str:
    s = text.replace("\r\n", "\n").replace("\r", "\n").strip()
    s = s.replace("\\", "\\\\").replace("|", "\\|")
    s = re.sub(r"\n+", "<br>", s)
    return s


def render_gfm_table(rows: list[list[str]]) -> str:
    if not rows:
        return ""
    col_count = max(len(r) for r in rows)
    if col_count == 0:
        return ""
    norm_rows = [
        [escape_gfm_cell(c) for c in (r + [""] * (col_count - len(r)))]
        for r in rows
    ]
    header = "| " + " | ".join(norm_rows[0]) + " |"
    sep = "| " + " | ".join(["---"] * col_count) + " |"
    body = ["| " + " | ".join(r) + " |" for r in norm_rows[1:]]
    return "\n".join([header, sep] + body)


def render_compact_html_table(grid_html_rows: list[list[tuple[str, int, int, bool]]]) -> str:
    lines = ["<table>"]
    for row in grid_html_rows:
        cells: list[str] = []
        for text, rs, cs, is_th in row:
            tag = "th" if is_th else "td"
            attrs = ""
            if rs > 1:
                attrs += f' rowspan="{rs}"'
            if cs > 1:
                attrs += f' colspan="{cs}"'
            safe = html_mod.escape(text.strip()).replace("\n", "<br>")
            cells.append(f"<{tag}{attrs}>{safe}</{tag}>")
        lines.append("<tr>" + "".join(cells) + "</tr>")
    lines.append("</table>")
    return "\n".join(lines)


def strip_running_headers_footers(units: list[DocUnit]) -> list[DocUnit]:
    """Strip identical leading/trailing lines repeating across >= 3 units."""
    if len(units) < 3:
        return units
    first_counts: dict[str, int] = {}
    last_counts: dict[str, int] = {}
    unit_lines: list[list[str]] = []
    for u in units:
        lines = [ln for ln in u.markdown.splitlines()]
        unit_lines.append(lines)
        non_empty = [ln.strip() for ln in lines if ln.strip()]
        if non_empty:
            first_counts[non_empty[0]] = first_counts.get(non_empty[0], 0) + 1
            last_counts[non_empty[-1]] = last_counts.get(non_empty[-1], 0) + 1

    strip_first = {k for k, v in first_counts.items() if v >= 3 and not k.startswith("#")}
    strip_last = {k for k, v in last_counts.items() if v >= 3 and not k.startswith("#")}

    cleaned: list[DocUnit] = []
    for u, lines in zip(units, unit_lines):
        out = list(lines)
        while out and not out[0].strip():
            out.pop(0)
        if len(out) > 1 and out[0].strip() in strip_first:
            out.pop(0)
        while out and not out[-1].strip():
            out.pop()
        if len(out) > 1:
            last_s = out[-1].strip()
            is_explicit_page_num = bool(re.fullmatch(r"Page\s*\d+(?:\s*/\s*\d+)?|\d+\s*/\s*\d+", last_s, re.I))
            is_seq_page_num = (u.unit_kind == "Page" and last_s.isdigit() and int(last_s) == u.unit_num)
            if last_s in strip_last or is_explicit_page_num or is_seq_page_num:
                out.pop()
        cleaned.append(DocUnit(
            unit_num=u.unit_num,
            unit_kind=u.unit_kind,
            locator=u.locator,
            title=u.title,
            markdown="\n".join(out).strip(),
            needs_vision=u.needs_vision,
            vision_reason=u.vision_reason,
        ))
    return cleaned


def _split_fenced_blocks(text: str) -> list[tuple[bool, str]]:
    """Split Markdown into alternating (is_code_fence, segment) tuples."""
    segs: list[tuple[bool, str]] = []
    pos = 0
    for m in re.finditer(r"(?m)^```[^\n]*\n[\s\S]*?^```[ \t]*$", text):
        if m.start() > pos:
            segs.append((False, text[pos : m.start()]))
        segs.append((True, m.group(0)))
        pos = m.end()
    if pos < len(text):
        segs.append((False, text[pos:]))
    return segs


def sanitize_markdown(text: str) -> str:
    # 1. Strip base64 data URIs everywhere
    text = re.sub(
        r"!\[([^\]]*)\]\(" + BASE64_URI_RE.pattern + r"\)",
        r"![\1]()",
        text,
    )
    text = BASE64_URI_RE.sub("[base64-image-stripped]", text)

    # 2. Clean accidental ```latex fences wrapping display math before protecting other fences
    def _clean_latex_fence(m: re.Match[str]) -> str:
        inner = m.group(1).strip()
        inner = re.sub(r"^\$\$|\$\$$", "", inner).strip()
        inner = re.sub(r"^\\\[|\\\]$", "", inner).strip()
        return f"$$\n{inner}\n$$"

    text = re.sub(r"```latex\s*\n([\s\S]*?)\n```", _clean_latex_fence, text)

    def _clean_display_math(m: re.Match[str]) -> str:
        body = m.group(1).strip()
        tag_m = re.search(r"\s*\((\d+)\)\s*$", body)
        tag = ""
        if tag_m and "\\tag{" not in body:
            tag = f" \\tag{{{tag_m.group(1)}}}"
            body = body[: tag_m.start()].strip()
        body = body.replace("\\[", "").replace("\\]", "").replace("\\(", "").replace("\\)", "")
        body = body.replace("$", "")
        return f"$$\n{body.strip()}{tag}\n$$"

    # 3. Apply prose-only normalizations outside fenced code blocks
    rebuilt: list[str] = []
    for is_code, seg in _split_fenced_blocks(text):
        if is_code:
            rebuilt.append(seg)
            continue
        seg = re.sub(r"([a-z]{2,})-\n([a-z]{2,})", r"\1\2", seg)
        seg = re.sub(r"\$\$([\s\S]*?)\$\$", _clean_display_math, seg)
        rebuilt.append(seg)
    text = "".join(rebuilt)

    # 4. Deduplicate adjacent identical non-empty prose blocks (keep code blocks intact)
    deduped: list[str] = []
    prev_norm = ""
    for is_code, seg in _split_fenced_blocks(text):
        if is_code:
            deduped.append(seg.strip())
            prev_norm = ""
            continue
        for b in re.split(r"\n{2,}", seg):
            s = "\n".join(ln.rstrip() for ln in b.splitlines()).strip()
            if not s:
                continue
            norm = re.sub(r"\s+", " ", s)
            if norm == prev_norm and not s.startswith("<!--"):
                continue
            deduped.append(s)
            prev_norm = norm

    out = "\n\n".join(deduped).strip()
    out = re.sub(r"\n{3,}", "\n\n", out)
    return out + ("\n" if out else "")


# ---------------------------------------------------------------------------
# HTML Parser with Complex rowspan/colspan Expansion & HTML Fallback
# ---------------------------------------------------------------------------

class _DocHTMLParser(HTMLParser):
    SKIP_TAGS = {
        "script", "style", "noscript", "svg", "iframe", "nav", "footer", "aside",
        "annotation", "annotation-xml",
    }
    VOID_TAGS = {"area", "base", "br", "col", "embed", "hr", "img", "input", "link", "meta", "param", "source", "track", "wbr"}

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.skip_stack: list[str] = []
        self.in_note_outer_depth = 0
        self.note_outer_stack: list[int] = []
        self.in_pre = False
        self.in_code = False
        self.in_blockquote = False
        self.list_stack: list[tuple[str, int]] = []
        self.href_stack: list[str] = []
        self.heading_level = 0
        self.heading_buf: list[str] = []
        self.out: list[str] = []

        # Table capture
        self.in_table = False
        self.table_rows: list[list[tuple[str, int, int, bool]]] = []
        self.cur_row: list[tuple[str, int, int, bool]] = []
        self.in_cell = False
        self.cell_buf: list[str] = []
        self.cell_rs = 1
        self.cell_cs = 1
        self.cell_is_th = False
        self.in_thead = False
        self.thead_row_count = 0

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        attr_map = {k.lower(): (v or "") for k, v in attrs}
        classes = set(attr_map.get("class", "").split())
        if self.skip_stack:
            if t not in self.VOID_TAGS:
                self.skip_stack.append(t)
            return
        skip_class = (
            "ltx_ERROR" in classes
            or "ltx_tag_note" in classes
            or (self.in_note_outer_depth > 0 and "ltx_note_mark" in classes)
        )
        if t in self.SKIP_TAGS or skip_class:
            if t not in self.VOID_TAGS:
                self.skip_stack.append(t)
            return
        if "ltx_note_outer" in classes:
            self.in_note_outer_depth += 1
            self.note_outer_stack.append(1)
            target_buf = self.cell_buf if self.in_cell else (self.heading_buf if self.heading_level else self.out)
            target_buf.append(" (footnote: ")
        elif self.note_outer_stack and t not in self.VOID_TAGS:
            self.note_outer_stack[-1] += 1

        if t == "table":
            self.in_table = True
            self.table_rows = []
            self.thead_row_count = 0
            return
        if self.in_table:
            if t == "thead":
                self.in_thead = True
            elif t == "tr":
                self.cur_row = []
            elif t in ("td", "th"):
                self.in_cell = True
                self.cell_buf = []
                self.cell_is_th = (t == "th") or self.in_thead
                try:
                    self.cell_rs = max(1, int(attr_map.get("rowspan", "1") or "1"))
                except ValueError:
                    self.cell_rs = 1
                try:
                    self.cell_cs = max(1, int(attr_map.get("colspan", "1") or "1"))
                except ValueError:
                    self.cell_cs = 1
            elif t in ("br", "p", "div", "li") and self.in_cell:
                self.cell_buf.append(" ")
            return

        if t in ("h1", "h2", "h3", "h4", "h5", "h6"):
            self.heading_level = int(t[1])
            self.heading_buf = []
        elif t in ("p", "div"):
            if not self.heading_level:
                self.out.append("\n\n")
        elif t == "br":
            self.out.append("\n")
        elif t == "pre":
            self.in_pre = True
            self.out.append("\n\n```\n")
        elif t == "code" and not self.in_pre:
            self.in_code = True
            self.out.append("`")
        elif t == "blockquote":
            self.in_blockquote = True
            self.out.append("\n\n> ")
        elif t == "ul":
            self.list_stack.append(("ul", 0))
            self.out.append("\n")
        elif t == "ol":
            self.list_stack.append(("ol", 0))
            self.out.append("\n")
        elif t == "li":
            indent = "  " * max(0, len(self.list_stack) - 1)
            if self.list_stack:
                kind, idx = self.list_stack[-1]
                idx += 1
                self.list_stack[-1] = (kind, idx)
                bullet = f"{idx}. " if kind == "ol" else "- "
            else:
                bullet = "- "
            self.out.append(f"\n{indent}{bullet}")
        elif t == "a":
            self.href_stack.append(attr_map.get("href", ""))
            self.out.append("[")
        elif t == "img":
            alt = attr_map.get("alt", "image")
            src = attr_map.get("src", "")
            if BASE64_URI_RE.match(src):
                src = ""
            self.out.append(f"![{alt}]({src})")

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if self.skip_stack:
            if self.skip_stack[-1] == t:
                self.skip_stack.pop()
            elif t in self.skip_stack:
                while self.skip_stack and self.skip_stack.pop() != t:
                    pass
            return
        if self.note_outer_stack:
            self.note_outer_stack[-1] -= 1
            if self.note_outer_stack[-1] <= 0:
                self.note_outer_stack.pop()
                self.in_note_outer_depth = max(0, self.in_note_outer_depth - 1)
                target_buf = self.cell_buf if self.in_cell else (self.heading_buf if self.heading_level else self.out)
                target_buf.append(") ")

        if self.in_table:
            if t == "thead":
                self.in_thead = False
            elif t in ("td", "th") and self.in_cell:
                txt = re.sub(r"\s+", " ", "".join(self.cell_buf)).strip()
                self.cur_row.append((txt, self.cell_rs, self.cell_cs, self.cell_is_th))
                self.in_cell = False
            elif t == "tr":
                if self.cur_row:
                    if self.in_thead or all(c[3] for c in self.cur_row):
                        self.thead_row_count += 1
                    self.table_rows.append(self.cur_row)
                self.cur_row = []
            elif t == "table":
                self.out.append("\n\n" + self._finalize_table() + "\n\n")
                self.in_table = False
            return

        if t in ("h1", "h2", "h3", "h4", "h5", "h6") and self.heading_level:
            txt = re.sub(r"\s+", " ", "".join(self.heading_buf)).strip()
            if txt:
                self.out.append(f"\n\n{'#' * self.heading_level} {txt}\n\n")
            self.heading_level = 0
            self.heading_buf = []
        elif t == "pre" and self.in_pre:
            self.in_pre = False
            self.out.append("\n```\n\n")
        elif t == "code" and self.in_code:
            self.in_code = False
            self.out.append("`")
        elif t == "div":
            if not self.heading_level:
                self.out.append("\n\n")
        elif t == "blockquote":
            self.in_blockquote = False
            self.out.append("\n\n")
        elif t in ("ul", "ol") and self.list_stack:
            self.list_stack.pop()
            self.out.append("\n")
        elif t == "a" and self.href_stack:
            href = self.href_stack.pop()
            self.out.append(f"]({href})" if href else "]")

    def handle_data(self, data: str) -> None:
        if self.skip_stack:
            return
        if self.in_table:
            if self.in_cell:
                self.cell_buf.append(data)
            return
        if self.heading_level:
            self.heading_buf.append(data)
            return
        if self.in_pre:
            self.out.append(data)
        else:
            cleaned = re.sub(r"[ \t\r\n]+", " ", data)
            if cleaned:
                self.out.append(cleaned)

    def _finalize_table(self) -> str:
        if not self.table_rows:
            return ""
        # Detect multi-level complex header spans -> preserve compact HTML <table>
        complex_header = self.thead_row_count >= 2 and any(
            (rs > 1 or cs > 1)
            for row in self.table_rows[: self.thead_row_count]
            for (_, rs, cs, _) in row
        )
        if complex_header:
            return render_compact_html_table(self.table_rows)

        # Deterministic rowspan/colspan expansion into rectangular GFM grid
        grid: list[list[str | None]] = []
        for r_idx, row in enumerate(self.table_rows):
            while len(grid) <= r_idx:
                grid.append([])
            c_idx = 0
            for text, rs, cs, _ in row:
                while c_idx < len(grid[r_idx]) and grid[r_idx][c_idx] is not None:
                    c_idx += 1
                for dr in range(rs):
                    while len(grid) <= r_idx + dr:
                        grid.append([])
                    while len(grid[r_idx + dr]) < c_idx + cs:
                        grid[r_idx + dr].append(None)
                    for dc in range(cs):
                        grid[r_idx + dr][c_idx + dc] = text
                c_idx += cs

        max_cols = max((len(r) for r in grid), default=0)
        rect = [[(cell or "") for cell in (r + [""] * (max_cols - len(r)))] for r in grid]
        # Drop completely empty EDGAR spacer rows
        rect = [row for row in rect if any(c.strip() for c in row)]
        if not rect:
            return ""
        # Drop completely empty spacer columns
        keep_cols = [ci for ci in range(max_cols) if any(row[ci].strip() for row in rect)]
        if keep_cols and len(keep_cols) < max_cols:
            rect = [[row[ci] for ci in keep_cols] for row in rect]
        return render_gfm_table(rect)


def html_to_markdown(raw_html: str) -> str:
    # Prefer <main> or <article> when present
    scoped = raw_html
    for tag in ("main", "article"):
        m = re.search(rf"<{tag}\b[^>]*>([\s\S]*?)</{tag}>", raw_html, re.IGNORECASE)
        if m and len(m.group(1).strip()) > 40:
            scoped = m.group(1)
            break
    parser = _DocHTMLParser()
    parser.feed(scoped)
    parser.close()
    return sanitize_markdown("".join(parser.out))


# ---------------------------------------------------------------------------
# Format Parsers: DOCX, PPTX, XLSX, ODF, EPUB, EML, IPYNB, CSV, ZIP, PDF, TEXT
# ---------------------------------------------------------------------------

def _split_markdown_sections(md: str, unit_kind: str = "Section", max_chars: int = 4000) -> list[DocUnit]:
    """Split Markdown into addressable units by H1/H2 headings or character windows."""
    if not md.strip():
        return [DocUnit(1, unit_kind, f"{unit_kind.lower()}:1", "Empty", "")]
    parts = re.split(r"(?m)(?=^#{1,2}\s+)", md.strip())
    chunks: list[tuple[str, str]] = []
    for p in parts:
        p = p.strip()
        if not p:
            continue
        first_ln = p.splitlines()[0].lstrip("#").strip()[:80]
        if len(p) <= max_chars:
            chunks.append((first_ln, p))
        else:
            # Sub-split oversized sections on paragraph boundaries, with line/slice fallback
            raw_paras = p.split("\n\n")
            paras: list[str] = []
            for rp in raw_paras:
                if len(rp) <= max_chars:
                    paras.append(rp)
                    continue
                lbuf: list[str] = []
                lbuf_len = 0
                for ln in rp.splitlines():
                    if len(ln) > max_chars:
                        if lbuf:
                            paras.append("\n".join(lbuf))
                            lbuf, lbuf_len = [], 0
                        for k in range(0, len(ln), max_chars):
                            paras.append(ln[k : k + max_chars])
                        continue
                    if lbuf and lbuf_len + len(ln) + 1 > max_chars:
                        paras.append("\n".join(lbuf))
                        lbuf = [ln]
                        lbuf_len = len(ln)
                    else:
                        lbuf.append(ln)
                        lbuf_len += len(ln) + 1
                if lbuf:
                    paras.append("\n".join(lbuf))
            buf: list[str] = []
            buf_len = 0
            sub_idx = 1
            for para in paras:
                if buf and buf_len + len(para) > max_chars:
                    chunks.append((f"{first_ln} (part {sub_idx})", "\n\n".join(buf)))
                    buf = [para]
                    buf_len = len(para)
                    sub_idx += 1
                else:
                    buf.append(para)
                    buf_len += len(para) + 2
            if buf:
                title = first_ln if sub_idx == 1 else f"{first_ln} (part {sub_idx})"
                chunks.append((title, "\n\n".join(buf)))
    units: list[DocUnit] = []
    for idx, (title, body) in enumerate(chunks, start=1):
        units.append(DocUnit(idx, unit_kind, f"{unit_kind.lower()}:{idx}", title or f"{unit_kind} {idx}", body))
    return units


def parse_docx(path: Path) -> ParsedDoc:
    size = path.stat().st_size
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        rels: dict[str, str] = {}
        if "word/_rels/document.xml.rels" in names:
            r_root = ET.fromstring(zf.read("word/_rels/document.xml.rels"))
            for rel in r_root:
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "")
                if rid and target:
                    rels[rid] = target

        footnotes: dict[str, str] = {}
        if "word/footnotes.xml" in names:
            fn_root = ET.fromstring(zf.read("word/footnotes.xml"))
            for fn in fn_root.findall(f"{{{NS_W}}}footnote"):
                fid = fn.attrib.get(f"{{{NS_W}}}id", "")
                if fid and fid not in ("-1", "0"):
                    ftxt = "".join(fn.itertext()).strip()
                    if ftxt:
                        footnotes[fid] = ftxt

        comments: dict[str, tuple[str, str]] = {}
        if "word/comments.xml" in names:
            cm_root = ET.fromstring(zf.read("word/comments.xml"))
            for cm in cm_root.findall(f"{{{NS_W}}}comment"):
                cid = cm.attrib.get(f"{{{NS_W}}}id", "")
                author = cm.attrib.get(f"{{{NS_W}}}author", "Author")
                ctxt = "".join(cm.itertext()).strip()
                if cid and ctxt:
                    comments[cid] = (author, ctxt)

        doc_root = ET.fromstring(zf.read("word/document.xml"))
        body = doc_root.find(f"{{{NS_W}}}body")
        out_blocks: list[str] = []
        used_footnotes: list[str] = []
        used_comments: list[str] = []

        def extract_inline(elem: ET.Element) -> str:
            parts: list[str] = []
            for child in elem:
                tag = child.tag
                # Drop tracked deletions and moved origins
                if tag in (f"{{{NS_W}}}del", f"{{{NS_W}}}moveFrom"):
                    continue
                # Keep tracked insertions and moved destinations
                if tag in (f"{{{NS_W}}}ins", f"{{{NS_W}}}moveTo", f"{{{NS_W}}}sdtContent", f"{{{NS_W}}}smartTag"):
                    parts.append(extract_inline(child))
                elif tag == f"{{{NS_W}}}sdt":
                    sc = child.find(f"{{{NS_W}}}sdtContent")
                    if sc is not None:
                        parts.append(extract_inline(sc))
                elif tag == f"{{{NS_W}}}hyperlink":
                    rid = child.attrib.get(f"{{{NS_R}}}id", "")
                    link_txt = extract_inline(child).strip()
                    url = rels.get(rid, "")
                    if link_txt and url:
                        parts.append(f"[{link_txt}]({url})")
                    else:
                        parts.append(link_txt)
                elif tag == f"{{{NS_W}}}r":
                    for sub in child:
                        st = sub.tag
                        if st == f"{{{NS_W}}}t" and sub.text:
                            parts.append(sub.text)
                        elif st == f"{{{NS_W}}}tab":
                            parts.append("\t")
                        elif st == f"{{{NS_W}}}br":
                            parts.append("\n")
                        elif st == f"{{{NS_W}}}footnoteReference":
                            fid = sub.attrib.get(f"{{{NS_W}}}id", "")
                            if fid in footnotes:
                                parts.append(f"[^{fid}]")
                                if fid not in used_footnotes:
                                    used_footnotes.append(fid)
                        elif st == f"{{{NS_W}}}commentReference":
                            cid = sub.attrib.get(f"{{{NS_W}}}id", "")
                            if cid in comments and cid not in used_comments:
                                used_comments.append(cid)
                elif tag == f"{{{NS_W}}}commentReference":
                    cid = child.attrib.get(f"{{{NS_W}}}id", "")
                    if cid in comments and cid not in used_comments:
                        used_comments.append(cid)
            return "".join(parts)

        def parse_paragraph(p: ET.Element) -> str:
            ppr = p.find(f"{{{NS_W}}}pPr")
            style_val = ""
            ilvl: int | None = None
            if ppr is not None:
                pstyle = ppr.find(f"{{{NS_W}}}pStyle")
                if pstyle is not None:
                    style_val = pstyle.attrib.get(f"{{{NS_W}}}val", "")
                numpr = ppr.find(f"{{{NS_W}}}numPr")
                if numpr is not None:
                    il = numpr.find(f"{{{NS_W}}}ilvl")
                    if il is not None:
                        try:
                            ilvl = int(il.attrib.get(f"{{{NS_W}}}val", "0"))
                        except ValueError:
                            ilvl = 0
                    else:
                        ilvl = 0

            txt = extract_inline(p).strip()
            if not txt:
                return ""
            hm = re.match(r"^Heading\s*([1-6])$", style_val, re.IGNORECASE)
            if hm:
                return f"{'#' * int(hm.group(1))} {txt}"
            if ilvl is not None:
                return f"{'  ' * ilvl}- {txt}"
            return txt

        def parse_table(tbl: ET.Element) -> str:
            rows: list[list[str]] = []
            prev_row: list[str] = []
            for tr in tbl.findall(f"{{{NS_W}}}tr"):
                row_cells: list[str] = []
                col_idx = 0
                for tc in tr.findall(f"{{{NS_W}}}tc"):
                    tcpr = tc.find(f"{{{NS_W}}}tcPr")
                    span = 1
                    vmerge_cont = False
                    if tcpr is not None:
                        gs = tcpr.find(f"{{{NS_W}}}gridSpan")
                        if gs is not None:
                            try:
                                span = max(1, int(gs.attrib.get(f"{{{NS_W}}}val", "1")))
                            except ValueError:
                                span = 1
                        vm = tcpr.find(f"{{{NS_W}}}vMerge")
                        if vm is not None and vm.attrib.get(f"{{{NS_W}}}val", "") != "restart":
                            vmerge_cont = True
                    cell_paras = [extract_inline(p).strip() for p in tc.findall(f"{{{NS_W}}}p")]
                    cell_txt = "\n".join(x for x in cell_paras if x)
                    for _ in range(span):
                        if vmerge_cont and not cell_txt and col_idx < len(prev_row):
                            row_cells.append(prev_row[col_idx])
                        else:
                            row_cells.append(cell_txt)
                        col_idx += 1
                if row_cells:
                    rows.append(row_cells)
                    prev_row = row_cells
            return render_gfm_table(rows)

        def walk_container(container: ET.Element) -> None:
            for child in container:
                tag = child.tag
                if tag == f"{{{NS_W}}}p":
                    res = parse_paragraph(child)
                    if res:
                        out_blocks.append(res)
                elif tag == f"{{{NS_W}}}tbl":
                    res = parse_table(child)
                    if res:
                        out_blocks.append(res)
                elif tag == f"{{{NS_W}}}sdt":
                    sc = child.find(f"{{{NS_W}}}sdtContent")
                    if sc is not None:
                        walk_container(sc)

        if body is not None:
            walk_container(body)

        if used_footnotes:
            fn_lines = ["## Footnotes"] + [f"[^{fid}]: {footnotes[fid]}" for fid in used_footnotes]
            out_blocks.append("\n".join(fn_lines))
        if comments:
            # Emit referenced comments (or all if unreferenced)
            cids = used_comments or list(comments.keys())
            cm_lines = ["## Comments"] + [f"- **{comments[cid][0]}** (Comment #{cid}): {comments[cid][1]}" for cid in cids]
            out_blocks.append("\n".join(cm_lines))

    full_md = sanitize_markdown("\n\n".join(out_blocks))
    units = _split_markdown_sections(full_md, unit_kind="Section")
    return ParsedDoc(str(path), "docx", "utf-8", size, "Section", units, metadata={"comments": len(comments), "footnotes": len(footnotes)})


def parse_pptx(path: Path) -> ParsedDoc:
    size = path.stat().st_size
    units: list[DocUnit] = []
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        pres_root = ET.fromstring(zf.read("ppt/presentation.xml"))
        pres_rels: dict[str, str] = {}
        if "ppt/_rels/presentation.xml.rels" in names:
            rr = ET.fromstring(zf.read("ppt/_rels/presentation.xml.rels"))
            for rel in rr:
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "").lstrip("/")
                if rid and target:
                    pres_rels[rid] = posixpath.normpath(target if target.startswith("ppt/") else posixpath.join("ppt", target))

        slide_targets: list[str] = []
        sld_id_lst = pres_root.find(f"{{{NS_P}}}sldIdLst")
        if sld_id_lst is not None:
            for sld_id in sld_id_lst.findall(f"{{{NS_P}}}sldId"):
                rid = sld_id.attrib.get(f"{{{NS_R}}}id", "")
                if rid in pres_rels and pres_rels[rid] in names:
                    slide_targets.append(pres_rels[rid])
        if not slide_targets:
            # Numeric fallback sort (never alphabetical!)
            slide_targets = sorted(
                (n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
                key=lambda s: int(re.search(r"(\d+)\.xml$", s).group(1)),  # type: ignore[union-attr]
            )

        def collect_shapes(sp_tree: ET.Element) -> list[tuple[bool, int, int, str]]:
            items: list[tuple[bool, int, int, str]] = []
            for child in sp_tree:
                tag = child.tag
                if tag == f"{{{NS_P}}}grpSp":
                    items.extend(collect_shapes(child))
                elif tag == f"{{{NS_P}}}sp":
                    is_title = False
                    ph = child.find(f".//{{{NS_P}}}ph")
                    if ph is not None and ph.attrib.get("type", "") in ("title", "ctrTitle"):
                        is_title = True
                    off = child.find(f".//{{{NS_A}}}off")
                    x = int(off.attrib.get("x", "0")) if off is not None else 0
                    y = int(off.attrib.get("y", "0")) if off is not None else 0
                    paras: list[str] = []
                    for ap in child.findall(f".//{{{NS_A}}}p"):
                        ptxt = "".join(t.text or "" for t in ap.findall(f".//{{{NS_A}}}t")).strip()
                        if ptxt:
                            paras.append(ptxt)
                    if paras:
                        items.append((is_title, y, x, "\n".join(paras)))
                elif tag == f"{{{NS_P}}}graphicFrame":
                    tbl = child.find(f".//{{{NS_A}}}tbl")
                    if tbl is not None:
                        off = child.find(f".//{{{NS_A}}}off")
                        x = int(off.attrib.get("x", "0")) if off is not None else 0
                        y = int(off.attrib.get("y", "0")) if off is not None else 0
                        rows: list[list[str]] = []
                        for tr in tbl.findall(f"{{{NS_A}}}tr"):
                            row = []
                            for tc in tr.findall(f"{{{NS_A}}}tc"):
                                ctxt = " ".join(t.text or "" for t in tc.findall(f".//{{{NS_A}}}t")).strip()
                                row.append(ctxt)
                            rows.append(row)
                        if rows:
                            items.append((False, y, x, render_gfm_table(rows)))
            return items

        for idx, starget in enumerate(slide_targets, start=1):
            sroot = ET.fromstring(zf.read(starget))
            sptree = sroot.find(f".//{{{NS_P}}}spTree")
            blocks: list[str] = []
            title_txt = f"Slide {idx}"
            if sptree is not None:
                shapes = collect_shapes(sptree)
                titles = [s for s in shapes if s[0]]
                others = sorted([s for s in shapes if not s[0]], key=lambda item: (item[1], item[2]))
                if titles:
                    title_txt = titles[0][3].splitlines()[0].strip()
                    blocks.append(f"## {title_txt}")
                    for extra in titles[1:]:
                        blocks.append(extra[3])
                for _, _, _, txt in others:
                    blocks.append(txt)

            # Speaker notes via slide rels
            srel_path = f"ppt/slides/_rels/{Path(starget).name}.rels"
            if srel_path in names:
                srr = ET.fromstring(zf.read(srel_path))
                for rel in srr:
                    if "notesSlide" in rel.attrib.get("Type", ""):
                        nt = posixpath.normpath(posixpath.join("ppt/slides", rel.attrib.get("Target", "").lstrip("/"))) if not rel.attrib.get("Target", "").startswith("/") else rel.attrib.get("Target", "").lstrip("/")
                        if nt in names:
                            nroot = ET.fromstring(zf.read(nt))
                            ntxts = [
                                "".join(t.text or "" for t in ap.findall(f".//{{{NS_A}}}t")).strip()
                                for ap in nroot.findall(f".//{{{NS_A}}}p")
                            ]
                            ntxts = [x for x in ntxts if x and not x.isdigit()]
                            if ntxts:
                                blocks.append("### Notes:\n" + "\n".join(ntxts))

            units.append(DocUnit(idx, "Slide", f"slide:{idx}", title_txt, sanitize_markdown("\n\n".join(blocks))))

    return ParsedDoc(str(path), "pptx", "utf-8", size, "Slide", units)


def _col_letters_to_idx(col: str) -> int:
    idx = 0
    for ch in col.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _parse_cell_ref(ref: str) -> tuple[int, int]:
    m = re.match(r"^([A-Za-z]+)(\d+)$", ref)
    if not m:
        return 0, 0
    return int(m.group(2)) - 1, _col_letters_to_idx(m.group(1))


_EXCEL_BUILTIN_DATE_FMTS = {
    14, 15, 16, 17, 18, 19, 20, 21, 22,
    27, 28, 29, 30, 31, 32, 33, 34, 35, 36,
    45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58,
}


def _is_excel_date_fmt(num_fmt_id: int, custom_fmts: dict[int, str]) -> bool:
    if num_fmt_id in _EXCEL_BUILTIN_DATE_FMTS:
        return True
    code = custom_fmts.get(num_fmt_id, "")
    if not code:
        return False
    # Strip quoted literals, escaped chars, and bracketed locale/color directives
    cleaned = re.sub(r'"[^"]*"', "", code)
    cleaned = re.sub(r"\\.", "", cleaned)
    cleaned = re.sub(r"\[[^\]]*\]", "", cleaned)
    if not cleaned:
        return False
    if re.search(r"[ydh]", cleaned, re.I):
        return True
    return bool(re.search(r"m+", cleaned, re.I) and not re.search(r"[#0%]", cleaned))


def _format_excel_serial(serial_str: str, date1904: bool = False) -> str:
    try:
        val = float(serial_str)
    except ValueError:
        return serial_str
    if val < 0 or val > 2958465:
        return serial_str
    epoch = datetime(1904, 1, 1) if date1904 else datetime(1899, 12, 30)
    try:
        # Round to nearest second to avoid float drift like 23:59:59.999999
        whole_days = int(val)
        frac = val - whole_days
        secs = int(round(frac * 86400))
        if secs >= 86400:
            whole_days += 1
            secs = 0
        dt = epoch + timedelta(days=whole_days, seconds=secs)
    except (OverflowError, ValueError):
        return serial_str
    if secs == 0:
        return dt.strftime("%Y-%m-%d")
    if whole_days == 0:
        return dt.strftime("%H:%M:%S")
    return dt.strftime("%Y-%m-%d %H:%M:%S")


def parse_xlsx(path: Path) -> ParsedDoc:
    size = path.stat().st_size
    units: list[DocUnit] = []
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in names:
            ss_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in ss_root.findall(f"{{{NS_X}}}si"):
                shared_strings.append("".join(t.text or "" for t in si.iter(f"{{{NS_X}}}t")))

        wb_rels: dict[str, str] = {}
        if "xl/_rels/workbook.xml.rels" in names:
            rr = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            for rel in rr:
                rid = rel.attrib.get("Id", "")
                target = rel.attrib.get("Target", "").lstrip("/")
                wb_rels[rid] = posixpath.normpath(target if target.startswith("xl/") else posixpath.join("xl", target))

        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        wb_pr = wb_root.find(f"{{{NS_X}}}workbookPr")
        date1904 = bool(wb_pr is not None and wb_pr.attrib.get("date1904", "").lower() in ("1", "true"))

        # Parse xl/styles.xml to detect date-formatted numeric cells (serial -> ISO date)
        xf_is_date: list[bool] = []
        if "xl/styles.xml" in names:
            try:
                st_root = ET.fromstring(zf.read("xl/styles.xml"))
                custom_fmts: dict[int, str] = {}
                for nf in st_root.findall(f"{{{NS_X}}}numFmts/{{{NS_X}}}numFmt"):
                    fid_s = nf.attrib.get("numFmtId", "")
                    if fid_s.isdigit():
                        custom_fmts[int(fid_s)] = nf.attrib.get("formatCode", "")
                for xf in st_root.findall(f"{{{NS_X}}}cellXfs/{{{NS_X}}}xf"):
                    fid_s = xf.attrib.get("numFmtId", "0")
                    fid = int(fid_s) if fid_s.isdigit() else 0
                    xf_is_date.append(_is_excel_date_fmt(fid, custom_fmts))
            except ET.ParseError:
                xf_is_date = []

        sheet_idx = 0
        for sh in wb_root.findall(f".//{{{NS_X}}}sheet"):
            state = sh.attrib.get("state", "visible")
            if state in ("hidden", "veryHidden"):
                continue
            sname = sh.attrib.get("name", "Sheet")
            rid = sh.attrib.get(f"{{{NS_R}}}id", "")
            starget = wb_rels.get(rid, "")
            if not starget or starget not in names:
                continue

            sroot = ET.fromstring(zf.read(starget))
            cells: dict[tuple[int, int], str] = {}
            seq_r = 0
            for row in sroot.findall(f".//{{{NS_X}}}sheetData/{{{NS_X}}}row"):
                r_attr = row.attrib.get("r", "")
                cur_r = (int(r_attr) - 1) if r_attr.isdigit() else seq_r
                seq_r = cur_r + 1
                seq_c = 0
                for c in row.findall(f"{{{NS_X}}}c"):
                    ref = c.attrib.get("r", "")
                    if ref:
                        r_i, c_i = _parse_cell_ref(ref)
                        seq_c = c_i + 1
                    else:
                        r_i, c_i = cur_r, seq_c
                        seq_c += 1
                    ctype = c.attrib.get("t", "")
                    val = ""
                    if ctype == "s":
                        v_el = c.find(f"{{{NS_X}}}v")
                        if v_el is not None and v_el.text:
                            try:
                                val = shared_strings[int(v_el.text)]
                            except (ValueError, IndexError):
                                val = v_el.text
                    elif ctype == "inlineStr":
                        val = "".join(t.text or "" for t in c.iter(f"{{{NS_X}}}t"))
                    elif ctype == "b":
                        v_el = c.find(f"{{{NS_X}}}v")
                        val = "TRUE" if (v_el is not None and v_el.text == "1") else "FALSE"
                    else:
                        v_el = c.find(f"{{{NS_X}}}v")
                        if v_el is not None and v_el.text is not None:
                            val = v_el.text
                            if ctype in ("", "n") and xf_is_date:
                                s_attr = c.attrib.get("s", "")
                                if s_attr.isdigit():
                                    s_idx = int(s_attr)
                                    if 0 <= s_idx < len(xf_is_date) and xf_is_date[s_idx]:
                                        val = _format_excel_serial(val, date1904=date1904)
                    if val != "":
                        cells[(r_i, c_i)] = val

            # Collect merged cell ranges before expansion
            merges: list[tuple[int, int, int, int]] = []
            for mc in sroot.findall(f".//{{{NS_X}}}mergeCells/{{{NS_X}}}mergeCell"):
                mref = mc.attrib.get("ref", "")
                if ":" in mref:
                    a, b = mref.split(":", 1)
                    r1, c1 = _parse_cell_ref(a)
                    r2, c2 = _parse_cell_ref(b)
                    merges.append((r1, c1, r2, c2))

            if not cells:
                continue
            min_r = min(k[0] for k in cells)
            max_r = max(k[0] for k in cells)
            min_c = min(k[1] for k in cells)
            max_c = max(k[1] for k in cells)
            for _, c1, _, c2 in merges:
                min_c = min(min_c, c1)
                max_c = max(max_c, c2)
            num_cols = max_c - min_c + 1

            # Separate full-width merged prose banners from in-table merges
            banner_start: dict[int, str] = {}
            banner_rows: set[int] = set()
            for r1, c1, r2, c2 in merges:
                top_val = cells.get((r1, c1), "").strip()
                if num_cols >= 2 and c1 == min_c and c2 == max_c:
                    if top_val != "":
                        banner_start[r1] = top_val
                    for rr_i in range(r1, r2 + 1):
                        banner_rows.add(rr_i)
                    max_r = max(max_r, r2)
                elif top_val != "":
                    for rr_i in range(r1, r2 + 1):
                        for cc_i in range(c1, c2 + 1):
                            cells.setdefault((rr_i, cc_i), top_val)

            # Segment sheet vertically into banner paragraphs and GFM table blocks
            blocks: list[str] = [f"## {sname}"]
            table_buf: list[list[str]] = []

            def _flush_table_buf() -> None:
                if table_buf:
                    trimmed = [row for row in table_buf if any(x.strip() for x in row)]
                    if trimmed:
                        blocks.append(render_gfm_table(trimmed))
                    table_buf.clear()

            for r in range(min_r, max_r + 1):
                if r in banner_rows:
                    _flush_table_buf()
                    if r in banner_start:
                        text = re.sub(r"\s+", " ", banner_start[r]).strip()
                        if text:
                            blocks.append(text)
                else:
                    row_vals = [cells.get((r, c), "") for c in range(min_c, max_c + 1)]
                    if any(x.strip() for x in row_vals):
                        table_buf.append(row_vals)
            _flush_table_buf()

            if len(blocks) <= 1:
                continue
            sheet_idx += 1
            md = "\n\n".join(blocks)
            units.append(DocUnit(sheet_idx, "Sheet", f"sheet:{sname}", sname, sanitize_markdown(md)))

    return ParsedDoc(str(path), "xlsx", "utf-8", size, "Sheet", units)


def parse_odf(path: Path, fmt: str) -> ParsedDoc:
    size = path.stat().st_size
    with zipfile.ZipFile(path, "r") as zf:
        root = ET.fromstring(zf.read("content.xml"))
    blocks: list[str] = []
    if fmt == "ods":
        units: list[DocUnit] = []
        for idx, tbl in enumerate(root.findall(f".//{{{NS_ODF_TABLE}}}table"), start=1):
            tname = tbl.attrib.get(f"{{{NS_ODF_TABLE}}}name", f"Sheet {idx}")
            rows: list[list[str]] = []
            for tr in tbl.findall(f"{{{NS_ODF_TABLE}}}table-row"):
                row: list[str] = []
                for tc in tr.findall(f"{{{NS_ODF_TABLE}}}table-cell"):
                    rep = int(tc.attrib.get(f"{{{NS_ODF_TABLE}}}number-columns-repeated", "1"))
                    txt = " ".join("".join(p.itertext()).strip() for p in tc.findall(f"{{{NS_ODF_TEXT}}}p")).strip()
                    if rep <= 50:
                        row.extend([txt] * rep)
                if any(x.strip() for x in row):
                    rows.append(row)
            if rows:
                units.append(DocUnit(len(units) + 1, "Sheet", f"sheet:{tname}", tname, sanitize_markdown(f"## {tname}\n\n{render_gfm_table(rows)}")))
        return ParsedDoc(str(path), fmt, "utf-8", size, "Sheet", units)

    for el in root.iter():
        if el.tag == f"{{{NS_ODF_TEXT}}}h":
            lvl = min(6, max(1, int(el.attrib.get(f"{{{NS_ODF_TEXT}}}outline-level", "1"))))
            txt = "".join(el.itertext()).strip()
            if txt:
                blocks.append(f"{'#' * lvl} {txt}")
        elif el.tag == f"{{{NS_ODF_TEXT}}}p":
            txt = "".join(el.itertext()).strip()
            if txt:
                blocks.append(txt)
    md = sanitize_markdown("\n\n".join(blocks))
    return ParsedDoc(str(path), fmt, "utf-8", size, "Section", _split_markdown_sections(md, "Section"))


def parse_epub(path: Path) -> ParsedDoc:
    size = path.stat().st_size
    units: list[DocUnit] = []
    with zipfile.ZipFile(path, "r") as zf:
        names = set(zf.namelist())
        opf_path = ""
        if "META-INF/container.xml" in names:
            croot = ET.fromstring(zf.read("META-INF/container.xml"))
            for rf in croot.iter():
                if rf.tag.endswith("rootfile") and "full-path" in rf.attrib:
                    opf_path = rf.attrib["full-path"]
                    break
        chapter_paths: list[str] = []
        if opf_path and opf_path in names:
            opf_dir = str(Path(opf_path).parent)
            oroot = ET.fromstring(zf.read(opf_path))
            manifest: dict[str, str] = {}
            for item in oroot.iter():
                if item.tag.endswith("item") and "id" in item.attrib and "href" in item.attrib:
                    href = item.attrib["href"]
                    full = f"{opf_dir}/{href}" if opf_dir not in ("", ".") else href
                    manifest[item.attrib["id"]] = full
            for itemref in oroot.iter():
                if itemref.tag.endswith("itemref"):
                    idref = itemref.attrib.get("idref", "")
                    if idref in manifest and manifest[idref] in names:
                        chapter_paths.append(manifest[idref])
        if not chapter_paths:
            chapter_paths = sorted(n for n in names if n.lower().endswith((".xhtml", ".html", ".htm")))

        for idx, cp in enumerate(chapter_paths, start=1):
            raw, _ = decode_bytes(zf.read(cp))
            md = html_to_markdown(raw)
            if md.strip():
                title = md.splitlines()[0].lstrip("#").strip()[:80] or f"Chapter {idx}"
                units.append(DocUnit(len(units) + 1, "Chapter", f"chapter:{len(units) + 1}", title, md))
    return ParsedDoc(str(path), "epub", "utf-8", size, "Chapter", units)


def parse_eml(path: Path) -> ParsedDoc:
    blob = path.read_bytes()
    msg = email.parser.BytesParser(policy=email.policy.default).parsebytes(blob)
    headers = []
    for h in ("From", "To", "Cc", "Date", "Subject"):
        if msg[h]:
            headers.append(f"**{h}:** {msg[h]}")
    body_text = ""
    attachments: list[str] = []
    if msg.is_multipart():
        plain_parts: list[str] = []
        html_parts: list[str] = []
        for part in msg.walk():
            disp = str(part.get_content_disposition() or "")
            ctype = part.get_content_type()
            if disp == "attachment":
                fname = part.get_filename() or "unnamed"
                attachments.append(f"{fname} ({ctype})")
            elif ctype == "text/plain" and disp != "attachment":
                try:
                    plain_parts.append(str(part.get_content()))
                except (LookupError, KeyError, UnicodeDecodeError):
                    raw_p = part.get_payload(decode=True) or b""
                    plain_parts.append(decode_bytes(raw_p)[0])
            elif ctype == "text/html" and disp != "attachment":
                try:
                    html_parts.append(str(part.get_content()))
                except (LookupError, KeyError, UnicodeDecodeError):
                    raw_p = part.get_payload(decode=True) or b""
                    html_parts.append(decode_bytes(raw_p)[0])
        if plain_parts:
            body_text = "\n\n".join(plain_parts)
        elif html_parts:
            body_text = "\n\n".join(html_to_markdown(h) for h in html_parts)
    else:
        ctype = msg.get_content_type()
        try:
            content = str(msg.get_content())
        except (LookupError, KeyError, UnicodeDecodeError):
            raw_p = msg.get_payload(decode=True) or b""
            content = decode_bytes(raw_p)[0]
        body_text = html_to_markdown(content) if ctype == "text/html" else content

    parts_md = ["\n".join(headers), body_text.strip()]
    if attachments:
        parts_md.append("### Attachments\n" + "\n".join(f"- {a}" for a in attachments))
    md = sanitize_markdown("\n\n".join(p for p in parts_md if p))
    return ParsedDoc(str(path), "eml", "utf-8", len(blob), "Section", _split_markdown_sections(md, "Section"))


def parse_ipynb(path: Path) -> ParsedDoc:
    blob = path.read_bytes()
    txt, enc = decode_bytes(blob)
    nb = json.loads(txt)
    lang = nb.get("metadata", {}).get("kernelspec", {}).get("language", "python")
    blocks: list[str] = []
    for cell in nb.get("cells", []):
        ctype = cell.get("cell_type", "")
        src = "".join(cell.get("source", []))
        if ctype == "markdown":
            blocks.append(src)
        elif ctype == "code":
            blocks.append(f"```{lang}\n{src.rstrip()}\n```")
            outs: list[str] = []
            for out in cell.get("outputs", []):
                if out.get("output_type") == "stream":
                    outs.append("".join(out.get("text", "")))
                elif "data" in out and "text/plain" in out["data"]:
                    outs.append("".join(out["data"]["text/plain"]))
            if outs:
                joined = "\n".join(outs).strip()[:1500]
                blocks.append(f"```text\n{joined}\n```")
    md = sanitize_markdown("\n\n".join(blocks))
    return ParsedDoc(str(path), "ipynb", enc, len(blob), "Section", _split_markdown_sections(md, "Section"))


def parse_csv_tsv(path: Path, fmt: str) -> ParsedDoc:
    blob = path.read_bytes()
    txt, enc = decode_bytes(blob)
    delim = "\t" if fmt == "tsv" else ","
    reader = csv.reader(io.StringIO(txt), delimiter=delim)
    rows = [r for r in reader if any(c.strip() for c in r)]
    if not rows:
        return ParsedDoc(str(path), fmt, enc, len(blob), "Chunk", [DocUnit(1, "Chunk", "chunk:1", "Empty", "")])
    header = rows[0]
    body = rows[1:]
    chunk_size = 200
    units: list[DocUnit] = []
    if not body:
        units.append(DocUnit(1, "Chunk", "chunk:1", "Rows 1-1", render_gfm_table([header])))
    else:
        for i in range(0, len(body), chunk_size):
            batch = body[i : i + chunk_size]
            u_num = len(units) + 1
            units.append(DocUnit(u_num, "Chunk", f"chunk:{u_num}", f"Rows {i + 1}-{i + len(batch)}", render_gfm_table([header] + batch)))
    return ParsedDoc(str(path), fmt, enc, len(blob), "Chunk", units)


def parse_zip(path: Path) -> ParsedDoc:
    size = path.stat().st_size
    units: list[DocUnit] = []
    warnings: list[str] = []
    with zipfile.ZipFile(path, "r") as zf:
        infos = sorted(zf.infolist(), key=lambda zi: zi.filename)
        if len(infos) > ZIP_MAX_ENTRIES:
            raise PermissionError(f"ZIP security guardrail: entry count {len(infos)} exceeds limit {ZIP_MAX_ENTRIES}")
        total_uncompressed = 0
        safe_infos: list[zipfile.ZipInfo] = []
        for zi in infos:
            fn = zi.filename
            if fn.endswith("/"):
                continue
            if fn.startswith("__MACOSX/") or Path(fn).name in (".DS_Store", "Thumbs.db"):
                continue
            # Path traversal check
            norm_parts = Path(fn).parts
            if fn.startswith("/") or ".." in norm_parts or "\\" in fn and ".." in fn.replace("\\", "/").split("/"):
                raise PermissionError(f"ZIP security guardrail: unsafe path traversal entry '{fn}'")
            total_uncompressed += zi.file_size
            if total_uncompressed > ZIP_MAX_UNCOMPRESSED_BYTES:
                raise PermissionError(f"ZIP security guardrail: uncompressed size {total_uncompressed} exceeds 50 MB cap")
            if zi.compress_size > 0 and (zi.file_size / zi.compress_size) > ZIP_MAX_COMPRESSION_RATIO:
                raise PermissionError(f"ZIP security guardrail: compression ratio on '{fn}' exceeds {ZIP_MAX_COMPRESSION_RATIO}x")
            safe_infos.append(zi)

        with tempfile.TemporaryDirectory(prefix="docforge_zip_") as tmpdir:
            actual_total = 0
            for zi in safe_infos:
                remaining = ZIP_MAX_UNCOMPRESSED_BYTES - actual_total
                with zf.open(zi, "r") as zstream:
                    data = zstream.read(remaining + 1)
                if len(data) > remaining:
                    raise PermissionError("ZIP security guardrail: actual decompressed stream exceeds 50 MB cap")
                actual_total += len(data)
                dest = Path(tmpdir) / Path(zi.filename).name
                dest.write_bytes(data)
                sub_fmt = detect_format(dest)
                if sub_fmt == "zip":
                    warnings.append(f"Skipped nested ZIP: {zi.filename}")
                    continue
                sub_doc = parse_document(dest)
                combined = "\n\n".join(u.markdown for u in sub_doc.units if u.markdown.strip())
                u_num = len(units) + 1
                units.append(DocUnit(u_num, "Entry", f"entry:{zi.filename}", zi.filename, sanitize_markdown(f"## {zi.filename}\n\n{combined}")))

    return ParsedDoc(str(path), "zip", "utf-8", size, "Entry", units, warnings=warnings)


def _is_mojibake(text: str) -> bool:
    if not text:
        return False
    bad = text.count("\ufffd") + sum(1 for ch in text if unicodedata.category(ch) == "Co")
    return (bad / max(1, len(text))) > PDF_MOJIBAKE_RATIO


def _pdf_stdlib_page_count(blob: bytes) -> tuple[int, bool]:
    # Count /Type /Page (excluding /Type /Pages)
    pages = len(re.findall(rb"/Type\s*/Page(?![a-zA-Z])", blob))
    encrypted = bool(re.search(rb"/Encrypt\b", blob))
    return max(1, pages), encrypted


def _pdf_effective_text_len(txt: str) -> int:
    """Count non-whitespace characters, weighting CJK ideographs 2x for scanned-page gating."""
    stripped = re.sub(r"\s+", "", txt)
    cjk_count = sum(1 for ch in stripped if CJK_RE.match(ch))
    return len(stripped) + cjk_count


def parse_pdf(path: Path) -> ParsedDoc:
    blob = path.read_bytes()
    size = len(blob)
    est_pages, encrypted = _pdf_stdlib_page_count(blob)
    backends = detect_optional_backends()
    warnings: list[str] = []
    if encrypted:
        warnings.append("PDF appears encrypted (/Encrypt dictionary detected)")

    units: list[DocUnit] = []
    backend_used = "stdlib-router"

    # Try optional installed host backends in priority order with fault-tolerant cascade
    if not units and backends["external_pdf_cli"]:
        ext_bin = os.environ["DOC_FORGE_PDF_CLI"]
        try:
            with tempfile.TemporaryDirectory(prefix="docforge_extpdf_") as etmp:
                out_md = Path(etmp) / "out.md"
                proc = subprocess.run(
                    [ext_bin, "parse", str(path), "-o", str(out_md)],
                    capture_output=True,
                    text=True,
                    timeout=180,
                )
                if proc.returncode == 0 and out_md.is_file():
                    md_txt = sanitize_markdown(out_md.read_text(encoding="utf-8", errors="replace"))
                    if md_txt.strip():
                        units = _split_markdown_sections(md_txt, unit_kind="Page")
                        backend_used = "external-pdf-cli"
        except Exception as exc:
            units = []
            warnings.append(f"external-pdf-cli fallback triggered: {exc}")

    # Prefer pdftotext for fast, low-RAM text extraction (~80x faster / ~700x less RAM than pdfplumber on large PDFs)
    if not units and backends["pdftotext"]:
        try:
            proc = subprocess.run(["pdftotext", str(path), "-"], capture_output=True, text=True, timeout=60)
            if proc.returncode == 0 and proc.stdout.strip():
                raw_pages = proc.stdout.split("\x0c")
                if raw_pages and not raw_pages[-1].strip() and len(raw_pages) > 1:
                    raw_pages.pop()
                for idx, ptxt in enumerate(raw_pages, start=1):
                    txt = ptxt.strip()
                    non_ws = _pdf_effective_text_len(txt)
                    needs_vis = non_ws < PDF_SCANNED_MIN_CHARS or _is_mojibake(txt)
                    reason = "mojibake" if _is_mojibake(txt) else ("low_text_or_scan" if needs_vis else "")
                    units.append(DocUnit(idx, "Page", f"page:{idx}", f"Page {idx}", sanitize_markdown(txt), needs_vis, reason))
                backend_used = "pdftotext"
        except Exception as exc:
            units = []
            warnings.append(f"pdftotext fallback triggered: {exc}")

    if not units and backends["pdfplumber"]:
        try:
            import pdfplumber  # type: ignore
            with pdfplumber.open(str(path)) as pdf:
                for idx, page in enumerate(pdf.pages, start=1):
                    txt = (page.extract_text() or "").strip()
                    has_img = bool(getattr(page, "images", []))
                    non_ws = _pdf_effective_text_len(txt)
                    needs_vis = (non_ws < PDF_SCANNED_MIN_CHARS and has_img) or _is_mojibake(txt)
                    reason = "mojibake" if _is_mojibake(txt) else ("scanned_page" if needs_vis else "")
                    units.append(DocUnit(idx, "Page", f"page:{idx}", f"Page {idx}", sanitize_markdown(txt), needs_vis, reason))
                    try:
                        page.flush_cache()
                    except Exception:
                        pass
            backend_used = "pdfplumber"
        except Exception as exc:
            units = []
            warnings.append(f"pdfplumber fallback triggered: {exc}")

    if not units and backends["pypdf"]:
        try:
            import pypdf  # type: ignore
            reader = pypdf.PdfReader(str(path))
            for idx, page in enumerate(reader.pages, start=1):
                txt = (page.extract_text() or "").strip()
                non_ws = _pdf_effective_text_len(txt)
                has_img = False
                try:
                    has_img = len(page.images) > 0
                except Exception:
                    has_img = non_ws < PDF_SCANNED_MIN_CHARS
                needs_vis = (non_ws < PDF_SCANNED_MIN_CHARS and has_img) or _is_mojibake(txt)
                reason = "mojibake" if _is_mojibake(txt) else ("scanned_page" if needs_vis else "")
                units.append(DocUnit(idx, "Page", f"page:{idx}", f"Page {idx}", sanitize_markdown(txt), needs_vis, reason))
            backend_used = "pypdf"
        except Exception as exc:
            units = []
            warnings.append(f"pypdf fallback triggered: {exc}")

    # Pure-stdlib fallback: never fabricate mojibake; emit explicit Vision handoff units
    if not units:
        backend_used = "stdlib-vision-handoff"
        warnings.append("No PDF text backend installed; flagging pages for native Vision OCR to avoid CMap mojibake.")
        for idx in range(1, est_pages + 1):
            units.append(DocUnit(idx, "Page", f"page:{idx}", f"Page {idx}", "", True, "no_pdf_text_backend"))

    return ParsedDoc(
        str(path),
        "pdf",
        "utf-8",
        size,
        "Page",
        units,
        metadata={"encrypted": encrypted, "page_count": len(units)},
        warnings=warnings,
        backend_used=backend_used,
    )


def parse_media_handoff(path: Path, fmt: str) -> ParsedDoc:
    blob = path.read_bytes()
    meta: dict[str, Any] = {"size_bytes": len(blob)}
    if fmt == "image":
        if blob.startswith(b"\x89PNG\r\n\x1a\n") and len(blob) >= 24:
            w, h = struct.unpack(">II", blob[16:24])
            meta.update({"format": "PNG", "width": w, "height": h})
        elif blob.startswith((b"GIF87a", b"GIF89a")) and len(blob) >= 10:
            w, h = struct.unpack("<HH", blob[6:10])
            meta.update({"format": "GIF", "width": w, "height": h})
    elif fmt == "audio" and blob.startswith(b"RIFF") and blob[8:12] == b"WAVE":
        try:
            with wave.open(io.BytesIO(blob), "rb") as wf:
                meta.update({
                    "channels": wf.getnchannels(),
                    "sample_rate": wf.getframerate(),
                    "duration_sec": round(wf.getnframes() / max(1, wf.getframerate()), 2),
                })
        except wave.Error:
            pass
    unit = DocUnit(1, "Section", "media:1", path.name, "", needs_vision=True, vision_reason=f"{fmt}_handoff")
    return ParsedDoc(str(path), fmt, "binary", len(blob), "Section", [unit], metadata=meta, warnings=[f"Route {fmt} to native multimodal Vision/Audio runtime."])


def parse_document(path: Path, keep_headers: bool = False) -> ParsedDoc:
    fmt = detect_format(path)
    if fmt == "docx":
        doc = parse_docx(path)
    elif fmt == "pptx":
        doc = parse_pptx(path)
    elif fmt == "xlsx":
        doc = parse_xlsx(path)
    elif fmt in ("odt", "ods", "odp"):
        doc = parse_odf(path, fmt)
    elif fmt == "epub":
        doc = parse_epub(path)
    elif fmt == "html":
        raw, enc = decode_bytes(path.read_bytes())
        md = html_to_markdown(raw)
        doc = ParsedDoc(str(path), "html", enc, path.stat().st_size, "Section", _split_markdown_sections(md, "Section"))
    elif fmt == "eml":
        doc = parse_eml(path)
    elif fmt == "ipynb":
        doc = parse_ipynb(path)
    elif fmt in ("csv", "tsv"):
        doc = parse_csv_tsv(path, fmt)
    elif fmt == "zip":
        doc = parse_zip(path)
    elif fmt == "pdf":
        doc = parse_pdf(path)
    elif fmt in ("image", "audio"):
        doc = parse_media_handoff(path, fmt)
    elif fmt == "legacy_ole":
        return ParsedDoc(
            str(path),
            "legacy_ole",
            "binary",
            path.stat().st_size,
            "Section",
            [],
            warnings=["Legacy binary Office/OLE format (.doc/.xls/.ppt/.msg) cannot be parsed in pure stdlib; convert to OOXML or use LibreOffice/Vision."],
        )
    else:
        blob = path.read_bytes()
        txt, enc = decode_bytes(blob)
        if fmt in ("json", "xml"):
            md = f"```{fmt}\n{txt.strip()}\n```\n"
        else:
            md = sanitize_markdown(txt)
        doc = ParsedDoc(str(path), fmt, enc, len(blob), "Section", _split_markdown_sections(md, "Section"))

    if not keep_headers and doc.unit_kind in ("Page", "Slide"):
        doc.units = strip_running_headers_footers(doc.units)
    return doc


# ---------------------------------------------------------------------------
# Range Parsing, FTS5 Search (EN + CJK Bigrams), and Verifier
# ---------------------------------------------------------------------------

def parse_range(spec: str | None, total: int, default_cap: int = DEFAULT_MAX_UNITS) -> tuple[int, int]:
    if total <= 0:
        return 1, 0
    if not spec:
        return 1, min(total, default_cap)
    s = spec.strip().lower()
    if s == "all":
        return 1, total
    if "-" in s:
        a_raw, b_raw = s.split("-", 1)
        a_i, b_i = int(a_raw), int(b_raw)
        if a_i < 1 or b_i < 1 or a_i > b_i:
            raise ValueError(f"Invalid range '{spec}'")
        if a_i > total:
            raise ValueError(f"Range start {a_i} exceeds total units {total}")
        return a_i, min(total, b_i)
    n = int(s)
    if n < 1 or n > total:
        raise ValueError(f"Unit {n} out of bounds (1..{total})")
    return n, n


def cjk_bigram_tokenize(text: str) -> str:
    """Expand CJK runs into overlapping bigrams alongside normal tokens for FTS5."""
    out: list[str] = []
    buf: list[str] = []

    def flush_cjk() -> None:
        if not buf:
            return
        if len(buf) == 1:
            out.append(" " + buf[0] + " ")
        else:
            out.append(" " + " ".join(buf[i] + buf[i + 1] for i in range(len(buf) - 1)) + " ")
        buf.clear()

    for ch in text:
        if CJK_RE.match(ch):
            buf.append(ch)
        else:
            flush_cjk()
            out.append(ch)
    flush_cjk()
    return " ".join("".join(out).split())


def format_unit_block(u: DocUnit) -> str:
    marker = f"<!-- {u.unit_kind} {u.unit_num} -->"
    if u.needs_vision and not u.markdown.strip():
        return f"{marker}\n[VISION_REQUIRED: {u.locator} ({u.vision_reason})]"
    return f"{marker}\n{u.markdown.strip()}"


def verify_markdown_file(path: Path, expected_units: int | None = None, unit_kind: str | None = None) -> tuple[list[str], dict[str, Any]]:
    errors: list[str] = []
    if not path.exists():
        return [f"File not found: {path}"], {}
    text = path.read_text(encoding="utf-8", errors="replace")
    if not text.strip():
        return ["Output Markdown file is empty"], {}

    # 1. Base64 leak check
    if BASE64_URI_RE.search(text):
        errors.append("Raw base64 data:image URI leaked into Markdown")

    # 2. Balanced fenced code blocks
    fences = len(re.findall(r"(?m)^```", text))
    if fences % 2 != 0:
        errors.append(f"Unbalanced fenced code blocks ({fences} fences)")

    # 3. Balanced HTML <table> tags
    open_t = len(re.findall(r"<table\b", text, re.IGNORECASE))
    close_t = len(re.findall(r"</table>", text, re.IGNORECASE))
    if open_t != close_t:
        errors.append(f"Unbalanced HTML <table> tags ({open_t} open vs {close_t} close)")

    # 4. Nested math delimiters inside $$...$$ (excluding fenced code blocks)
    prose_only = "".join(seg for is_code, seg in _split_fenced_blocks(text) if not is_code)
    for m in re.finditer(r"\$\$([\s\S]*?)\$\$", prose_only):
        inner = m.group(1)
        if "$" in inner or "\\[" in inner or "\\]" in inner:
            errors.append("Nested math delimiters detected inside $$...$$ block")
            break

    # 5. GFM table column count balance
    lines = text.splitlines()
    in_code = False
    i = 0
    table_count = 0
    while i < len(lines):
        ln = lines[i]
        if ln.startswith("```"):
            in_code = not in_code
            i += 1
            continue
        if not in_code and ln.strip().startswith("|") and ln.strip().endswith("|"):
            tbl_lines: list[tuple[int, str]] = []
            while i < len(lines) and lines[i].strip().startswith("|") and lines[i].strip().endswith("|"):
                tbl_lines.append((i + 1, lines[i].strip()))
                i += 1
            if len(tbl_lines) >= 2 and re.match(r"^\|[\s:\-|]+\|$", tbl_lines[1][1]):
                table_count += 1
                expected_cols = len(re.findall(r"(?<!\\)\|", tbl_lines[0][1])) - 1
                for lno, tln in tbl_lines[1:]:
                    cols = len(re.findall(r"(?<!\\)\|", tln)) - 1
                    if cols != expected_cols:
                        errors.append(f"Unbalanced GFM table columns at line {lno}: expected {expected_cols}, got {cols}")
                        break
            continue
        i += 1

    # 6. Contiguous unit coverage & duplicate marker check
    found_markers = [(m.group(1), int(m.group(2))) for m in UNIT_MARKER_RE.finditer(text)]
    raw_nums = [
        num for k, num in found_markers
        if (not unit_kind) or (k.lower() == unit_kind.lower())
    ]
    counts: dict[int, int] = {}
    for n in raw_nums:
        counts[n] = counts.get(n, 0) + 1
    dups = sorted(n for n, c in counts.items() if c > 1)
    if dups:
        errors.append(f"Duplicate unit marker(s) detected: {', '.join(str(d) for d in dups)}")
    found_nums = sorted(counts.keys())

    missing_ranges: list[str] = []
    if expected_units is not None and expected_units > 0:
        missing = [n for n in range(1, expected_units + 1) if n not in set(found_nums)]
        if missing:
            # Compress missing numbers into ranges
            start = prev = missing[0]
            for n in missing[1:]:
                if n == prev + 1:
                    prev = n
                else:
                    missing_ranges.append(f"{start}-{prev}" if start != prev else str(start))
                    start = prev = n
            missing_ranges.append(f"{start}-{prev}" if start != prev else str(start))
            errors.append(f"Incomplete unit coverage: missing {', '.join(missing_ranges)} of {expected_units}")

    stats = {
        "bytes": len(text.encode("utf-8")),
        "tables_checked": table_count,
        "unit_markers_found": len(found_nums),
        "missing_ranges": missing_ranges,
    }
    return errors, stats


# ---------------------------------------------------------------------------
# Subcommand Handlers
# ---------------------------------------------------------------------------

def cmd_inspect(args: argparse.Namespace) -> int:
    path = Path(args.file).resolve()
    if not path.is_file():
        return emit(1, {"status": "FAIL", "error": f"File not found: {path}"}, args.pretty)

    # Fast-path PDF inspect: count pages & check encryption without full-document text extraction
    if path.suffix.lower() == ".pdf" and not getattr(args, "deep", False):
        try:
            blob = path.read_bytes()
            est_pages, encrypted = _pdf_stdlib_page_count(blob)
            size_bytes = len(blob)
        except OSError as exc:
            return emit(1, {"status": "FAIL", "error": f"Failed to read PDF: {exc}"}, args.pretty)
        warnings: list[str] = []
        if encrypted:
            warnings.append("PDF appears encrypted (/Encrypt dictionary detected)")
        warnings.append("Fast-path PDF inspect (pass --deep to run per-page Vision scanning).")
        chunk_required = est_pages > CHUNK_TRIGGER_UNITS or size_bytes > CHUNK_TRIGGER_BYTES
        payload = {
            "status": "OK",
            "file": str(path),
            "format": "pdf",
            "encoding": "utf-8",
            "size_bytes": size_bytes,
            "unit_kind": "Page",
            "total_units": est_pages,
            "chunk_required": chunk_required,
            "recommended_mode": "targeted_read" if chunk_required else "full_convert",
            "backend_used": "stdlib-fast-inspect",
            "available_backends": detect_optional_backends(),
            "pages_needing_vision": [],
            "warnings": warnings,
            "toc_preview": [{"unit": i, "locator": f"page:{i}", "title": f"Page {i}"} for i in range(1, min(est_pages, 50) + 1)],
        }
        return emit(0, payload, args.pretty)

    try:
        doc = parse_document(path, keep_headers=args.keep_headers)
    except PermissionError as exc:
        return emit(2, {"status": "SECURITY_BLOCK", "error": str(exc)}, args.pretty)
    except (zipfile.BadZipFile, ET.ParseError, json.JSONDecodeError, OSError) as exc:
        return emit(1, {"status": "FAIL", "error": f"Failed to parse document: {exc}"}, args.pretty)

    total = len(doc.units)
    chunk_required = total > CHUNK_TRIGGER_UNITS or doc.size_bytes > CHUNK_TRIGGER_BYTES
    vision_units = [u.unit_num for u in doc.units if u.needs_vision]
    toc = [{"unit": u.unit_num, "locator": u.locator, "title": u.title} for u in doc.units[:50]]
    payload = {
        "status": "HANDOFF" if doc.fmt in ("legacy_ole", "image", "audio") else "OK",
        "file": str(path),
        "format": doc.fmt,
        "encoding": doc.encoding,
        "size_bytes": doc.size_bytes,
        "unit_kind": doc.unit_kind,
        "total_units": total,
        "chunk_required": chunk_required,
        "recommended_mode": "targeted_read" if chunk_required else "full_convert",
        "backend_used": doc.backend_used,
        "available_backends": detect_optional_backends(),
        "pages_needing_vision": vision_units,
        "toc": toc,
        "toc_truncated": total > 50,
        "metadata": doc.metadata,
        "warnings": doc.warnings,
    }
    return emit(2 if doc.fmt == "legacy_ole" else 0, payload, args.pretty)


def cmd_read(args: argparse.Namespace) -> int:
    path = Path(args.file).resolve()
    if not path.is_file():
        return emit(1, {"status": "FAIL", "error": f"File not found: {path}"}, args.pretty)

    max_units = max(1, int(args.max_units))
    max_chars = max(500, int(args.max_chars))
    stat = path.stat()
    cache_key = hashlib.sha256(f"{path}:{stat.st_mtime_ns}:{stat.st_size}:{args.keep_headers}".encode("utf-8")).hexdigest()[:16]
    idx_dir = Path(args.index_dir).resolve() if getattr(args, "index_dir", None) else Path(tempfile.gettempdir()) / "doc_forge_fts"
    db_path = idx_dir / f"{cache_key}.sqlite3"

    cache_hit = False
    units_subset: list[DocUnit] = []
    doc_fmt = ""
    unit_kind = ""
    total = 0
    doc_warnings: list[str] = []

    if db_path.is_file():
        conn = sqlite3.connect(str(db_path))
        try:
            cur = conn.cursor()
            has_fts = cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='units_fts'").fetchone()
            has_meta = cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='doc_meta'").fetchone()
            if has_fts and has_meta:
                meta = dict(cur.execute("SELECT key, val FROM doc_meta").fetchall())
                if {"total_units", "format", "unit_kind", "vision_units", "warnings"}.issubset(meta.keys()):
                    total = int(meta["total_units"])
                    doc_fmt = meta["format"]
                    unit_kind = meta["unit_kind"]
                    vis_set = set(json.loads(meta["vision_units"]))
                    doc_warnings = json.loads(meta["warnings"])
                    try:
                        start, req_end = parse_range(args.range, total, default_cap=max_units)
                    except ValueError:
                        return emit(1, {"status": "FAIL", "error": f"Invalid --range value: '{args.range}' (expected '1-10', '5', or 'all')"}, args.pretty)
                    end = min(req_end, start + max_units - 1)
                    rows = cur.execute(
                        "SELECT unit_num, locator, body_raw FROM units_fts WHERE CAST(unit_num AS INTEGER) BETWEEN ? AND ? ORDER BY CAST(unit_num AS INTEGER)",
                        (start, end),
                    ).fetchall()
                    units_subset = [
                        DocUnit(int(u_num), unit_kind, loc, "", raw, int(u_num) in vis_set, "")
                        for u_num, loc, raw in rows
                    ]
                    cache_hit = True
        finally:
            conn.close()

    if not cache_hit:
        try:
            doc = parse_document(path, keep_headers=args.keep_headers)
        except PermissionError as exc:
            return emit(2, {"status": "SECURITY_BLOCK", "error": str(exc)}, args.pretty)
        except (zipfile.BadZipFile, ET.ParseError, json.JSONDecodeError, OSError) as exc:
            return emit(1, {"status": "FAIL", "error": f"Failed to parse document: {exc}"}, args.pretty)

        if doc.fmt == "legacy_ole":
            return emit(2, {"status": "HANDOFF", "format": doc.fmt, "warnings": doc.warnings}, args.pretty)
        doc_fmt = doc.fmt
        unit_kind = doc.unit_kind
        total = len(doc.units)
        doc_warnings = doc.warnings
        try:
            start, req_end = parse_range(args.range, total, default_cap=max_units)
        except ValueError:
            return emit(1, {"status": "FAIL", "error": f"Invalid --range value: '{args.range}' (expected '1-10', '5', or 'all')"}, args.pretty)
        end = min(req_end, start + max_units - 1)
        units_subset = [u for u in doc.units if start <= u.unit_num <= end]

    selected_blocks: list[str] = []
    vision_needed: list[int] = []
    actual_end = start - 1
    char_total = 0

    for u in units_subset:
        blk = format_unit_block(u)
        if selected_blocks and (char_total + len(blk) > max_chars):
            break
        selected_blocks.append(blk)
        char_total += len(blk) + 2
        actual_end = u.unit_num
        if u.needs_vision:
            vision_needed.append(u.unit_num)

    next_cmd = None
    unread_ranges: list[str] = []
    if start > 1:
        unread_ranges.append(f"1-{start - 1}" if start > 2 else "1")
    if actual_end < total:
        nxt_start = actual_end + 1
        nxt_end = min(total, nxt_start + max_units - 1)
        next_cmd = f"python3 scripts/doc_engine.py read {shlex.quote(args.file)} --range {nxt_start}-{nxt_end}"
        unread_ranges.append(f"{nxt_start}-{total}" if nxt_start < total else str(total))

    payload = {
        "status": "OK",
        "file": str(path),
        "format": doc_fmt,
        "unit_kind": unit_kind,
        "cache_hit": cache_hit,
        "total_units": total,
        "returned_range": f"{start}-{actual_end}" if actual_end >= start else "",
        "remaining_units": max(0, total - actual_end),
        "unread_ranges": unread_ranges,
        "pages_needing_vision": vision_needed,
        "next_command": next_cmd,
        "warnings": doc_warnings,
        "content": "\n\n".join(selected_blocks),
    }
    return emit(0, payload, args.pretty)


def cmd_convert(args: argparse.Namespace) -> int:
    path = Path(args.file).resolve()
    if not path.is_file():
        return emit(1, {"status": "FAIL", "error": f"File not found: {path}"}, args.pretty)
    try:
        doc = parse_document(path, keep_headers=args.keep_headers)
    except PermissionError as exc:
        return emit(2, {"status": "SECURITY_BLOCK", "error": str(exc)}, args.pretty)
    except (zipfile.BadZipFile, ET.ParseError, json.JSONDecodeError, OSError) as exc:
        return emit(1, {"status": "FAIL", "error": f"Failed to parse document: {exc}"}, args.pretty)

    if doc.fmt == "legacy_ole":
        return emit(2, {"status": "HANDOFF", "format": doc.fmt, "warnings": doc.warnings}, args.pretty)
    total = len(doc.units)
    try:
        start, end = parse_range(args.range or "all", total, default_cap=total)
    except ValueError:
        return emit(1, {"status": "FAIL", "error": f"Invalid --range value: '{args.range}' (expected '1-10', '5', or 'all')"}, args.pretty)
    chosen = [u for u in doc.units if start <= u.unit_num <= end]
    vision_needed = [u.unit_num for u in chosen if u.needs_vision]

    parts: list[str] = []
    if args.front_matter:
        fm = [
            "---",
            f"source: {path.name}",
            f"format: {doc.fmt}",
            f"unit_kind: {doc.unit_kind}",
            f"total_units: {total}",
            "---",
        ]
        parts.append("\n".join(fm))
    for u in chosen:
        parts.append(format_unit_block(u))
    full_md = sanitize_markdown("\n\n".join(parts))

    if not args.output:
        if len(full_md.encode("utf-8")) > CHUNK_TRIGGER_BYTES:
            return emit(
                1,
                {
                    "status": "FAIL",
                    "error": f"Converted output ({len(full_md)} chars) exceeds stdout cap ({CHUNK_TRIGGER_BYTES} bytes). Pass -o <output.md> or use 'read --range'.",
                },
                args.pretty,
            )
        return emit(
            0,
            {
                "status": "OK",
                "format": doc.fmt,
                "unit_kind": doc.unit_kind,
                "units_converted": len(chosen),
                "total_units": total,
                "pages_needing_vision": vision_needed,
                "content": full_md,
            },
            args.pretty,
        )

    out_path = Path(args.output).resolve()
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(full_md, encoding="utf-8")
    return emit(
        0,
        {
            "status": "OK",
            "file": str(path),
            "output": str(out_path),
            "format": doc.fmt,
            "unit_kind": doc.unit_kind,
            "units_converted": len(chosen),
            "total_units": total,
            "bytes_written": len(full_md.encode("utf-8")),
            "pages_needing_vision": vision_needed,
            "warnings": doc.warnings,
        },
        args.pretty,
    )


def cmd_search(args: argparse.Namespace) -> int:
    path = Path(args.file).resolve()
    if not path.is_file():
        return emit(1, {"status": "FAIL", "error": f"File not found: {path}"}, args.pretty)
    query = args.query.strip()
    if not query:
        return emit(1, {"status": "FAIL", "error": "Query must be non-empty"}, args.pretty)

    stat = path.stat()
    cache_key = hashlib.sha256(f"{path}:{stat.st_mtime_ns}:{stat.st_size}:{args.keep_headers}".encode("utf-8")).hexdigest()[:16]
    idx_dir = Path(args.index_dir).resolve() if args.index_dir else Path(tempfile.gettempdir()) / "doc_forge_fts"
    idx_dir.mkdir(parents=True, exist_ok=True)
    db_path = idx_dir / f"{cache_key}.sqlite3"

    conn = sqlite3.connect(str(db_path))
    cache_hit = False
    total_units = 0
    try:
        cur = conn.cursor()
        exists = cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='units_fts'").fetchone()
        meta_exists = cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='doc_meta'").fetchone()
        if exists and meta_exists:
            row = cur.execute("SELECT val FROM doc_meta WHERE key='total_units'").fetchone()
            if row is not None:
                total_units = int(row[0])
                cache_hit = True

        if not cache_hit:
            try:
                doc = parse_document(path, keep_headers=args.keep_headers)
            except PermissionError as exc:
                return emit(2, {"status": "SECURITY_BLOCK", "error": str(exc)}, args.pretty)
            except (zipfile.BadZipFile, ET.ParseError, json.JSONDecodeError, OSError) as exc:
                return emit(1, {"status": "FAIL", "error": f"Failed to parse document: {exc}"}, args.pretty)

            if doc.fmt == "legacy_ole":
                return emit(2, {"status": "HANDOFF", "format": doc.fmt, "warnings": doc.warnings}, args.pretty)

            cur.execute("DROP TABLE IF EXISTS units_fts")
            cur.execute("DROP TABLE IF EXISTS doc_meta")
            cur.execute("CREATE VIRTUAL TABLE units_fts USING fts5(unit_num UNINDEXED, locator UNINDEXED, title, body_tok, body_raw UNINDEXED)")
            cur.execute("CREATE TABLE doc_meta (key TEXT PRIMARY KEY, val TEXT)")
            for u in doc.units:
                cur.execute(
                    "INSERT INTO units_fts VALUES (?, ?, ?, ?, ?)",
                    (u.unit_num, u.locator, cjk_bigram_tokenize(u.title), cjk_bigram_tokenize(u.markdown), u.markdown),
                )
            total_units = len(doc.units)
            vis_list = [u.unit_num for u in doc.units if u.needs_vision]
            meta_rows = [
                ("total_units", str(total_units)),
                ("format", doc.fmt),
                ("unit_kind", doc.unit_kind),
                ("vision_units", json.dumps(vis_list)),
                ("warnings", json.dumps(doc.warnings)),
            ]
            cur.executemany("INSERT OR REPLACE INTO doc_meta VALUES (?, ?)", meta_rows)
            conn.commit()

        q_tok = cjk_bigram_tokenize(query)
        terms = [re.sub(r'["\'*]', "", t) for t in q_tok.split()]
        terms = [t for t in terms if t.strip()]
        fts_query = " AND ".join(f'"{t}"' for t in terms) if terms else f'"{query.replace(chr(34), "")}"'
        top_k = max(1, int(args.top_k))
        try:
            rows = cur.execute(
                "SELECT unit_num, locator, body_raw, bm25(units_fts) AS score FROM units_fts WHERE units_fts MATCH ? ORDER BY score LIMIT ?",
                (fts_query, top_k),
            ).fetchall()
        except sqlite3.OperationalError:
            rows = []
        if not rows and len(query) == 1 and CJK_RE.match(query):
            rows = cur.execute(
                "SELECT unit_num, locator, body_raw, 0.0 FROM units_fts WHERE instr(body_raw, ?) > 0 OR instr(title, ?) > 0 LIMIT ?",
                (query, query, top_k),
            ).fetchall()
        elif not rows and any(ch in query for ch in ":+-/()"):
            rows = cur.execute(
                "SELECT unit_num, locator, body_raw, 0.0 FROM units_fts WHERE instr(lower(body_raw), lower(?)) > 0 LIMIT ?",
                (query, top_k),
            ).fetchall()
    finally:
        conn.close()

    hits: list[dict[str, Any]] = []
    for u_num, loc, raw_body, score in rows:
        pos = raw_body.lower().find(query.lower())
        if pos >= 0:
            s = max(0, pos - 60)
            e = min(len(raw_body), pos + len(query) + 100)
            snippet = raw_body[s:e].replace("\n", " ").strip()
        else:
            snippet = raw_body[:160].replace("\n", " ").strip()
        hits.append({
            "unit": int(u_num),
            "locator": loc,
            "score": round(float(score), 4),
            "snippet": snippet,
            "read_command": f"python3 scripts/doc_engine.py read {shlex.quote(args.file)} --range {u_num}-{u_num}",
        })

    return emit(
        0,
        {
            "status": "OK",
            "file": str(path),
            "query": query,
            "cache_hit": cache_hit,
            "total_units": total_units,
            "hit_count": len(hits),
            "hits": hits,
        },
        args.pretty,
    )


def cmd_verify(args: argparse.Namespace) -> int:
    path = Path(args.file).resolve()
    errors, stats = verify_markdown_file(path, expected_units=args.expected_units, unit_kind=args.unit_kind)
    code = 0 if not errors else 1
    return emit(
        code,
        {
            "status": "PASS" if code == 0 else "FAIL",
            "file": str(path),
            "errors": errors,
            "stats": stats,
        },
        args.pretty,
    )


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(description=f"doc-forge zero-dependency stdlib document engine (v{VERSION})")
    p.add_argument("--pretty", action="store_true", help="Pretty-print JSON output")
    sub = p.add_subparsers(dest="subcommand", required=True)

    p_ins = sub.add_parser("inspect", help="Inspect format, unit count, TOC, and backends without dumping body")
    p_ins.add_argument("file")
    p_ins.add_argument("--keep-headers", action="store_true")
    p_ins.add_argument("--deep", action="store_true", help="Force full PDF parse and per-page Vision scan during inspect")

    p_read = sub.add_parser("read", help="Read a hard-capped window of units with next_command cursor")
    p_read.add_argument("file")
    p_read.add_argument("--range", default=None, help="1-indexed range like '1-10' or single unit '5'")
    p_read.add_argument("--max-units", type=int, default=DEFAULT_MAX_UNITS)
    p_read.add_argument("--max-chars", type=int, default=DEFAULT_MAX_CHARS)
    p_read.add_argument("--index-dir", default=None)
    p_read.add_argument("--keep-headers", action="store_true")

    p_conv = sub.add_parser("convert", help="Convert document to Markdown (use -o for files >40 KB)")
    p_conv.add_argument("file")
    p_conv.add_argument("-o", "--output", default=None)
    p_conv.add_argument("--range", default="all")
    p_conv.add_argument("--keep-headers", action="store_true")
    p_conv.add_argument("--front-matter", action="store_true")

    p_srch = sub.add_parser("search", help="Search document with local SQLite FTS5 (EN + CJK bigrams)")
    p_srch.add_argument("file")
    p_srch.add_argument("query")
    p_srch.add_argument("--top-k", type=int, default=5)
    p_srch.add_argument("--index-dir", default=None)
    p_srch.add_argument("--keep-headers", action="store_true")

    p_ver = sub.add_parser("verify", help="Verify Markdown coverage, GFM table balance, math, and base64 hygiene")
    p_ver.add_argument("file")
    p_ver.add_argument("--expected-units", type=int, default=None)
    p_ver.add_argument("--unit-kind", default=None)
    return p


def main() -> int:
    args = build_parser().parse_args()
    handlers = {
        "inspect": cmd_inspect,
        "read": cmd_read,
        "convert": cmd_convert,
        "search": cmd_search,
        "verify": cmd_verify,
    }
    return handlers[args.subcommand](args)


if __name__ == "__main__":
    sys.exit(main())
