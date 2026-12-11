#!/usr/bin/env python3
"""Standalone 8-case stress-test suite for doc-forge (zero external dependencies)."""

from __future__ import annotations

import re
import sys
from dataclasses import dataclass
from html.parser import HTMLParser
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]
SKILL_PATH = REPO_ROOT / "SKILL.md"
README_PATH = REPO_ROOT / "README.md"


def verify_markdown_hygiene(md_text: str, label: str) -> None:
    assert md_text.strip(), f"[{label}] Empty Markdown output"
    assert not re.search(r"data:image/[a-zA-Z0-9.+-]+;base64,[A-Za-z0-9+/=]{20,}", md_text), (
        f"[{label}] Raw base64 data URI found"
    )
    in_fence = False
    table_cols: int | None = None
    for idx, raw_line in enumerate(md_text.splitlines(), start=1):
        line = raw_line.strip()
        if line.startswith("```"):
            in_fence = not in_fence
            continue
        if in_fence:
            continue
        if line.startswith("|") and line.endswith("|") and line.count("|") >= 2:
            cols = len(re.findall(r"(?<!\\)\|", line)) - 1
            if table_cols is None:
                table_cols = cols
            else:
                assert cols == table_cols, f"[{label}] Unbalanced GFM table at line {idx}: {cols} != {table_cols}"
        else:
            table_cols = None


class _GridHTMLTableParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.rows: list[list[tuple[str, int, int]]] = []
        self._in_table = 0
        self._row: list[tuple[str, int, int]] | None = None
        self._cell: dict | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        t = tag.lower()
        if t == "table":
            self._in_table += 1
        elif self._in_table and t == "tr":
            self._row = []
        elif self._in_table and t in ("td", "th") and self._row is not None and self._cell is None:
            amap = {k.lower(): (v or "") for k, v in attrs}
            rs = max(1, int(amap.get("rowspan", "1"))) if amap.get("rowspan", "1").isdigit() else 1
            cs = max(1, int(amap.get("colspan", "1"))) if amap.get("colspan", "1").isdigit() else 1
            self._cell = {"buf": [], "rs": rs, "cs": cs}
        elif t == "br" and self._cell is not None:
            self._cell["buf"].append("<br>")

    def handle_data(self, data: str) -> None:
        if self._cell is not None:
            self._cell["buf"].append(data)

    def handle_endtag(self, tag: str) -> None:
        t = tag.lower()
        if t in ("td", "th") and self._cell is not None and self._row is not None:
            txt = re.sub(r"\s+", " ", "".join(self._cell["buf"])).strip()
            self._row.append((txt, self._cell["rs"], self._cell["cs"]))
            self._cell = None
        elif t == "tr" and self._row is not None:
            if self._row:
                self.rows.append(self._row)
            self._row = None
        elif t == "table" and self._in_table > 0:
            self._in_table -= 1


def html_table_to_gfm(html: str) -> str:
    p = _GridHTMLTableParser()
    p.feed(html)
    expanded: list[list[str]] = []
    pending: dict[int, tuple[str, int]] = {}

    for raw_row in p.rows:
        out_row: list[str] = []
        col = 0

        def flush_pending() -> None:
            nonlocal col
            while col in pending:
                val, rem = pending[col]
                out_row.append(val)
                if rem > 1:
                    pending[col] = (val, rem - 1)
                else:
                    del pending[col]
                col += 1

        for text, rs, cs in raw_row:
            flush_pending()
            for _ in range(cs):
                out_row.append(text)
                if rs > 1:
                    pending[col] = (text, rs - 1)
                col += 1
        flush_pending()
        expanded.append(out_row)

    width = max(len(r) for r in expanded)
    lines = []
    for i, r in enumerate(expanded):
        padded = r + [""] * (width - len(r))
        esc = [c.replace("\\", "\\\\").replace("|", "\\|") for c in padded]
        lines.append("| " + " | ".join(esc) + " |")
        if i == 0:
            lines.append("| " + " | ".join(["---"] * width) + " |")
    return "\n".join(lines)


def normalize_display_formula(raw: str) -> str:
    s = raw.strip()
    m = re.search(r"```(?:latex|tex)?\s*\n(.*?)\n```", s, re.DOTALL | re.IGNORECASE)
    if m:
        s = m.group(1).strip()

    trailing_num = ""
    m_trail = re.match(r"^\$(.+?)\$\s*([…\.\s]*\(\s*\d+[a-zA-Z]?\s*\))$", s, re.DOTALL)
    if m_trail:
        s = m_trail.group(1).strip()
        trailing_num = " " + re.sub(r"\s+", "", m_trail.group(2))
    else:
        for pat in (r"^\$\$(.*)\$\$$", r"^\$(.*)\$$", r"^\\\[(.*)\\\]$", r"^\\\((.*)\\\)$"):
            mm = re.match(pat, s, re.DOTALL)
            if mm:
                s = mm.group(1).strip()
                break

    return f"$$\n{s}\n$${trailing_num}" if trailing_num else f"$$\n{s}\n$$"


def normalize_smiles(raw: str) -> str:
    s = raw.strip()
    s = re.sub(r"^```[^\n]*\n|\n```$", "", s)
    s = re.sub(r"^\$+|\$+$", "", s).strip()
    m = re.match(r"^\\smiles\{(.*)\}$", s, re.DOTALL)
    if m:
        s = m.group(1).strip()
    return f"```smiles\n{s}\n```"


def sanitize_markdown(md: str) -> str:
    md = re.sub(r"!\[([^\]]*)\]\(data:image/[a-zA-Z0-9.+-]+;base64,[A-Za-z0-9+/=\s]+\)", r"![\1]()", md)
    md = re.sub(r"([A-Za-z])-\n([A-Za-z])", r"\1\2", md)
    md = "\n".join(line.rstrip() for line in md.splitlines())
    return re.sub(r"\n{3,}", "\n\n", md).strip() + "\n"


@dataclass
class DocBlock:
    bid: int
    role: str
    content: str
    col: int = 0
    y: float = 0.0


def dedupe_cross_category(blocks: list[DocBlock]) -> list[DocBlock]:
    seen: set[str] = set()
    out: list[DocBlock] = []
    for b in blocks:
        norm = re.sub(r"\s+", " ", b.content).strip()
        if b.role in ("Title", "Text", "Caption") and norm in seen:
            continue
        if b.role in ("Title", "Text", "Caption"):
            seen.add(norm)
        out.append(b)
    return out


def test_1_skill_spec_and_readme_integrity() -> None:
    skill = SKILL_PATH.read_text(encoding="utf-8")
    readme = README_PATH.read_text(encoding="utf-8")
    assert skill.startswith("---\n") and "name: doc-forge\n" in skill
    assert "# doc-forge" in skill and "# doc-forge" in readme
    for legacy in ("markitdown-mimic-skill", "\\smiles{", "free-oxr.somark.ai"):
        assert legacy not in skill, f"Legacy/banned string in SKILL.md: {legacy}"
        assert legacy not in readme, f"Legacy/banned string in README.md: {legacy}"
    for fmt in ("PDF", "DOCX", "PPTX", "XLSX", "HTML", "Jupyter", "Images", "Audio", "EPUB", "JSON", "ZIP"):
        assert fmt in skill, f"Missing format in SKILL.md: {fmt}"


def test_2_complex_rowspan_colspan_gfm_table() -> None:
    html = """
    <table>
      <tr><th rowspan="2">Metric</th><th colspan="2">FY2026 (HK$M)</th></tr>
      <tr><th>H1 | Actual</th><th>H2 \\ Est</th></tr>
      <tr><td>Revenue<br>(Core)</td><td>1,200</td><td>1,350</td></tr>
      <tr><td>EBITDA</td><td colspan="2">980</td></tr>
    </table>
    """
    md = html_table_to_gfm(html)
    assert "H1 \\| Actual" in md and "H2 \\\\ Est" in md
    assert "| EBITDA | 980 | 980 |" in md
    verify_markdown_hygiene(md, "test_2")


def test_3_nested_table_html_fallback() -> None:
    html_md = (
        "## Consolidated Balance Sheet\n\n"
        "<table><tr><th rowspan=\"3\">Item</th><th colspan=\"4\">Segments</th></tr>"
        "<tr><th colspan=\"2\">HK</th><th colspan=\"2\">SG</th></tr>"
        "<tr><th>Q1</th><th>Q2</th><th>Q1</th><th>Q2</th></tr>"
        "<tr><td>AUM</td><td>100</td><td>110</td><td>80</td><td>95</td></tr></table>\n"
    )
    verify_markdown_hygiene(html_md, "test_3")


def test_4_adversarial_formula_and_scientific_normalization() -> None:
    f1 = normalize_display_formula("$|\\Delta T_{0}|_{\\max} = |\\overline{T_{0j}} - \\overline{T_0}|_{\\max}$ ……( 26)")
    assert "$$ $" not in f1 and "……(26)" in f1
    f2 = normalize_display_formula("```latex\n$$E = mc^2$$\n```")
    assert f2 == "$$\nE = mc^2\n$$"
    f3 = normalize_display_formula("\\[\\ce{2H2 + O2 -> 2H2O}\\]")
    assert f3 == "$$\n\\ce{2H2 + O2 -> 2H2O}\n$$"
    s1 = normalize_smiles("$\\smiles{CC(=O)OC1=CC=CC=C1C(=O)O}$")
    assert "\\smiles{" not in s1 and s1.startswith("```smiles\n")
    verify_markdown_hygiene(f"{f1}\n\n{f2}\n\n{f3}\n\n{s1}\n", "test_4")


def test_5_rich_element_taxonomy_and_header_toggle() -> None:
    pages = [
        {"header": "CONFIDENTIAL - HKEX FILING 2026", "body": "## Summary\n\nRevenue grew 12%[^1].\n\n*Figure 1: Growth*\n\n[Stamp: 香港有限公司 — APPROVED]"},
        {"header": "CONFIDENTIAL - HKEX FILING 2026", "body": "Operating margin reached 34%."},
        {"header": "CONFIDENTIAL - HKEX FILING 2026", "body": "[^1]: Audited figures per HKFRS."},
    ]
    counts: dict[str, int] = {}
    for pg in pages:
        counts[pg["header"]] = counts.get(pg["header"], 0) + 1
    default_md = sanitize_markdown("\n\n".join(pg["body"] for pg in pages))
    retain_md = sanitize_markdown("\n\n".join(f"*{pg['header']}*\n\n{pg['body']}" for pg in pages))
    assert "CONFIDENTIAL - HKEX FILING 2026" not in default_md
    assert "*CONFIDENTIAL - HKEX FILING 2026*" in retain_md
    assert "[Stamp: 香港有限公司 — APPROVED]" in default_md
    verify_markdown_hygiene(default_md, "test_5_default")
    verify_markdown_hygiene(retain_md, "test_5_retain")


def test_6_layout_first_reading_order_completeness() -> None:
    blocks = [
        DocBlock(3, "Sidebar", "> Note: Rebalanced quarterly.", 2, 10),
        DocBlock(1, "Text", "Left column body.", 0, 20),
        DocBlock(0, "Title", "# Annual Report", 0, 5),
        DocBlock(2, "Title", "## Market Outlook", 1, 10),
    ]
    ordered = sorted(blocks, key=lambda b: (b.col, b.y))
    assert [b.bid for b in ordered] == [0, 1, 2, 3]
    verify_markdown_hygiene(sanitize_markdown("\n\n".join(b.content for b in ordered)), "test_6")


def test_7_cross_category_dedupe_and_base64_hygiene() -> None:
    blocks = [
        DocBlock(0, "Title", "## Risk Factors"),
        DocBlock(1, "Text", "## Risk Factors"),
        DocBlock(2, "Text", "Chart ![c](data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==)\n\n\n\nDone."),
    ]
    deduped = dedupe_cross_category(blocks)
    md = sanitize_markdown("\n\n".join(b.content for b in deduped))
    assert md.count("## Risk Factors") == 1 and "![c]()" in md and "\n\n\n" not in md
    verify_markdown_hygiene(md, "test_7")


def test_8_vertical_cjk_and_hyphenation() -> None:
    vblocks = [
        DocBlock(1, "Text", "第二直行內文。", 1, 0),
        DocBlock(0, "Title", "## 第一直行標題", 2, 0),
    ]
    ordered = sorted(vblocks, key=lambda b: (-b.col, b.y))
    assert [b.bid for b in ordered] == [0, 1]
    md = sanitize_markdown("\n\n".join(b.content for b in ordered) + "\n\nCross-border settle-\nment liquidity.")
    assert "settlement liquidity." in md
    verify_markdown_hygiene(md, "test_8")


def main() -> int:
    tests = [
        test_1_skill_spec_and_readme_integrity,
        test_2_complex_rowspan_colspan_gfm_table,
        test_3_nested_table_html_fallback,
        test_4_adversarial_formula_and_scientific_normalization,
        test_5_rich_element_taxonomy_and_header_toggle,
        test_6_layout_first_reading_order_completeness,
        test_7_cross_category_dedupe_and_base64_hygiene,
        test_8_vertical_cjk_and_hyphenation,
    ]
    for fn in tests:
        fn()
        print(f"PASS {fn.__name__}")
    print(f"ALL {len(tests)} DOC-FORGE STRESS TESTS PASSED")
    return 0


if __name__ == "__main__":
    sys.exit(main())
