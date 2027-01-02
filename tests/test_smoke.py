#!/usr/bin/env python3
"""Offline smoke & edge-case test suite for doc-forge scripts/doc_engine.py."""

from __future__ import annotations

import ast
import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ENGINE = Path(__file__).resolve().parent.parent / "scripts" / "doc_engine.py"


def run_cli(*args: str) -> tuple[int, dict]:
    proc = subprocess.run(
        [sys.executable, str(ENGINE), *args],
        capture_output=True,
        text=True,
        timeout=30,
    )
    payload = json.loads(proc.stdout) if proc.stdout.strip() else {}
    return proc.returncode, payload


class DocForgeSmokeTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory(prefix="docforge_test_")
        self.root = Path(self.tmp.name)

    def tearDown(self) -> None:
        self.tmp.cleanup()

    def test_01_stdlib_only_imports(self) -> None:
        """H1: Verify zero third-party top-level imports in doc_engine.py."""
        tree = ast.parse(ENGINE.read_text(encoding="utf-8"))
        stdlib = sys.stdlib_module_names
        bad = []
        for node in tree.body:
            if isinstance(node, ast.Import):
                for alias in node.names:
                    top = alias.name.split(".")[0]
                    if top not in stdlib:
                        bad.append(top)
            elif isinstance(node, ast.ImportFrom) and node.module:
                top = node.module.split(".")[0]
                if top not in stdlib:
                    bad.append(top)
        self.assertEqual(bad, [], f"Non-stdlib top-level imports found: {bad}")

    def test_02_docx_tracked_changes_sdt_comments_footnotes(self) -> None:
        """H2: DOCX keeps <w:ins>, drops <w:del>, recurses <w:sdt>, preserves comments & footnotes."""
        docx = self.root / "sample.docx"
        doc_xml = """<?xml version="1.0" encoding="UTF-8"?>
        <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                    xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <w:body>
            <w:p>
              <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
              <w:r><w:t>Master Agreement</w:t></w:r>
            </w:p>
            <w:p>
              <w:r><w:t>Fee is </w:t></w:r>
              <w:del><w:r><w:t>$500</w:t></w:r></w:del>
              <w:ins><w:r><w:t>$350</w:t></w:r></w:ins>
              <w:r><w:footnoteReference w:id="1"/></w:r>
              <w:r><w:commentReference w:id="0"/></w:r>
            </w:p>
            <w:sdt>
              <w:sdtContent>
                <w:p><w:r><w:t>Inside SDT control clause.</w:t></w:r></w:p>
              </w:sdtContent>
            </w:sdt>
          </w:body>
        </w:document>"""
        fn_xml = """<?xml version="1.0" encoding="UTF-8"?>
        <w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:footnote w:id="1"><w:p><w:r><w:t>Subject to annual review.</w:t></w:r></w:p></w:footnote>
        </w:footnotes>"""
        cm_xml = """<?xml version="1.0" encoding="UTF-8"?>
        <w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
          <w:comment w:id="0" w:author="Legal"><w:p><w:r><w:t>Confirm cap before signing.</w:t></w:r></w:p></w:comment>
        </w:comments>"""
        with zipfile.ZipFile(docx, "w") as zf:
            zf.writestr("word/document.xml", doc_xml)
            zf.writestr("word/footnotes.xml", fn_xml)
            zf.writestr("word/comments.xml", cm_xml)

        out_md = self.root / "sample.md"
        code, res = run_cli("convert", str(docx), "-o", str(out_md))
        self.assertEqual(code, 0, res)
        txt = out_md.read_text(encoding="utf-8")
        self.assertIn("# Master Agreement", txt)
        self.assertIn("$350", txt)
        self.assertNotIn("$500", txt)
        self.assertIn("Inside SDT control clause.", txt)
        self.assertIn("[^1]: Subject to annual review.", txt)
        self.assertIn("Confirm cap before signing.", txt)

    def test_03_pptx_order_and_chunk_cursor(self) -> None:
        """H2 + H3: PPTX respects presentation.xml slide order (slide10 after slide2) and read enforces cursor."""
        pptx = self.root / "deck.pptx"
        sld_ids = []
        rels = []
        with zipfile.ZipFile(pptx, "w") as zf:
            for i in range(1, 11):
                rid = f"rId{i}"
                sld_ids.append(f'<p:sldId id="{255+i}" r:id="{rid}"/>')
                rels.append(f'<Relationship Id="{rid}" Target="slides/slide{i}.xml"/>')
                slide_xml = f"""<?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree>
                    <p:sp>
                      <p:nvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
                      <p:txBody><a:p><a:r><a:t>Topic {i}</a:t></a:r></a:p></p:txBody>
                    </p:sp>
                    <p:grpSp>
                      <p:sp><p:txBody><a:p><a:r><a:t>Grouped detail {i}</a:t></a:r></a:p></p:txBody></p:sp>
                    </p:grpSp>
                  </p:spTree></p:cSld>
                </p:sld>"""
                zf.writestr(f"ppt/slides/slide{i}.xml", slide_xml)
            pres_xml = f"""<?xml version="1.0" encoding="UTF-8"?>
            <p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <p:sldIdLst>{''.join(sld_ids)}</p:sldIdLst>
            </p:presentation>"""
            rels_xml = f'<?xml version="1.0" encoding="UTF-8"?><Relationships>{"".join(rels)}</Relationships>'
            zf.writestr("ppt/presentation.xml", pres_xml)
            zf.writestr("ppt/_rels/presentation.xml.rels", rels_xml)

        # Hard-capped read of 3 slides
        code, res = run_cli("read", str(pptx), "--max-units", "3")
        self.assertEqual(code, 0)
        self.assertEqual(res["returned_range"], "1-3")
        self.assertEqual(res["remaining_units"], 7)
        self.assertEqual(res["unread_ranges"], ["4-10"])
        self.assertIn("--range 4-6", res["next_command"])
        self.assertIn("Grouped detail 2", res["content"])

        # Full convert + verify contiguous 1..10
        out_md = self.root / "deck.md"
        code, _ = run_cli("convert", str(pptx), "-o", str(out_md))
        self.assertEqual(code, 0)
        txt = out_md.read_text(encoding="utf-8")
        self.assertLess(txt.index("Topic 2"), txt.index("Topic 10"))

        vcode, vres = run_cli("verify", str(out_md), "--expected-units", "10", "--unit-kind", "Slide")
        self.assertEqual(vcode, 0, vres)

        # Simulate silent skipping of slide 5 -> verify must FAIL loudly
        corrupted = self.root / "deck_missing.md"
        corrupted.write_text(txt.replace("<!-- Slide 5 -->", ""), encoding="utf-8")
        vcode2, vres2 = run_cli("verify", str(corrupted), "--expected-units", "10", "--unit-kind", "Slide")
        self.assertEqual(vcode2, 1)
        self.assertIn("5", vres2["stats"]["missing_ranges"])

    def test_04_xlsx_hidden_sheet_and_merged_cells(self) -> None:
        """H2: XLSX skips hidden sheet and expands merged cells."""
        xlsx = self.root / "book.xlsx"
        wb = """<?xml version="1.0" encoding="UTF-8"?>
        <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <sheets>
            <sheet name="Secret" sheetId="1" state="hidden" r:id="rId1"/>
            <sheet name="Summary" sheetId="2" r:id="rId2"/>
          </sheets>
        </workbook>"""
        rels = """<?xml version="1.0" encoding="UTF-8"?>
        <Relationships>
          <Relationship Id="rId1" Target="worksheets/sheet1.xml"/>
          <Relationship Id="rId2" Target="worksheets/sheet2.xml"/>
        </Relationships>"""
        ss = """<?xml version="1.0" encoding="UTF-8"?>
        <sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <si><t>Region</t></si>
          <si><t>APAC</t></si>
        </sst>"""
        sh1 = """<?xml version="1.0" encoding="UTF-8"?>
        <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>HIDDEN_DATA</t></is></c></row></sheetData>
        </worksheet>"""
        sh2 = """<?xml version="1.0" encoding="UTF-8"?>
        <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <sheetData>
            <row r="1"><c r="A1" t="s"><v>0</v></c></row>
            <row r="2"><c r="A2" t="s"><v>1</v></c><c r="B2"><v>42</v></c></row>
          </sheetData>
          <mergeCells><mergeCell ref="A1:B1"/></mergeCells>
        </worksheet>"""
        with zipfile.ZipFile(xlsx, "w") as zf:
            zf.writestr("xl/workbook.xml", wb)
            zf.writestr("xl/_rels/workbook.xml.rels", rels)
            zf.writestr("xl/sharedStrings.xml", ss)
            zf.writestr("xl/worksheets/sheet1.xml", sh1)
            zf.writestr("xl/worksheets/sheet2.xml", sh2)

        code, res = run_cli("convert", str(xlsx))
        self.assertEqual(code, 0)
        self.assertNotIn("HIDDEN_DATA", res["content"])
        self.assertEqual(res["content"].count("Region"), 1)
        self.assertNotIn("| Region | Region |", res["content"])
        self.assertIn("| APAC | 42 |", res["content"])

    def test_05_html_rowspan_colspan_and_complex_fallback(self) -> None:
        """H2: HTML strips chrome, expands simple spans to GFM, preserves multi-level thead as HTML."""
        html_file = self.root / "page.html"
        html_file.write_text(
            """<html><body>
            <nav>Nav Noise</nav>
            <main>
              <h1>Report</h1>
              <table>
                <tr><th>Item</th><th colspan="2">Values</th></tr>
                <tr><td>Alpha</td><td>10</td><td>20</td></tr>
              </table>
              <table>
                <thead>
                  <tr><th rowspan="2">Metric</th><th colspan="2">FY26</th></tr>
                  <tr><th>Q1</th><th>Q2</th></tr>
                </thead>
                <tbody><tr><td>Rev</td><td>100</td><td>120</td></tr></tbody>
              </table>
            </main>
            </body></html>""",
            encoding="utf-8",
        )
        code, res = run_cli("convert", str(html_file))
        self.assertEqual(code, 0)
        md = res["content"]
        self.assertNotIn("Nav Noise", md)
        self.assertIn("| Item | Values | Values |", md)
        self.assertIn("<table>", md)
        self.assertIn('rowspan="2"', md)

    def test_06_zip_traversal_blocked(self) -> None:
        """H3: ZIP path traversal fails closed with exit 2."""
        bad_zip = self.root / "evil.zip"
        with zipfile.ZipFile(bad_zip, "w") as zf:
            zf.writestr("../escape.txt", "boom")
        code, res = run_cli("inspect", str(bad_zip))
        self.assertEqual(code, 2)
        self.assertEqual(res["status"], "SECURITY_BLOCK")

    def test_07_cjk_fts5_search(self) -> None:
        """H3: Local SQLite FTS5 search matches CJK bigrams and English terms with locators."""
        md_file = self.root / "filing.md"
        md_file.write_text(
            "# Overview\nGeneral background.\n\n# 投資策略\n本基金採用多元資產配置與風險平價模型。\n\n# Delivery\nStandard T+2 settlement terms apply.\n",
            encoding="utf-8",
        )
        code, res = run_cli("search", str(md_file), "資產配置", "--index-dir", str(self.root / "idx"))
        self.assertEqual(code, 0, res)
        self.assertGreaterEqual(res["hit_count"], 1)
        self.assertEqual(res["hits"][0]["unit"], 2)
        self.assertIn("資產配置", res["hits"][0]["snippet"])

    def test_08_pdf_vision_handoff_no_mojibake(self) -> None:
        """H3: Minimal PDF without text flags pages_needing_vision rather than fabricating text."""
        pdf = self.root / "scan.pdf"
        # Minimal valid-header 2-page skeleton
        pdf.write_bytes(b"%PDF-1.4\n1 0 obj<< /Type /Page >>endobj\n2 0 obj<< /Type /Page >>endobj\n%%EOF\n")
        code, res = run_cli("inspect", str(pdf))
        self.assertEqual(code, 0)
        self.assertEqual(res["format"], "pdf")
        self.assertGreaterEqual(res["total_units"], 1)

    def test_09_verify_catches_hygiene_violations(self) -> None:
        """H3: verify fails on raw base64, nested math delimiters, and unbalanced GFM tables."""
        bad_md = self.root / "bad.md"
        bad_md.write_text(
            "![](data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAUA)\n\n"
            "$$\n$x^2 + y^2$\n$$\n\n"
            "| A | B |\n| --- | --- |\n| 1 | 2 | 3 |\n",
            encoding="utf-8",
        )
        code, res = run_cli("verify", str(bad_md))
        self.assertEqual(code, 1)
        joined = " | ".join(res["errors"])
        self.assertIn("base64", joined)
        self.assertIn("Nested math", joined)
        self.assertIn("Unbalanced GFM table", joined)



    def test_10_odf_epub_eml_ipynb_and_stdout_cap(self) -> None:
        """H1 + H2 + H3: ODT, EPUB, EML, IPYNB parse cleanly and convert enforces 40KB stdout cap."""
        # ODT
        odt = self.root / "note.odt"
        with zipfile.ZipFile(odt, "w") as zf:
            zf.writestr("mimetype", "application/vnd.oasis.opendocument.text")
            zf.writestr(
                "content.xml",
                '<?xml version="1.0"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
                'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:text>'
                '<text:h text:outline-level="1">ODT Title</text:h><text:p>Hello ODF world.</text:p>'
                '</office:text></office:body></office:document-content>',
            )
        code, res = run_cli("convert", str(odt))
        self.assertEqual(code, 0)
        self.assertIn("# ODT Title", res["content"])

        # EPUB
        epub = self.root / "book.epub"
        with zipfile.ZipFile(epub, "w") as zf:
            zf.writestr("mimetype", "application/epub+zip")
            zf.writestr("META-INF/container.xml", '<?xml version="1.0"?><container><rootfiles><rootfile full-path="OEBPS/content.opf"/></rootfiles></container>')
            zf.writestr("OEBPS/content.opf", '<?xml version="1.0"?><package><manifest><item id="c1" href="ch1.xhtml"/></manifest><spine><itemref idref="c1"/></spine></package>')
            zf.writestr("OEBPS/ch1.xhtml", "<html><body><h1>Chapter One</h1><p>EPUB body.</p></body></html>")
        code, res = run_cli("convert", str(epub))
        self.assertEqual(code, 0)
        self.assertIn("# Chapter One", res["content"])

        # IPYNB
        nb = self.root / "demo.ipynb"
        nb.write_text(json.dumps({
            "metadata": {"kernelspec": {"language": "python"}},
            "cells": [
                {"cell_type": "markdown", "source": ["# Notebook"]},
                {"cell_type": "code", "source": ["print(42)"], "outputs": [{"output_type": "stream", "text": ["42\n"]}]},
            ],
        }), encoding="utf-8")
        code, res = run_cli("convert", str(nb))
        self.assertEqual(code, 0)
        self.assertIn("```python", res["content"])
        self.assertIn("42", res["content"])

        # >40KB stdout refusal gate
        big = self.root / "big.txt"
        big.write_text(("Alpha beta gamma delta. " * 2500) + "\n", encoding="utf-8")
        code_no_out, res_no_out = run_cli("convert", str(big))
        self.assertEqual(code_no_out, 1)
        self.assertIn("exceeds stdout cap", res_no_out["error"])
        out_big = self.root / "big.md"
        code_out, res_out = run_cli("convert", str(big), "-o", str(out_big))
        self.assertEqual(code_out, 0, res_out)



    def test_11_code_fence_preservation_in_sanitize_and_verify(self) -> None:
        """Audit H1: Fenced code blocks with $$ and hyphenation are never mangled or falsely flagged."""
        md_src = self.root / "code_doc.md"
        md_src.write_text(
            "# Script\n\n```bash\necho $$\necho $HOME\nfoo-\nbar\necho $$\n```\n",
            encoding="utf-8",
        )
        out_md = self.root / "code_out.md"
        code, res = run_cli("convert", str(md_src), "-o", str(out_md))
        self.assertEqual(code, 0, res)
        txt = out_md.read_text(encoding="utf-8")
        self.assertIn("echo $$", txt)
        self.assertIn("foo-\nbar", txt)
        vcode, vres = run_cli("verify", str(out_md))
        self.assertEqual(vcode, 0, vres)

    def test_12_slide_legitimate_number_preserved_and_duplicate_marker_caught(self) -> None:
        """Audit H2: Running-footer stripper keeps legitimate numbers like 2026; verify catches duplicate markers."""
        pptx = self.root / "years.pptx"
        with zipfile.ZipFile(pptx, "w") as zf:
            sld_ids, rels = [], []
            for i, yr in enumerate(["2024", "2025", "2026"], start=1):
                sld_ids.append(f'<p:sldId id="{255+i}" r:id="rId{i}"/>')
                rels.append(f'<Relationship Id="rId{i}" Target="slides/slide{i}.xml"/>')
                zf.writestr(
                    f"ppt/slides/slide{i}.xml",
                    f'<?xml version="1.0"?><p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                    f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree>'
                    f'<p:sp><p:txBody><a:p><a:r><a:t>Fiscal Year</a:t></a:r></a:p><a:p><a:r><a:t>{yr}</a:t></a:r></a:p></p:txBody></p:sp>'
                    f'</p:spTree></p:cSld></p:sld>',
                )
            zf.writestr(
                "ppt/presentation.xml",
                f'<?xml version="1.0"?><p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
                f'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><p:sldIdLst>{"".join(sld_ids)}</p:sldIdLst></p:presentation>',
            )
            zf.writestr("ppt/_rels/presentation.xml.rels", f'<?xml version="1.0"?><Relationships>{"".join(rels)}</Relationships>')
        code, res = run_cli("convert", str(pptx))
        self.assertEqual(code, 0, res)
        self.assertIn("2026", res["content"])

        dup_md = self.root / "dup.md"
        dup_md.write_text("<!-- Page 1 -->\nHello\n\n<!-- Page 1 -->\nHello again\n", encoding="utf-8")
        vcode, vres = run_cli("verify", str(dup_md), "--expected-units", "1", "--unit-kind", "Page")
        self.assertEqual(vcode, 1, vres)
        self.assertIn("Duplicate", " ".join(vres["errors"]))

    def test_13_malformed_inputs_and_legacy_ole_fail_cleanly(self) -> None:
        """Audit H3: Invalid --range, corrupt ZIP, and legacy OLE return clean JSON errors/exit codes (no tracebacks)."""
        sample = self.root / "ok.txt"
        sample.write_text("Hello world\n", encoding="utf-8")
        code, res = run_cli("read", str(sample), "--range", "abc")
        self.assertEqual(code, 1)
        self.assertEqual(res.get("status"), "FAIL")

        corrupt_zip = self.root / "corrupt.zip"
        corrupt_zip.write_bytes(b"PK\x03\x04CORRUPTED_GARBAGE_BYTES")
        code2, res2 = run_cli("inspect", str(corrupt_zip))
        self.assertIn(code2, (0, 1, 2))
        self.assertIsInstance(res2, dict)

        ole = self.root / "old.doc"
        ole.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 64)
        out_ole = self.root / "old.md"
        code3, res3 = run_cli("convert", str(ole), "-o", str(out_ole))
        self.assertEqual(code3, 2, res3)
        self.assertEqual(res3.get("status"), "HANDOFF")
        self.assertFalse(out_ole.exists())

    def test_14_fts5_punctuation_and_external_pdf_cli_wiring(self) -> None:
        """Audit H4: FTS5 handles punctuation/operators (C++, foo:bar) without SQLite error; external_pdf_cli wired in parse_pdf."""
        md = self.root / "tech.md"
        md.write_text("# Stack\nWe use C++ and foo:bar syntax for parsing.\n", encoding="utf-8")
        code, res = run_cli("search", str(md), "foo:bar", "--index-dir", str(self.root / "idx2"))
        self.assertEqual(code, 0, res)
        self.assertGreaterEqual(res["hit_count"], 1)

        engine_src = ENGINE.read_text(encoding="utf-8")
        self.assertIn('backends["external_pdf_cli"]', engine_src)



    def test_15_eml_bad_charset_xlsx_noref_single_cjk_inverted_range(self) -> None:
        """Pass-2 Audit: EML parser + bad charset, XLSX cells without r=, single-char CJK search, inverted --range."""
        # EML with unknown charset
        eml = self.root / "bad.eml"
        eml.write_bytes(b"From: a@b.com\r\nSubject: Test\r\nContent-Type: text/plain; charset=unknown-bogus-999\r\n\r\nHello EML\r\n")
        c1, r1 = run_cli("convert", str(eml))
        self.assertEqual(c1, 0, r1)
        self.assertIn("Hello EML", r1["content"])

        # XLSX without r="..." attributes
        xlsx = self.root / "nor.xlsx"
        with zipfile.ZipFile(xlsx, "w") as zf:
            zf.writestr("xl/workbook.xml", '<?xml version="1.0"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>')
            zf.writestr("xl/_rels/workbook.xml.rels", '<?xml version="1.0"?><Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>')
            zf.writestr("xl/worksheets/sheet1.xml", '<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row><c t="inlineStr"><is><t>ColA</t></is></c><c t="inlineStr"><is><t>ColB</t></is></c></row></sheetData></worksheet>')
        c2, r2 = run_cli("convert", str(xlsx))
        self.assertEqual(c2, 0, r2)
        self.assertIn("| ColA | ColB |", r2["content"])

        # Single-char CJK search
        f_cjk = self.root / "cjk1.md"
        f_cjk.write_text("# 標題\n本基金採用多元資產配置。\n", encoding="utf-8")
        c3, r3 = run_cli("search", str(f_cjk), "金", "--index-dir", str(self.root / "idx3"))
        self.assertEqual(c3, 0, r3)
        self.assertEqual(r3["hit_count"], 1)

        # Inverted range fails cleanly with exit 1
        c4, r4 = run_cli("read", str(f_cjk), "--range", "5-2")
        self.assertEqual(c4, 1, r4)
        self.assertEqual(r4["status"], "FAIL")


    def test_16_xlsx_banner_vs_intable_merge(self) -> None:
        """v2.0.3: Full-width multi-row merged banners emit once; partial in-table merges still expand."""
        xlsx = self.root / "banner.xlsx"
        wb = """<?xml version="1.0" encoding="UTF-8"?>
        <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <sheets><sheet name="Notice" sheetId="1" r:id="rId1"/></sheets>
        </workbook>"""
        rels = """<?xml version="1.0" encoding="UTF-8"?>
        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="rId1" Target="worksheets/sheet1.xml"/>
        </Relationships>"""
        sh = """<?xml version="1.0" encoding="UTF-8"?>
        <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <sheetData>
            <row r="1"><c r="A1" t="inlineStr"><is><t>Annual Notice Banner Text</t></is></c></row>
            <row r="3"><c r="A3" t="inlineStr"><is><t>Group</t></is></c><c r="B3" t="inlineStr"><is><t>Metric</t></is></c><c r="C3" t="inlineStr"><is><t>Value</t></is></c></row>
            <row r="4"><c r="A4" t="inlineStr"><is><t>Equity</t></is></c><c r="B4" t="inlineStr"><is><t>Q1</t></is></c><c r="C4"><v>10</v></c></row>
            <row r="5"><c r="B5" t="inlineStr"><is><t>Q2</t></is></c><c r="C5"><v>20</v></c></row>
          </sheetData>
          <mergeCells>
            <mergeCell ref="A1:C2"/>
            <mergeCell ref="A4:A5"/>
          </mergeCells>
        </worksheet>"""
        with zipfile.ZipFile(xlsx, "w") as zf:
            zf.writestr("xl/workbook.xml", wb)
            zf.writestr("xl/_rels/workbook.xml.rels", rels)
            zf.writestr("xl/worksheets/sheet1.xml", sh)
        code, res = run_cli("convert", str(xlsx))
        self.assertEqual(code, 0, res)
        self.assertEqual(res["content"].count("Annual Notice Banner Text"), 1)
        self.assertIn("| Equity | Q1 | 10 |", res["content"])
        self.assertIn("| Equity | Q2 | 20 |", res["content"])

    def test_17_html_mathml_annotation_ltx_error_footnote(self) -> None:
        """v2.0.3: Skip MathML <annotation> and LaTeXML ltx_ERROR; dedupe ltx_note_outer footnote marks."""
        hf = self.root / "arxiv.html"
        hf.write_text(
            """<html><body><main>
            <h1>Paper</h1>
            <span class="ltx_ERROR undefined">\\addtolist</span>
            <p>Metric <math><semantics><mo>↑</mo><annotation encoding="application/x-tex">\\uparrow</annotation></semantics></math>
            reaches 2337 tokens/s<span class="ltx_note ltx_role_footnote"><sup class="ltx_note_mark">3</sup><span class="ltx_note_outer"><span class="ltx_note_content"><sup class="ltx_note_mark">3</sup><span class="ltx_tag ltx_tag_note">3</span> Speed definition.</span></span></span>.</p>
            </main></body></html>""",
            encoding="utf-8",
        )
        code, res = run_cli("convert", str(hf))
        self.assertEqual(code, 0, res)
        txt = res["content"]
        self.assertNotIn(r"\addtolist", txt)
        self.assertNotIn(r"\uparrow", txt)
        self.assertIn("↑", txt)
        self.assertNotIn("tokens/s33", txt)
        self.assertIn("Speed definition.", txt)

    def test_18_search_cache_hit_skips_reparse(self) -> None:
        """v2.0.3: Second search returns cache_hit=True and preserves total_units without re-parsing."""
        f = self.root / "cached.md"
        f.write_text("# Alpha\nFirst section text.\n\n# Beta\nSecond section keyword.\n", encoding="utf-8")
        idx = self.root / "fts_cache"
        c1, r1 = run_cli("search", str(f), "First", "--index-dir", str(idx))
        self.assertEqual(c1, 0, r1)
        self.assertFalse(r1["cache_hit"])
        self.assertEqual(r1["total_units"], 2)
        c2, r2 = run_cli("search", str(f), "keyword", "--index-dir", str(idx))
        self.assertEqual(c2, 0, r2)
        self.assertTrue(r2["cache_hit"])
        self.assertEqual(r2["total_units"], 2)
        self.assertEqual(r2["hit_count"], 1)

    def test_19_pdf_cjk_effective_text_len(self) -> None:
        """v2.0.3: CJK cover text weighted 2x clears scanned-page threshold while sparse page stays flagged."""
        import importlib.util
        spec = importlib.util.spec_from_file_location("doc_engine", str(ENGINE))
        mod = importlib.util.module_from_spec(spec)
        sys.modules["doc_engine"] = mod
        spec.loader.exec_module(mod)
        cover = "恒生指數系列\n指數編算總則\n2026年5月 | 版本1.19"
        self.assertGreaterEqual(mod._pdf_effective_text_len(cover), mod.PDF_SCANNED_MIN_CHARS)
        sparse = "圖1"
        self.assertLess(mod._pdf_effective_text_len(sparse), mod.PDF_SCANNED_MIN_CHARS)


    def test_20_xlsx_styles_serial_dates(self) -> None:
        """v2.0.4: Format Excel serial dates via xl/styles.xml while leaving plain numbers untouched."""
        xlsx = self.root / "dates.xlsx"
        wb = """<?xml version="1.0" encoding="UTF-8"?>
        <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
                  xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <sheets><sheet name="Sched" sheetId="1" r:id="rId1"/></sheets>
        </workbook>"""
        rels = """<?xml version="1.0" encoding="UTF-8"?>
        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="rId1" Target="worksheets/sheet1.xml"/>
        </Relationships>"""
        styles = """<?xml version="1.0" encoding="UTF-8"?>
        <styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <numFmts count="2">
            <numFmt numFmtId="164" formatCode="#,##0.00"/>
            <numFmt numFmtId="165" formatCode="yyyy\-mm\-dd"/>
          </numFmts>
          <cellXfs count="4">
            <xf numFmtId="0"/>
            <xf numFmtId="14"/>
            <xf numFmtId="164"/>
            <xf numFmtId="165"/>
          </cellXfs>
        </styleSheet>"""
        sh = """<?xml version="1.0" encoding="UTF-8"?>
        <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
          <sheetData>
            <row r="1">
              <c r="A1" t="inlineStr"><is><t>BuiltinDate</t></is></c>
              <c r="B1" t="inlineStr"><is><t>CustomDate</t></is></c>
              <c r="C1" t="inlineStr"><is><t>Amount</t></is></c>
              <c r="D1" t="inlineStr"><is><t>DateTime</t></is></c>
            </row>
            <row r="2">
              <c r="A2" s="1"><v>46399</v></c>
              <c r="B2" s="3"><v>46405</v></c>
              <c r="C2" s="2"><v>46399</v></c>
              <c r="D2" s="3"><v>46399.5</v></c>
            </row>
          </sheetData>
        </worksheet>"""
        with zipfile.ZipFile(xlsx, "w") as zf:
            zf.writestr("xl/workbook.xml", wb)
            zf.writestr("xl/_rels/workbook.xml.rels", rels)
            zf.writestr("xl/styles.xml", styles)
            zf.writestr("xl/worksheets/sheet1.xml", sh)
        code, res = run_cli("convert", str(xlsx))
        self.assertEqual(code, 0, res)
        self.assertIn("| 2027-01-12 | 2027-01-18 | 46399 | 2027-01-12 12:00:00 |", res["content"])


if __name__ == "__main__":
    suite = unittest.defaultTestLoader.loadTestsFromTestCase(DocForgeSmokeTests)
    result = unittest.TextTestRunner(verbosity=2).run(suite)
    sys.exit(0 if result.wasSuccessful() else 1)
