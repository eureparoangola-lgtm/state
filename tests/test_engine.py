import hashlib
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from docauto import (CellRule, ColumnRule, Document, ExportError, ParagraphRule, RegexRule, RowRule,
                     RuleTargetError, WordRule, audit_formatting)

NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' \
     'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ' \
     'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
BOLD = '<w:rPr><w:rFonts w:ascii="Arial"/><w:b/><w:sz w:val="26"/></w:rPr>'
PLAIN = '<w:rPr><w:rFonts w:ascii="Times New Roman"/><w:sz w:val="20"/></w:rPr>'


def r(text, rpr=PLAIN):
    return f"<w:r>{rpr}<w:t>{text}</w:t></w:r>"


def make_docx(path, body, header=""):
    doc = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{body}</w:body></w:document>'
    hdr = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr {NS}>{header or "<w:p/>"}</w:hdr>'
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>')
        z.writestr("word/document.xml", doc)
        z.writestr("word/header1.xml", hdr)
        z.writestr("word/media/logo.png", b"\x89PNG-binary-that-must-survive")
    return path


class EngineTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())

    def doc(self, body, header=""):
        return Document.open(make_docx(self.tmp / "t.docx", body, header))

    def test_word_across_split_runs_keeps_first_run_format(self):
        d = self.doc(f"<w:p>{r('Cli', BOLD)}{r('ente: ')}{r('Maria')}</w:p>")
        rep = d.replace_word("Cliente", "TITULAR")
        self.assertEqual(len(rep), 1)
        p = d.package.part("word/document.xml").paragraphs[0]
        self.assertEqual(p.text, "TITULAR: Maria")
        runs = p.runs()
        self.assertIn(b'w:b', __import__("lxml.etree", fromlist=["x"]).tostring(runs[0]))  # negrito mantido

    def test_word_does_not_match_inside_other_words(self):
        d = self.doc(f"<w:p>{r('CONTA e CONTABILIDADE')}</w:p>")
        d.replace_word("CONTA", "X")
        self.assertEqual(d.package.part("word/document.xml").paragraphs[0].text, "X e CONTABILIDADE")

    def test_regex_backrefs_and_callable(self):
        d = self.doc(f"<w:p>{r('Data 05/12/2026')}</w:p>")
        d.replace_regex(r"(\d\d)/(\d\d)/(\d{4})", r"\3-\2-\1")
        self.assertEqual(d.package.part("word/document.xml").paragraphs[0].text, "Data 2026-12-05")
        d.replace_regex(r"\d{4}", lambda m: str(int(m.group()) + 1))
        self.assertEqual(d.package.part("word/document.xml").paragraphs[0].text, "Data 2027-12-05")

    def test_paragraph_by_index_and_contains(self):
        d = self.doc(f"<w:p>{r('um')}</w:p><w:p>{r('dois ', BOLD)}{r('tres')}</w:p>")
        d.set_paragraph("NOVO", index=1)
        ps = d.package.part("word/document.xml").paragraphs
        self.assertEqual([p.text for p in ps], ["um", "NOVO"])
        with self.assertRaises(RuleTargetError):
            d.set_paragraph("x", index=9)

    def _table(self):
        cell = lambda t, span=1: (f'<w:tc><w:tcPr><w:gridSpan w:val="{span}"/></w:tcPr><w:p>{r(t)}</w:p></w:tc>')
        rows = [("A", "B", "C"), ("1", "2", "3"), ("x", "y", "z")]
        trs = "".join("<w:tr>" + "".join(cell(c) for c in row) + "</w:tr>" for row in rows)
        trs += "<w:tr>" + cell("merged", 2) + cell("end") + "</w:tr>"
        return f"<w:tbl>{trs}</w:tbl>"

    def test_cell_row_column(self):
        d = self.doc(self._table())
        d.set_cell("Z", table=0, row=1, col=1)
        d.set_row(["a", None, "c"], table=0, row=2)
        d.set_column(lambda i, old: old.upper() if i else old, table=0, col=0, start_row=0, end_row=3)
        tb = d.package.part("word/document.xml").tables[0]
        self.assertEqual([c.text for c in tb.rows[1].cells], ["1", "Z", "3"])
        self.assertEqual([c.text for c in tb.rows[2].cells], ["A", "y", "c"])  # linha→"a", coluna→maiúsculas
        d.set_cell("G", table=0, row=3, col=2, grid=True)  # coluna de grelha 2 = célula 'end' (a 1.ª ocupa 0-1)
        self.assertEqual(tb.rows[3].cells[1].text, "G")
        d.set_cell("last", table=0, row=-1, col=-1)
        self.assertEqual(tb.rows[3].cells[-1].text, "last")
        with self.assertRaises(RuleTargetError):
            d.set_cell("x", table=5, row=0, col=0)

    def test_empty_cell_inherits_paragraph_mark_format(self):
        tc = f'<w:tc><w:p><w:pPr>{BOLD}</w:pPr></w:p></w:tc>'
        d = self.doc(f"<w:tbl><w:tr>{tc}</w:tr></w:tbl>")
        d.set_cell("novo", table=0, row=0, col=0)
        xml = __import__("lxml.etree", fromlist=["x"]).tostring(d.package.part("word/document.xml").root).decode()
        self.assertIn('w:ascii="Arial"', xml)
        self.assertIn("novo", xml)

    def test_mirror_fallback_stays_in_sync(self):
        box = lambda t: f"<w:txbxContent><w:p>{r(t)}</w:p></w:txbxContent>"
        body = (f"<w:p><w:r><mc:AlternateContent><mc:Choice Requires=\"wps\">{box('NOME')}</mc:Choice>"
                f"<mc:Fallback>{box('NOME')}</mc:Fallback></mc:AlternateContent></w:r></w:p>")
        d = self.doc(body)
        part = d.package.part("word/document.xml")
        self.assertEqual(len(part.paragraphs), 2)  # exterior + caixa (o duplicado não conta)
        self.assertEqual(len(d.replace_word("NOME", "JOAO")), 1)
        self.assertTrue(all(p.text in ("JOAO", "") for p in part.raw_paragraphs))
        self.assertEqual(sum("JOAO" in p.text for p in part.raw_paragraphs), 2)

    def test_header_scope_and_dry_run(self):
        d = self.doc(f"<w:p>{r('corpo CLIENTE')}</w:p>", header=f"<w:p>{r('topo CLIENTE')}</w:p>")
        rep = d.apply([WordRule("CLIENTE", "X", scope="header")], dry_run=True)
        self.assertEqual(len(rep), 1)
        self.assertEqual(len(d.package.dirty_parts), 0)  # simulação não toca no original
        d.apply([WordRule("CLIENTE", "X", scope="all")])
        self.assertEqual(len(d.package.dirty_parts), 2)

    def test_export_copy_policy_and_untouched_parts(self):
        src = make_docx(self.tmp / "tpl.docx", f"<w:p>{r('CLIENTE', BOLD)}</w:p>")
        before = hashlib.sha256(src.read_bytes()).hexdigest()
        d = Document.open(src)
        d.replace_word("CLIENTE", "MARIA")
        with self.assertRaises(ExportError):
            d.save(src)  # nunca sobrescreve o modelo por acidente
        out = d.save(self.tmp / "out.docx")
        self.assertEqual(hashlib.sha256(src.read_bytes()).hexdigest(), before)
        with zipfile.ZipFile(src) as a, zipfile.ZipFile(out) as b:
            self.assertEqual(a.namelist(), b.namelist())
            self.assertEqual(a.read("word/media/logo.png"), b.read("word/media/logo.png"))
            self.assertEqual(a.read("word/header1.xml"), b.read("word/header1.xml"))
        self.assertTrue(audit_formatting(src, out).ok)


if __name__ == "__main__":
    unittest.main()
