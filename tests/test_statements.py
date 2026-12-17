import hashlib
import random
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from docauto import Document, audit_formatting
from docauto.statements.catalog import DEFAULT_FORM, load_catalog
from docauto.statements.filler import WARNING, StatementBuilder
from docauto.statements.data import StatementDataError, money, parse_amount


class StatementTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.catalog = load_catalog(ROOT / "Templates" / "catalog.json")
        cls.tmp = Path(tempfile.mkdtemp())

    def test_money_roundtrip(self):
        self.assertEqual(money(123456789), "1.234.567,89")
        self.assertEqual(parse_amount("1.234.567,89"), 123456789)

    def test_all_templates_available(self):
        self.assertEqual(set(self.catalog), {"atlantico", "bfa", "bic", "economico"})
        for e in self.catalog.values():
            self.assertTrue(e.available, e.info.error)

    def test_build_each_template(self):
        form = {**DEFAULT_FORM(), "clientName": "JOAO DEMO", "from": "2026-06-01", "to": "2026-10-08"}
        for tid, e in self.catalog.items():
            with self.subTest(template=tid):
                before = hashlib.sha256(e.path.read_bytes()).hexdigest()
                res = StatementBuilder(random.Random(3)).build(e.path, tid, form, self.tmp / f"{tid}.docx")
                st = res.statement
                self.assertEqual(len(st.rows), e.info.rows)
                bal = st.opening
                for row in st.rows:  # saldos coerentes e fecho exato
                    bal += row.credit - row.debit
                    self.assertEqual(bal, row.balance)
                self.assertEqual(bal, st.closing)
                self.assertEqual(hashlib.sha256(e.path.read_bytes()).hexdigest(), before)  # modelo intacto
                audit = audit_formatting(e.path, res.path, allow_new_parts=("word/header-demo.xml",), ignore_text="DEMONSTRA", frame_geometry=False)
                self.assertTrue(audit.ok, (audit.new_fonts, audit.changed_paragraph_props))
                with zipfile.ZipFile(res.path) as z:  # a marca existe
                    hdrs = [n for n in z.namelist() if n.startswith("word/header")]
                    self.assertTrue(hdrs)
                    self.assertTrue(all(WARNING.encode() in z.read(n) for n in hdrs))
                text = "\n".join(p.text for p in Document.open(res.path).package.part("word/document.xml").paragraphs)
                self.assertIn("JOAO DEMO", text)

    def test_atlantico_tables_order_carry_and_no_source_data(self):
        from docauto.statements.filler import movement_groups, ctext, is_movement_row
        e = self.catalog["atlantico"]
        src = Document.open(e.path).package.part("word/document.xml")
        groups = movement_groups(src)
        self.assertEqual(sum(len(g.rows) for g in groups), 218)
        # as "caudas" de página (tabelas flutuantes de 1 linha) vêm depois da tabela principal da página
        self.assertEqual([len(g.rows) for g in groups], [35, 1, 51, 50, 1, 51, 28, 1])
        form = {**DEFAULT_FORM(), "clientName": "JOAO DEMO", "from": "2026-06-01", "to": "2026-10-08"}
        res = StatementBuilder(random.Random(5)).build(e.path, "atlantico", form, self.tmp / "at_tbl.docx")
        out = Document.open(res.path).package
        text = "\n".join(p.text for part in out.parts() for p in part.paragraphs)
        for token in ("PAULO", "ANTONIO", "QUITUXI", "CAXITO", "BENGO", "005500000876305810194", "10615012510001"):
            self.assertNotIn(token, text)
        # a ordem física das linhas é cronológica e termina no fecho pedido
        out_part = out.part("word/document.xml")
        rows = [r for g in movement_groups(out_part) for r in g.rows]
        self.assertEqual([ctext(r.cells[5]) for r in rows][-1], money(res.statement.closing))
        dates = [ctext(r.cells[0]) for r in rows]
        self.assertEqual(dates, sorted(dates))
        self.assertIn("Saldo final", text)
        self.assertIn(f"{form['from']} a {form['to']}", text)  # período com início e fim distintos

    def test_bic_bfa_loose_values_suffix_and_personal_data(self):
        """Saldo inicial/final soltos, transportes e sufixo " -" dos débitos (lido do modelo)."""
        form = {**DEFAULT_FORM(), "clientName": "JOAO DEMO", "from": "2026-06-01", "to": "2026-10-08",
                "opening": "500000.00", "closing": "1200000.00"}
        for tid, bad in (("bic", ("MANGUILU", "NZAZI", "Quifica", "4324929010")),
                         ("bfa", ("LUKITADI", "NSALA", "Jericota", "7153524430", "ESTRADA DE CATETE"))):
            with self.subTest(template=tid):
                e = self.catalog[tid]
                res = StatementBuilder(random.Random(9)).build(e.path, tid, form, self.tmp / f"{tid}_n.docx")
                pkg = Document.open(res.path).package
                text = "\n".join(p.text for part in pkg.parts() for p in part.paragraphs)
                for token in bad:
                    self.assertNotIn(token, text)
                self.assertIn("500.000,00", text)   # saldo inicial
                self.assertIn("1.200.000,00", text)  # saldo final / transporte final
                from docauto.statements.filler import movement_groups, ctext
                rows = [r for g in movement_groups(pkg.part("word/document.xml")) for r in g.rows]
                col = 4 if len(rows[0].cells) == 7 else 3
                debits = [ctext(r.cells[col]) for r in rows if ctext(r.cells[col])]
                self.assertTrue(debits and all(d.endswith(" -") for d in debits))

    def test_validation(self):
        e = self.catalog["bfa"]
        bad = {**DEFAULT_FORM(), "from": "2026-06-01", "to": "2026-06-20"}
        with self.assertRaises(StatementDataError):
            StatementBuilder().build(e.path, "bfa", bad, self.tmp / "bad.docx")


if __name__ == "__main__":
    unittest.main()
