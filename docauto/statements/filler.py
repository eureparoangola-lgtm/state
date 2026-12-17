"""Preenchimento de extratos de DEMONSTRAÇÃO sobre os modelos DOCX.

Usa o motor ``docauto`` (lxml, sem LibreOffice). A formatação nunca é alterada:
o texto novo herda o ``rPr`` do run onde o texto antigo estava; para células
vazias copia-se o ``rPr`` de uma célula da mesma coluna ("dador").

Todos os documentos gerados levam, em todas as páginas, a marca
"AMOSTRA / DEMONSTRAÇÃO — DADOS FICTÍCIOS — NÃO VÁLIDO COMO COMPROVATIVO".
A marca não é opcional e é aplicada por ``StatementBuilder.build``.
"""
from __future__ import annotations

import copy
import hashlib
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path
from typing import Optional

from lxml import etree

from .. import Document
from ..exporter import DocxExporter
from ..model import MC_FALLBACK, P, PPR, R, RPR, T, W_NS, Cell, Paragraph, Part, Row, Table, w
from ..parser import DocxError, DocxPackage
from .data import Movement, Statement, StatementGenerator, money

WARNING = "AMOSTRA / DEMONSTRAÇÃO — DADOS FICTÍCIOS — NÃO VÁLIDO COMO COMPROVATIVO"
DEMO_HEADER_PART = "word/header-demo.xml"

REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
DOC_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
HEADER_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"

DATE_RE = r"(?:\d{1,2}[./-]\d{1,2}[./-]\d{4}|\d{4}-\d{2}-\d{2})"


class TemplateError(DocxError):
    pass


# ---------------------------------------------------------------------------
# Utilitários de texto/célula
# ---------------------------------------------------------------------------
def ctext(cell: Optional[Cell]) -> str:
    """Texto "plano" da célula (equivalente a ``textContent`` com trim)."""
    if cell is None:
        return ""
    return "".join(p.t_text for p in cell.paragraphs).strip()


def is_date(value: str) -> bool:
    return re.fullmatch(rf"\s*{DATE_RE}\s*", value) is not None


def is_movement_date_cell(value: str) -> bool:
    return is_date(value) or re.fullmatch(r"\d{5}\d{4}-\d{2}-\d{2}", value.strip()) is not None


def extract_date(value: str) -> Optional[str]:
    m = re.search(rf"({DATE_RE})\s*$", value.strip())
    return m.group(1) if m and is_date(m.group(1)) else None


def is_movement_row(row: Row) -> bool:
    cells = row.cells
    return len(cells) >= 5 and is_movement_date_cell(ctext(cells[0])) and is_date(ctext(cells[1]))


def is_movement_row_paragraph(p: Paragraph) -> bool:
    return p.cell is not None and is_movement_row(p.cell.row)


def format_date(original: str, d: date) -> str:
    original = extract_date(original) or original
    if re.fullmatch(r"\s*\d{4}-\d{2}-\d{2}\s*", original):
        return d.strftime("%Y-%m-%d")
    m = re.search(r"[./-]", original)
    sep = m.group(0) if m else "/"
    return d.strftime(f"%d{sep}%m{sep}%Y")


# ---------------------------------------------------------------------------
# Campos rotulados
# ---------------------------------------------------------------------------
LABELS: list[tuple[str, str]] = [
    (r"\bCLIENTES?\b|\bTITULAR\b|\bNOME(?:\s+DO\s+CLIENTE)?\b", "clientName"),
    (r"\bMORADA\b|\bENDERE[CÇ]O\b|\bDOMIC[IÍ]LIO\b", "clientAddr1"),
    (r"\bPROV[IÍ]NCIA\b|\bMUNIC[IÍ]PIO\b|\bPA[IÍ]S\b", "clientAddr2"),
    (r"\bIBAN\b", "iban"),
    (r"\bNBA\b|\bNIB\b", "nba"),
    (r"\bN[.º°o]*\s*(?:DA\s*)?CONTA\b|\bCONTA\s+BANC[ÁA]RIA\b|\bCONTA\b", "acctNo"),
    (r"\bMOEDA\b", "currency"),
    (r"\bTIPO\s+DE\s+CONTA\b", "acctType"),
    (r"\bBALC[ÃA]O\b|\bAG[ÊE]NCIA\b", "branch"),
    (r"\bPER[IÍ]ODO\b", "_period"),
    (r"\bSALDO\s+INICIAL\b|\bSALDO\s+ANTERIOR\b", "_opening"),
    (r"\bSALDO\s+FINAL\b|\bSALDO\s+ATUAL\b|\bSALDO\s+DISPON[IÍ]VEL\b|\bSALDO\s+AUTORIZADO\b", "_closing"),
    (r"\bDATA\s+(?:DO\s+)?EXTRATO\b|\bDATA\s+DE\s+EMISS[ÃA]O\b", "_to"),
]
_FLAGS = re.IGNORECASE | re.UNICODE


def field_values(form: dict, st: Statement, template_id: str) -> list[tuple[re.Pattern, str, str]]:
    extra = {"_period": f"{st.start:%d/%m/%Y} a {st.end:%d/%m/%Y}", "_opening": money(st.opening),
             "_closing": money(st.closing), "_to": f"{st.end:%d/%m/%Y}"}
    out = []
    for pattern, key in LABELS:
        if template_id == "atlantico" and key == "branch":
            continue
        value = extra[key] if key.startswith("_") else str(form.get(key, ""))
        out.append((re.compile(pattern, _FLAGS), value, key))
    return out


# ---------------------------------------------------------------------------
# Grupos de tabelas de movimentos
# ---------------------------------------------------------------------------
@dataclass
class MovementGroup:
    tables: list[Table]
    rows: list[Row]  # linhas de movimento da 1.ª tabela do grupo
    donors: dict[int, etree._Element] = field(default_factory=dict)  # coluna → rPr
    pdonors: dict[int, etree._Element] = field(default_factory=dict)  # coluna → pPr (alinhamento/recuos)


def movement_groups(part: Part) -> list[MovementGroup]:
    """Agrupa tabelas de movimentos idênticas (páginas repetidas do modelo)."""
    groups: dict[str, MovementGroup] = {}
    for table in part.tables:
        rows = [r for r in table.rows if is_movement_row(r)]
        if not rows:
            continue
        key = hashlib.sha256(etree.tostring(table.el, method="c14n")).hexdigest()
        if key not in groups:
            groups[key] = MovementGroup([], rows)
        groups[key].tables.append(table)
    for g in groups.values():
        for table in g.tables:
            for row in table.rows:
                if not is_movement_row(row):
                    continue
                for c, cell in enumerate(row.cells):
                    if c not in g.donors:
                        rpr = cell.donor_rpr()
                        if rpr is not None:
                            g.donors[c] = copy.deepcopy(rpr)
                            ppr = cell.paragraphs[0].el.find(PPR) if cell.paragraphs else None
                            for para in cell.paragraphs:
                                if para.t_text.strip():
                                    ppr = para.el.find(PPR)
                                    break
                            if ppr is not None:
                                g.pdonors[c] = copy.deepcopy(ppr)
    ordered = list(groups.values())
    shared: dict[int, etree._Element] = {}  # reserva: dador da mesma coluna noutro grupo do modelo
    for g in ordered:
        for c, rpr in g.donors.items():
            shared.setdefault(c, rpr)
    pshared: dict[int, etree._Element] = {}
    for g in ordered:
        for c, ppr in g.pdonors.items():
            pshared.setdefault(c, ppr)
    for g in ordered:
        for c, rpr in shared.items():
            g.donors.setdefault(c, copy.deepcopy(rpr))
        for c, ppr in pshared.items():
            g.pdonors.setdefault(c, copy.deepcopy(ppr))
    return _physical_order(ordered)


def _physical_order(groups: list[MovementGroup]) -> list[MovementGroup]:
    """Põe cada "cauda de página" depois do grupo principal da mesma página.

    Em alguns modelos a última linha de cada página vive numa tabela flutuante de 1 linha
    (com a linha "A Transportar"/"Saldo final"), que está *antes* da tabela principal no XML
    mas aparece *depois* dela na página. Sem isto, as datas ficariam fora de ordem.
    """
    def is_tail(g: MovementGroup) -> bool:
        if len(g.rows) != 1 or len(g.tables) != 1:
            return False
        return any(re.search(r"A\s+TRANSPORTAR|SALDO\s+FINAL", " ".join(ctext(c) for c in r.cells).upper())
                   for r in g.tables[0].rows if not is_movement_row(r))

    out, pending = [], []
    for g in groups:
        if is_tail(g):
            pending.append(g)
        else:
            out.append(g)
            out.extend(pending)
            pending = []
    return out + pending


# ---------------------------------------------------------------------------
# Resultado
# ---------------------------------------------------------------------------
@dataclass
class TemplateInfo:
    rows: int
    error: Optional[str] = None


@dataclass
class BuildResult:
    path: Path
    statement: Statement
    warnings: list[str] = field(default_factory=list)


class StatementBuilder:
    def __init__(self, rng=None):
        self.generator = StatementGenerator(rng)

    # -- inspeção ---------------------------------------------------------
    @staticmethod
    def inspect(template_path: str | Path, template_id: str) -> TemplateInfo:
        try:
            package = DocxPackage(template_path)
            part = package.part("word/document.xml")
            groups = movement_groups(part)
            if groups:
                return TemplateInfo(sum(len(g.rows) for g in groups))
            return TemplateInfo(0, error="O modelo não contém linhas de movimentos reconhecíveis.")
        except DocxError as exc:
            return TemplateInfo(0, error=str(exc))

    # -- construção ----------------------------------------------------------
    def build(self, template_path: str | Path, template_id: str, form: dict, destination: str | Path) -> BuildResult:
        template_path = Path(template_path)
        info = self.inspect(template_path, template_id)
        if info.error:
            raise TemplateError(info.error)
        doc = Document.open(template_path)  # lê para memória; o modelo nunca é escrito
        pkg = doc.package
        doc_part = pkg.part("word/document.xml")
        groups = movement_groups(doc_part)
        statement = self.generator.generate(form, info.rows, max_amount_chars=12)
        residual = self._residual_rows(doc_part)
        loose = self._claim_loose_values(doc_part, groups)
        claimed = {id(p) for _, p, _ in loose}
        floating = [p for p in self._floating_amounts(doc_part) if id(p) not in claimed]
        self._scrub_source(pkg, doc_part, statement, groups)
        self._fill_labels(doc_part, form, statement, template_id)
        self._recipient_block(doc_part, form)
        for part in pkg.parts():
            if part is not doc_part:
                self._fill_labels(part, form, statement, template_id)
                self._recipient_block(part, form)
        suffix = self._debit_suffix(groups)  # ex.: " -" (BIC/BFA) ou "-" (Atlântico), lido do próprio modelo
        self._fill_movements(groups, template_id, statement.rows, suffix)
        self._clear_rows(residual)
        for p in floating:
            p.set_text(" ")  # espaço (não vazio): mantém o tamanho de letra do run e, com ele, a altura da linha
        self._fill_carry_rows(doc_part, groups, statement)
        self._set_loose_values(loose, groups, statement)
        if template_id == "bfa":
            for part in pkg.parts():
                self._bfa_extras(part, form)
        if template_id in ("bic", "atlantico"):
            self._account_rows(doc_part, form)
            for part in pkg.parts():
                self._branch_and_header(part, form, statement, template_id)
        self._watermark(pkg)
        out = DocxExporter(pkg).export(destination, overwrite=True)
        warnings = []
        if template_id == "atlantico" and len(str(form.get("branch", ""))) > 12:
            warnings.append("O nome do balcão é longo: nos cabeçalhos das páginas 2 a 5 a caixa é pequena e o texto "
                            "pode quebrar. Use um nome curto (a fonte não é alterada).")
        return BuildResult(out, statement, warnings)

    # ------------------------------------------------------------------
    # 1. Limpeza de dados do modelo de origem
    # ------------------------------------------------------------------
    def _scrub_source(self, pkg, doc_part, st, groups) -> dict[str, str]:
        source = []
        for part in pkg.parts():
            for p in part.raw_paragraphs:
                source.append(p.t_text)
        text = "\n".join(source)
        dates = {d: format_date(d, st.end) for d in re.findall(rf"(?<!\d){DATE_RE}(?!\d)", text)}
        ids = {i: "0" * len(i) for i in re.findall(r"(?<!\d)\d{8,}(?!\d)", text)}
        amounts = {a: "0,00" for a in re.findall(r"(?<!\d)\d{1,3}(?:[.,]\d{3})+(?:,\d{2})?(?!\d)|(?<!\d)\d+,\d{2}(?!\d)", text)}
        descs: dict[str, str] = {}
        for g in groups:
            for row in g.rows:
                for cell in row.cells[2:]:
                    d = ctext(cell)
                    if len(d) >= 12 and re.search(r"[^\W\d_]{4}", d):
                        descs[d] = "MOVIMENTO DEMONSTRATIVO"
        tokens = {**dates, **ids, **amounts, **descs}
        tokens = {**dates, **{k: v for k, v in ids.items() if k not in dates},
                  **{k: v for k, v in amounts.items() if k not in dates and k not in ids}, **descs}

        for part in pkg.parts():
            is_doc = part is doc_part
            for p in part.raw_paragraphs:
                if is_doc and self._in_movement_row(p):
                    continue
                self._scrub_paragraph(p, tokens)
        # "data a data" ficou com as duas pontas na data final → repõe o início do período
        period = re.compile(rf"({DATE_RE})([\s\u00a0]+a[\s\u00a0]+)({DATE_RE})", re.I)
        for part in pkg.parts():
            for p in part.raw_paragraphs:
                m = period.search(p.t_text)
                if m and m.group(1) == m.group(3):
                    p.apply_edits([(m.start(1), m.end(1), format_date(m.group(1), st.start))], text_only=True)
        return tokens

    @staticmethod
    def _in_movement_row(p: Paragraph) -> bool:
        return p.cell is not None and is_movement_row(p.cell.row)

    @staticmethod
    def _scrub_paragraph(p: Paragraph, tokens: dict[str, str], preserved: Optional[list[tuple[int, int]]] = None) -> None:
        text = p.t_text
        if not text:
            return
        found: list[tuple[int, int, str]] = []
        for old, new in tokens.items():
            if not old or old == new:
                continue
            pos = text.find(old)
            while pos != -1:
                end = pos + len(old)
                if not any(pos < pe and ps < end for ps, pe in (preserved or [])):
                    found.append((pos, end, new))
                pos = text.find(old, end)
        if not found:
            return
        found.sort(key=lambda r: (r[0], -r[1]))
        chosen, last = [], -1
        for s, e, v in found:
            if s >= last:
                chosen.append((s, e, v))
                last = e
        p.apply_edits(chosen, text_only=True)

    # ------------------------------------------------------------------
    # 2. Campos rotulados (cabeçalho do cliente, conta, IBAN, período, saldos)
    # ------------------------------------------------------------------
    def _fill_labels(self, part: Part, form: dict, st: Statement, template_id: str) -> None:
        fields = field_values(form, st, template_id)
        is_label = lambda txt: any(re.fullmatch(rf"\s*(?:{pat.pattern})\s*:?\s*", txt, _FLAGS) for pat, _, _ in fields)  # noqa: E731

        for table in part.tables:
            for row in table.rows:
                if is_movement_row(row):
                    continue
                cells = row.cells
                for i, cell in enumerate(cells):
                    label = ctext(cell)
                    for pat, value, _ in fields:
                        if re.fullmatch(rf"\s*(?:{pat.pattern})\s*:?\s*", label, _FLAGS):
                            for j in range(i + 1, len(cells)):
                                nxt = ctext(cells[j])
                                if nxt == "":
                                    continue
                                if not is_label(nxt):
                                    cells[j].set_text(value)
                                break
                            break

        acct = str(form.get("acctNo", ""))
        for p in part.paragraphs:
            if self._in_movement_row(p):
                continue
            self._replace_paragraph_fields(p, fields, acct)
        self._following_account_paragraphs(part, acct)

    @staticmethod
    def _replace_paragraph_fields(p: Paragraph, fields, acct: str) -> None:
        text = p.text
        if not text:
            return
        labels = []
        for pat, value, _ in fields:
            for m in pat.finditer(text):
                labels.append((m.start(), m.end(), value))
        labels.sort(key=lambda l: (l[0], -l[1]))
        unique, last = [], -1
        for l in labels:
            if l[0] < last:
                continue
            unique.append(l)
            last = l[1]
        edits = []
        for i, (ls, le, value) in enumerate(unique):
            start = le
            sep = re.match(r"[\s:：\-–—]*", text[start:])
            start += len(sep.group(0)) if sep else 0
            end = unique[i + 1][0] if i + 1 < len(unique) else len(text)
            end = len(text[:end].rstrip())
            if start >= end or end - start > 180:
                continue
            current = text[start:end]
            if not re.search(r"\w", current):
                continue  # só pontuação (ex.: "Titular.") — não há valor para substituir
            if re.match(r"(?:DATA|PER[IÍ]ODO|AG[ÊE]NCIA|CONTA|NBA|IBAN|MOEDA|SALDO|P[ÁA]GINA)\b", current.strip(), _FLAGS):
                continue  # é outra etiqueta (linha de rótulos separados por tabulação), não um valor
            if value == acct and not re.search(r"\d{5,}", current):
                continue
            if current.strip() and current != value:
                edits.append((start, end, value))
        if edits:
            p.apply_edits(edits)

    @staticmethod
    def _following_account_paragraphs(part: Part, acct: str) -> None:
        label_re = re.compile(r"\b(?:N[.º°o]*\s*(?:DA\s*)?CONTA|CONTA)\b", _FLAGS)
        other_re = re.compile(r"\b(?:IBAN|NBA|NIB|CONTA|SALDO|MOEDA|PER[IÍ]ODO)\b", _FLAGS)
        by_el = {id(p.el): p for p in part.raw_paragraphs}
        for p in part.paragraphs:
            if p.cell is not None and is_movement_row(p.cell.row):
                continue
            if not label_re.search(p.t_text):
                continue
            sib, checked = p.el.getnext(), 0
            while sib is not None and checked < 8:
                if sib.tag == P and id(sib) in by_el:
                    sp = by_el[id(sib)]
                    t = sp.t_text.strip()
                    if t and not other_re.search(t):
                        digits = sum(ch.isdigit() for ch in t)
                        if 5 <= digits <= 14:
                            m = list(re.finditer(r"\d[\d ]{3,}\d", sp.t_text))
                            if m:  # só o número; "Kz", tabulações e o resto ficam
                                sp.apply_edits([(m[-1].start(), m[-1].end(), acct)], text_only=True)
                            else:
                                sp.set_text(acct)
                            break
                    checked += 1
                sib = sib.getnext()

    # ------------------------------------------------------------------
    # 3. Bloco do destinatário (EXMO(S) SR(S) / nome / morada)
    # ------------------------------------------------------------------
    @staticmethod
    def _recipient_block(part: Part, form: dict) -> None:
        greet = re.compile(r"\bEXM[OA]S?\b|\bILM[OA]S?\b", _FLAGS)
        stop = re.compile(r"EXTRACTO|EXTRATO|AG[ÊE]NCIA|\bCONTA\b", _FLAGS)
        by_el = {id(p.el): p for p in part.raw_paragraphs}
        ends = {w("tc"), w("txbxContent"), w("body")}
        for p in part.raw_paragraphs:
            if not greet.search(p.t_text):
                continue
            container = p.el.getparent()
            while container is not None and container.tag not in ends:
                container = container.getparent()
            if container is None:
                continue
            name, a1, a2 = (str(form.get(k, "")) for k in ("clientName", "clientAddr1", "clientAddr2"))
            cands, found = [], False
            for sib in container:
                if sib is p.el:
                    found = True
                    continue
                if not found or sib.tag != P or id(sib) not in by_el:
                    continue
                sp = by_el[id(sib)]
                if not sp.t_text.strip():
                    continue
                if stop.search(sp.t_text) or len(cands) == 3:
                    break
                cands.append(sp)
            if len(cands) >= 3:
                for sp, v in zip(cands, (name, a1, a2)):
                    sp.set_text(v)
            elif len(cands) == 2:  # nome e morada 1 no mesmo parágrafo (quebra de linha)
                cands[0].set_text(f"{name}\n{a1}")
                cands[1].set_text(a2)
            elif len(cands) == 1:
                cands[0].set_text(f"{name}\n{a1}\n{a2}")
            else:
                continue
            return

    # ------------------------------------------------------------------
    # 4. Cabeçalho do Atlântico: AGÊNCIA / DATA / PERÍODO (rótulo e valor em parágrafos seguidos)
    # ------------------------------------------------------------------
    # ------------------------------------------------------------------
    # 5a. Movimentos em tabelas (BFA, BIC, Económico)
    # ------------------------------------------------------------------
    def _fill_movements(self, groups: list[MovementGroup], template_id: str, records: list[Movement],
                        suffix: str = "") -> None:
        offset = 0
        for g in groups:
            n = len(g.rows)
            chunk = records[offset:offset + n]
            for table in g.tables:
                rows = [r for r in table.rows if is_movement_row(r)]
                for i, row in enumerate(rows):
                    if i < len(chunk):
                        self._fill_row(row, template_id, chunk[i], g.donors, g.pdonors, suffix)
            offset += n
        if offset != len(records):
            raise TemplateError("Nem todos os movimentos foram associados ao modelo selecionado.")

    # -- valores soltos (fora de tabelas): saldo inicial, transportes, saldos finais ---------
    AMOUNT_ONLY = re.compile(r"\s*\d{1,3}(?:\.\d{3})*,\d{2}\s*$")

    @classmethod
    def _claim_loose_values(cls, part: Part, groups: list[MovementGroup]) -> list[tuple[str, Paragraph, Optional[int]]]:
        """Parágrafos fora de tabelas que guardam um valor ligado a uma etiqueta.

        Devolve (tipo, parágrafo do valor, posição no documento do rótulo); tipos: 'opening',
        'carry' (transporte/a transportar) e 'closing'. Deteta-se pelo texto do rótulo, antes da limpeza."""
        P = part.paragraphs
        order = {id(el): i for i, el in enumerate(part.root.iter())}
        out: list[tuple[str, Paragraph, Optional[int]]] = []
        amount_re = re.compile(r"\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d{2}")

        def next_amounts(k: int, n: int, span: int = 6) -> list[Paragraph]:
            found = []
            for q in P[k + 1:k + 1 + span]:
                if cls.AMOUNT_ONLY.match(q.t_text):
                    found.append(q)
                    if len(found) == n:
                        break
            return found

        for k, p in enumerate(P):
            if p.cell is not None or is_movement_row_paragraph(p):
                continue
            t = p.t_text.strip()
            up = t.upper()
            pos = order[id(p.el)]
            if re.fullmatch(r"SALDO\s+INICIAL", up):
                out += [("opening", q, pos) for q in next_amounts(k, 1)]
            elif "TRANSPORT" in up:
                if amount_re.search(t):
                    out.append(("carry", p, pos))  # "A Transportar9.528.106,60" no mesmo parágrafo
                else:
                    out += [("carry", q, pos) for q in next_amounts(k, 1, 4)]
            elif re.search(r"SALDO\s+(?:FINAL|CONTABIL[IÍ]STICO|DISPON[IÍ]VEL|AUTORIZADO)", up) and not amount_re.search(t):
                n = len(re.findall(r"SALDO\s+(?:FINAL|CONTABIL[IÍ]STICO|DISPON[IÍ]VEL|AUTORIZADO)", up))
                out += [("closing", q, pos) for q in next_amounts(k, n)]
        # sem repetições
        seen, uniq = set(), []
        for item in out:
            if id(item[1]) not in seen:
                seen.add(id(item[1]))
                uniq.append(item)
        return uniq

    @staticmethod
    def _set_loose_values(loose, groups: list[MovementGroup], st: Statement) -> None:
        if not loose:
            return
        part = groups[0].tables[0].part if groups else None
        order = {id(el): i for i, el in enumerate(part.root.iter())} if part else {}
        spans, offset = [], 0
        for g in groups:  # (posição no documento da tabela, índice do último movimento do grupo)
            for t in g.tables:
                spans.append((order.get(id(t.el), 0), offset + len(g.rows) - 1))
            offset += len(g.rows)
        amount_re = re.compile(r"\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d{2}")
        for kind, p, pos in loose:
            if kind == "opening":
                value = st.opening
            elif kind == "closing":
                value = st.rows[-1].balance
            else:  # transporte: saldo do último movimento da página (grupo mais próximo antes do rótulo)
                cands = [(tpos, last) for tpos, last in spans if tpos < (pos or 0)]
                if not cands:
                    continue
                value = st.rows[max(cands, key=lambda c: c[0])[1]].balance
            ms = list(amount_re.finditer(p.t_text))
            if ms:
                p.apply_edits([(ms[-1].start(), ms[-1].end(), money(value))], text_only=True)

    @staticmethod
    def _debit_suffix(groups: list[MovementGroup]) -> str:
        """Sufixo que o modelo põe nos débitos (o mais frequente): ``" -"``, ``"-"`` ou vazio."""
        from collections import Counter
        found: Counter[str] = Counter()
        for g in groups:
            for row in g.rows:
                n = len(row.cells)
                col = 4 if n == 7 else 3 if n == 6 else None
                if col is None:
                    continue
                m = re.search(r"\d,\d{2}([^\d]*)$", ctext(row.cells[col]))
                if m and m.group(1).strip():
                    found[m.group(1)] += 1
        return found.most_common(1)[0][0] if found else ""

    @staticmethod
    def _adopt_ppr(cell: Cell, donor: etree._Element, row_ref: Cell) -> None:
        """Dá a um parágrafo antes vazio o pPr de uma célula da mesma coluna.

        O espaçamento vertical é o da própria linha (célula de referência), para não mudar a altura."""
        para = cell.paragraphs[0] if cell.paragraphs else None
        if para is None:
            return
        for p in cell.paragraphs:
            if p.t_text.strip():
                para = p
                break
        old = para.el.find(PPR)
        new = copy.deepcopy(donor)
        ref = row_ref.paragraphs[0].el.find(PPR) if row_ref.paragraphs else None
        ref_sp = ref.find(w("spacing")) if ref is not None else None
        sp = new.find(w("spacing"))
        if ref_sp is not None and sp is not None:
            new.replace(sp, copy.deepcopy(ref_sp))
        if old is not None:
            para.el.replace(old, new)
        else:
            para.el.insert(0, new)
        para.part.dirty = True

    @staticmethod
    def _residual_rows(part: Part) -> list[Row]:
        """Linhas fragmentadas do modelo (começam por data mas não têm a estrutura de um movimento).

        Sobram de conversões PDF→DOCX; se ficassem, mostrariam dados do documento de origem.
        Só em tabelas que têm movimentos; as linhas de transporte são tratadas à parte.
        """
        amount_re = re.compile(r"\d{1,3}(?:[.,]\d{3})+(?:,\d{2})?|\d+,\d{2}")
        out = []
        for table in part.tables:
            has_moves = any(is_movement_row(r) for r in table.rows)
            for row in table.rows:
                if is_movement_row(row) or not row.cells:
                    continue
                label = " ".join(ctext(c) for c in row.cells).upper()
                if "TRANSPORT" in label or "SALDO" in label:
                    continue  # linhas de transporte/saldos são preenchidas à parte
                if re.search(r"P[ÁA]G\.?\s*\d|PER[IÍ]ODO|\d{4}-\d{2}-\d{2}\s+A\s+\d{4}|\d{2}/\d{2}/\d{4}\s+A\s+\d", label):
                    continue  # cabeçalho de página: data | período | página
                starts_with_date = re.match(rf"\s*{DATE_RE}", ctext(row.cells[0])) is not None
                if starts_with_date or (has_moves and any(
                        re.search(DATE_RE, ctext(c)) or amount_re.search(ctext(c)) for c in row.cells)):
                    out.append(row)
        return out

    @staticmethod
    def _floating_amounts(part: Part, anywhere: bool = False) -> list[Paragraph]:
        """Valores soltos em caixas de texto (colunas de saldo flutuantes do modelo)."""
        loose = [p for p in part.paragraphs
                 if (p.in_textbox or anywhere) and p.cell is None
                 and re.fullmatch(r"\d{1,3}(?:[.,]\d{3})*,\d{2}", p.t_text.strip())]
        # linhas de movimento "soltas" (data + tabulações) fora de qualquer tabela
        loose += [p for p in part.paragraphs
                  if p.cell is None and "\t" in p.text and re.match(rf"\s*{DATE_RE}", p.t_text)]
        return loose

    @staticmethod
    def _clear_rows(rows: list[Row]) -> None:
        for row in rows:
            for cell in row.cells:
                if ctext(cell):
                    cell.set_text("")

    @staticmethod
    def _fill_carry_rows(part: Part, groups: list[MovementGroup], st: Statement) -> None:
        """Linhas "Transporte" (saldo que vem) e "A Transportar" (saldo que segue) de cada página."""
        span: dict[int, tuple[int, int]] = {}
        offset = 0
        for g in groups:
            for t in g.tables:
                span[id(t)] = (offset, len(g.rows))
            offset += len(g.rows)

        def carry_in(start: int) -> int:
            return st.opening if start == 0 else st.rows[start - 1].balance

        amount = re.compile(r"\d{1,3}(?:\.\d{3})*,\d{2}|\d+,\d{2}")

        def put_amount(row: Row, value: int) -> None:
            """Substitui só o último valor da linha (a etiqueta 'A Transportar' fica intacta)."""
            for cell in reversed(row.cells):
                for p in reversed(cell.paragraphs):
                    last = None
                    for last in amount.finditer(p.t_text):
                        pass
                    if last is not None:
                        p.apply_edits([(last.start(), last.end(), money(value))], text_only=True)
                        return

        tables = part.tables
        for ti, table in enumerate(tables):
            for row in table.rows:
                if is_movement_row(row):
                    continue
                label = " ".join(ctext(c) for c in row.cells).upper()
                if "A TRANSPORTAR" in label and id(table) in span:
                    start, count = span[id(table)]
                    put_amount(row, st.rows[start + count - 1].balance)
                elif "TRANSPORTE" in label and "A TRANSPORTAR" not in label:
                    if id(table) in span:
                        put_amount(row, carry_in(span[id(table)][0]))
                    else:
                        nxt = next((t for t in tables[ti + 1:] if id(t) in span), None)
                        if nxt is not None:
                            put_amount(row, carry_in(span[id(nxt)][0]))

    @staticmethod
    def _fill_row(row: Row, template_id: str, rec: Movement, donors: dict[int, etree._Element],
                  pdonors: Optional[dict[int, etree._Element]] = None, suffix: str = "") -> None:
        cells = row.cells
        if len(cells) < 5:
            raise TemplateError("Foi encontrada uma linha de movimentos incompatível com o modelo.")
        d = format_date(ctext(cells[0]), rec.date)

        def put(i: int, value: str) -> None:
            if i >= len(cells):
                return
            cell = cells[i]
            was_empty = not ctext(cell)
            cell.set_text(value, donors.get(i))
            if was_empty and value and pdonors and i in pdonors:
                # célula vazia no modelo: não tinha alinhamento/recuos → copia os da coluna
                StatementBuilder._adopt_ppr(cell, pdonors[i], cells[-1])

        debit = money(rec.debit) + suffix if rec.debit else ""
        credit = money(rec.credit) if rec.credit else ""
        n = len(cells)
        if template_id == "economico":
            put(0, d); put(1, d); put(2, rec.doc_no); put(3, rec.description)
            if n >= 6 and re.fullmatch(r"[DC]", ctext(cells[-1])):
                # variante "montante + D/C" (sem coluna de saldo): colunas intermédias ficam vazias
                for i in range(4, n - 2):
                    put(i, "")
                put(n - 2, money(rec.credit or rec.debit))
                put(n - 1, "C" if rec.credit else "D")
            elif n == 6:
                amount = rec.credit if rec.credit else -rec.debit
                put(4, ("-" if amount < 0 else "") + money(abs(amount)))
                put(5, money(rec.balance))
            elif n == 7:
                last = ctext(cells[6])
                dc = "C" if rec.credit else "D"
                if re.fullmatch(r"[DC]", last) or re.fullmatch(r"[DC]\d[\d.,]*", last):
                    # [..., local, montante, D/C(+saldo)]: a coluna 4 é um código de local do modelo
                    put(4, ""); put(5, money(rec.credit or rec.debit))
                    put(6, dc + (money(rec.balance) if len(last) > 1 else ""))
                else:
                    put(4, dc); put(5, money(rec.credit or rec.debit)); put(6, money(rec.balance))
            elif n == 8:  # variante sem coluna de saldo: 4-5 extra, 6 montante, 7 D/C
                put(4, ""); put(5, "")
                put(6, money(rec.credit or rec.debit))
                put(7, "C" if rec.credit else "D")
            else:
                if n > 4:
                    put(4, "")
                put(n - 3, "C" if rec.credit else "D")
                put(n - 2, money(rec.credit or rec.debit))
                put(n - 1, money(rec.balance))
            return
        if template_id == "atlantico":
            put(0, d); put(1, d); put(2, rec.description)
            put(3, debit + suffix if rec.debit else ""); put(4, credit); put(n - 1, money(rec.balance))
            return
        put(0, d)
        if n == 6:
            put(1, d); put(2, f"{rec.doc_no} {rec.description}"); put(3, debit); put(4, credit); put(5, money(rec.balance))
            return
        put(1, d); put(2, rec.doc_no); put(3, rec.description); put(4, debit); put(5, credit)
        put(n - 1, money(rec.balance))

    @staticmethod
    def _branch_and_header(part: Part, form: dict, st: Statement, template_id: str) -> None:
        """Balcão ("Agência <nome>" → só o nome) e, no Atlântico, data/período do cabeçalho."""
        end, start = st.end.isoformat(), st.start.isoformat()
        branch = str(form.get("branch", ""))
        if template_id == "atlantico":
            for table in part.tables:
                for row in table.rows:
                    cells = row.cells
                    if len(cells) == 4 and re.match(r"Ag[êe]ncia\s+\S", ctext(cells[0])):  # agência | data | período | página
                        cells[0].set_text(branch)
                        cells[1].set_text(end)
                        cells[2].set_text(f"{start} a {end}")
        for p in part.raw_paragraphs:  # "Agência <balcão>" em cabeçalhos e caixas de texto
            if re.match(r"\s*Ag[êe]ncia\s+\S", p.t_text):
                p.set_text(branch)

    @staticmethod
    def _bfa_extras(part: Part, form: dict) -> None:
        """BFA: balcão no topo, tipo de conta e nome do gestor (dados do documento de origem)."""
        for p in part.raw_paragraphs:
            t = p.t_text
            if p.in_textbox and re.fullmatch(r"\s*AG\.?\s+[A-ZÀ-Ý ]+", t):
                p.set_text(str(form.get("branch", "")))
            elif (m := re.match(r"(\s*Gestor de Cliente:\s*)(.+)$", t, re.I)):
                p.apply_edits([(m.end(1), len(t), "GESTOR (FICTÍCIO)")], text_only=True)
            elif (m := re.search(r"Dep[óo]sitos?\s+[àa]\s+Ordem", t, re.I)) and p.cell is None:
                p.apply_edits([(m.start(), m.end(), str(form.get("acctType", "")))], text_only=True)

    @staticmethod
    def _account_rows(part: Part, form: dict) -> None:
        """Linhas CONTA | tipo | moeda | n.º e IBAN | valor (BIC, Atlântico)."""
        for table in part.tables:
            for row in table.rows:
                if is_movement_row(row):
                    continue
                cells = row.cells
                first = ctext(cells[0]).upper() if cells else ""
                if len(cells) == 4 and first == "CONTA":
                    cells[1].set_text(str(form.get("acctType", "")))
                    cells[2].set_text(str(form.get("currency", "")))
                    cells[3].set_text(str(form.get("acctNo", "")))
                elif len(cells) == 4 and first == "NBA":
                    cells[1].set_text(str(form.get("nba", "")))
                    cells[3].set_text(str(form.get("iban", "")))
                elif len(cells) == 2 and first == "IBAN":
                    cells[1].set_text(str(form.get("iban", "")))


    # ------------------------------------------------------------------
    # 5b. Atlântico: movimentos por intervalos de texto (mapa validado)
    # ------------------------------------------------------------------
    # ------------------------------------------------------------------
    # 6. Marca de demonstração (obrigatória, em todas as páginas)
    # ------------------------------------------------------------------
    def _watermark(self, pkg: DocxPackage) -> None:
        rels_name, ct_name = "word/_rels/document.xml.rels", "[Content_Types].xml"
        rels = etree.fromstring(pkg.blobs[rels_name])
        header_rels: dict[str, str] = {}
        max_id = 0
        for rel in rels.findall(f"{{{REL_NS}}}Relationship"):
            m = re.fullmatch(r"rId(\d+)", rel.get("Id", ""))
            if m:
                max_id = max(max_id, int(m.group(1)))
            if rel.get("Type", "").endswith("/header"):
                header_rels[rel.get("Id")] = rel.get("Target")

        header_parts = []
        for target in header_rels.values():
            name = "word/" + target.lstrip("/")
            if "/" not in target and name in pkg.blobs:
                header_parts.append(name)
        for name in header_parts:
            self._prepend_warning(pkg.part(name))

        doc_part = pkg.part("word/document.xml")
        sections = list(doc_part.root.iter(w("sectPr")))
        if not header_parts:
            pkg.put(DEMO_HEADER_PART, self._new_header())
            rid = f"rId{max_id + 1}"
            rel = etree.SubElement(rels, f"{{{REL_NS}}}Relationship")
            rel.set("Id", rid)
            rel.set("Type", DOC_REL_NS + "/header")
            rel.set("Target", "header-demo.xml")
            header_rels[rid] = "header-demo.xml"
            ct = etree.fromstring(pkg.blobs[ct_name])
            ov = etree.SubElement(ct, f"{{{CT_NS}}}Override")
            ov.set("PartName", "/" + DEMO_HEADER_PART)
            ov.set("ContentType", HEADER_CT)
            pkg.put(ct_name, etree.tostring(ct, xml_declaration=True, encoding="UTF-8", standalone=True))

        rid = next(iter(header_rels))
        settings = pkg.blobs.get("word/settings.xml", b"")
        even = b"evenAndOddHeaders" in settings
        available = {"default": False, "first": False, "even": False}
        for sect in sections:
            have = {r.get(w("type")) for r in sect.findall(w("headerReference"))}
            needed = ["default"]
            if sect.find(w("titlePg")) is not None:
                needed.append("first")
            if even:
                needed.append("even")
            for kind in needed:
                if kind in have:
                    available[kind] = True
                    continue
                if available[kind]:
                    continue
                ref = etree.Element(w("headerReference"))
                ref.set(w("type"), kind)
                ref.set(f"{{{DOC_REL_NS}}}id", rid)
                sect.insert(0, ref)
                available[kind] = True
        doc_part.dirty = True
        pkg.put(rels_name, etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True))

    @staticmethod
    def _warning_paragraph() -> etree._Element:
        p = etree.Element(P)
        ppr = etree.SubElement(p, PPR)
        jc = etree.SubElement(ppr, w("jc"))
        jc.set(w("val"), "center")
        run = etree.SubElement(p, R)
        rpr = etree.SubElement(run, RPR)
        etree.SubElement(rpr, w("b"))
        color = etree.SubElement(rpr, w("color"))
        color.set(w("val"), "C00000")
        sz = etree.SubElement(rpr, w("sz"))
        sz.set(w("val"), "22")
        t = etree.SubElement(run, T)
        t.text = WARNING
        return p

    def _prepend_warning(self, part: Part) -> None:
        if any("DEMONSTRA" in (t.text or "").upper() for t in part.root.iter(T)):
            return
        part.root.insert(0, self._warning_paragraph())
        part.dirty = True

    def _new_header(self) -> bytes:
        root = etree.Element(w("hdr"), nsmap={"w": W_NS, "r": DOC_REL_NS})
        root.append(self._warning_paragraph())
        return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
