"""Modelo em memória de uma parte WordprocessingML (document, header, footer...).

Regra de ouro deste módulo: **nunca tocar em propriedades de formatação**.
Todas as edições alteram apenas o texto dentro de ``<w:t>`` existentes; o
``<w:rPr>`` (fonte, tamanho, negrito, cor...) e o ``<w:pPr>`` (alinhamento,
recuos, tabulações...) ficam exatamente como estavam no modelo.
"""
from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Iterable, Iterator, Optional

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
XML_NS = "http://www.w3.org/XML/1998/namespace"


def w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


P, R, T, TAB, BR, CR = w("p"), w("r"), w("t"), w("tab"), w("br"), w("cr")
TBL, TR, TC = w("tbl"), w("tr"), w("tc")
PPR, RPR = w("pPr"), w("rPr")
TXBX = w("txbxContent")
MC_ALT, MC_CHOICE, MC_FALLBACK = (f"{{{MC_NS}}}{t}" for t in ("AlternateContent", "Choice", "Fallback"))
XML_SPACE = f"{{{XML_NS}}}space"

# elementos cujo conteúdo NÃO faz parte do texto visível do parágrafo
_SKIP_CHILDREN = {PPR, RPR, w("del"), w("moveFrom"), w("rPrChange"), w("pPrChange")}
# filhos de rPr que não devem ser copiados para runs novos
_REVISION_TAGS = {w("ins"), w("del"), w("moveFrom"), w("moveTo"), w("rPrChange")}

_TOKEN_SPLIT = re.compile(r"(\n|\t)")


@dataclass
class Segment:
    """Um pedaço editável (ou estrutural) do texto de um parágrafo."""

    el: etree._Element
    kind: str  # 't' | 'tab' | 'br'
    start: int
    end: int


def _walk_text_elements(el: etree._Element) -> Iterator[etree._Element]:
    """Percorre ``el`` em ordem de documento, devolvendo t/tab/br próprios.

    Parágrafos aninhados (caixas de texto) são ignorados: têm o seu próprio
    objeto ``Paragraph``.
    """
    for child in el:
        if not isinstance(child.tag, str):
            continue
        tag = child.tag
        if tag == P or tag in _SKIP_CHILDREN:
            continue
        if tag in (T, TAB, BR, CR):
            # w:tab dentro de w:tabs (pPr) já foi excluído por _SKIP_CHILDREN
            if tag == BR and child.get(w("type")) in ("page", "column"):
                yield child  # conta como separador, mas é tratado como 'br'
            else:
                yield child
        else:
            yield from _walk_text_elements(child)


def _set_t_text(t: etree._Element, text: str) -> None:
    """Escreve ``text`` num ``<w:t>``; ``\\n`` e ``\\t`` viram ``w:br``/``w:tab``."""
    parts = _TOKEN_SPLIT.split(text)
    first = parts[0]
    t.text = first
    _mark_space(t, first)
    anchor = t
    run = t.getparent()
    i = 1
    while i < len(parts):
        sep, chunk = parts[i], parts[i + 1] if i + 1 < len(parts) else ""
        el = etree.Element(BR if sep == "\n" else TAB)
        anchor.addnext(el)
        anchor = el
        if chunk:
            nt = etree.Element(T)
            nt.text = chunk
            _mark_space(nt, chunk)
            anchor.addnext(nt)
            anchor = nt
        i += 2
    _ = run


def _mark_space(t: etree._Element, text: str) -> None:
    if text != text.strip() or "  " in text:
        t.set(XML_SPACE, "preserve")


def _is_run_empty(run: etree._Element) -> bool:
    for child in run:
        if child.tag == RPR:
            continue
        if child.tag == T and not (child.text or ""):
            continue
        return False
    return True


class Paragraph:
    """Um ``<w:p>`` com acesso a texto linear e edição por intervalos."""

    def __init__(self, el: etree._Element, part: "Part", raw_index: int):
        self.el = el
        self.part = part
        self.raw_index = raw_index  # posição em //w:p (inclui duplicados mc:Fallback)
        self.index: Optional[int] = None  # posição entre os parágrafos canónicos
        self.is_fallback = False
        self.in_textbox = False
        self.mirror: Optional["Paragraph"] = None
        self.cell: Optional["Cell"] = None
        self._segments: Optional[list[Segment]] = None

    # -- leitura -----------------------------------------------------------
    def segments(self) -> list[Segment]:
        if self._segments is None:
            segs: list[Segment] = []
            pos = 0
            for node in _walk_text_elements(self.el):
                if node.tag == T:
                    text = node.text or ""
                    kind = "t"
                elif node.tag == TAB:
                    text, kind = "\t", "tab"
                else:
                    text, kind = "\n", "br"
                segs.append(Segment(node, kind, pos, pos + len(text)))
                pos += len(text)
            self._segments = segs
        return self._segments

    def t_segments(self) -> list[Segment]:
        """Só os ``<w:t>`` (ignora tabs e quebras), com offsets nesse texto reduzido."""
        out, pos = [], 0
        for seg in self.segments():
            if seg.kind == "t":
                n = len(seg.el.text or "")
                out.append(Segment(seg.el, "t", pos, pos + n))
                pos += n
        return out

    @property
    def t_text(self) -> str:
        return "".join(s.el.text or "" for s in self.segments() if s.kind == "t")

    @property
    def text(self) -> str:
        parts = []
        for seg in self.segments():
            parts.append((seg.el.text or "") if seg.kind == "t" else ("\t" if seg.kind == "tab" else "\n"))
        return "".join(parts)

    def runs(self) -> list[etree._Element]:
        seen, out = set(), []
        for seg in self.segments():
            run = seg.el.getparent()
            if run is not None and id(run) not in seen:
                seen.add(id(run))
                out.append(run)
        return out

    # -- escrita -----------------------------------------------------------
    def apply_edits(self, edits: Iterable[tuple[int, int, str]], *, text_only: bool = False) -> int:
        """Aplica substituições ``(início, fim, novo_texto)`` sobre o texto atual.

        Os intervalos referem-se ao texto antes de qualquer edição e não
        podem sobrepor-se. O texto novo herda a formatação do run onde o
        intervalo começa (o comportamento do Word).
        """
        edits = sorted(edits, key=lambda e: (e[0], e[1]))
        for a, b in zip(edits, edits[1:]):
            if b[0] < a[1]:
                raise ValueError("Intervalos de substituição sobrepostos")
        if not edits:
            return 0
        segs = self.t_segments() if text_only else self.segments()
        touched: list[etree._Element] = []
        for start, end, new in reversed(edits):
            self._apply_one(segs, start, end, new, touched)
        self._segments = None
        self._cleanup(touched)
        self.part.dirty = True
        return len(edits)

    def set_text(self, text: str, rpr: Optional[etree._Element] = None) -> None:
        """Substitui o texto completo do parágrafo, mantendo a formatação.

        ``rpr`` (opcional) é um ``<w:rPr>`` "dador": só é usado quando o parágrafo
        não tem nenhum run com texto de onde herdar a formatação.
        """
        segs = self.segments()
        total = segs[-1].end if segs else 0
        if not any(s.kind == "t" for s in segs):
            if text:
                self._append_run(text, rpr)
                self._segments = None
                self.part.dirty = True
            return
        self.apply_edits([(0, total, text)])

    def _apply_one(self, segs, start, end, new, touched) -> None:
        if end == start:
            cands = [s for s in segs if s.kind == "t" and s.start <= start <= s.end]
            if not cands:
                if new:
                    self._append_run(new)
                return
            # prefere o segmento que termina em `start` (herda formato do texto anterior)
            anchor = next((s for s in cands if s.start < start), cands[0])
            live = anchor.el.text or ""
            off = start - anchor.start
            _set_t_text(anchor.el, live[:off] + new + live[off:])
            touched.append(anchor.el.getparent())
            return

        overlapped = [s for s in segs if s.start < end and s.end > start]
        t_segs = [s for s in overlapped if s.kind == "t"]
        structural = [s for s in overlapped if s.kind != "t"]
        if not t_segs:
            marker = etree.Element(T)
            _set_t_text(marker, new)
            structural[0].el.addprevious(marker)
            for s in structural:
                s.el.getparent().remove(s.el)
            return
        anchor = t_segs[0]
        for seg in t_segs:
            live = seg.el.text or ""
            lo = max(start, seg.start) - seg.start
            hi = min(end, seg.end) - seg.start
            if seg is anchor:
                _set_t_text(seg.el, live[:lo] + new + live[hi:])
            else:
                seg.el.text = live[:lo] + live[hi:]
            touched.append(seg.el.getparent())
        for s in structural:
            parent = s.el.getparent()
            if parent is not None:
                parent.remove(s.el)

    def _cleanup(self, touched: list[etree._Element]) -> None:
        """Remove runs que ficaram vazios, mantendo pelo menos um (com o seu rPr)."""
        unique, seen = [], set()
        for run in touched:
            if run is not None and run.tag == R and id(run) not in seen:
                seen.add(id(run))
                unique.append(run)
        empties = [r for r in unique if r.getparent() is not None and _is_run_empty(r)]
        if not empties:
            return
        has_other = any(
            not _is_run_empty(r) for r in self.el.iter(R) if self._owns(r)
        )
        keep_first = not has_other
        for i, run in enumerate(empties):
            if keep_first and i == 0:
                continue
            run.getparent().remove(run)

    def _owns(self, node: etree._Element) -> bool:
        parent = node.getparent()
        while parent is not None and parent.tag != P:
            parent = parent.getparent()
        return parent is self.el

    def _append_run(self, text: str, rpr_donor: Optional[etree._Element] = None) -> None:
        run = etree.SubElement(self.el, R)
        ppr = self.el.find(PPR)
        mark = rpr_donor if rpr_donor is not None else (ppr.find(RPR) if ppr is not None else None)
        if mark is not None:
            rpr = etree.SubElement(run, RPR)
            for child in mark:
                if child.tag not in _REVISION_TAGS:
                    rpr.append(etree.fromstring(etree.tostring(child)))
        t = etree.SubElement(run, T)
        _set_t_text(t, text)

    def __repr__(self) -> str:  # pragma: no cover
        return f"<Paragraph {self.part.name}#{self.index} {self.text[:40]!r}>"


class Cell:
    def __init__(self, el: etree._Element, row: "Row", col: int, grid_col: int, span: int):
        self.el, self.row, self.col, self.grid_col, self.span = el, row, col, grid_col, span
        self.paragraphs: list[Paragraph] = []

    @property
    def text(self) -> str:
        return "\n".join(p.text for p in self.paragraphs)

    def donor_rpr(self) -> Optional[etree._Element]:
        """Primeiro ``rPr`` de um run com texto nesta célula (para copiar noutras células)."""
        for p in self.paragraphs:
            for seg in p.segments():
                if seg.kind == "t" and (seg.el.text or "").strip():
                    rpr = seg.el.getparent().find(RPR)
                    if rpr is not None:
                        return rpr
        return None

    @property
    def v_merge_continue(self) -> bool:
        vm = self.el.find(f"{{{W_NS}}}tcPr/{{{W_NS}}}vMerge")
        return vm is not None and vm.get(w("val")) in (None, "continue")

    def set_text(self, text: str, rpr: Optional[etree._Element] = None) -> None:
        """Define o texto da célula: 1.º parágrafo recebe o texto; os restantes ficam vazios."""
        if not self.paragraphs:
            p_el = etree.SubElement(self.el, P)
            para = Paragraph(p_el, self.row.table.part, -1)
            self.paragraphs.append(para)
        first, rest = self.paragraphs[0], self.paragraphs[1:]
        # se o 1.º parágrafo não tem texto mas outro tem, usa o primeiro com texto
        if not first.text and any(p.text for p in rest):
            for i, p in enumerate(rest):
                if p.text:
                    first, rest = p, [q for q in self.paragraphs if q is not p]
                    break
        first.set_text(text, rpr)
        for p in rest:
            if p.text:
                p.set_text("")


class Row:
    def __init__(self, el: etree._Element, table: "Table", index: int):
        self.el, self.table, self.index = el, table, index
        self.cells: list[Cell] = []

    @property
    def texts(self) -> list[str]:
        return [c.text for c in self.cells]


class Table:
    def __init__(self, el: etree._Element, part: "Part", index: int):
        self.el, self.part, self.index = el, part, index
        self.rows: list[Row] = []
        self.parent_cell: Optional[Cell] = None
        self.is_fallback = False

    @property
    def n_rows(self) -> int:
        return len(self.rows)

    @property
    def n_cols(self) -> int:
        return max((sum(c.span for c in r.cells) for r in self.rows), default=0)

    @property
    def text(self) -> str:
        return "\n".join("\t".join(r.texts) for r in self.rows)


class Part:
    """Uma parte XML do pacote (ex.: ``word/document.xml``)."""

    KINDS = {"document": "body", "header": "header", "footer": "footer",
             "footnotes": "footnote", "endnotes": "endnote", "comments": "comment"}

    def __init__(self, name: str, root: etree._Element):
        self.name = name
        self.root = root
        self.dirty = False
        base = re.sub(r"\d+$", "", name.rsplit("/", 1)[-1].removesuffix(".xml"))
        self.kind = self.KINDS.get(base, "other")
        self.raw_paragraphs: list[Paragraph] = []
        self.paragraphs: list[Paragraph] = []  # canónicos (sem duplicados mc:Fallback)
        self.tables: list[Table] = []  # canónicas, ordem de documento (inclui aninhadas)
        self._build()

    # ------------------------------------------------------------------
    def _build(self) -> None:
        by_el: dict[int, Paragraph] = {}
        for raw_index, p_el in enumerate(self.root.iter(P)):
            para = Paragraph(p_el, self, raw_index)
            by_el[id(p_el)] = para
            self.raw_paragraphs.append(para)
            for anc in p_el.iterancestors():
                if anc.tag == MC_FALLBACK:
                    para.is_fallback = True
                if anc.tag == TXBX:
                    para.in_textbox = True

        # tabelas e células
        cell_by_el: dict[int, Cell] = {}
        for tbl_el in self.root.iter(TBL):
            if any(a.tag == MC_FALLBACK for a in tbl_el.iterancestors()):
                continue
            table = Table(tbl_el, self, len(self.tables))
            for r_index, tr_el in enumerate(tbl_el.findall(TR)):
                row = Row(tr_el, table, r_index)
                grid = 0
                for c_index, tc_el in enumerate(tr_el.findall(TC)):
                    span_el = tc_el.find(f"{{{W_NS}}}tcPr/{{{W_NS}}}gridSpan")
                    span = int(span_el.get(w("val"), "1")) if span_el is not None else 1
                    cell = Cell(tc_el, row, c_index, grid, span)
                    cell.paragraphs = [by_el[id(p)] for p in tc_el.findall(P) if id(p) in by_el]
                    for para in cell.paragraphs:
                        para.cell = cell
                    cell_by_el[id(tc_el)] = cell
                    row.cells.append(cell)
                    grid += span
                table.rows.append(row)
            self.tables.append(table)
        for table in self.tables:
            for anc in table.el.iterancestors():
                if anc.tag == TC and id(anc) in cell_by_el:
                    table.parent_cell = cell_by_el[id(anc)]
                    break

        # contexto de célula para parágrafos aninhados (caixas de texto dentro de células)
        for para in self.raw_paragraphs:
            if para.cell is None:
                for anc in para.el.iterancestors():
                    if anc.tag == TC and id(anc) in cell_by_el:
                        para.cell = cell_by_el[id(anc)]
                        break

        # índices canónicos + espelhos de mc:AlternateContent
        for para in self.raw_paragraphs:
            if not para.is_fallback:
                para.index = len(self.paragraphs)
                self.paragraphs.append(para)
        for alt in self.root.iter(MC_ALT):
            choice, fallback = alt.find(MC_CHOICE), alt.find(MC_FALLBACK)
            if choice is None or fallback is None:
                continue
            a = [by_el[id(x)] for x in choice.iter(P)]
            b = [by_el[id(x)] for x in fallback.iter(P)]
            if len(a) == len(b):
                for pa, pb in zip(a, b):
                    pa.mirror = pb

    # ------------------------------------------------------------------
    def orphan_fallbacks(self) -> list[Paragraph]:
        paired = {id(p.mirror) for p in self.raw_paragraphs if p.mirror is not None}
        return [p for p in self.raw_paragraphs if p.is_fallback and id(p) not in paired]

    def serialize(self) -> bytes:
        return etree.tostring(self.root, xml_declaration=True, encoding="UTF-8", standalone=True)
