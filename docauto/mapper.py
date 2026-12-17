"""2. Document Mapper — cria um mapa com índices, conteúdos e localização de
cada elemento (parágrafo, tabela, linha, célula), por parte do documento."""
from __future__ import annotations

import json
from collections import Counter
from pathlib import Path
from typing import Any

from lxml import etree

from .model import RPR, Paragraph, Part, Table, w
from .parser import DocxPackage

_FONT = w("rFonts")


def _run_format(run: etree._Element) -> dict[str, Any]:
    rpr = run.find(RPR)
    info: dict[str, Any] = {}
    if rpr is None:
        return info
    fonts = rpr.find(_FONT)
    if fonts is not None:
        info["font"] = fonts.get(w("ascii")) or fonts.get(w("hAnsi")) or fonts.get(w("cs"))
    sz = rpr.find(w("sz"))
    if sz is not None:
        info["size_pt"] = int(sz.get(w("val"), "0")) / 2
    if rpr.find(w("b")) is not None:
        info["bold"] = True
    if rpr.find(w("i")) is not None:
        info["italic"] = True
    return info


class DocumentMap:
    def __init__(self, source: str, parts: list[dict]):
        self.source = source
        self.parts = parts

    # -- consulta ----------------------------------------------------------
    def find(self, needle: str, *, case_sensitive: bool = False) -> list[dict]:
        key = needle if case_sensitive else needle.lower()
        hits = []
        for part in self.parts:
            for item in part["paragraphs"]:
                text = item["text"] if case_sensitive else item["text"].lower()
                if key in text:
                    hits.append({"part": part["part"], **item})
        return hits

    def summary(self) -> dict[str, Any]:
        return {
            "source": self.source,
            "parts": [
                {"part": p["part"], "kind": p["kind"], "paragraphs": len(p["paragraphs"]),
                 "tables": len(p["tables"]), "fallback_paragraphs": p["fallback_paragraphs"]}
                for p in self.parts
            ],
        }

    # -- exportação ----------------------------------------------------------
    def to_dict(self) -> dict[str, Any]:
        return {"source": self.source, "indexing": "0-based; table/row/col/paragraph referem-se à mesma parte",
                "parts": self.parts}

    def save_json(self, path: str | Path) -> Path:
        out = Path(path)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps(self.to_dict(), ensure_ascii=False, indent=1), encoding="utf-8")
        return out

    def to_text(self, *, only_text: bool = True, width: int = 90) -> str:
        lines = [f"# {self.source}"]
        for part in self.parts:
            lines.append(f"\n== {part['part']} ({part['kind']}) — {len(part['paragraphs'])} parágrafos, "
                         f"{len(part['tables'])} tabelas ==")
            for tbl in part["tables"]:
                lines.append(f"  [tabela {tbl['index']}] {tbl['rows']}x{tbl['cols']}"
                             + (f"  (dentro da tabela {tbl['parent_table']})" if tbl["parent_table"] is not None else ""))
            for p in part["paragraphs"]:
                if only_text and not p["text"].strip():
                    continue
                loc = p["location"]
                where = loc["container"]
                if "table" in loc:
                    where += f" t{loc['table']}.r{loc['row']}.c{loc['col']}"
                text = p["text"].replace("\n", "⏎").replace("\t", "→")
                lines.append(f"  p{p['index']:<5} {where:<22} {text[:width]}")
        return "\n".join(lines)


class DocumentMapper:
    def __init__(self, package: DocxPackage):
        self.package = package

    def build(self) -> DocumentMap:
        return DocumentMap(self.package.path.name, [self._map_part(p) for p in self.package.parts()])

    # ------------------------------------------------------------------
    def _map_part(self, part: Part) -> dict[str, Any]:
        table_index = {id(t): t.index for t in part.tables}
        cell_table = {}
        for t in part.tables:
            for row in t.rows:
                for cell in row.cells:
                    cell_table[id(cell)] = t
        paragraphs = [self._map_paragraph(p, cell_table) for p in part.paragraphs]
        tables = [self._map_table(t, table_index) for t in part.tables]
        return {
            "part": part.name,
            "kind": part.kind,
            "fallback_paragraphs": sum(1 for p in part.raw_paragraphs if p.is_fallback),
            "paragraphs": paragraphs,
            "tables": tables,
        }

    @staticmethod
    def _map_paragraph(p: Paragraph, cell_table: dict) -> dict[str, Any]:
        container = p.part.kind
        if p.in_textbox:
            container = "textbox"
        if p.cell is not None:
            container = "cell" if not p.in_textbox else "cell+textbox"
        loc: dict[str, Any] = {"container": container}
        if p.cell is not None:
            table = cell_table.get(id(p.cell))
            if table is not None:
                loc.update(table=table.index, row=p.cell.row.index, col=p.cell.col,
                           grid_col=p.cell.grid_col)
        fmt = Counter()
        for run in p.runs():
            f = _run_format(run)
            if f:
                fmt[(f.get("font"), f.get("size_pt"))] += 1
        ppr = p.el.find(w("pPr"))
        style = ppr.find(w("pStyle")) if ppr is not None else None
        return {
            "index": p.index,
            "raw_index": p.raw_index,
            "text": p.text,
            "style": style.get(w("val")) if style is not None else None,
            "runs": len(p.runs()),
            "fonts": [{"font": f, "size_pt": s, "runs": n} for (f, s), n in fmt.most_common()],
            "has_mirror": p.mirror is not None,
            "location": loc,
        }

    @staticmethod
    def _map_table(t: Table, table_index: dict) -> dict[str, Any]:
        return {
            "index": t.index,
            "rows": t.n_rows,
            "cols": t.n_cols,
            "parent_table": table_index.get(id(t.parent_cell.row.table)) if t.parent_cell is not None else None,
            "cells": [
                [{"row": r.index, "col": c.col, "grid_col": c.grid_col, "span": c.span, "text": c.text}
                 for c in r.cells]
                for r in t.rows
            ],
        }
