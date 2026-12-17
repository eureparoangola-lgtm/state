"""3. Replacement Engine — substituições por palavra, expressão, parágrafo,
tabela, linha ou coluna. Toda a escrita passa por ``Paragraph.apply_edits`` /
``Paragraph.set_text`` (model.py), que só mexem no texto dos ``<w:t>``."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Callable, Iterable, Optional, Sequence, Union

from .model import Cell, Paragraph, Part, Table
from .parser import DocxPackage

Replacement = Union[str, Callable[..., str]]


class RuleTargetError(LookupError):
    """A regra aponta para uma tabela/linha/coluna/parágrafo que não existe."""


# ---------------------------------------------------------------------------
# Resultado
# ---------------------------------------------------------------------------
@dataclass
class Change:
    rule: str
    part: str
    where: str
    before: str
    after: str


@dataclass
class Report:
    changes: list[Change] = field(default_factory=list)
    skipped: list[str] = field(default_factory=list)
    unmatched_rules: list[str] = field(default_factory=list)

    def __len__(self) -> int:
        return len(self.changes)

    def summary(self) -> str:
        lines = [f"{len(self.changes)} substituição(ões) aplicada(s)"]
        if self.unmatched_rules:
            lines.append("Regras sem correspondência: " + "; ".join(self.unmatched_rules))
        if self.skipped:
            lines.append("Ignoradas: " + "; ".join(self.skipped))
        return "\n".join(lines)


# ---------------------------------------------------------------------------
# Âmbito
# ---------------------------------------------------------------------------
@dataclass(frozen=True)
class Scope:
    """Onde procurar: tipos de parte ('body','header','footer','footnote','endnote',
    'comment' ou 'all') e/ou nomes explícitos de partes."""

    kinds: tuple[str, ...] = ("body",)
    part_names: tuple[str, ...] = ()
    textboxes: bool = True  # incluir texto em caixas de texto
    tables: bool = True  # incluir texto dentro de tabelas

    def select(self, package: DocxPackage) -> list[Part]:
        if self.part_names:
            return [package.part(n) for n in self.part_names]
        return package.parts(self.kinds)


def _scope(value: Any) -> Scope:
    if isinstance(value, Scope):
        return value
    if value is None:
        return Scope()
    if isinstance(value, str):
        return Scope(kinds=(value,)) if "/" not in value else Scope(part_names=(value,))
    return Scope(kinds=tuple(value))


# ---------------------------------------------------------------------------
# Regras
# ---------------------------------------------------------------------------
class Rule:
    name = "rule"

    def __init__(self, scope: Any = None, label: Optional[str] = None, required: bool = False):
        self.scope = _scope(scope)
        self.label = label
        self.required = required  # se True e nada mudar → erro

    def describe(self) -> str:
        return self.label or self.name

    def run(self, package: DocxPackage, report: Report) -> int:  # pragma: no cover
        raise NotImplementedError


def _call(repl: Replacement, match: Optional[re.Match]) -> str:
    if callable(repl):
        return str(repl(match))
    if match is not None and "\\" in repl and isinstance(match.re.pattern, str):
        try:
            return match.expand(repl)
        except (re.error, IndexError):
            return repl
    return repl


class _TextRule(Rule):
    """Base das regras que procuram padrões dentro do texto dos parágrafos."""

    def __init__(self, find: str, replace: Replacement, *, count: Optional[int] = None,
                 occurrence: Optional[int] = None, case_sensitive: bool = True, **kw):
        super().__init__(**kw)
        self.find, self.replace = find, replace
        self.count, self.occurrence, self.case_sensitive = count, occurrence, case_sensitive

    def pattern(self) -> re.Pattern:  # pragma: no cover
        raise NotImplementedError

    def describe(self) -> str:
        return self.label or f"{self.name}({self.find!r})"

    def _paragraphs(self, package: DocxPackage) -> Iterable[Paragraph]:
        for part in self.scope.select(package):
            for p in part.paragraphs:
                if not self.scope.textboxes and p.in_textbox:
                    continue
                if not self.scope.tables and p.cell is not None:
                    continue
                yield p
            for p in part.orphan_fallbacks():
                yield p

    def run(self, package: DocxPackage, report: Report) -> int:
        pattern = self.pattern()
        total = 0
        seen_matches = 0
        for para in self._paragraphs(package):
            if self.count is not None and total >= self.count:
                break
            text = para.text
            matches = list(pattern.finditer(text))
            if not matches:
                continue
            chosen = []
            for m in matches:
                seen_matches += 1
                if self.occurrence is not None and seen_matches != self.occurrence:
                    continue
                if self.count is not None and total + len(chosen) >= self.count:
                    break
                chosen.append(m)
            if not chosen:
                continue
            edits = [(m.start(), m.end(), _call(self.replace, m)) for m in chosen]
            para.apply_edits(edits)
            total += len(edits)
            report.changes.extend(
                Change(self.describe(), para.part.name, _where(para), text[s:e], new) for s, e, new in edits
            )
            if para.mirror is not None:  # espelho mc:Fallback — mantém as duas variantes iguais
                self._mirror(para.mirror, pattern, len(chosen))
        return total

    def _mirror(self, mirror: Paragraph, pattern: re.Pattern, n: int) -> None:
        ms = list(pattern.finditer(mirror.text))[:n]
        if ms:
            mirror.apply_edits([(m.start(), m.end(), _call(self.replace, m)) for m in ms])


class WordRule(_TextRule):
    """Substitui uma palavra inteira (``\\b`` Unicode), não partes de outras palavras."""

    name = "word"

    def __init__(self, find: str, replace: Replacement, **kw):
        super().__init__(find, replace, **kw)

    def pattern(self) -> re.Pattern:
        flags = 0 if self.case_sensitive else re.IGNORECASE
        return re.compile(rf"(?<!\w){re.escape(self.find)}(?!\w)", flags | re.UNICODE)


class TextRule(_TextRule):
    """Substitui uma expressão literal (qualquer sequência de caracteres)."""

    name = "text"

    def pattern(self) -> re.Pattern:
        return re.compile(re.escape(self.find), 0 if self.case_sensitive else re.IGNORECASE)


class RegexRule(_TextRule):
    """Substitui por expressão regular; ``replace`` aceita ``\\1`` ou função(match)."""

    name = "regex"

    def pattern(self) -> re.Pattern:
        return re.compile(self.find, 0 if self.case_sensitive else re.IGNORECASE)


class ParagraphRule(Rule):
    """Substitui o parágrafo inteiro, escolhido por índice (do mapa) e/ou por conteúdo."""

    name = "paragraph"

    def __init__(self, replace: Replacement, *, index: Optional[int] = None,
                 equals: Optional[str] = None, contains: Optional[str] = None,
                 matches: Optional[str] = None, part: Optional[str] = None, **kw):
        super().__init__(scope=part and _scope(part), **kw)
        self.replace, self.index = replace, index
        self.equals, self.contains, self.matches = equals, contains, matches

    def run(self, package: DocxPackage, report: Report) -> int:
        total = 0
        for part in self.scope.select(package):
            candidates = part.paragraphs
            if self.index is not None:
                i = self.index if self.index >= 0 else len(candidates) + self.index
                if not 0 <= i < len(candidates):
                    raise RuleTargetError(f"parágrafo {self.index} fora do intervalo em {part.name}")
                candidates = [candidates[i]]
            for p in candidates:
                text = p.text
                if self.equals is not None and text.strip() != self.equals.strip():
                    continue
                if self.contains is not None and self.contains not in text:
                    continue
                if self.matches is not None and not re.search(self.matches, text):
                    continue
                if self.index is None and self.equals is None and self.contains is None and self.matches is None:
                    continue
                new = _call(self.replace, None) if not callable(self.replace) else str(self.replace(p))
                p.set_text(new)
                if p.mirror is not None:
                    p.mirror.set_text(new)
                report.changes.append(Change(self.describe(), part.name, _where(p), text, new))
                total += 1
        return total


# -- tabelas ---------------------------------------------------------------
class _TableRule(Rule):
    def __init__(self, *, table: Optional[int] = None, table_contains: Optional[str] = None,
                 part: Optional[str] = None, strict: bool = True, **kw):
        super().__init__(scope=_scope(part) if part else None, **kw)
        self.table, self.table_contains, self.strict = table, table_contains, strict

    def tables(self, package: DocxPackage) -> list[Table]:
        found: list[Table] = []
        for part in self.scope.select(package):
            if self.table is not None:
                n = len(part.tables)
                i = self.table if self.table >= 0 else n + self.table
                if not 0 <= i < n:
                    raise RuleTargetError(f"tabela {self.table} inexistente em {part.name} ({n} tabelas)")
                found.append(part.tables[i])
            elif self.table_contains is not None:
                found.extend(t for t in part.tables if self.table_contains in t.text)
            else:
                raise RuleTargetError("indique 'table' (índice) ou 'table_contains' (texto)")
        if not found and self.strict:
            raise RuleTargetError(f"nenhuma tabela corresponde à regra {self.describe()}")
        return found

    @staticmethod
    def pick_row(table: Table, row: int):
        i = row if row >= 0 else table.n_rows + row
        if not 0 <= i < table.n_rows:
            raise RuleTargetError(f"linha {row} inexistente na tabela {table.index} ({table.n_rows} linhas)")
        return table.rows[i]

    @staticmethod
    def pick_cell(row, col: int, grid: bool):
        if grid:
            for c in row.cells:
                if c.grid_col <= col < c.grid_col + c.span:
                    return c
            return None
        i = col if col >= 0 else len(row.cells) + col
        return row.cells[i] if 0 <= i < len(row.cells) else None

    def _set(self, cell: Cell, new: str, report: Report, label: str) -> None:
        before = cell.text
        cell.set_text(new)
        for para in cell.paragraphs:
            if para.mirror is not None:
                para.mirror.set_text(para.text)
        report.changes.append(Change(label, cell.row.table.part.name,
                                     f"table[{cell.row.table.index}].row[{cell.row.index}].col[{cell.col}]",
                                     before, new))


class CellRule(_TableRule):
    name = "cell"

    def __init__(self, replace: Replacement, *, row: int, col: int, grid: bool = False, **kw):
        super().__init__(**kw)
        self.replace, self.row, self.col, self.grid = replace, row, col, grid

    def run(self, package: DocxPackage, report: Report) -> int:
        n = 0
        for table in self.tables(package):
            row = self.pick_row(table, self.row)
            cell = self.pick_cell(row, self.col, self.grid)
            if cell is None:
                raise RuleTargetError(f"coluna {self.col} inexistente na linha {row.index} da tabela {table.index}")
            new = str(self.replace(cell.text)) if callable(self.replace) else self.replace
            self._set(cell, new, report, self.describe())
            n += 1
        return n


class RowRule(_TableRule):
    """Escreve uma lista de valores numa linha (``None`` = deixar a célula como está)."""

    name = "row"

    def __init__(self, values: Sequence[Optional[str]], *, row: int, start_col: int = 0, grid: bool = False, **kw):
        super().__init__(**kw)
        self.values, self.row, self.start_col, self.grid = list(values), row, start_col, grid

    def run(self, package: DocxPackage, report: Report) -> int:
        n = 0
        for table in self.tables(package):
            row = self.pick_row(table, self.row)
            for offset, value in enumerate(self.values):
                if value is None:
                    continue
                cell = self.pick_cell(row, self.start_col + offset, self.grid)
                if cell is None:
                    if self.strict:
                        raise RuleTargetError(f"linha {row.index} da tabela {table.index} tem menos células")
                    continue
                self._set(cell, str(value), report, self.describe())
                n += 1
        return n


class ColumnRule(_TableRule):
    """Escreve uma coluna: lista de valores (a partir de ``start_row``), um valor
    único para todas as linhas, ou função ``f(row_index, texto_atual) -> novo``."""

    name = "column"

    def __init__(self, values: Union[str, Sequence[Optional[str]], Callable[[int, str], Optional[str]]], *,
                 col: int, start_row: int = 0, end_row: Optional[int] = None, grid: bool = False, **kw):
        super().__init__(**kw)
        self.values, self.col, self.start_row, self.end_row, self.grid = values, col, start_row, end_row, grid

    def run(self, package: DocxPackage, report: Report) -> int:
        n = 0
        for table in self.tables(package):
            stop = table.n_rows if self.end_row is None else min(self.end_row, table.n_rows)
            for k, r in enumerate(range(self.start_row, stop)):
                row = table.rows[r]
                cell = self.pick_cell(row, self.col, self.grid)
                if cell is None:
                    continue
                if callable(self.values):
                    value = self.values(r, cell.text)
                elif isinstance(self.values, str):
                    value = self.values
                else:
                    if k >= len(self.values):
                        break
                    value = self.values[k]
                if value is None:
                    continue
                self._set(cell, str(value), report, self.describe())
                n += 1
        return n


# ---------------------------------------------------------------------------
# Motor
# ---------------------------------------------------------------------------
def _where(p: Paragraph) -> str:
    loc = f"p[{p.index}]" if p.index is not None else f"raw[{p.raw_index}]"
    if p.cell is not None:
        t = next((t for t in p.part.tables if p.cell.row.table is t), None)
        if t is not None:
            loc = f"table[{t.index}].row[{p.cell.row.index}].col[{p.cell.col}]/{loc}"
    return loc


class ReplacementEngine:
    def __init__(self, package: DocxPackage):
        self.package = package

    def apply(self, rules: Iterable[Rule], *, dry_run: bool = False) -> Report:
        report = Report()
        if dry_run:
            return self._dry_run(rules)
        for rule in rules:
            before = len(report.changes)
            rule.run(self.package, report)
            if len(report.changes) == before:
                report.unmatched_rules.append(rule.describe())
                if rule.required:
                    raise RuleTargetError(f"regra obrigatória sem correspondência: {rule.describe()}")
        return report

    def _dry_run(self, rules: Iterable[Rule]) -> Report:
        """Simula numa cópia do pacote, sem tocar no original."""
        return ReplacementEngine(self.package.clone()).apply(rules)


# ---------------------------------------------------------------------------
# Regras a partir de dicionários (JSON)
# ---------------------------------------------------------------------------
def rule_from_dict(spec: dict[str, Any]) -> Rule:
    spec = dict(spec)
    kind = spec.pop("type")
    common = {k: spec.pop(k) for k in ("label", "required", "strict") if k in spec}
    if "scope" in spec:  # 'scope' nas regras JSON = tipo de parte ou nome da parte
        value = spec.pop("scope")
        if kind in ("word", "text", "regex"):
            common["scope"] = value
        else:
            spec["part"] = value
    if kind not in ("cell", "row", "column"):
        common.pop("strict", None)
    if kind in ("word", "text", "regex"):
        cls = {"word": WordRule, "text": TextRule, "regex": RegexRule}[kind]
        return cls(spec.pop("find"), spec.pop("replace"), **spec, **common)
    if kind == "paragraph":
        return ParagraphRule(spec.pop("replace"), **spec, **common)
    if kind == "cell":
        return CellRule(spec.pop("replace"), **spec, **common)
    if kind == "row":
        return RowRule(spec.pop("values"), **spec, **common)
    if kind == "column":
        return ColumnRule(spec.pop("values"), **spec, **common)
    raise ValueError(f"Tipo de regra desconhecido: {kind!r}")
