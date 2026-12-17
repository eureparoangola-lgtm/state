"""docauto — automação documental sobre DOCX, em Python puro (lxml), sem LibreOffice.

Pipeline:  DocxParser → DocumentMapper → ReplacementEngine → DocxExporter
"""
from __future__ import annotations

from pathlib import Path
from typing import Iterable, Optional

from .engine import (CellRule, ColumnRule, ParagraphRule, RegexRule, Replacement, ReplacementEngine,
                     Report, RowRule, Rule, RuleTargetError, Scope, TextRule, WordRule, rule_from_dict)
from .exporter import DocxExporter, ExportError, audit_formatting, make_working_copy
from .mapper import DocumentMap, DocumentMapper
from .parser import DocxError, DocxPackage, DocxParser

__all__ = [
    "Document", "DocxParser", "DocxPackage", "DocumentMapper", "DocumentMap", "ReplacementEngine",
    "DocxExporter", "Report", "Rule", "Scope", "WordRule", "TextRule", "RegexRule", "ParagraphRule",
    "CellRule", "RowRule", "ColumnRule", "rule_from_dict", "audit_formatting", "make_working_copy",
    "DocxError", "ExportError", "RuleTargetError",
]


class Document:
    """Fachada que junta as 4 etapas.

    >>> doc = Document.open("Templates/BFA.docx")          # 1. parser
    >>> print(doc.map().to_text())                          # 2. mapper
    >>> doc.replace_word("CLIENTE", "JOÃO SILVA")           # 3. engine
    >>> doc.save("work/BFA-joao.docx")                      # 4. exporter
    """

    def __init__(self, package: DocxPackage):
        self.package = package
        self.engine = ReplacementEngine(package)
        self.report = Report()

    @classmethod
    def open(cls, path: str | Path, *, work_copy_in: Optional[str | Path] = None) -> "Document":
        """Abre um DOCX. Com ``work_copy_in`` trabalha numa cópia desse ficheiro."""
        if work_copy_in is not None:
            path = make_working_copy(path, work_copy_in)
        return cls(DocxParser.open(path))

    # 2
    def map(self) -> DocumentMap:
        return DocumentMapper(self.package).build()

    # 3
    def apply(self, rules: Iterable[Rule], *, dry_run: bool = False) -> Report:
        rep = self.engine.apply(rules, dry_run=dry_run)
        if not dry_run:
            self.report.changes += rep.changes
            self.report.unmatched_rules += rep.unmatched_rules
        return rep

    def replace_word(self, find: str, replace: Replacement, **kw) -> Report:
        return self.apply([WordRule(find, replace, **kw)])

    def replace_text(self, find: str, replace: Replacement, **kw) -> Report:
        return self.apply([TextRule(find, replace, **kw)])

    def replace_regex(self, pattern: str, replace: Replacement, **kw) -> Report:
        return self.apply([RegexRule(pattern, replace, **kw)])

    def set_paragraph(self, replace: Replacement, **kw) -> Report:
        return self.apply([ParagraphRule(replace, **kw)])

    def set_cell(self, replace: Replacement, **kw) -> Report:
        return self.apply([CellRule(replace, **kw)])

    def set_row(self, values, **kw) -> Report:
        return self.apply([RowRule(values, **kw)])

    def set_column(self, values, **kw) -> Report:
        return self.apply([ColumnRule(values, **kw)])

    # 4
    def save(self, destination: str | Path, **kw) -> Path:
        return DocxExporter(self.package).export(destination, **kw)
