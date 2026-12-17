"""Linha de comandos:  python -m docauto <comando> ..."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import (Document, DocxError, RuleTargetError, audit_formatting, make_working_copy, rule_from_dict)


def _cmd_map(a) -> int:
    doc = Document.open(a.docx)
    m = doc.map()
    if a.json:
        print(f"Mapa guardado em {m.save_json(a.json)}")
    if a.find:
        for h in m.find(a.find):
            print(f"{h['part']}  p{h['index']}  {h['location']}  {h['text'][:100]!r}")
    elif not a.json:
        print(m.to_text(only_text=not a.all))
    return 0


def _cmd_replace(a) -> int:
    doc = Document.open(a.docx)
    rules = []
    if a.rules:
        data = json.loads(Path(a.rules).read_text(encoding="utf-8"))
        rules += [rule_from_dict(r) for r in (data["rules"] if isinstance(data, dict) else data)]
    for kind, pairs in (("word", a.word), ("text", a.text), ("regex", a.regex)):
        for find, repl in pairs or []:
            rules.append(rule_from_dict({"type": kind, "find": find, "replace": repl, "scope": a.scope}))
    if not rules:
        print("Nada a fazer: indique --rules, --word, --text ou --regex", file=sys.stderr)
        return 2
    report = doc.apply(rules, dry_run=a.dry_run)
    for c in report.changes[:50]:
        print(f"  {c.part.split('/')[-1]:<14} {c.where:<40} {c.before[:30]!r} → {c.after[:30]!r}")
    print(report.summary())
    if a.dry_run:
        return 0
    out = doc.save(a.output, overwrite=a.overwrite)
    print(f"Guardado: {out}")
    audit = audit_formatting(a.docx, out)
    print("Formatação preservada ✔" if audit.ok else f"Atenção: {len(audit.new_fonts)} formatos novos, "
          f"{len(audit.changed_paragraph_props)} parágrafos com pPr alterado")
    return 0


def _cmd_audit(a) -> int:
    r = audit_formatting(a.original, a.result)
    print("OK" if r.ok else "DIFERENÇAS", "| partes alteradas:", ", ".join(r.changed_parts) or "-")
    return 0 if r.ok else 1


def _cmd_copy(a) -> int:
    print(make_working_copy(a.template, a.workdir))
    return 0


def _cmd_statement(a) -> int:
    from .statements.filler import StatementBuilder
    from .statements.catalog import load_catalog

    entry = load_catalog(a.catalog)[a.template]
    form = json.loads(Path(a.form).read_text(encoding="utf-8")) if a.form else {}
    form.setdefault("template", a.template)
    from .statements.catalog import DEFAULT_FORM
    full = {**DEFAULT_FORM(), **form}
    res = StatementBuilder().build(entry.path, entry.id, full, a.output)
    print(f"Extrato de demonstração gerado: {res.path} ({len(res.statement.rows)} movimentos)")
    for w_ in res.warnings:
        print(f"Aviso: {w_}")
    return 0


def main(argv=None) -> int:
    p = argparse.ArgumentParser(prog="docauto", description="Automação documental DOCX (Python/lxml)")
    sub = p.add_subparsers(dest="cmd", required=True)

    s = sub.add_parser("map", help="mapeia parágrafos, tabelas, cabeçalhos e rodapés")
    s.add_argument("docx"); s.add_argument("--json"); s.add_argument("--find"); s.add_argument("--all", action="store_true")
    s.set_defaults(fn=_cmd_map)

    s = sub.add_parser("replace", help="substituições (palavra/expressão/regex/regras JSON)")
    s.add_argument("docx"); s.add_argument("-o", "--output", required=True)
    s.add_argument("--rules"); s.add_argument("--word", nargs=2, action="append", metavar=("FIND", "REPL"))
    s.add_argument("--text", nargs=2, action="append", metavar=("FIND", "REPL"))
    s.add_argument("--regex", nargs=2, action="append", metavar=("PATTERN", "REPL"))
    s.add_argument("--scope", default="all", help="body|header|footer|all (por omissão all)")
    s.add_argument("--dry-run", action="store_true"); s.add_argument("--overwrite", action="store_true")
    s.set_defaults(fn=_cmd_replace)

    s = sub.add_parser("audit", help="verifica se a formatação foi preservada")
    s.add_argument("original"); s.add_argument("result"); s.set_defaults(fn=_cmd_audit)

    s = sub.add_parser("copy", help="copia um modelo para a pasta de trabalho")
    s.add_argument("template"); s.add_argument("--workdir", default="work"); s.set_defaults(fn=_cmd_copy)

    s = sub.add_parser("statement", help="gera um extrato de DEMONSTRAÇÃO a partir do catálogo")
    s.add_argument("template"); s.add_argument("-o", "--output", required=True)
    s.add_argument("--form", help="JSON com os campos do formulário")
    s.add_argument("--catalog", default="Templates/catalog.json"); s.set_defaults(fn=_cmd_statement)

    a = p.parse_args(argv)
    try:
        return a.fn(a)
    except (DocxError, RuleTargetError, KeyError, FileNotFoundError) as exc:
        print(f"Erro: {exc}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
