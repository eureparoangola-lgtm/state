"""Interface web (Flask) — substitui index.php / download.php. Sem LibreOffice."""
from __future__ import annotations

import os
import re
import secrets
import tempfile
import time
from pathlib import Path

from flask import Flask, abort, jsonify, redirect, render_template_string, request, send_file, session, url_for

from docauto import Document
from docauto.statements.catalog import DEFAULT_FORM, CatalogError, load_catalog
from docauto.statements.data import StatementDataError
from docauto.statements.filler import StatementBuilder, TemplateError
from docauto.parser import DocxError

BASE = Path(__file__).resolve().parent
CATALOG = BASE / "Templates" / "catalog.json"
OUTPUT = Path(tempfile.gettempdir()) / "docauto-output"
TTL = 3600
FIELDS = {"template": 40, "clientName": 120, "clientAddr1": 120, "clientAddr2": 120, "branch": 100, "acctType": 100,
          "currency": 8, "acctNo": 40, "nba": 40, "iban": 50, "from": 10, "to": 10, "opening": 30, "closing": 30}

app = Flask(__name__)
app.secret_key = os.environ.get("DOCAUTO_SECRET") or secrets.token_hex(32)
app.config.update(SESSION_COOKIE_HTTPONLY=True, SESSION_COOKIE_SAMESITE="Strict")

PAGE = """<!doctype html><html lang="pt"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>Gerador de extratos de demonstração</title><style>
:root{font-family:system-ui,sans-serif;color:#20242a;background:#f3f5f8}body{margin:0;padding:24px}main{max-width:980px;margin:0 auto}
.panel{background:#fff;border:1px solid #dfe3e8;border-radius:12px;padding:24px;margin:0 0 16px}
.notice{border-left:4px solid #b42318;background:#fff2f0;padding:12px 14px;border-radius:4px}
.grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px}.full{grid-column:1/-1}
label{display:block;font-weight:650;font-size:13px;margin:0 0 5px}input,select{width:100%;border:1px solid #b9c1cb;border-radius:6px;padding:10px;font:inherit}
button,.dl{display:inline-block;border:0;border-radius:6px;background:#165dba;color:#fff;padding:11px 16px;font-weight:650;text-decoration:none;cursor:pointer;margin-top:16px}
.err{border:1px solid #e4a5a1;background:#fff0ef;padding:10px 14px;border-radius:6px}@media(max-width:640px){.grid{grid-template-columns:1fr}}
</style></head><body><main>
<section class="panel"><h1>Gerador de extratos de demonstração</h1>
<p>Preenche uma <b>cópia</b> do modelo DOCX escolhido, em Python (sem LibreOffice), preservando fonte e estilo. O modelo original nunca é alterado.</p>
<div class="notice"><strong>Uso exclusivamente demonstrativo.</strong> Todos os ficheiros levam, em todas as páginas, a marca “AMOSTRA / DEMONSTRAÇÃO — DADOS FICTÍCIOS — NÃO VÁLIDO COMO COMPROVATIVO”.</div></section>
{% for e in errors %}<section class="panel err">{{ e }}</section>{% endfor %}
{% if done %}<section class="panel"><h2>Ficheiro pronto — {{ done.name }}</h2>
{% for w in done.warnings %}<p class="notice">{{ w }}</p>{% endfor %}
<a class="dl" href="{{ url_for('download', token=done.token) }}">Descarregar DOCX</a></section>{% endif %}
<form class="panel" method="post"><input type="hidden" name="csrf" value="{{ csrf }}"><div class="grid">
<div class="full"><label>Modelo bancário</label><select name="template">{% for t in templates.values() %}
<option value="{{ t.id }}" {{ 'selected' if f.template==t.id }} {{ 'disabled' if not t.available }}>{{ t.name }} — {{ (t.info.rows ~ ' movimentos') if t.available else 'indisponível: ' ~ t.info.error }}</option>{% endfor %}</select></div>
{% for k,l in [('clientName','Nome do cliente'),('branch','Balcão / agência'),('clientAddr1','Morada — linha 1'),('clientAddr2','Morada — linha 2'),('acctType','Tipo de conta'),('acctNo','Número da conta'),('currency','Moeda'),('nba','NBA / NIB')] %}
<div><label>{{ l }}</label><input name="{{ k }}" value="{{ f[k] }}" maxlength="{{ L[k] }}"></div>{% endfor %}
<div class="full"><label>IBAN</label><input name="iban" value="{{ f.iban }}"></div>
<div><label>Data inicial</label><input type="date" name="from" value="{{ f['from'] }}" required></div>
<div><label>Data final</label><input type="date" name="to" value="{{ f.to }}" required></div>
<div><label>Saldo inicial</label><input type="number" step="0.01" min="0.01" name="opening" value="{{ f.opening }}" required></div>
<div><label>Saldo final</label><input type="number" step="0.01" min="0.01" name="closing" value="{{ f.closing }}" required></div>
</div><p style="font-size:12px;color:#58616d">Período de 3 a 6 meses. O número de movimentos é o do modelo escolhido.</p>
<button type="submit">Gerar DOCX de demonstração</button></form></main></body></html>"""


def _cleanup() -> None:
    OUTPUT.mkdir(parents=True, exist_ok=True)
    for p in OUTPUT.glob("*.docx"):
        if p.stat().st_mtime < time.time() - TTL:
            p.unlink(missing_ok=True)


@app.route("/", methods=["GET", "POST"])
def index():
    errors: list[str] = []
    try:
        templates = load_catalog(CATALOG)
    except CatalogError as exc:
        templates, errors = {}, [str(exc)]
    session.setdefault("csrf", secrets.token_hex(32))
    f = {**DEFAULT_FORM(), **(session.get("form") or {})}
    done = None
    if request.method == "POST":
        if not secrets.compare_digest(session["csrf"], request.form.get("csrf", "")):
            errors.append("O formulário expirou. Atualize a página e tente novamente.")
        else:
            f = {k: request.form.get(k, f.get(k, "")).strip() for k in FIELDS}
            if any(len(v) > FIELDS[k] or re.search(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", v) for k, v in f.items()):
                errors.append("Um ou mais campos de texto são inválidos ou demasiado longos.")
            elif f["template"] not in templates or not templates[f["template"]].available:
                errors.append("Selecione um modelo DOCX disponível.")
            elif not (f["clientName"] and f["acctNo"] and f["currency"]):
                errors.append("Preencha o nome do cliente, o número da conta e a moeda.")
            else:
                session["form"] = f
                _cleanup()
                token = secrets.token_hex(24)
                entry = templates[f["template"]]
                try:
                    res = StatementBuilder().build(entry.path, entry.id, f, OUTPUT / f"{token}.docx")
                    session["last"] = {"token": token, "name": entry.name, "warnings": res.warnings}
                    return redirect(url_for("index", generated=1), 303)
                except (StatementDataError, TemplateError, DocxError) as exc:
                    errors.append(str(exc))
    if request.args.get("generated") == "1":
        done = session.get("last")
    return render_template_string(PAGE, errors=errors, templates=templates, f=f, L=FIELDS, csrf=session["csrf"], done=done)


@app.route("/download/<token>")
def download(token: str):
    if not re.fullmatch(r"[a-f0-9]{48}", token) or session.get("last", {}).get("token") != token:
        abort(404)
    path = OUTPUT / f"{token}.docx"
    if not path.is_file() or path.stat().st_mtime < time.time() - TTL:
        abort(404)
    return send_file(path, as_attachment=True, download_name="Extrato-DEMONSTRACAO.docx",
                     mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")


@app.route("/map/<template_id>")
def map_template(template_id: str):
    """Document Mapper via web: devolve o mapa JSON de um modelo do catálogo."""
    entry = load_catalog(CATALOG).get(template_id)
    if entry is None:
        abort(404)
    return jsonify(Document.open(entry.path).map().summary())


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", "8000")))
