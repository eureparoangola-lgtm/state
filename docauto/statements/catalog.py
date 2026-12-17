"""Catálogo de modelos (Templates/catalog.json, versão 1)."""
from __future__ import annotations

import json
import re
from dataclasses import dataclass
from datetime import date, timedelta
from pathlib import Path
from typing import Optional

from .filler import StatementBuilder, TemplateInfo


@dataclass
class CatalogEntry:
    id: str
    name: str
    path: Path
    info: TemplateInfo

    @property
    def available(self) -> bool:
        return self.info.error is None


class CatalogError(RuntimeError):
    pass


def load_catalog(catalog_path: str | Path = "Templates/catalog.json") -> dict[str, CatalogEntry]:
    path = Path(catalog_path)
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        raise CatalogError(f"O catálogo {path} está em falta ou é inválido.") from exc
    if data.get("version") != 1 or not isinstance(data.get("templates"), list):
        raise CatalogError("O catálogo tem versão ou estrutura inválida.")
    out: dict[str, CatalogEntry] = {}
    for e in data["templates"]:
        tid, name, src = e.get("id"), e.get("name"), e.get("sourceDocx")
        if not (isinstance(tid, str) and re.fullmatch(r"[a-z0-9-]+", tid) and isinstance(name, str) and name.strip()
                and isinstance(src, str) and Path(src).name == src and re.fullmatch(r"[A-Za-z0-9_-]+\.docx", src, re.I)):
            continue
        p = path.parent / src
        info = StatementBuilder.inspect(p, tid) if p.is_file() else TemplateInfo(0, None, None, "O ficheiro DOCX não está disponível.")
        out[tid] = CatalogEntry(tid, name.strip(), p, info)
    return out


def DEFAULT_FORM() -> dict:
    today = date.today()
    return {
        "template": "atlantico", "clientName": "NOME DO CLIENTE (FICTÍCIO)",
        "clientAddr1": "MORADA DE EXEMPLO, BAIRRO EXEMPLO", "clientAddr2": "LUANDA, ANGOLA",
        "branch": "Agência Demo", "acctType": "DEPÓSITOS À ORDEM", "currency": "AKZ",
        "acctNo": "0000000000001", "nba": "000000000000000000000", "iban": "AO00 0000 0000 0000 0000 0000 0",
        "from": (today - timedelta(days=122)).isoformat(), "to": today.isoformat(),
        "opening": "500000.00", "closing": "1200000.00",
    }
