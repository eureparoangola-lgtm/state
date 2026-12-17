"""Geração de dados FICTÍCIOS para extratos de demonstração (valores em cêntimos)."""
from __future__ import annotations

import math
import random
import re
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from typing import Optional, Sequence

DEBITS = ["TPA MERCADO", "TPA FARMACIA", "TPA COMBUST", "LEVANTAMENTO", "SERVICO DEMO", "ENERGIA DEMO",
          "AGUA DEMO", "INTERNET", "TRANSPORTE", "TRF DEMO", "TELEFONE", "MATERIAL ESC", "RENDA DEMO",
          "DESPESA MED", "MERCEARIA"]
CREDITS = ["TRF REC DEMO", "DEPOSITO", "CRED SERVICO", "CREDITO DEMO", "REEMBOLSO", "TRF ENTRE",
           "CRED DIVERSO", "SALARIO"]


class StatementDataError(ValueError):
    pass


@dataclass
class Movement:
    date: date
    doc_no: str
    description: str
    debit: int
    credit: int
    balance: int = 0


@dataclass
class Statement:
    rows: list[Movement]
    opening: int
    closing: int
    start: date
    end: date


def parse_amount(value: str) -> Optional[int]:
    value = value.replace(" ", "").replace("\u00a0", "").strip()
    if not value:
        return None
    if re.search(r",\d{1,2}$", value):
        value = value.replace(".", "").replace(",", ".")
    else:
        value = value.replace(",", "")
    try:
        number = float(value)
    except ValueError:
        return None
    if number < 0 or number > 1e13:
        return None
    return int(round(number * 100))


def money(cents: int) -> str:
    """1234567 → '12.345,67' (formato angolano/português)."""
    sign = "-" if cents < 0 else ""
    cents = abs(cents)
    whole, frac = divmod(cents, 100)
    return f"{sign}{whole:,}".replace(",", ".") + f",{frac:02d}"


def parse_date(value: str) -> Optional[date]:
    try:
        d = datetime.strptime(value, "%Y-%m-%d").date()
    except ValueError:
        return None
    return d if d.isoformat() == value else None


class StatementGenerator:
    def __init__(self, rng: Optional[random.Random] = None):
        self.rng = rng or random.SystemRandom()

    # ------------------------------------------------------------------
    def generate(self, form: dict, row_count: int, max_amount_chars: Optional[int] = None) -> Statement:
        opening = parse_amount(str(form.get("opening", "")))
        closing = parse_amount(str(form.get("closing", "")))
        if opening is None or closing is None or opening <= 0 or closing <= 0:
            raise StatementDataError("Os saldos inicial e final devem ser valores positivos válidos.")
        if row_count < 2:
            raise StatementDataError("O modelo selecionado não tem espaço suficiente para os movimentos.")
        start, end = parse_date(str(form.get("from", ""))), parse_date(str(form.get("to", "")))
        if not start or not end or end <= start:
            raise StatementDataError("A data inicial deve ser anterior à data final.")
        days = (end - start).days
        if days < 84 or days > 190:
            raise StatementDataError("O período deve ter entre 3 e 6 meses.")
        base = max(opening, closing, 100_000_000)
        return self._free(start, end, opening, closing, row_count, days, base, max_amount_chars)

    # -- sem direções impostas (modelos em tabela) ------------------------
    def _free(self, start, end, opening, closing, row_count, days, base, cap=None) -> Statement:
        rng = self.rng
        rows: list[Movement] = []
        last_day = max(0, days - 2)
        for _ in range(row_count - 2):
            d = start + timedelta(days=rng.randint(0, last_day))
            is_credit = rng.randint(0, 100) < 48
            desc = rng.choice(CREDITS if is_credit else DEBITS)
            amount = self._amount_for(desc, base)
            if cap:  # o valor tem de caber na coluna do modelo
                amount = self._fit_width(amount, cap, not is_credit)
            rows.append(self._row(d, desc, is_credit, amount))
        rows.sort(key=lambda r: r.date)

        balance = opening
        for row in rows:
            if row.debit >= balance:
                row.description = rng.choice(CREDITS)
                row.credit, row.debit = row.debit, 0
            balance += row.credit - row.debit

        diff = closing - balance
        pre = end - timedelta(days=1)
        if diff == 0:
            amt = min(100_000, balance)
            rows += [self._row(pre, "DEBITO DE DEMONSTRACAO", False, amt),
                     self._row(end, "CREDITO DE DEMONSTRACAO", True, amt)]
        elif abs(diff) == 1:
            pos = diff > 0
            rows += [self._row(pre, "CREDITO DE AJUSTE DEMONSTRATIVO", pos, 2 if pos else 1),
                     self._row(end, "DEBITO DE AJUSTE DEMONSTRATIVO", not pos, 1 if pos else 2)]
        else:
            first = abs(diff) // 2
            second = abs(diff) - first
            is_credit = diff > 0
            desc = "CREDITO DE AJUSTE DEMONSTRATIVO" if is_credit else "DEBITO DE AJUSTE DEMONSTRATIVO"
            rows += [self._row(pre, desc, is_credit, first), self._row(end, desc, is_credit, second)]
        rows.sort(key=lambda r: r.date)
        balance = opening
        for row in rows:
            balance += row.credit - row.debit
            row.balance = balance
            if balance < 0:
                raise StatementDataError("Não foi possível gerar saldos coerentes para este modelo.")
        if len(rows) != row_count or balance != closing:
            raise StatementDataError("Não foi possível fechar os saldos do extrato gerado.")
        return Statement(rows, opening, closing, start, end)

    @staticmethod
    def _fit_width(amount: int, width: int, is_debit: bool) -> int:
        """Reduz o valor até caber em ``width`` caracteres (coluna de largura fixa do modelo)."""
        while amount > 100 and len(money(amount)) + (1 if is_debit else 0) > width:
            amount //= 10
        return amount

    def _row(self, d: date, description: str, is_credit: bool, amount: int) -> Movement:
        doc = "".join(str(self.rng.randint(0, 9)) for _ in range(7))
        return Movement(d, doc, description, 0 if is_credit else amount, amount if is_credit else 0)

    def _amount_for(self, description: str, base: int) -> int:
        u = description.upper()
        if "ATM" in u:
            lo, hi = 500_000, 15_000_000
        elif "TRANSPORTE" in u or "TELEMOVEL" in u:
            lo, hi = 20_000, 600_000
        elif any(k in u for k in ("ENERGIA", "AGUA", "INTERNET")):
            lo, hi = 400_000, 6_000_000
        elif any(k in u for k in ("SUPERMERCADO", "MERCADO", "MERCEARIA", "FARMACIA")):
            lo, hi = 150_000, 4_500_000
        else:
            lo, hi = 100_000, 25_000_000
        scale = max(1.0, min(4.0, math.sqrt((base / 100) / 1_000_000)))
        return self.rng.randint(lo, max(lo, int(round(hi * scale))))
