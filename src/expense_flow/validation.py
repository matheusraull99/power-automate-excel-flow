"""Validação e processamento de uma entrada de despesa.

Espelha o bloco ``Condition`` + ``Compose`` do fluxo Power Automate.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Any

from expense_flow.policy import REQUIRED_FIELDS, limit_for_category, normalize_vendor


@dataclass
class ProcessedExpense:
    """Resultado do processamento de uma linha de despesa."""

    employee: str
    raw_vendor: str
    vendor: str
    category: str
    amount: float
    date: str
    limit: float
    status: str  # "Aprovado", "Violação" ou "Inválido"
    violation: bool
    reasons: list[str] = field(default_factory=list)

    def as_row(self) -> dict[str, Any]:
        """Converte para um dicionário pronto para virar linha de planilha."""
        return {
            "Colaborador": self.employee,
            "Data": self.date,
            "Fornecedor": self.vendor,
            "Fornecedor (original)": self.raw_vendor,
            "Categoria": self.category,
            "Valor (R$)": round(self.amount, 2),
            "Limite (R$)": round(self.limit, 2),
            "Status": self.status,
            "Violação": "Sim" if self.violation else "Não",
            "Motivos": "; ".join(self.reasons),
        }


def _missing_fields(entry: dict[str, Any]) -> list[str]:
    missing: list[str] = []
    for fieldname in REQUIRED_FIELDS:
        value = entry.get(fieldname)
        if value is None or (isinstance(value, str) and not value.strip()):
            missing.append(fieldname)
    return missing


def _coerce_amount(value: Any) -> float | None:
    if value is None or value == "":
        return None
    try:
        return float(str(value).replace(",", "."))
    except (TypeError, ValueError):
        return None


def _coerce_date(value: Any) -> str | None:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    text = str(value).strip()
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y-%m-%dT%H:%M:%S"):
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            continue
    return None


def process_entry(entry: dict[str, Any]) -> ProcessedExpense:
    """Valida, normaliza e classifica uma entrada de despesa.

    Replica a lógica do fluxo:
    1. Campos obrigatórios presentes?
    2. Valor numérico e positivo?
    3. Normaliza fornecedor -> categoria.
    4. Valor <= limite da categoria?
    """
    reasons: list[str] = []

    raw_vendor = str(entry.get("vendor", "") or "")
    vendor, category = normalize_vendor(raw_vendor)
    limit = limit_for_category(category)

    missing = _missing_fields(entry)
    if missing:
        reasons.append(f"Campos obrigatórios ausentes: {', '.join(missing)}")

    amount = _coerce_amount(entry.get("amount"))
    if amount is None:
        reasons.append("Valor inválido ou não numérico")
    elif amount <= 0:
        reasons.append("Valor deve ser maior que zero")

    iso_date = _coerce_date(entry.get("date"))
    if entry.get("date") not in (None, "") and iso_date is None:
        reasons.append("Data em formato não reconhecido")

    employee = str(entry.get("employee", "") or "").strip()

    # Decisão de status (espelha a Condition do fluxo).
    if missing or amount is None or (amount is not None and amount <= 0):
        status = "Inválido"
        violation = True
    elif amount > limit:
        status = "Violação"
        violation = True
        reasons.append(
            f"Valor R$ {amount:.2f} excede o limite de R$ {limit:.2f} "
            f"para a categoria {category}"
        )
    else:
        status = "Aprovado"
        violation = False

    return ProcessedExpense(
        employee=employee,
        raw_vendor=raw_vendor.strip(),
        vendor=vendor,
        category=category,
        amount=amount if amount is not None else 0.0,
        date=iso_date or str(entry.get("date", "") or ""),
        limit=limit,
        status=status,
        violation=violation,
        reasons=reasons,
    )


def process_entries(entries: list[dict[str, Any]]) -> list[ProcessedExpense]:
    """Processa uma lista de entradas de despesa."""
    return [process_entry(entry) for entry in entries]
