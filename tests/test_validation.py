"""Testes das regras de validação e limite por categoria."""

from __future__ import annotations

from expense_flow.policy import CATEGORY_LIMITS
from expense_flow.validation import process_entry


def test_within_limit_is_approved() -> None:
    result = process_entry(
        {"employee": "Ana", "date": "2026-06-01", "vendor": "iFood", "amount": 100.0}
    )
    assert result.status == "Aprovado"
    assert result.violation is False
    assert result.category == "Alimentação"
    assert result.limit == CATEGORY_LIMITS["Alimentação"]


def test_over_limit_is_violation() -> None:
    result = process_entry(
        {"employee": "Ana", "date": "2026-06-01", "vendor": "iFood", "amount": 250.0}
    )
    assert result.status == "Violação"
    assert result.violation is True
    assert any("excede o limite" in r for r in result.reasons)


def test_exactly_at_limit_is_approved() -> None:
    # Limite é inclusivo: valor == limite deve ser aprovado.
    limit = CATEGORY_LIMITS["Transporte"]
    result = process_entry(
        {"employee": "Bruno", "date": "2026-06-01", "vendor": "Uber", "amount": limit}
    )
    assert result.status == "Aprovado"
    assert result.violation is False


def test_missing_required_field_is_invalid() -> None:
    result = process_entry(
        {"employee": "", "date": "2026-06-01", "vendor": "Uber", "amount": 30.0}
    )
    assert result.status == "Inválido"
    assert result.violation is True
    assert any("Campos obrigatórios" in r for r in result.reasons)


def test_non_numeric_amount_is_invalid() -> None:
    result = process_entry(
        {"employee": "Ana", "date": "2026-06-01", "vendor": "Uber", "amount": "abc"}
    )
    assert result.status == "Inválido"
    assert any("Valor inválido" in r for r in result.reasons)


def test_negative_amount_is_invalid() -> None:
    result = process_entry(
        {"employee": "Ana", "date": "2026-06-01", "vendor": "Uber", "amount": -5.0}
    )
    assert result.status == "Inválido"
    assert any("maior que zero" in r for r in result.reasons)


def test_comma_decimal_amount_is_parsed() -> None:
    result = process_entry(
        {"employee": "Ana", "date": "2026-06-01", "vendor": "iFood", "amount": "49,90"}
    )
    assert result.status == "Aprovado"
    assert abs(result.amount - 49.90) < 1e-9
