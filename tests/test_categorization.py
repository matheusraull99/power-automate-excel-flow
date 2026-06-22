"""Testes de normalização de fornecedor e categorização."""

from __future__ import annotations

import pytest

from expense_flow.policy import DEFAULT_CATEGORY, normalize_vendor


@pytest.mark.parametrize(
    ("raw", "expected_vendor", "expected_category"),
    [
        ("Uber Trip Sao Paulo", "Uber", "Transporte"),
        ("iFood Pedido 8821", "iFood", "Alimentação"),
        ("Hotel Ibis Centro", "Hotel", "Hospedagem"),
        ("Microsoft 365 Business", "Microsoft", "Software"),
        ("KaBuM Eletronicos", "KaBuM", "Material de Escritório"),
        ("GITHUB Copilot", "GitHub", "Software"),
    ],
)
def test_known_vendors_are_normalized(
    raw: str, expected_vendor: str, expected_category: str
) -> None:
    vendor, category = normalize_vendor(raw)
    assert vendor == expected_vendor
    assert category == expected_category


def test_unknown_vendor_falls_back_to_default_category() -> None:
    vendor, category = normalize_vendor("Loja Aleatoria XPTO")
    assert category == DEFAULT_CATEGORY
    assert vendor == "Loja Aleatoria Xpto"


def test_empty_vendor_is_handled() -> None:
    vendor, category = normalize_vendor("")
    assert vendor == "Desconhecido"
    assert category == DEFAULT_CATEGORY
