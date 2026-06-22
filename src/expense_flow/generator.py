"""Gerador de dados sintéticos.

Cria um workbook de entrada com ~15 despesas, algumas violando a política,
sem nenhuma rede ou dado proprietário. Determinístico (seed fixa) para que
os testes sejam reproduzíveis.
"""

from __future__ import annotations

import random
from datetime import date
from pathlib import Path

from openpyxl import Workbook

INPUT_SHEET = "Despesas"
INPUT_HEADERS = ["employee", "date", "vendor", "amount"]

# Cenários fixos: garantem cobertura de aprovados, violações de limite e
# linhas inválidas (campo faltando / valor não numérico).
_FIXED_ROWS: list[list[object]] = [
    ["Ana Souza", "2026-06-02", "Uber Trip Sao Paulo", 38.90],
    ["Bruno Lima", "2026-06-03", "iFood Pedido 8821", 47.50],
    ["Ana Souza", "2026-06-04", "Hotel Ibis Centro", 420.00],
    ["Carla Dias", "2026-06-05", "Microsoft 365 Business", 56.00],
    ["Diego Alves", "2026-06-06", "Restaurante Sabor & Cia", 210.00],  # viola Alim.
    ["Bruno Lima", "2026-06-07", "KaBuM Eletronicos", 289.90],
    ["Carla Dias", "2026-06-08", "Uber Trip Aeroporto", 245.00],  # viola Transp.
    ["Diego Alves", "2026-06-09", "GitHub Copilot", 95.00],
    ["Ana Souza", "2026-06-10", "Padaria Pao Quente", 18.00],
    ["Elaine Castro", "2026-06-11", "Airbnb Reserva 4471", 980.00],  # viola Hosp.
    ["Bruno Lima", "2026-06-12", "Papelaria Central", 64.30],
    ["Carla Dias", "2026-06-13", "OpenAI API Credits", 1450.00],  # viola Software
    ["", "2026-06-14", "99 Taxi Corrida", 33.00],  # inválido: sem colaborador
    ["Diego Alves", "2026-06-15", "Estacionamento Shopping", "abc"],  # inválido
    ["Elaine Castro", "2026-06-16", "Google Workspace", 72.00],
]


def generate_input_workbook(path: str | Path, *, seed: int = 42) -> Path:
    """Gera o workbook de entrada e retorna o caminho gerado."""
    random.seed(seed)
    out_path = Path(path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = INPUT_SHEET
    ws.append(INPUT_HEADERS)
    for row in _FIXED_ROWS:
        ws.append(row)

    wb.save(out_path)
    return out_path


def build_entries() -> list[dict[str, object]]:
    """Retorna as entradas sintéticas como lista de dicionários (sem I/O)."""
    return [dict(zip(INPUT_HEADERS, row, strict=True)) for row in _FIXED_ROWS]


if __name__ == "__main__":
    default = Path(__file__).resolve().parents[2] / "output" / "input_expenses.xlsx"
    generated = generate_input_workbook(default)
    print(f"Workbook de entrada gerado em: {generated}")  # noqa: T201
    print(f"Linhas geradas: {len(_FIXED_ROWS)} (entrada de {date.today().year})")  # noqa: T201
