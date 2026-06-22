"""Consolidação: lê entradas, processa e escreve o relatório Excel.

Espelha o Office Script ``consolidate.ts`` (lado Excel) e a ação de
``Append row`` + ``Create file`` do fluxo Power Automate.
"""

from __future__ import annotations

from collections import defaultdict
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

from expense_flow.generator import INPUT_HEADERS, INPUT_SHEET
from expense_flow.validation import ProcessedExpense, process_entries

CONSOLIDATED_SHEET = "Consolidado"
VIOLATIONS_SHEET = "Violacoes"
SUMMARY_SHEET = "Resumo"

_VIOLATION_FILL = PatternFill(
    start_color="FFF8CBAD", end_color="FFF8CBAD", fill_type="solid"
)
_HEADER_FILL = PatternFill(
    start_color="FF1F4E78", end_color="FF1F4E78", fill_type="solid"
)
_HEADER_FONT = Font(color="FFFFFFFF", bold=True)


def read_input(path: str | Path) -> list[dict[str, Any]]:
    """Lê a tabela de despesas do workbook de entrada."""
    wb = load_workbook(path, data_only=True)
    ws = wb[INPUT_SHEET] if INPUT_SHEET in wb.sheetnames else wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    entries: list[dict[str, Any]] = []
    for raw in rows[1:]:
        if all(cell is None for cell in raw):
            continue
        record = dict(zip(header, raw, strict=False))
        entries.append({key: record.get(key) for key in INPUT_HEADERS})
    return entries


def build_summary(processed: list[ProcessedExpense]) -> dict[str, Any]:
    """Calcula o resumo agregado (espelha o Compose final do fluxo)."""
    total = len(processed)
    approved = sum(1 for p in processed if p.status == "Aprovado")
    violations = sum(1 for p in processed if p.status == "Violação")
    invalid = sum(1 for p in processed if p.status == "Inválido")
    total_approved_amount = sum(p.amount for p in processed if p.status == "Aprovado")

    by_category: dict[str, float] = defaultdict(float)
    for p in processed:
        if p.status == "Aprovado":
            by_category[p.category] += p.amount

    return {
        "total": total,
        "approved": approved,
        "violations": violations,
        "invalid": invalid,
        "total_approved_amount": round(total_approved_amount, 2),
        "by_category": {k: round(v, 2) for k, v in sorted(by_category.items())},
    }


def _style_header(ws) -> None:
    for cell in ws[1]:
        cell.fill = _HEADER_FILL
        cell.font = _HEADER_FONT


def _autofit(ws) -> None:
    for column_cells in ws.columns:
        length = max(
            (len(str(c.value)) if c.value is not None else 0) for c in column_cells
        )
        width = min(max(length + 2, 12), 48)
        ws.column_dimensions[column_cells[0].column_letter].width = width


def write_report(processed: list[ProcessedExpense], path: str | Path) -> Path:
    """Escreve o relatório consolidado com 3 abas: Consolidado, Violacoes, Resumo."""
    out_path = Path(path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    consolidated_df = pd.DataFrame([p.as_row() for p in processed])
    violations_df = pd.DataFrame([p.as_row() for p in processed if p.violation])
    summary = build_summary(processed)

    summary_rows = [
        ("Total de lançamentos", summary["total"]),
        ("Aprovados", summary["approved"]),
        ("Violações de política", summary["violations"]),
        ("Lançamentos inválidos", summary["invalid"]),
        ("Total aprovado (R$)", summary["total_approved_amount"]),
    ]
    summary_rows += [
        (f"Aprovado em {cat} (R$)", val) for cat, val in summary["by_category"].items()
    ]
    summary_df = pd.DataFrame(summary_rows, columns=["Indicador", "Valor"])

    with pd.ExcelWriter(out_path, engine="xlsxwriter") as writer:
        consolidated_df.to_excel(writer, sheet_name=CONSOLIDATED_SHEET, index=False)
        if violations_df.empty:
            violations_df = pd.DataFrame(columns=consolidated_df.columns)
        violations_df.to_excel(writer, sheet_name=VIOLATIONS_SHEET, index=False)
        summary_df.to_excel(writer, sheet_name=SUMMARY_SHEET, index=False)

    # Reabre com openpyxl para aplicar estilos e destacar violações.
    wb = load_workbook(out_path)
    for sheet_name in (CONSOLIDATED_SHEET, VIOLATIONS_SHEET, SUMMARY_SHEET):
        ws = wb[sheet_name]
        if ws.max_row >= 1:
            _style_header(ws)
            _autofit(ws)

    # Destaca linhas em violação na aba consolidada.
    ws_cons = wb[CONSOLIDATED_SHEET]
    headers = [c.value for c in ws_cons[1]]
    if "Violação" in headers:
        viol_idx = headers.index("Violação") + 1
        for row in ws_cons.iter_rows(min_row=2):
            cell = ws_cons.cell(row=row[0].row, column=viol_idx)
            if cell.value == "Sim":
                for c in row:
                    c.fill = _VIOLATION_FILL

    wb.save(out_path)
    return out_path


def run(input_path: str | Path, output_path: str | Path) -> dict[str, Any]:
    """Pipeline completo: lê -> processa -> escreve relatório. Retorna o resumo."""
    entries = read_input(input_path)
    processed = process_entries(entries)
    write_report(processed, output_path)
    return build_summary(processed)
