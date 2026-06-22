"""Testes de consolidação e leitura de volta do relatório (openpyxl)."""

from __future__ import annotations

from pathlib import Path

from openpyxl import load_workbook

from expense_flow.consolidate import (
    CONSOLIDATED_SHEET,
    SUMMARY_SHEET,
    VIOLATIONS_SHEET,
    build_summary,
    run,
)
from expense_flow.generator import build_entries, generate_input_workbook
from expense_flow.validation import process_entries


def test_summary_counts_are_consistent() -> None:
    processed = process_entries(build_entries())
    summary = build_summary(processed)
    assert summary["total"] == len(processed)
    parts = summary["approved"] + summary["violations"] + summary["invalid"]
    assert parts == summary["total"]
    # O dataset sintético tem violações e inválidos garantidos.
    assert summary["violations"] >= 4
    assert summary["invalid"] >= 2


def test_report_has_three_sheets(tmp_path: Path) -> None:
    input_path = tmp_path / "input.xlsx"
    output_path = tmp_path / "consolidated.xlsx"
    generate_input_workbook(input_path)
    run(input_path, output_path)

    assert output_path.exists()
    wb = load_workbook(output_path)
    assert CONSOLIDATED_SHEET in wb.sheetnames
    assert VIOLATIONS_SHEET in wb.sheetnames
    assert SUMMARY_SHEET in wb.sheetnames


def test_consolidated_sheet_rowcount_matches_input(tmp_path: Path) -> None:
    input_path = tmp_path / "input.xlsx"
    output_path = tmp_path / "consolidated.xlsx"
    generate_input_workbook(input_path)
    run(input_path, output_path)

    wb = load_workbook(output_path)
    ws = wb[CONSOLIDATED_SHEET]
    data_rows = ws.max_row - 1  # menos o cabeçalho
    assert data_rows == len(build_entries())


def test_violations_sheet_only_contains_violations(tmp_path: Path) -> None:
    input_path = tmp_path / "input.xlsx"
    output_path = tmp_path / "consolidated.xlsx"
    generate_input_workbook(input_path)
    run(input_path, output_path)

    wb = load_workbook(output_path)
    ws = wb[VIOLATIONS_SHEET]
    headers = [c.value for c in ws[1]]
    viol_idx = headers.index("Violação")
    for row in ws.iter_rows(min_row=2, values_only=True):
        assert row[viol_idx] == "Sim"
