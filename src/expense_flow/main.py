"""CLI do simulador: gera entrada sintética e produz o relatório consolidado.

Uso:
    python -m expense_flow.main
    python -m expense_flow.main --input caminho.xlsx --output-dir output
"""

from __future__ import annotations

import argparse
from datetime import datetime
from pathlib import Path

from loguru import logger

from expense_flow.consolidate import run
from expense_flow.generator import generate_input_workbook

PROJECT_ROOT = Path(__file__).resolve().parents[2]
DEFAULT_OUTPUT_DIR = PROJECT_ROOT / "output"


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        prog="expense_flow",
        description="Simulador local do fluxo Power Automate de despesas.",
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=None,
        help="Workbook de entrada. Se omitido, gera dados sintéticos.",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=DEFAULT_OUTPUT_DIR,
        help="Diretório de saída (padrão: ./output).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> Path:
    args = parse_args(argv)
    output_dir: Path = args.output_dir
    output_dir.mkdir(parents=True, exist_ok=True)

    input_path: Path = args.input
    if input_path is None:
        input_path = output_dir / "input_expenses.xlsx"
        logger.info("Nenhuma entrada; gerando dados sintéticos em {}", input_path)
        generate_input_workbook(input_path)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_path = output_dir / f"consolidated_{timestamp}.xlsx"

    logger.info("Processando despesas de {}", input_path)
    summary = run(input_path, output_path)

    logger.success("Relatório gerado em {}", output_path)
    logger.info(
        "Resumo: {} lançamentos | {} aprovados | {} violações | {} inválidos | "
        "total aprovado R$ {:.2f}",
        summary["total"],
        summary["approved"],
        summary["violations"],
        summary["invalid"],
        summary["total_approved_amount"],
    )
    return output_path


if __name__ == "__main__":
    main()
