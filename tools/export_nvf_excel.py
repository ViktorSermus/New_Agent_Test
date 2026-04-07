"""
CLI: выгрузка графика НВФ в Excel из JSON.
"""
from __future__ import annotations

import argparse
from pathlib import Path

from nvf_export_core import (
    OUTPUT_DIR,
    build_workbook,
    DEFAULT_JSON,
    load_rows,
    parse_date,
)


def main() -> None:
    p = argparse.ArgumentParser(description="Выгрузка графика НВФ в Excel из JSON")
    p.add_argument(
        "--json",
        type=Path,
        default=DEFAULT_JSON,
        help="Путь к JSON (как из nvf_normalized_sample)",
    )
    p.add_argument(
        "--from",
        dest="date_from",
        required=True,
        metavar="DATE",
        help="Начало периода (YYYY-MM-DD)",
    )
    p.add_argument(
        "--to",
        dest="date_to",
        required=True,
        metavar="DATE",
        help="Конец периода (YYYY-MM-DD)",
    )
    p.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Куда сохранить .xlsx (по умолчанию tools/output/)",
    )
    args = p.parse_args()

    d0 = parse_date(args.date_from)
    d1 = parse_date(args.date_to)
    if d1 < d0:
        raise SystemExit("Дата «по» раньше даты «с»")

    rows = load_rows(args.json)
    wb = build_workbook(rows, d0, d1)

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    out = args.output
    if out is None:
        out = OUTPUT_DIR / f"График_НВФ_{d0.isoformat()}_{d1.isoformat()}.xlsx"

    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    print("Сохранено:", out)


if __name__ == "__main__":
    main()
