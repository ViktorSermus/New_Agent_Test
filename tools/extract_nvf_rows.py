"""Extract normalized rows from График НВФ xlsx for DB import."""
from __future__ import annotations

import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
XLSX = ROOT / "Examples" / "Копия График НВФ 17.03.xlsx"

# Первые строки листа: метаданные объекта; таблица начинается ниже (см. analyze_xlsx).
_HEADER_SCAN_MAX = 15
_DATA_START_ROW = 11


def read_sheet_metadata(ws) -> dict[str, str | None]:
    """Читает Объект и ID из верхних строк (метка в A, значение в B)."""
    object_name: str | None = None
    object_id: str | None = None

    for r in range(1, _HEADER_SCAN_MAX + 1):
        a = ws.cell(r, 1).value
        b = ws.cell(r, 2).value
        a_s = str(a).strip() if a is not None else ""
        b_s = str(b).strip() if b is not None else ""

        if a_s and re.search(r"объект", a_s, re.I):
            if b_s:
                object_name = b_s
            elif ":" in a_s:
                tail = a_s.split(":", 1)[1].strip()
                object_name = tail or None
        if re.match(r"^id\s*$", a_s, re.I) and b_s:
            object_id = b_s

    return {"object_name": object_name, "object_id": object_id}


def extract() -> list[dict]:
    from openpyxl import load_workbook

    wb = load_workbook(XLSX, data_only=True, read_only=False)
    ws = wb[wb.sheetnames[0]]
    meta = read_sheet_metadata(ws)
    rows_out: list[dict] = []

    current_section: int | None = None
    current_capture: int | None = None

    for r in range(_DATA_START_ROW, ws.max_row + 1):
        a = ws.cell(r, 1).value
        b = ws.cell(r, 2).value
        c = ws.cell(r, 3).value
        d = ws.cell(r, 4).value
        e = ws.cell(r, 5).value
        f = ws.cell(r, 6).value  # вид работ
        g = ws.cell(r, 7).value  # План/Факт

        if a is not None and str(a).strip() != "":
            try:
                current_section = int(float(a))
            except (TypeError, ValueError):
                pass
        if b is not None and str(b).strip() != "":
            try:
                current_capture = int(float(b))
            except (TypeError, ValueError):
                pass

        work = f
        if work is None or str(work).strip() == "":
            continue
        work_s = str(work).strip()
        # Skip label-only rows if any
        if work_s in ("План", "Факт"):
            continue

        rows_out.append(
            {
                "row": r,
                "object_name": meta["object_name"],
                "object_id": meta["object_id"],
                "section": current_section,
                "capture": current_capture,
                "item_name": work_s,
                "plan_fact_row": str(g).strip() if g is not None else None,
                "total_volume_m2": c,
                "done_m2": d,
                "remaining_m2": e,
            }
        )

    wb.close()
    return rows_out


def main() -> None:
    data = extract()
    out = ROOT / "tools" / "nvf_normalized_sample.json"
    out.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    print("rows:", len(data))
    print("wrote", out)


if __name__ == "__main__":
    main()
