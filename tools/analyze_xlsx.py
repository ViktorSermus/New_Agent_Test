# One-off analysis script for Examples xlsx
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
XLSX = ROOT / "Examples" / "Копия График НВФ 17.03.xlsx"
OUT = ROOT / "tools" / "xlsx_analysis_output.txt"


def main():
    from openpyxl import load_workbook

    lines: list[str] = []

    def out(s: str = "") -> None:
        lines.append(s)

    if not XLSX.exists():
        out("FILE_NOT_FOUND: " + str(XLSX))
        OUT.write_text("\n".join(lines), encoding="utf-8")
        return

    wb = load_workbook(XLSX, data_only=True, read_only=False)
    out("FILE: " + str(XLSX))
    out("SHEETS: " + repr(wb.sheetnames))
    for name in wb.sheetnames:
        ws = wb[name]
        out("\n=== Sheet: " + repr(name) + " ===")
        out("dimensions: " + str(ws.max_row) + " x " + str(ws.max_column))
        merges = list(ws.merged_cells.ranges)
        out("merged_ranges count: " + str(len(merges)))

        max_r = min(ws.max_row, 50)
        max_c = min(ws.max_column, 31)
        for r in range(1, max_r + 1):
            row_vals = []
            for c in range(1, max_c + 1):
                v = ws.cell(r, c).value
                if v is None:
                    s = ""
                else:
                    s = str(v).replace("\n", " ").strip()
                    if len(s) > 70:
                        s = s[:67] + "..."
                row_vals.append(s)
            if any(row_vals):
                out(f"R{r:02d}\t" + "\t".join(row_vals))
    wb.close()

    OUT.write_text("\n".join(lines), encoding="utf-8")
    sys.stdout.buffer.write(("WROTE " + str(OUT) + "\n").encode("utf-8"))


if __name__ == "__main__":
    main()
