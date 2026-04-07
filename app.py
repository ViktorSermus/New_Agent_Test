"""
Веб-форма выгрузки графика НВФ в Excel.
Запуск из корня проекта: python app.py
Откройте в браузере: http://127.0.0.1:5000
"""
from __future__ import annotations

from io import BytesIO
from pathlib import Path

from flask import Flask, flash, redirect, render_template, request, send_file, url_for

from tools.nvf_export_core import DEFAULT_JSON, build_workbook, load_rows, parse_date

app = Flask(__name__)
app.secret_key = "nvf-export-change-me"


@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        date_from = request.form.get("date_from", "").strip()
        date_to = request.form.get("date_to", "").strip()
        json_path_raw = request.form.get("json_path", "").strip()

        if not date_from or not date_to:
            flash("Укажите дату «с» и дату «по».")
            return redirect(url_for("index"))

        try:
            d0 = parse_date(date_from)
            d1 = parse_date(date_to)
        except ValueError:
            flash("Неверный формат даты. Выберите дату в календаре.")
            return redirect(url_for("index"))

        if d1 < d0:
            flash("Дата «по» не может быть раньше даты «с».")
            return redirect(url_for("index"))

        path = Path(json_path_raw) if json_path_raw else DEFAULT_JSON
        if not path.is_file():
            flash(f"Файл данных не найден: {path}")
            return redirect(url_for("index"))

        try:
            rows = load_rows(path)
            wb = build_workbook(rows, d0, d1)
        except ValueError as e:
            flash(str(e))
            return redirect(url_for("index"))

        bio = BytesIO()
        wb.save(bio)
        bio.seek(0)
        fname = f"График_НВФ_{d0.isoformat()}_{d1.isoformat()}.xlsx"
        return send_file(
            bio,
            as_attachment=True,
            download_name=fname,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    return render_template("index.html", default_json=str(DEFAULT_JSON))


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=True)
