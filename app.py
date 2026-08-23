"""Web UI for managing the roster and generating the weekly check-in workbook.

Run:  python app.py     ->  http://127.0.0.1:5000
"""

from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file
from io import BytesIO

from excel_generator import monday_of, suggested_filename, workbook_bytes

BASE_DIR = Path(__file__).resolve().parent
NAMES_FILE = BASE_DIR / "names.json"

app = Flask(__name__)


# --- roster storage (a plain JSON file next to the app) ----------------------
def load_names() -> list[str]:
    if not NAMES_FILE.exists():
        return []
    try:
        data = json.loads(NAMES_FILE.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError):
        return []
    return [str(n).strip() for n in data if str(n).strip()] if isinstance(data, list) else []


def save_names(names: list[str]) -> list[str]:
    cleaned: list[str] = []
    seen: set[str] = set()
    for name in names:
        name = str(name).strip()
        if name and name.lower() not in seen:
            seen.add(name.lower())
            cleaned.append(name)
    NAMES_FILE.write_text(json.dumps(cleaned, indent=2), encoding="utf-8")
    return cleaned


@app.get("/")
def index():
    return render_template("index.html")


@app.get("/api/names")
def get_names():
    return jsonify(names=load_names())


@app.post("/api/names")
def put_names():
    payload = request.get_json(silent=True) or {}
    return jsonify(names=save_names(payload.get("names", [])))


@app.post("/generate")
def generate():
    payload = request.get_json(silent=True) or {}

    names = payload.get("names") or load_names()
    if not names:
        return jsonify(error="Add at least one name before generating."), 400

    week_raw = payload.get("week_start")
    if not week_raw:
        return jsonify(error="Pick a week on the calendar."), 400
    try:
        week_start = monday_of(datetime.strptime(week_raw, "%Y-%m-%d").date())
    except ValueError:
        return jsonify(error="Bad week date; expected YYYY-MM-DD."), 400

    weekdays = payload.get("weekdays", [0, 1, 2, 3, 4])  # default: Mon-Fri
    try:
        weekdays = [int(d) for d in weekdays]
    except (TypeError, ValueError):
        return jsonify(error="Bad weekday selection."), 400
    if not any(0 <= d <= 6 for d in weekdays):
        return jsonify(error="Select at least one day of the week."), 400

    layout = "single_sheet" if payload.get("layout") == "single_sheet" else "per_day"
    try:
        blank_rows = max(0, min(20, int(payload.get("blank_rows", 3))))
    except (TypeError, ValueError):
        blank_rows = 3
    org = str(payload.get("org", ""))[:60]

    try:
        data = workbook_bytes(names, week_start, weekdays, layout, blank_rows, org)
    except ValueError as exc:
        return jsonify(error=str(exc)), 400

    return send_file(
        BytesIO(data),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=suggested_filename(week_start),
    )


if __name__ == "__main__":
    app.run(debug=True, port=5000)
