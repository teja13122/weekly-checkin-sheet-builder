# Weekly Check-In Sheet Builder

Manage a roster of names on a web page, pick a week on a calendar, and generate a
formatted Excel workbook with the columns **NAMES · IN · OUT · TOTAL HOURS**.

`TOTAL HOURS` is a live Excel formula, so it fills in by itself the moment someone
types the IN and OUT times.

---

## 1. Requirements

- **Python 3.9 or newer** — check with:

  ```bash
  python --version
  ```

  If that prints an error, install Python from https://www.python.org/downloads/
  and tick *"Add python.exe to PATH"* during setup.

## 2. Install the dependencies (one time)

Open a terminal **in the `checkin-app` folder** and run:

```bash
pip install -r requirements.txt
```

That installs Flask (the web server) and openpyxl (writes the .xlsx file).

## 3. Start the web app

```bash
python app.py
```

You will see `Running on http://127.0.0.1:5000`. Open that address in your browser.

To stop the server, press **Ctrl + C** in the terminal.

> On Windows you can also start it from any folder with the full path:
> `python C:\Users\saite\Documents\Teja\DL-TX\checkin-app\app.py`

## 4. Use the page

| Step | What to do |
|---|---|
| **1. Roster** | Type a name and press Enter (or click **Add**). Names save automatically to `names.json`, so they are still there next time. Click **×** to remove one, **Clear all** to empty the list. |
| **2. Pick a week** | Hover a calendar row to highlight the whole Mon–Sun week, then click it. Use **‹ ›** to change month and **Today** to jump back to the current week. |
| **3. Days to include** | Toggle the Mon–Sun chips. Mon–Fri are selected by default. |
| **4. Layout** | *One sheet per day* (a tab per date) or *All days on one sheet* (days stacked on a single tab). |
| **5. Spare blank rows** | Extra empty rows under the names for walk-ins or guests. |
| **6. Team / company** | Optional; printed in the sheet header. |
| **7. Generate** | Click **Generate Excel Sheet** — the file downloads as `CheckIn_2026-08-24_to_2026-08-30.xlsx`. |

## 5. What the workbook looks like

Each day has a title row followed by the table:

| NAMES | IN | OUT | TOTAL HOURS |
|---|---|---|---|
| Alice Smith | 9:00 AM | 5:30 PM | 8.50 |
| Bob Jones | 8:15 AM | 12:00 PM | 3.75 |

- IN / OUT cells are pre-formatted as `h:mm AM/PM` and reject anything that is not a time.
- TOTAL HOURS uses `=IF(OR(B5="",C5=""),"",MOD(C5-B5,1)*24)` — blank until both times
  are entered, and `MOD` keeps overnight shifts (10:00 PM → 6:00 AM = 8.00) positive.
- The header row is frozen on screen and repeats on every printed page.

---

## Running it without the web page (command line)

`excel_generator.py` works on its own:

```bash
python excel_generator.py --week 2026-08-26 --names "Alice,Bob" --weekdays 0,1,2,3,4 --out week.xlsx
```

| Option | Meaning |
|---|---|
| `--week` | Any date **inside** the target week, `YYYY-MM-DD`. Defaults to today. |
| `--names` | Comma-separated names. |
| `--names-file` | A text file with one name per line (combined with `--names`). |
| `--weekdays` | Which days, `0`=Mon … `6`=Sun. Default `0,1,2,3,4`. |
| `--layout` | `per_day` (default) or `single_sheet`. |
| `--blank-rows` | Spare empty rows per day. Default `3`. |
| `--org` | Team/company name for the header. |
| `--out` | Output path. Defaults to `CheckIn_<start>_to_<end>.xlsx`. |

Full option list:

```bash
python excel_generator.py --help
```

---

## Files in this folder

| File | Purpose |
|---|---|
| `app.py` | Flask server — roster API + `/generate`, which streams the .xlsx to the browser |
| `excel_generator.py` | Builds the workbook with openpyxl; also the command-line tool |
| `templates/index.html` | The page — roster manager, calendar week picker, Generate button |
| `requirements.txt` | Python packages to install |
| `names.json` | Created on first save; your roster |

## Troubleshooting

| Problem | Fix |
|---|---|
| `ModuleNotFoundError: No module named 'flask'` | Run `pip install -r requirements.txt` again, using the same Python you start the app with. |
| `Address already in use` / port 5000 busy | Something else uses port 5000. Change the last line of `app.py` to `app.run(debug=True, port=5001)` and open http://127.0.0.1:5001. |
| "Could not save the roster" on the page | The server stopped — restart it with `python app.py`. |
| TOTAL HOURS shows `0.00` for an overnight shift | That is correct only if IN equals OUT; otherwise check that both cells contain real times (right-aligned), not text. |
