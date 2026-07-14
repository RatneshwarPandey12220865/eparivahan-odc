# E-Parivahan ODC Vehicle Check

Automates the **Chhattisgarh ODC (Over Dimensional Cargo) checkpost** form on
[parivahan.gov.in](https://parivahan.gov.in) to look up vehicle details for one
or many vehicles, and exports the results to Excel.

For each vehicle it extracts:

| Field | Field |
|---|---|
| Vehicle No | Road Tax Validity |
| GVW (In Kg.) | Insurance Validity |
| Owner Type | Fitness Validity |
| Owner | PUCC Validity |
| Vehicle Class | Permit Validity |

> A field shows **`No Data`** when the portal has no value for it. Owner /
> chassis / mobile values are **masked by the government portal itself**
> (e.g. `R****H P M`) — that is the source data, not a bug.

The tool drives a **real Edge/Chromium browser** via Playwright, so it must run
on a machine **with a display** (your own Windows PC) — not a headless server.

---

## 1. Setup (one time)

You need **Python 3.13+**. The project uses [`uv`](https://docs.astral.sh/uv/),
but plain `pip` works too.

**With uv (recommended):**

```bash
uv sync                          # install dependencies into .venv
uv run playwright install chromium   # download the browser Playwright drives
```

**With pip:**

```bash
pip install -r requirements.txt
playwright install chromium
```

> First run only: `playwright install chromium` downloads the browser engine.
> The tool prefers Microsoft **Edge** if installed, and falls back to Chromium.

---

## 2. Run it

There are **three** ways to run — all share the same scraping engine
(`crawler.py`), so results are identical.

### A) Command line — `run.py`

Point it at an Excel/CSV whose **first column** holds the vehicle numbers:

```bash
uv run python run.py vehicles.xlsx
```

- `python run.py` (no arg) → looks for `vehicles.xlsx` in the folder
- `python run.py myfile.xlsx` → any file
- `python run.py myfile.xlsx B` → choose a column by name or 0-based index

**Outputs** (written next to the script):
- `e-parivahan_results.xlsx` — all vehicle details
- `e-parivahan_unprocessed.xlsx` — any vehicles that failed after retries

### B) Desktop app (file picker) — `Eparivahan4.py`

```bash
uv run python Eparivahan4.py
```

Click **Browse** → pick your `.xlsx` / `.xls` / `.csv` → **Process and Save**.
Results are written to your **Downloads** folder. The window stays responsive
while it works.

### C) Web UI (upload / download) — `streamlit_app.py`

```bash
uv run streamlit run streamlit_app.py
```

Opens a local web page: upload a file, pick the column, click **Run check**.
Results appear **live in a table as each vehicle is processed**, are saved to the
project folder, and can be downloaded as `.xlsx`.

Run on a different port:

```bash
uv run streamlit run streamlit_app.py --server.port 8080
```

---

## 3. What to expect while running

- A **browser window opens** and navigates the portal automatically — **don't
  close it** until the run finishes.
- The government portal is flaky: startup navigation auto-retries, and each
  vehicle retries up to 3 times.
- **Incorrect / unknown vehicle numbers** are detected quickly (the portal's
  "No Data Found" popup) and recorded as `No Data` rows — they don't stall the run.
- Large lists are processed in batches.

---

## Project layout

| File | Purpose |
|---|---|
| `crawler.py` | Core Playwright automation — navigation, extraction, popup handling. Shared by all frontends. |
| `run.py` | Command-line Excel-in / Excel-out runner. |
| `Eparivahan4.py` | Tkinter desktop app with a Browse file picker. |
| `streamlit_app.py` | Streamlit web UI with live results. |
| `requirements.txt` / `pyproject.toml` / `uv.lock` | Dependencies. |

---

## Troubleshooting

| Symptom | Fix |
|---|---|
| `playwright` browser errors | Run `playwright install chromium` once. |
| "Could not reach the ODC form" | The portal was unreachable/flaky — just run again. |
| Nothing happens / no browser | You're likely on a headless server. Run it on a machine with a display. |
| All fields `No Data` for a known-good vehicle | The portal may have changed its form; the selectors in `crawler.py` may need updating. |

---

## Notes

- This is intended for **local, authorised use**. It only reads publicly
  available checkpost data and does not submit anything.
- Scraped result spreadsheets are **git-ignored** and never committed.
