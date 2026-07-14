"""
Desktop GUI for the E-Parivahan ODC vehicle check.

Pick an input file with the Browse button (Excel .xlsx/.xls or .csv, first
column = vehicle numbers), click "Process and Save", and the results are
written to your Downloads folder.

The actual scraping lives in crawler.py (shared with run.py and the Streamlit
app). It runs on a background thread so the window stays responsive, and opens
a real Edge/Chromium browser — don't close that browser while it works.
"""

import os
import queue
import threading
import tkinter as tk
from tkinter import filedialog, messagebox

import pandas as pd

from crawler import RESULT_COLUMNS, run_crawler_sync


# ─────────────────────────── file loading ────────────────────────
def open_file_dialog(entry: tk.Entry) -> None:
    path = filedialog.askopenfilename(
        title="Select vehicle list",
        filetypes=[
            ("Spreadsheets", "*.xlsx *.xls *.csv"),
            ("Excel files", "*.xlsx *.xls"),
            ("CSV files", "*.csv"),
            ("All files", "*.*"),
        ],
    )
    if path:
        entry.delete(0, tk.END)
        entry.insert(0, path)


def load_vehicle_list(path: str) -> list[str]:
    """Read the first column, clean, upper-case and de-duplicate."""
    if path.lower().endswith(".csv"):
        df = pd.read_csv(path)
    else:
        df = pd.read_excel(path)
    if df.empty:
        return []

    seen: set[str] = set()
    cleaned: list[str] = []
    for raw in df[df.columns[0]].astype(str):
        v = raw.strip().upper()
        if not v or v.lower() == "nan" or v in seen:
            continue
        seen.add(v)
        cleaned.append(v)
    return cleaned


# ─────────────────────────── run (threaded) ──────────────────────
def process_and_save(
    entry: tk.Entry,
    status_var: tk.StringVar,
    process_btn: tk.Button,
) -> None:

    input_path = entry.get().strip()

    if not input_path or not os.path.exists(input_path):
        messagebox.showerror("Error", "Please select a valid input file.")
        return

    try:
        vehicle_list = load_vehicle_list(input_path)
    except Exception as exc:
        messagebox.showerror("Error", f"Could not read the file:\n{exc}")
        return

    if not vehicle_list:
        messagebox.showwarning("Warning", "No vehicle numbers found in the file.")
        return

    process_btn.config(state="disabled")
    status_var.set(f"Starting — {len(vehicle_list)} vehicles to process…")

    # The crawler pushes progress strings onto this queue from the worker
    # thread; the Tk main loop drains it (Tkinter is not thread-safe).
    msg_q: "queue.Queue[tuple[str, object]]" = queue.Queue()

    def worker() -> None:
        try:
            processed, unprocessed = run_crawler_sync(
                vehicle_list,
                progress_cb=lambda m: msg_q.put(("status", m)),
                log=lambda m: None,
            )
            msg_q.put(("done", (processed, unprocessed)))
        except Exception as exc:  # surface crashes back to the UI
            msg_q.put(("error", str(exc)))

    def poll_queue() -> None:
        try:
            while True:
                kind, payload = msg_q.get_nowait()
                if kind == "status":
                    status_var.set(str(payload))
                elif kind == "error":
                    process_btn.config(state="normal")
                    status_var.set("Failed.")
                    messagebox.showerror("Run failed", str(payload))
                    return
                elif kind == "done":
                    finish(*payload)
                    return
        except queue.Empty:
            pass
        root.after(100, poll_queue)

    def finish(processed: list, unprocessed: list) -> None:
        downloads = os.path.join(os.path.expanduser("~"), "Downloads")
        saved_files = []

        if processed:
            out_path = os.path.join(downloads, "e-parivahan_results.xlsx")
            pd.DataFrame(processed, columns=RESULT_COLUMNS).to_excel(out_path, index=False)
            saved_files.append(f"Results  →  {out_path}")

        if unprocessed:
            err_path = os.path.join(downloads, "e-parivahan_unprocessed.xlsx")
            pd.DataFrame(unprocessed, columns=["Vehicle No"]).to_excel(err_path, index=False)
            saved_files.append(f"Unprocessed  →  {err_path}")

        process_btn.config(state="normal")
        status_var.set(
            f"Done — Processed: {len(processed)}  |  Unprocessed: {len(unprocessed)}"
        )
        messagebox.showinfo(
            "Complete",
            f"Processed   : {len(processed)}\n"
            f"Unprocessed : {len(unprocessed)}\n\n" + "\n".join(saved_files),
        )

    threading.Thread(target=worker, daemon=True).start()
    root.after(100, poll_queue)


# ─────────────────────────── GUI ─────────────────────────────────
root = tk.Tk()
root.resizable(False, False)
root.title("E-Parivahan — ODC Vehicle Check")
root.geometry("500x360")

tk.Label(
    root,
    text="ODC Vehicle Class Check Automation",
    bg="dark blue",
    fg="white",
    font=("Helvetica", 14, "bold"),
    width=500,
    height=3,
).pack(fill="x", pady=(0, 20))

tk.Label(
    root,
    text="Select input file  (column 1 = Vehicle Numbers):",
    font=("Helvetica", 10),
).place(x=12, y=110)

entry_file = tk.Entry(root, width=56)
entry_file.place(x=10, y=138)

tk.Button(
    root,
    text="Browse",
    command=lambda: open_file_dialog(entry_file),
    bg="light grey",
    width=8,
).place(x=408, y=134)

status_var = tk.StringVar(value="Idle — select a file and click Process.")
tk.Label(
    root,
    textvariable=status_var,
    fg="dark blue",
    wraplength=460,
    font=("Helvetica", 9),
    justify="left",
).place(x=12, y=210)

tk.Label(
    root,
    text="Results will be saved to your Downloads folder.",
    fg="grey",
    font=("Helvetica", 8),
).place(x=12, y=240)

process_btn = tk.Button(
    root,
    text="Process and Save",
    bg="dark blue",
    fg="white",
    font=("Helvetica", 11, "bold"),
    width=22,
    height=2,
    cursor="hand2",
)
process_btn.config(
    command=lambda: process_and_save(entry_file, status_var, process_btn)
)
process_btn.place(x=150, y=285)

root.mainloop()
