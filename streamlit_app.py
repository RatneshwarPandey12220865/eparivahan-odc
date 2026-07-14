"""
Streamlit frontend for the E-Parivahan ODC vehicle check.

Run with:
    streamlit run streamlit_app.py

Two input modes:
  1. A single vehicle number typed into a text box.
  2. An uploaded Excel (.xlsx/.xls) or CSV file whose first column (or a chosen
     column) holds the vehicle numbers.

The scrape itself opens a real (Edge/Chromium) browser via Playwright, so this
must run on a machine with a display and the Playwright browsers installed
(`playwright install chromium`).
"""

import io
import os

import pandas as pd
import streamlit as st

from crawler import RESULT_COLUMNS, run_crawler_sync


# ─────────────────────────── helpers ─────────────────────────────
def read_uploaded_file(uploaded_file) -> pd.DataFrame:
    """Read an uploaded CSV / Excel file into a DataFrame."""
    name = uploaded_file.name.lower()
    if name.endswith(".csv"):
        return pd.read_csv(uploaded_file)
    return pd.read_excel(uploaded_file)


def clean_vehicle_list(series: pd.Series) -> list[str]:
    """Normalise a column of vehicle numbers into a clean list of strings.

    Stringifies each element individually (str(raw)) so mixed-type columns
    (text + blank/numeric cells) don't leave NaN floats in the list. If a
    duplicate header made the selection a DataFrame, use its first column.
    """
    if isinstance(series, pd.DataFrame):
        series = series.iloc[:, 0]

    seen: set[str] = set()
    cleaned: list[str] = []
    for raw in series.tolist():
        v = str(raw).strip().upper()
        if not v or v == "NAN" or v in seen:
            continue
        seen.add(v)
        cleaned.append(v)
    return cleaned


def to_excel_bytes(df: pd.DataFrame) -> bytes:
    """Serialise a DataFrame to .xlsx bytes for download."""
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False)
    return buffer.getvalue()


# ─────────────────────────── page setup ──────────────────────────
st.set_page_config(
    page_title="E-Parivahan ODC Vehicle Check",
    page_icon="🚛",
    layout="centered",
)

st.title("🚛 E-Parivahan — ODC Vehicle Check")
st.caption(
    "Look up Chhattisgarh ODC checkpost details for one or many vehicles. "
    "A browser window will open while scraping — please don't close it."
)

with st.expander("ℹ️  Before you run", expanded=False):
    st.markdown(
        "- This opens a **real browser** (Edge/Chromium) to scrape "
        "`parivahan.gov.in`, so run it locally — not on a headless server.\n"
        "- First-time setup: `pip install -r requirements.txt` then "
        "`playwright install chromium`.\n"
        "- Large lists are processed in batches and may take a while."
    )

mode = st.radio(
    "Input mode",
    ["Single vehicle number", "Upload Excel / CSV file"],
    horizontal=True,
)

vehicle_list: list[str] = []

# ─────────────────────────── single vehicle ──────────────────────
if mode == "Single vehicle number":
    vehicle_no = st.text_input(
        "Vehicle number",
        placeholder="e.g. CG04AB1234",
    ).strip().upper()
    if vehicle_no:
        vehicle_list = [vehicle_no]

# ─────────────────────────── file upload ─────────────────────────
else:
    uploaded = st.file_uploader(
        "Upload a file with vehicle numbers",
        type=["xlsx", "xls", "csv"],
    )
    if uploaded is not None:
        try:
            df_in = read_uploaded_file(uploaded)
        except Exception as exc:
            st.error(f"Could not read the file: {exc}")
            df_in = None

        if df_in is not None:
            if df_in.empty:
                st.warning("The uploaded file is empty.")
            else:
                st.write("Preview:")
                st.dataframe(df_in.head(), width='stretch')

                column = st.selectbox(
                    "Which column holds the vehicle numbers?",
                    list(df_in.columns),
                    index=0,
                )
                vehicle_list = clean_vehicle_list(df_in[column])
                st.info(f"Found **{len(vehicle_list)}** unique vehicle number(s).")

# ─────────────────────────── run ─────────────────────────────────
run_disabled = len(vehicle_list) == 0
run_clicked = st.button(
    "▶  Run check",
    type="primary",
    disabled=run_disabled,
    width='stretch',
)

if run_clicked and vehicle_list:
    status_box = st.empty()
    progress_bar = st.progress(0)
    log_lines: list[str] = []
    log_box = st.expander("Detailed log", expanded=False)
    total = len(vehicle_list)

    # Live results table — updated after each vehicle is processed.
    st.subheader("Results")
    results_ph = st.empty()
    live_rows: list[dict] = []

    def progress_cb(msg: str) -> None:
        status_box.info(msg)
        # Advance the bar when we see a "Processing N/total" message.
        if msg.startswith("Processing"):
            try:
                done = int(msg.split()[1].split("/")[0])
                progress_bar.progress(min(done / total, 1.0))
            except (ValueError, IndexError):
                pass

    def result_cb(row: dict) -> None:
        live_rows.append(row)
        results_ph.dataframe(
            pd.DataFrame(live_rows, columns=RESULT_COLUMNS),
            width='stretch',
        )

    def log_cb(msg: str) -> None:
        log_lines.append(str(msg))

    with st.spinner("Working… a browser window should have opened."):
        try:
            processed, unprocessed = run_crawler_sync(
                vehicle_list,
                progress_cb=progress_cb,
                log=log_cb,
                result_cb=result_cb,
            )
        except Exception as exc:
            # Keep whatever was collected before the failure.
            processed = live_rows
            done_vehicles = {r["Vehicle No"] for r in live_rows}
            unprocessed = [v for v in vehicle_list if v not in done_vehicles]
            st.error(f"Run failed: {exc}")

    progress_bar.progress(1.0)
    log_box.code("\n".join(log_lines) or "(no log output)")

    # ── Results ──
    st.success(
        f"Done — processed: {len(processed)}  |  unprocessed: {len(unprocessed)}"
    )

    # Save the same files run.py produces, into the project folder.
    out_dir = os.getcwd()

    if processed:
        df_out = pd.DataFrame(processed, columns=RESULT_COLUMNS)
        results_ph.dataframe(df_out, width='stretch')  # final render
        results_path = os.path.join(out_dir, "e-parivahan_results.xlsx")
        try:
            df_out.to_excel(results_path, index=False)
            st.caption(f"Saved to `{results_path}`")
        except Exception as exc:
            st.warning(f"Could not save to disk ({exc}); use the download button below.")

        st.download_button(
            "⬇  Download results (.xlsx)",
            data=to_excel_bytes(df_out),
            file_name="e-parivahan_results.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    if unprocessed:
        df_err = pd.DataFrame(unprocessed, columns=["Vehicle No"])
        unproc_path = os.path.join(out_dir, "e-parivahan_unprocessed.xlsx")
        try:
            df_err.to_excel(unproc_path, index=False)
            st.caption(f"Saved to `{unproc_path}`")
        except Exception as exc:
            st.warning(f"Could not save to disk ({exc}); use the download button below.")

        st.subheader("Unprocessed")
        st.dataframe(df_err, width='stretch')
        st.download_button(
            "⬇  Download unprocessed (.xlsx)",
            data=to_excel_bytes(df_err),
            file_name="e-parivahan_unprocessed.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
