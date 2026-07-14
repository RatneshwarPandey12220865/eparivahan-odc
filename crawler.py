"""
Core E-Parivahan ODC scraping logic — GUI-free.

This module contains the Playwright automation that navigates the Chhattisgarh
ODC (Over Dimensional Cargo) checkpost form on parivahan.gov.in and extracts
vehicle details. It is imported by the desktop app, the Streamlit app and the
simple Excel runner (run.py).

Nothing in here touches tkinter / streamlit, so it is safe to import anywhere.

Selector strategy
-----------------
The government form is built with JSF/PrimeFaces, which auto-generates component
IDs like ``j_idt436``. Those IDs *change whenever the form is regenerated*, so we
avoid depending on them:

  * Navigation uses role + visible-text selectors (``get_by_role``) — these match
    on a substring of the accessible name and survive ID churn.
  * Field extraction is done by *label* — we find the visible field label
    ("Insurance Validity", "Owner/Firm Name", …) and read the control that
    follows it. Only ``#txt_laden_wt`` (GVW) has a stable semantic ID, so we keep
    that as the primary GVW selector.
"""

import asyncio

from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeout


# ─────────────────────────── constants ───────────────────────────
CHECKPOST_TAX_URL = "https://parivahan.gov.in/en/node/579"
CG_CHECKPOST_URL = "https://checkpost.parivahan.gov.in/checkpost/faces/public/payment/TaxCollection.xhtml?statecd=Mzc2MzM2MzAzNjY0MzIzODM3NjIzNjY0MzY2MjM3NDM0Nw=="

TARGET_SERVICE = "ADVANCE PAYMENT OF ODC EXEMPTION FEE"
BATCH_SIZE = 15
MAX_RETRIES = 3
TIMEOUT = 12_000       # ms — general element/AJAX waits
NO_DATA_TIMEOUT = 6_000  # ms — cap for a lookup to resolve (data or "no data")

EDGE_PATH = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"

# Output column order — shared with the result writers.
RESULT_COLUMNS = [
    "Vehicle No",
    "GWV (In Kg.)",
    "Owner Type",
    "Owner",
    "Vehicle Class",
    "Road Tax Validity",
    "Insurance Validity",
    "Fitness Validity",
    "PUCC Validity",
    "Permit Validity",
]

# Fields extracted by their visible label (immune to JSF ID changes).
# (result key, label the field sits under, control kind)
#   "input"  → a text/date <input>; we read its value
#   "select" → a PrimeFaces selectOneMenu; we read the displayed label text
LABEL_FIELDS = [
    ("Owner Type",         "Owner Type",        "select"),
    ("Owner",              "Owner/Firm Name",   "input"),
    ("Vehicle Class",      "Vehicle Class",     "select"),
    ("Road Tax Validity",  "Road Tax Validity", "input"),
    ("Insurance Validity", "Insurance Validity", "input"),
    ("Fitness Validity",   "Fitness Validity",  "input"),
    ("PUCC Validity",      "PUCC Validity",     "input"),
    ("Permit Validity",    "Permit Validity",   "input"),
]


# ─────────────────────────── helpers ─────────────────────────────
def empty_row(vehicle_no: str) -> dict:
    return {col: ("No Data" if col != "Vehicle No" else vehicle_no) for col in RESULT_COLUMNS}


def _clean(text: str) -> str:
    """Trim and turn empties / dropdown placeholders into 'No Data'."""
    text = (text or "").strip()
    if not text or text.startswith("---") or text.lower().startswith("select"):
        return "No Data"
    return text


async def safe_input_value(page, selector: str) -> str:
    """Read an input's live value by selector, 'No Data' on failure."""
    try:
        val = await page.locator(selector).first.input_value(timeout=5_000)
        return _clean(val)
    except Exception:
        return "No Data"


async def get_value_by_label(page, label: str) -> str:
    """Read the value of the text <input> that follows a field label."""
    xpath = (
        f"xpath=//label[starts-with(normalize-space(.), '{label}')]"
        f"/following::input[not(@type='hidden')][1]"
    )
    try:
        val = await page.locator(xpath).first.input_value(timeout=5_000)
        return _clean(val)
    except Exception:
        return "No Data"


async def clear_result_fields(page) -> None:
    """Blank the extracted data fields before a new lookup.

    'Reset All' does NOT clear empty date fields, so a vehicle that has no
    Road Tax / PUCC / Permit validity would otherwise read the *previous*
    vehicle's value. Clearing first guarantees an empty field reads as empty.
    """
    try:
        await page.locator("#txt_laden_wt").evaluate("el => el.value = ''")
    except Exception:
        pass
    for _key, label, kind in LABEL_FIELDS:
        if kind != "input":
            continue
        xpath = (
            f"xpath=//label[starts-with(normalize-space(.), '{label}')]"
            f"/following::input[not(@type='hidden')][1]"
        )
        try:
            await page.locator(xpath).first.evaluate("el => el.value = ''")
        except Exception:
            pass


async def get_select_by_label(page, label: str) -> str:
    """Read the displayed text of the PrimeFaces dropdown that follows a label.

    The value sits in a <span class="ui-selectonemenu-label"> after the field
    label (confirmed against the live form).
    """
    xpath = (
        f"xpath=//label[starts-with(normalize-space(.), '{label}')]"
        f"/following::span[contains(@class, 'ui-selectonemenu-label')][1]"
    )
    try:
        txt = await page.locator(xpath).first.text_content(timeout=5_000)
        return _clean(txt)
    except Exception:
        return "No Data"


# ─────────────────────────── navigation ──────────────────────────
async def navigate_to_odc_form(page, log=print) -> bool:
    """
    Full navigation to the ODC form:
    Homepage → close modal → Checkpost Tax → select CG → wait for checkpost
    domain → select ODC service → Go → ODC form.

    Uses role/text selectors verified via Playwright codegen, with JS fallbacks.
    """
    try:
        # ── Step 1: Open homepage to get session cookies ──
        log("  Step 1: Opening Parivahan homepage …")
        await page.goto(
            "https://parivahan.gov.in/",
            wait_until="domcontentloaded",
            timeout=30_000,
        )
        await page.wait_for_timeout(2000)

        # ── Step 2: Close the auto-open modal ──
        log("  Step 2: Closing modal popup …")
        try:
            await page.get_by_role("button", name="Close").first.click(timeout=5_000)
        except Exception:
            # Fallback: rip the modal out of the DOM
            await page.evaluate("""
                () => {
                    document.querySelectorAll(
                        'section.modal, section.modal-dialog, .modal-backdrop, ' +
                        '.modal.fade, #modalCenterAuto, div.modal'
                    ).forEach(el => el.remove());
                    document.body.style.overflow = '';
                    document.body.classList.remove('modal-open');
                }
            """)
        await page.wait_for_timeout(500)

        # ── Step 3: Click the "Checkpost Tax" link ──
        log("  Step 3: Opening Checkpost Tax …")
        try:
            await page.get_by_role("link", name="Checkpost Tax").first.click(timeout=8_000)
            await page.wait_for_load_state("domcontentloaded", timeout=15_000)
        except Exception:
            log("  Link not found — navigating directly to node/579 …")
            await page.goto(CHECKPOST_TAX_URL, wait_until="domcontentloaded", timeout=20_000)
        await page.wait_for_timeout(1500)
        log(f"  On page: {page.url}")

        # ── Step 4: Select Chhattisgarh (fires the redirect to checkpost domain) ──
        log("  Step 4: Selecting CHHATTISGARH …")
        try:
            await page.locator(
                "select.select-css-check-post-services, "
                "select[data-once='key-checkpost-tax']"
            ).first.select_option("CG")
        except Exception:
            await page.get_by_role("combobox").first.select_option("CG")

        # select_option fires 'change', but the Drupal redirect handler doesn't
        # always pick it up — dispatch it explicitly so the redirect fires.
        try:
            await page.evaluate("""
                () => {
                    const sel = document.querySelector(
                        "select.select-css-check-post-services,"
                        + "select[data-once='key-checkpost-tax']");
                    if (sel) sel.dispatchEvent(new Event('change', {bubbles: true}));
                }
            """)
        except Exception:
            pass

        log("  Waiting to land on the checkpost domain …")
        try:
            await page.wait_for_url("**/checkpost.parivahan.gov.in/**", timeout=25_000)
        except PlaywrightTimeout:
            # Redirect didn't fire — try the URL directly as a last resort.
            log("  Redirect didn't fire — opening checkpost URL directly …")
            try:
                await page.goto(CG_CHECKPOST_URL, wait_until="domcontentloaded", timeout=25_000)
            except Exception:
                pass
        await page.wait_for_timeout(2000)
        log(f"  URL: {page.url}")

        # The service dropdown must be present; if not, this attempt is no good
        # and the caller will retry the whole navigation from scratch.
        op_ready = True
        try:
            await page.locator("#operation_code_label").first.wait_for(
                state="visible", timeout=8_000)
        except PlaywrightTimeout:
            op_ready = False
        if "checkpost.parivahan.gov.in" not in page.url or not op_ready:
            log("  Service page not ready — will retry navigation.")
            return False

        # ── Steps 5 & 6: Select ODC service → Go → refresh → select → Go ──
        # The ODC form only renders after the service is chosen and submitted,
        # the page is refreshed, and the service is chosen + submitted again.
        async def select_service_and_go() -> bool:
            await page.locator("#operation_code_label").wait_for(state="visible", timeout=15_000)
            try:
                await page.locator("#operation_code_label").click()
                await page.get_by_role("option", name="ADVANCE PAYMENT OF ODC").first.click(timeout=8_000)
            except Exception:
                # Fallback: drive the PrimeFaces widget directly
                await page.evaluate("""
                    () => {
                        try {
                            const w = PF('widget_operation_code');
                            if (w && w.selectValue) { w.selectValue('5007'); return; }
                        } catch (e) {}
                        const sel = document.getElementById('operation_code_input');
                        if (sel) sel.value = '5007';
                        const label = document.getElementById('operation_code_label');
                        if (label) label.textContent = 'ADVANCE PAYMENT OF ODC EXEMPTION FEE';
                    }
                """)
            await page.wait_for_timeout(500)

            try:
                await page.get_by_role("button", name="Go").first.click(timeout=8_000)
            except Exception:
                clicked = await page.evaluate("""
                    () => {
                        for (const span of document.querySelectorAll('span.ui-button-text')) {
                            if (span.textContent.trim() === 'Go') {
                                span.closest('button').click();
                                return true;
                            }
                        }
                        return false;
                    }
                """)
                if not clicked:
                    log("  Go button not found.")
                    return False

            # Wait for the PrimeFaces AJAX overlay to clear
            try:
                await page.wait_for_function(
                    "!document.querySelector('.ui-blockui-overlay') || "
                    "window.getComputedStyle(document.querySelector('.ui-blockui-overlay')).display === 'none'",
                    timeout=15_000,
                )
            except PlaywrightTimeout:
                pass
            return True

        async def form_loaded() -> bool:
            try:
                await page.get_by_role("button", name="Get Details").first.wait_for(timeout=3_000)
                return True
            except PlaywrightTimeout:
                return False

        # The first submit doesn't transition; the form only appears after the
        # page is refreshed and the service is submitted again. Rather than
        # hard-code exactly two submits (the site is timing-sensitive), loop:
        # submit → refresh → check for the form, until it loads.
        log(f"  Step 5: Selecting service '{TARGET_SERVICE}' and submitting until the form loads …")
        for attempt in range(5):
            if await form_loaded():
                break

            if await page.locator("#operation_code_label").first.is_visible():
                # On the service-selection page — pick ODC and submit …
                await select_service_and_go()
                # … then refresh once (the site's quirk) before re-checking.
                if not await form_loaded():
                    log(f"  Refreshing page (attempt {attempt + 1}) …")
                    await page.reload(wait_until="domcontentloaded", timeout=25_000)
                    await page.wait_for_timeout(1500)
            else:
                # Neither the form nor the selection page — reload to recover.
                await page.reload(wait_until="domcontentloaded", timeout=25_000)
                await page.wait_for_timeout(1500)

        # ── Step 7: Confirm ODC form loaded ──
        if not await form_loaded():
            log("  Could not reach the ODC form after retries.")
            return False
        log(f"  ODC form loaded successfully ({page.url}).")
        return True

    except Exception as exc:
        log(f"  Navigation failed: {exc}")
        return False


async def ensure_on_odc_form(page, log=print) -> bool:
    """Return True if the ODC form is loaded; navigate there otherwise."""
    try:
        await page.get_by_role("button", name="Get Details").first.wait_for(timeout=3_000)
        return True
    except PlaywrightTimeout:
        return await navigate_to_odc_form(page, log)


# ─────────────────────────── popup handler ───────────────────────
async def dismiss_popup(page, log=print) -> bool:
    """
    Close the "No Data Found" / error dialog if one is showing. Returns True if
    a popup was found and dismissed.

    Done entirely in JS so it is immune to the volatile JSF button IDs (the Ok
    button was j_idt189, then j_idt400…). Critically, it waits for the modal
    overlay (#popup_modal) to disappear — that overlay intercepts every click,
    so if it lingers the reset and the next vehicle's input become unclickable.
    """
    try:
        info = await page.evaluate("""
            () => {
                const vis = el => el && el.offsetParent !== null
                    && getComputedStyle(el).display !== 'none';
                let box = document.getElementById('popup_content');
                if (!vis(box))
                    box = [...document.querySelectorAll('div.ui-dialog')].find(vis) || null;
                if (!vis(box)) return null;
                const m = box.querySelector(
                    '.ui-messages-info-summary, .ui-messages-error-summary');
                const msg = m ? m.textContent.trim() : '';
                // Click the Ok / Close button by its text (IDs change).
                const btn = [...box.querySelectorAll('button, a')].find(
                    b => ['ok', 'close'].includes(b.textContent.trim().toLowerCase()));
                if (btn) btn.click();
                return {msg, clicked: !!btn};
            }
        """)
        if not info:
            return False
        if info.get("msg"):
            log(f"  Popup: {info['msg'][:80]}")

        # Wait for the dialog AND its click-blocking overlay to go away.
        try:
            await page.wait_for_function(
                """() => {
                    const hidden = el => !el || el.offsetParent === null
                        || getComputedStyle(el).display === 'none';
                    return hidden(document.getElementById('popup_content'))
                        && hidden(document.getElementById('popup_modal'))
                        && hidden(document.querySelector('div.ui-dialog-mask'));
                }""",
                timeout=5_000,
            )
        except PlaywrightTimeout:
            pass
        return True

    except Exception as exc:
        log(f"  Popup handler error: {exc}")
        return False


# ─────────────────────────── vehicle processor ───────────────────
async def process_vehicle(page, vehicle_no: str, log=print) -> dict:
    """
    Enter a vehicle number, click Get Details, extract all fields, reset form.
    Returns a data dict keyed by RESULT_COLUMNS.
    """
    result = empty_row(vehicle_no)

    try:
        # Safety: clear any popup/overlay left over from a previous lookup so it
        # can't intercept the clicks below.
        await dismiss_popup(page, log)

        # ── Enter vehicle number ──
        # The JSF ID for this input is unstable (was j_idt745, then j_idt436…),
        # so match on its stable attributes. ':visible' is essential: once a
        # record has been loaded the form keeps a *hidden* duplicate of this
        # input around, and without ':visible' .first() locks onto the hidden
        # one and waits forever for it to appear.
        veh_input = page.locator(
            "input[maxlength='10'][onkeyup='makeCaps(this);']:visible:not([disabled])"
        ).first
        await veh_input.wait_for(timeout=TIMEOUT)
        await veh_input.click()
        await veh_input.fill("")
        await veh_input.fill(vehicle_no)
        await page.wait_for_timeout(300)

        # Blank leftover values so fields this vehicle doesn't populate don't
        # read the previous vehicle's data.
        await clear_result_fields(page)

        # ── Click Get Details ──
        await page.get_by_role("button", name="Get Details").first.click()

        # Wait for the AJAX overlay to clear
        try:
            await page.wait_for_function(
                "!document.querySelector('.ui-blockui-overlay')",
                timeout=TIMEOUT,
            )
        except PlaywrightTimeout:
            pass

        # Resolve quickly: either a popup appears (unknown/invalid number →
        # "No Data") or the record renders (GVW gets a value). Whichever comes
        # first, capped at NO_DATA_TIMEOUT — so an incorrect vehicle number
        # doesn't hang waiting for data that will never load.
        try:
            await page.wait_for_function(
                """() => {
                    // The "No Data Found. Please enter details" dialog, or any
                    // visible PrimeFaces dialog / message popup.
                    const visible = el => el && el.offsetParent !== null
                        && getComputedStyle(el).display !== 'none';
                    const popup = visible(document.getElementById('popup_content'))
                        || visible(document.querySelector('div.ui-dialog'))
                        || visible(document.querySelector('.ui-messages-info-summary'));
                    const g = document.getElementById('txt_laden_wt');
                    const data = g && g.value && g.value.trim() !== '';
                    return popup || data;
                }""",
                timeout=NO_DATA_TIMEOUT,
            )
        except PlaywrightTimeout:
            pass

        # ── "No Data Found" popup → invalid/unknown number. Dismiss it FIRST
        #    (clearing the click-blocking overlay) and return the empty row. ──
        if await dismiss_popup(page, log):
            log(f"  – {vehicle_no}: no data found.")
            return result

        # ── Extract GVW; empty also means the record didn't load ──
        # GVW has a stable semantic ID; label fallback in case that changes.
        result["GWV (In Kg.)"] = await safe_input_value(page, "#txt_laden_wt")
        if result["GWV (In Kg.)"] == "No Data":
            result["GWV (In Kg.)"] = await get_value_by_label(page, "GVW")
        if result["GWV (In Kg.)"] == "No Data":
            return result

        # Everything else is located by its visible label.
        for key, label, kind in LABEL_FIELDS:
            if kind == "select":
                result[key] = await get_select_by_label(page, label)
            else:
                result[key] = await get_value_by_label(page, label)

        log(
            f"  ✓ {vehicle_no} | Class: {result['Vehicle Class']} | "
            f"GVW: {result['GWV (In Kg.)']} | Owner: {result['Owner']}"
        )

    except Exception as exc:
        log(f"  Error processing {vehicle_no}: {exc}")

    finally:
        # ── Reset All ──
        try:
            try:
                await page.get_by_role("button", name="Reset All").first.click(timeout=5_000)
            except Exception:
                await page.locator("button#getdetails1").click(timeout=5_000)
            await page.wait_for_function(
                "!document.querySelector('.ui-blockui-overlay')",
                timeout=8_000,
            )
            await page.wait_for_timeout(500)
        except Exception as exc:
            log(f"  Reset error: {exc}")

    return result


# ─────────────────────────── main crawler ────────────────────────
async def run_crawler(
    vehicle_list: list[str],
    progress_cb=lambda msg: None,
    log=print,
    result_cb=lambda row: None,
    headless: bool = False,
) -> tuple[list, list]:
    """
    Process a list of vehicle numbers and return (processed, unprocessed).

    progress_cb(msg) receives short status strings for a progress UI.
    log(msg) receives the verbose step-by-step trace.
    result_cb(row) is called with each vehicle's result dict the moment it is
        extracted, so a UI can display results as they come in.
    """
    processed:   list[dict] = []
    unprocessed: list[str] = []

    async with async_playwright() as pw:

        # ── Launch Edge (fall back to bundled Chromium) ──
        launch_kwargs = dict(
            headless=headless,
            slow_mo=50,
            args=[
                "--disable-blink-features=AutomationControlled",
                "--no-sandbox",
                "--disable-infobars",
                "--start-maximized",
            ],
        )

        try:
            browser = await pw.chromium.launch(executable_path=EDGE_PATH, **launch_kwargs)
            log("Launched Edge via executable path.")
        except Exception:
            try:
                browser = await pw.chromium.launch(channel="msedge", **launch_kwargs)
                log("Launched Edge via channel.")
            except Exception:
                browser = await pw.chromium.launch(**launch_kwargs)
                log("Launched Chromium (Edge not found).")

        context = await browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/122.0.0.0 Safari/537.36 Edg/122.0.0.0"
            ),
            viewport={"width": 1366, "height": 768},
            locale="en-IN",
            java_script_enabled=True,
        )

        page = await context.new_page()
        await page.add_init_script(
            "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})"
        )

        # ── First navigation (retry a few times; the govt redirect is flaky) ──
        progress_cb("Navigating to ODC form…")
        nav_ok = False
        for nav_attempt in range(3):
            if await navigate_to_odc_form(page, log):
                nav_ok = True
                break
            log(f"Navigation attempt {nav_attempt + 1} failed — retrying …")
            progress_cb(f"Navigation failed — retry {nav_attempt + 1}/3 …")
            await page.wait_for_timeout(2000)

        if not nav_ok:
            await browser.close()
            log("Could not reach the ODC form.")
            return [], vehicle_list

        total = len(vehicle_list)

        for batch_start in range(0, total, BATCH_SIZE):
            batch = vehicle_list[batch_start: batch_start + BATCH_SIZE]

            for idx, vehicle_no in enumerate(batch):
                global_idx = batch_start + idx + 1
                progress_cb(f"Processing {global_idx}/{total}:  {vehicle_no}")

                success = False
                for attempt in range(MAX_RETRIES):
                    try:
                        if attempt > 0:
                            log(f"  Retry {attempt} for {vehicle_no}…")
                            if not await ensure_on_odc_form(page, log):
                                await navigate_to_odc_form(page, log)

                        data = await process_vehicle(page, vehicle_no, log)
                        processed.append(data)
                        result_cb(data)
                        success = True
                        break

                    except Exception as exc:
                        log(f"  Attempt {attempt + 1} failed for {vehicle_no}: {exc}")
                        await page.wait_for_timeout(1000)

                if not success:
                    unprocessed.append(vehicle_no)
                    log(f"  ✗ {vehicle_no} — gave up.")

            # ── Re-check form is still alive after each batch ──
            progress_cb("Batch done. Verifying form…")
            try:
                await ensure_on_odc_form(page, log)
            except Exception as exc:
                log(f"  Batch re-check error: {exc}")

        await browser.close()

    return processed, unprocessed


def run_crawler_sync(
    vehicle_list: list[str],
    progress_cb=lambda msg: None,
    log=print,
    result_cb=lambda row: None,
    headless: bool = False,
) -> tuple[list, list]:
    """
    Blocking wrapper around run_crawler() that owns its own event loop.

    Safe to call from threads that are not the main thread (e.g. Streamlit's
    script-runner thread), where asyncio.run() / get_event_loop() can misbehave.
    """
    loop = asyncio.new_event_loop()
    asyncio.set_event_loop(loop)
    try:
        return loop.run_until_complete(
            run_crawler(vehicle_list, progress_cb, log, result_cb, headless)
        )
    finally:
        loop.close()
