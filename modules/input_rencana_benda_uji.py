# ODOO Automation Script - Excel Integration (Playwright)
import os, sys, time, logging, re
from pathlib import Path
try:
    # pyrefly: ignore [missing-import]
    from playwright.sync_api import TimeoutError as PlaywrightTimeoutError, Error as PlaywrightError, expect
except ImportError:  # pragma: no cover
    expect = None  # type: ignore[assignment]
    PlaywrightTimeoutError = TimeoutError  # type: ignore[assignment,misc]
    PlaywrightError = Exception  # type: ignore[assignment,misc]

# Import from modules
from modules.playwright_helpers import (
    BrowserWrapper,
    setup_driver,
    wait_for_loading_overlay_to_disappear,
    is_click_intercepted_error,
    fill_field,
    select_docket,
    verify_fields_filled,
    FieldFillError,
    handle_duplicate_docket_error,
    quick_delete_excess_rows,
    no_record_found,
)
from modules.data_generators import (
    generate_random_slump_test,
    generate_random_yield,
    calculate_jam_sample,
)
from modules.excel_handler import ExcelDataProcessor
from modules.exceptions import DuplicateDocketException, NoRecordFoundException

# Setup logging
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(funcName)s : %(lineno)d - %(message)s')
logger = logging.getLogger('Input_Rencana_Benda_Uji')
log_file = "automation_log.txt"


def logger_debug(pesan):
    # Keep this for backward compatibility if used elsewhere, or move to utils
    from datetime import datetime
    waktu = datetime.now().strftime("[%Y-%m-%d %H:%M:%S]")
    log_message = f"{waktu} {pesan}"

    try:
        with open(log_file, "a", encoding="utf-8") as f:
            f.write(f"{log_message}\n")
    except Exception as e:
        safe_message = log_message.encode('ascii', 'ignore').decode('ascii')
        with open(log_file, "a") as f:
            f.write(f"{safe_message}\n")

    print(log_message, flush=True)


def login(driver: BrowserWrapper):
    """
    Handle login process.
    
    Token-based: If SESSION_TOKEN is set, navigates directly (cookie already set by setup_driver).
    Form-based: Falls back to username+password login if no token available.
    """
    from modules.config import get_config
    config = get_config()
    
    page = driver.page
    session_token = config.get_session_token()
    
    if session_token:
        # Token-based auth - cookie already set, just navigate to app
        logger.info("Using token-based authentication (cookie already set)")
        app_url = "https://rmc.adhimix.web.id/web"
        logger.info(f"Navigating to app: {app_url}")
        page.goto(app_url)
        time.sleep(1)
        logger.info(f"✓ Authenticated via session token. Current URL: {page.url}")
        return
    
    # Fallback to form-based login
    username = config.get_selenium_user()
    password = config.get_selenium_password()
    login_url = config.get_selenium_url()

    if not username or not password:
        raise ValueError("Either SESSION_TOKEN or (SELENIUM_USER and SELENIUM_PASSWORD) must be set")

    logger.info("Using form-based authentication (username + password)")
    logger.info("Navigating to login page...")
    page.goto(login_url)
    logger.info("Entering credentials...")
    page.locator("#login").wait_for(state="visible")
    page.locator("#login").fill(username)
    page.locator("#password").fill(password)
    logger.info("Clicking login button...")
    page.locator("button[type='submit'].btn-primary:has-text('Log in')").click()
    time.sleep(1)
    logger.info(f"✓ Logged in via form. Current URL: {page.url}")


def navigate_and_create(driver: BrowserWrapper):
    """Navigate to create page and click create button"""
    wait_for_loading_overlay_to_disappear(driver)
    create_rbu_url = "https://rmc.adhimix.web.id/web#model=schedule.truck.mixer.benda.uji&view_type=list&cids=124&menu_id=669"
    logger.info("Navigating to CREATE RENCANA BENDA UJI page...")
    page = driver.page
    page.goto(create_rbu_url)
    wait_for_loading_overlay_to_disappear(driver)
    logger.info("CREATE RENCANA BENDA UJI...")
    page.get_by_role("button", name="New").click()


def fill_proyek_form(driver: BrowserWrapper, row_data=None):
    """Fill main form fields using Excel data"""
    # Date field - from Excel column 1 (index 0)
    wait_for_loading_overlay_to_disappear(driver)
    page = driver.page
    tgl_mulai_prod = str(row_data.iloc[0]) if len(row_data) > 0 else "None"
    logger.info(f"Filling Date form with: {tgl_mulai_prod}")
    tgl_field = page.locator("#mulai_produksi_docket_0")
    tgl_field.wait_for(state="visible")
    tgl_field.fill("")
    tgl_field.fill(tgl_mulai_prod)
    tgl_field.evaluate("el => el.blur()")
    expect(tgl_field).not_to_have_value("", timeout=3000)


def fill_docket_form(driver: BrowserWrapper, row_data=None):
    """Fill docket form using Excel data"""
    # No. Docket field - from Excel column 2 (index 1)
    wait_for_loading_overlay_to_disappear(driver)
    page = driver.page
    no_docket = str(row_data.iloc[1]) if len(row_data) > 1 else "None"
    logger.info(f"Filling No. Docket field with: {no_docket}")

    select_docket(driver, no_docket)  # isi, pilih item yang cocok, verifikasi, handle duplicate/no-record

    # Fill remaining fields using Excel data
    wait_for_loading_overlay_to_disappear(driver)
    slump_value = str(row_data.iloc[6]) if len(row_data) > 6 else "12"  # Column 7 (index 6)

    # Extract number after "Slump" dynamically
    match = re.search(r'[Ss]lump\s+(\d+(?:\.\d+)?)', slump_value)
    slump_rencana = match.group(1) if match else "12"
    slump_test = generate_random_slump_test(slump_rencana)
    yield_value = generate_random_yield()
    nama_teknisi = str(row_data.iloc[4]) if len(row_data) > 4 else "TEKNISI"  # Column 5 (index 4)

    # Try to extract base_jam from web
    try:
        jam_berangkat_elem = page.locator("div[name='jam_berangkat'] span.text-truncate")
        base_jam = jam_berangkat_elem.inner_text().strip()
        logger.info(f"Extracted base_jam from web: {base_jam}")
    except Exception as e:
        logger.warning(f"Could not extract base_jam from web, falling back to Excel. Error: {e}")
        base_jam = str(row_data.iloc[8]) if len(row_data) > 8 else "10:30"  # Column 9 (index 8)
    jam_sample = calculate_jam_sample(base_jam)
    logger.info(f"Calculated jam_sample: {jam_sample}")

    # Fill remaining fields
    date_sample_field = page.locator("#date_sample_0")
    date_sample_field.wait_for(state="visible", timeout=5000)
    date_sample_field.click()
    date_sample_field.fill(jam_sample)
    page.keyboard.press("Tab")
    expect(date_sample_field).not_to_have_value("", timeout=3000)

    # Format HH:MM for jam_sample_0
    jam_to_input = jam_sample
    if ' ' in jam_sample:
        try:
            jam_to_input = jam_sample.split(' ')[1][:5]
        except:
            pass
    time.sleep(0.5)
    form_fields = [
        ("slump_rencana_0", slump_rencana, "Slump Rencana"),
        ("slump_test_0", slump_test, "Slump Test"),
        ("yield_test_0", yield_value, "Yield"),
        ("nama_teknisi_0", nama_teknisi, "Nama Teknisi"),
        ("jam_sample_0", jam_to_input, "Jam Sampel"),
    ]
    for field_id, value, field_name in form_fields:
        fill_field(driver, field_id, value, field_name)

    # Cek akhir: onchange Odoo yang telat bisa mengosongkan field yang sudah terisi
    wait_for_loading_overlay_to_disappear(driver)
    verify_fields_filled(driver, form_fields)


# ---------------------------------------------------------------------------
# Helper pengisian cell tabel Odoo (benda_uji_ids)
# ---------------------------------------------------------------------------
ROW_SELECTOR = "div[name='benda_uji_ids'] table.o_list_table tbody tr.o_data_row"
DROPDOWN_ITEM = (
    "li.o-autocomplete--dropdown-item:not(.o_m2o_dropdown_option), "
    "ul.ui-autocomplete li.ui-menu-item:not(.o_m2o_dropdown_option)"
)
REQUIRED_CELLS = ("nomor_urut", "kode_benda_uji", "benda_uji_id", "bentuk_benda_uji", "tempat_pengetesan")
EXPECTED_ROWS = 4


def _norm(text):
    return re.sub(r"\s+", " ", str(text if text is not None else "")).strip()


def _exact_re(value):
    return re.compile(rf"^\s*{re.escape(_norm(value))}\s*$", re.I)


def _token_re(value):
    # "7" cocok dengan "7 Hari" tetapi TIDAK cocok dengan "17" atau "27 Hari"
    return re.compile(rf"(?<![\w.]){re.escape(_norm(value))}(?![\w.])", re.I)


def _pattern_for(value, field_type):
    return _exact_re(value) if field_type == "input" else _token_re(value)


def _get_cell(row, field_name):
    return row.locator(f"td[name='{field_name}'], td[data-name='{field_name}']").first


def read_cell_value(cell):
    """Baca nilai cell, baik saat baris mode edit (input/select) maupun mode baca (teks)."""
    if cell.count() == 0:
        return ""
    inp = cell.locator("input, textarea")
    if inp.count():
        return _norm(inp.first.input_value())
    sel = cell.locator("select")
    if sel.count():
        return _norm(sel.first.evaluate(
            "el => el.selectedIndex >= 0 ? el.options[el.selectedIndex].text : ''"))
    return _norm(cell.inner_text())


def _wait_cell_value(cell, pattern, timeout_ms=4000):
    """Tunggu sampai nilai cell BENAR-BENAR sesuai (bukan sekadar sleep)."""
    deadline = time.monotonic() + timeout_ms / 1000
    actual = ""
    while time.monotonic() < deadline:
        try:
            actual = read_cell_value(cell)
        except PlaywrightError:
            actual = ""  # DOM sedang di-render ulang oleh OWL, coba lagi
        if actual and pattern.search(actual):
            return actual
        time.sleep(0.15)
    raise ValueError(f"nilai cell '{actual}' tidak cocok dengan '{pattern.pattern}'")


def _activate_cell(cell, widget_selector):
    """Pastikan cell dalam mode edit. Klik hanya jika widget belum tampil
    (mengurangi klik ganda yang memicu render ulang)."""
    widget = cell.locator(widget_selector).first
    if not (widget.count() and widget.is_visible()):
        cell.click()
    widget.wait_for(state="visible", timeout=5000)
    return widget


def _fill_input(cell, value):
    inp = _activate_cell(cell, "input, textarea")
    inp.fill(value)
    expect(inp).to_have_value(value, timeout=3000)   # pastikan isi benar sebelum commit
    inp.press("Tab")                                  # commit ke Odoo
    _wait_cell_value(cell, _exact_re(value))          # pastikan tidak di-reset setelah commit


def _wait_dropdown_item(page, value, timeout_ms=6000):
    items = page.locator(DROPDOWN_ITEM).filter(
        has_not_text=re.compile(r"^\s*(Search|Create|Start typing)", re.I))
    deadline = time.monotonic() + timeout_ms / 1000
    while time.monotonic() < deadline:
        for pat in (_exact_re(value), _token_re(value)):   # prioritas: persis, lalu token utuh
            cand = items.filter(has_text=pat)
            if cand.count() > 0:
                return cand.first
        time.sleep(0.15)
    raise ValueError(f"opsi '{value}' tidak muncul di dropdown. Yang tampil: {items.all_inner_texts()}")


def _fill_autocomplete(page, cell, value, slow=False):
    inp = _activate_cell(cell, "input")
    if slow:  # percobaan ulang: ketik per karakter agar debounce Odoo pasti terpicu
        inp.fill("")
        inp.press_sequentially(value, delay=80)
    else:
        inp.fill(value)
    _wait_dropdown_item(page, value).click()          # klik item yang COCOK, bukan Enter buta
    _wait_cell_value(cell, _token_re(value))          # pastikan many2one benar-benar terisi


def _fill_select(cell, value):
    sel = _activate_cell(cell, "select")              # DI DALAM cell, bukan select pertama di halaman
    options = sel.evaluate(
        "el => Array.from(el.options).map(o => ({value: o.value, text: o.text.trim()}))")
    v = value.lower()
    match = (
        next((o for o in options if o["text"].lower() == v), None)
        or next((o for o in options if v in o["text"].lower()), None)
        or next((o for o in options if v in o["value"].lower()), None)
    )
    if not match:
        raise ValueError(f"opsi '{value}' tidak ada. Tersedia: {[o['text'] for o in options]}")
    sel.select_option(value=match["value"])
    _wait_cell_value(cell, _exact_re(match["text"]))


def fill_cell(page, row, field_name, value, field_type="input", retries=3):
    """Isi satu cell, verifikasi hasilnya, ulangi jika gagal, dan RAISE jika tetap gagal."""
    value = _norm(value)
    if value.lower() in ("", "nan", "none", "nat"):
        raise FieldFillError(f"Nilai untuk '{field_name}' kosong/NaN. Cek data Excel.")
    cell = _get_cell(row, field_name)
    last_error = None
    for attempt in range(1, retries + 1):
        try:
            if field_type == "select":
                _fill_select(cell, value)
            elif field_type == "autocomplete":
                _fill_autocomplete(page, cell, value, slow=attempt > 1)
            else:
                _fill_input(cell, value)
            return
        except (PlaywrightError, AssertionError, ValueError) as e:
            last_error = e
            logger.warning(f"[{field_name}] percobaan {attempt}/{retries} gagal: {str(e).splitlines()[0]}")
            page.wait_for_timeout(400 * attempt)
    raise FieldFillError(f"Cell '{field_name}' gagal diisi '{value}' setelah {retries} percobaan: {last_error}")


def _verify_row(row, plan, no_urut):
    """Cek ulang seluruh cell di baris setelah selesai diisi."""
    bad = []
    for field_name, value, field_type in plan:
        actual = read_cell_value(_get_cell(row, field_name))
        if not actual or not _pattern_for(value, field_type).search(actual):
            bad.append(f"{field_name}: diharapkan '{_norm(value)}', terbaca '{actual}'")
    if row.locator(".o_field_invalid").count():
        bad.append("ada field bertanda invalid (merah)")
    if bad:
        raise FieldFillError(f"Baris {no_urut} tidak valid -> " + "; ".join(bad))


def wait_rows_stable(page, selector=ROW_SELECTOR, stable_ms=800, timeout_ms=8000):
    """Tunggu jumlah baris tidak berubah (onchange docket Odoo bisa menambah baris belakangan)."""
    deadline = time.monotonic() + timeout_ms / 1000
    last, since = -1, time.monotonic()
    while time.monotonic() < deadline:
        n = page.locator(selector).count()
        if n != last:
            last, since = n, time.monotonic()
        elif (time.monotonic() - since) * 1000 >= stable_ms:
            return n
        time.sleep(0.1)
    return last


def verify_table_not_blank(driver: BrowserWrapper):
    """Gerbang terakhir sebelum Save: tidak boleh ada cell wajib yang blank."""
    page = driver.page
    rows = page.locator(ROW_SELECTOR)
    n = rows.count()
    if n < EXPECTED_ROWS:
        raise FieldFillError(f"Tabel benda uji hanya punya {n} baris (seharusnya {EXPECTED_ROWS}).")
    blanks = [
        f"baris {i + 1}: {name}"
        for i in range(n)
        for name in REQUIRED_CELLS
        if not read_cell_value(_get_cell(rows.nth(i), name))
    ]
    invalid = page.locator("div[name='benda_uji_ids'] .o_field_invalid").count()
    if blanks or invalid:
        raise FieldFillError(f"Cell blank/invalid sebelum Save -> {blanks} (invalid={invalid})")


def data_to_input(driver: BrowserWrapper, no_urut, row_data, is_first_row=False, stop_event=None):
    """Input data to the table row using Excel data with robust selectors"""
    page = driver.page
    kode_benda_uji = str(row_data.iloc[2]) if len(row_data) > 2 else f" Isi Kode Benda Uji - {no_urut}"
    _mutu_benda_uji = str(row_data.iloc[5]) if len(row_data) > 5 else ""

    # Determine rencana_umur_test based on conditions
    if "CTB" in _mutu_benda_uji:
        rencana_umur_test = "7"
    elif "FT 14D" in kode_benda_uji:
        rencana_umur_test = "7" if no_urut in [1, 2] else "14"
    else:
        rencana_umur_test = "7" if no_urut in [1, 2] else "28"

    bentuk_benda_uji = "Beam 15 x 15 x 60 cm" if any(m in _mutu_benda_uji for m in ["Class P-1 NFA", "Fs-35", "Fs-38", "Fs-41", "Fs-45"]) else "Silinder 15 x 30 cm"
    logger.info(f"Input Row {no_urut} on data table...")
    wait_for_loading_overlay_to_disappear(driver)

    # 1. FIND THE TARGET ROW (strict: tidak ada fallback diam-diam ke baris terakhir)
    rows = page.locator(ROW_SELECTOR)
    idx = 0 if is_first_row else (no_urut - 1)
    target_row = rows.nth(idx)
    try:
        target_row.wait_for(state="visible", timeout=10000)
    except PlaywrightTimeoutError:
        raise FieldFillError(f"Baris ke-{idx + 1} tidak ditemukan di benda_uji_ids (jumlah baris: {rows.count()})")
    target_row.scroll_into_view_if_needed()
    # Tidak ada target_row.click(): klik cell di fill_cell() sudah mengaktifkan mode edit,
    # dan klik ganda memicu render ulang OWL yang membuat isian hilang.

    # 2. FILL DATA (setiap cell diverifikasi; gagal = exception, bukan log lalu lanjut)
    plan = [
        ("nomor_urut", no_urut, "input"),
        ("kode_benda_uji", kode_benda_uji, "input"),
        ("benda_uji_id", rencana_umur_test, "autocomplete"),
        ("bentuk_benda_uji", bentuk_benda_uji, "autocomplete"),
        ("tempat_pengetesan", "Internal", "select"),
    ]
    for field_name, value, field_type in plan:
        fill_cell(page, target_row, field_name, value, field_type)

    # 3. VERIFIKASI SELURUH BARIS
    _verify_row(target_row, plan, no_urut)


def add_table_rows(driver: BrowserWrapper, row_data=None, stop_event=None):
    """Add and fill table rows using Excel data"""
    page = driver.page
    logger.info("Processing table rows...")

    wait_for_loading_overlay_to_disappear(driver)
    existing_count = wait_rows_stable(page)  # tunggu onchange docket selesai menambah/mengganti baris
    logger.info(f"Found {existing_count} existing rows")

    # Delete excess rows if more than 4 exist
    if existing_count > 4:
        logger.info(f"More than 4 rows exist ({existing_count}), deleting excess rows...")
        rows_to_delete = existing_count - 4
        quick_delete_excess_rows(driver, rows_to_delete)
        wait_for_loading_overlay_to_disappear(driver)
        existing_count = wait_rows_stable(page)

    # Get add item link
    try:
        add_item_link = page.locator("div[name='benda_uji_ids'] .o_field_x2many_list_row_add a")
        add_item_link.wait_for(state="visible")
    except PlaywrightTimeoutError:
        add_item_link = page.get_by_text("Add a line", exact=True)

    if existing_count < 4:
        logger.info("Less than 4 rows exist, filling existing rows first...")
        for no_urut in range(1, existing_count + 1):
            if stop_event and stop_event.is_set():
                return
            logger.info(f"Filling existing row {no_urut}...")
            data_to_input(driver, no_urut, row_data, is_first_row=(no_urut == 1), stop_event=stop_event)

        for no_urut in range(existing_count + 1, 5):
            if stop_event and stop_event.is_set():
                return
            logger.info(f"Adding new row {no_urut}...")
            wait_for_loading_overlay_to_disappear(driver)
            add_item_link.click()
            page.locator(ROW_SELECTOR).nth(no_urut - 1).wait_for(state="visible", timeout=8000)
            wait_for_loading_overlay_to_disappear(driver)
            data_to_input(driver, no_urut, row_data, is_first_row=False, stop_event=stop_event)
    else:
        logger.info("Sufficient rows exist, filling first 4...")
        for no_urut in range(1, 5):
            if stop_event and stop_event.is_set():
                return
            logger.info(f"Filling row {no_urut}...")
            data_to_input(driver, no_urut, row_data, is_first_row=(no_urut == 1), stop_event=stop_event)


def save_form(driver: BrowserWrapper):
    """Save the form"""
    page = driver.page
    logger.info("Saving Rencana Benda Uji...")
    wait_for_loading_overlay_to_disappear(driver)
    verify_table_not_blank(driver)  # jangan pernah menyimpan form dengan cell blank
    save_button = page.locator(".o_form_button_save")
    save_button.wait_for(state="visible", timeout=10000)
    logger.info("Save button found, clicking...")
    save_button.click()

def create_form(driver: BrowserWrapper):
    """Create new form"""
    page = driver.page
    logger.info("Creating new form...")
    page.get_by_role("button", name="New").click()

def duplicate_form(driver: BrowserWrapper, next_row_data=None, stop_event=None):
    """Duplicate form for next entry with same kode_benda_uji and proyek"""
    page = driver.page
    wait_for_loading_overlay_to_disappear(driver)
    logger.info("Click Duplicate Form...")
    page.locator("button:has(i[data-hotkey='u'])").click()
    page.get_by_role("menuitem", name="Duplicate").click()
    fill_docket_form(driver, next_row_data)
    logger.info("Input data to the table row using Excel data")
    if stop_event and stop_event.is_set():
        driver.quit()
        return
    add_table_rows(driver, next_row_data, stop_event=stop_event)


def alternative_form(driver: BrowserWrapper, next_row_data=None, stop_event=None):
    wait_for_loading_overlay_to_disappear(driver)
    logger.info("Updating duplicated form with next row data...")
    fill_docket_form(driver, next_row_data)
    logger.info("Input data to the table row using Excel data")
    if stop_event and stop_event.is_set():
        driver.quit()
        return
    add_table_rows(driver, next_row_data, stop_event=stop_event)


def refresh_and_wait(driver: BrowserWrapper):
    """Refresh page and wait for it to load"""
    logger.info("Refreshing page...")
    driver.page.reload()
    navigate_and_create(driver)
    wait_for_loading_overlay_to_disappear(driver)


def process_excel_row_with_retry(driver: BrowserWrapper, excel_processor=None, row_data=None, row_index=0, max_retries=3, stop_event=None):
    """Process single Excel row with retry logic for click intercepted errors"""
    no_docket = row_data.get('No. Docket', 'Unknown')
    logger.info(f"Processing Excel row {row_index + 1} - No. Docket: {no_docket}")

    for attempt in range(max_retries):
        try:
            if stop_event and stop_event.is_set():
                driver.quit()
                return False, no_docket, "Stopped by user"
            navigate_and_create(driver)

            wait_for_loading_overlay_to_disappear(driver)
            fill_proyek_form(driver, row_data)

            wait_for_loading_overlay_to_disappear(driver)
            fill_docket_form(driver, row_data)

            wait_for_loading_overlay_to_disappear(driver)
            if stop_event and stop_event.is_set():
                driver.quit()
                return False, no_docket, "Stopped by user"
            add_table_rows(driver, row_data, stop_event=stop_event)

            save_form(driver)
            logger.info(f"Success processing row {row_index + 1}: No. Docket {no_docket}")
            return True, no_docket, ""

        except (DuplicateDocketException, NoRecordFoundException) as e:
            logger.warning(f"Duplicate or No Record Found detected for row {row_index + 1} (No. Docket: {no_docket}). Skipping...")
            refresh_and_wait(driver)
            return False, no_docket, str(e)

        except PlaywrightError as e:
            error_message = str(e)
            if is_click_intercepted_error(error_message):
                logger.warning(f"Click intercepted on attempt {attempt + 1}/{max_retries} for row {row_index + 1} (No. Docket: {no_docket})")
                if attempt < max_retries - 1:
                    logger.info(f"Retrying after refresh for No. Docket: {no_docket}")
                    refresh_and_wait(driver)
                    continue
                else:
                    logger.error(f"Max retries reached for row {row_index + 1} (No. Docket: {no_docket}). Skipping...")
                    return False, no_docket, f"Click intercepted after {max_retries} attempts"
            else:
                return False, no_docket, error_message

        except Exception as e:
            error_message = str(e)
            logger.warning(f"Click intercepted detected on attempt {attempt + 1}/{max_retries} for row {row_index + 1}")
            if attempt < max_retries - 1:
                logger.info(f"Retrying after refresh for No. Docket: {no_docket}")
                refresh_and_wait(driver)
                continue
            else:
                logger.error(f"Max retries reached for row {row_index + 1}. Skipping...")
                return False, no_docket, f"Click intercepted after {max_retries} attempts"

    return False, no_docket, "Unknown error after all retries"


def process_duplicate_row_with_retry(driver: BrowserWrapper, next_row_data=None, next_row_index=0, max_retries=3, stop_event=None):
    """Process next row using duplicate form with retry logic"""
    no_docket = next_row_data.get('No. Docket', 'Unknown')
    logger.info(f"Processing row {next_row_index + 1} using duplicate form - No. Docket: {no_docket}")

    use_duplicate = True

    for attempt in range(max_retries):
        try:
            if use_duplicate:
                logger.info(f"Using duplicate_form on attempt {attempt + 1}")
                duplicate_form(driver, next_row_data, stop_event=stop_event)
            else:
                logger.info(f"Using alternative_form on attempt {attempt + 1}")
                alternative_form(driver, next_row_data, stop_event=stop_event)

            save_form(driver)
            logger.info(f"Success processing row {next_row_index + 1}: No. Docket {no_docket}")
            return True, no_docket, ""

        except (DuplicateDocketException, NoRecordFoundException) as e:
            logger.warning(f"Duplicate or No Record Found detected for row {next_row_index + 1} (No. Docket: {no_docket}). Skipping...")
            refresh_and_wait(driver)
            return False, no_docket, str(e)

        except PlaywrightError as e:
            error_message = str(e)
            if is_click_intercepted_error(error_message):
                logger.warning(f"Click intercepted on attempt {attempt + 1}/{max_retries} for row {next_row_index + 1}")
                if attempt < max_retries - 1:
                    logger.info(f"Retrying after refresh for No. Docket: {no_docket}")
                    refresh_and_wait(driver)
                    navigate_and_create(driver)
                    fill_proyek_form(driver, next_row_data)
                    if use_duplicate:
                        use_duplicate = False
                        logger.info("Switching from duplicate_form to alternative_form strategy")
                    continue
                else:
                    logger.error(f"Max retries reached for row {next_row_index + 1}. Skipping...")
                    return False, no_docket, f"Click intercepted after {max_retries} attempts"
            else:
                return False, no_docket, error_message

        except Exception as e:
            error_message = str(e)
            logger.warning(f"Click intercepted detected on attempt {attempt + 1}/{max_retries}")
            if attempt < max_retries - 1:
                logger.info(f"Retrying after refresh for No. Docket: {no_docket}")
                refresh_and_wait(driver)
                navigate_and_create(driver)
                fill_proyek_form(driver, next_row_data)
                if use_duplicate:
                    use_duplicate = False
                    logger.info("Exception occurred, switching from duplicate_form to alternative_form strategy")
                continue
            else:
                logger.error(f"Max retries reached for row {next_row_index + 1}. Skipping...")
                return False, no_docket, f"Click intercepted after {max_retries} attempts"

    return False, no_docket, "Unknown error after all retries"


def prepare_for_next_row(driver: BrowserWrapper, excel_processor=None, row_index=0):
    """Prepare for next row - either duplicate or create new form"""
    try:
        wait_for_loading_overlay_to_disappear(driver)
        if excel_processor.should_duplicate(row_index):
            logger.info("Next row has same kode_benda_uji and proyek - will use duplicate")
            return "duplicate"
        else:
            logger.info("Next row has different kode_benda_uji or proyek - creating new form")
            create_form(driver)
            return "create"
    except Exception as e:
        logger.error(f"Error preparing for next row after {row_index + 1}: {e}")
        return "error"


def log_processing_summary(successful_rows, failed_rows, skipped_rows, last_success_info, last_failure_info):
    """Log processing summary with last success/failure details"""
    logger.info(f"{'='*60}")
    logger_debug("="*60)
    logger.info("PROCESSING SUMMARY")
    logger_debug("PROCESSING SUMMARY")
    logger.info(f"{'='*60}")
    logger_debug("="*60)
    logger.info(f"Total successful rows: {len(successful_rows)}")
    logger_debug(f"Total successful rows: {len(successful_rows)}")
    logger.info(f"Total failed rows: {len(failed_rows)}")
    logger_debug(f"Total failed rows: {len(failed_rows)}")
    logger.info(f"Total skipped rows (after retries): {len(skipped_rows)}")
    logger_debug(f"Total skipped rows (after retries): {len(skipped_rows)}")
    logger.info(f"\n{'='*120}")
    logger_debug("="*120)

    if successful_rows:
        logger.info(f"\nSuccessful rows:")
        for row_info in successful_rows[-5:]:
            logger.info(f"  - Row {row_info['index']}: No. Docket {row_info['no_docket']}")
        if len(successful_rows) > 5:
            logger.info(f"  ... and {len(successful_rows) - 5} more")

    if failed_rows:
        logger.info(f"\nFailed rows:")
        for row_info in failed_rows:
            logger.info(f"  - Row {row_info['index']}: No. Docket {row_info['no_docket']} - {row_info['error']}")

    if skipped_rows:
        logger.info(f"\nSkipped rows (after max retries):")
        for row_info in skipped_rows:
            logger.info(f"  - Row {row_info['index']}: No. Docket {row_info['no_docket']} - {row_info['error']}")

    if last_success_info:
        logger.info(f"\nLast successful row: {last_success_info['index']} - No. Docket {last_success_info['no_docket']}")

    if last_failure_info:
        logger.info(f"Last failed row: {last_failure_info['index']} - No. Docket {last_failure_info['no_docket']}")

    logger.info(f"{'='*60}")


def initialize_components(excel_file_path):
    """Initialize Excel processor and web driver with token-based auth support"""
    try:
        if not os.path.exists(excel_file_path):
            logger.error(f"Excel file not found: {excel_file_path}")
            return None, None

        excel_processor = ExcelDataProcessor(excel_file_path)
        
        # Get session token from config if available
        from modules.config import get_config
        config = get_config()
        session_token = config.get_session_token()
        
        # Pass token to driver setup
        driver = setup_driver(session_token=session_token)

        return driver, excel_processor
    except Exception as e:
        logger.error(f"Failed to initialize components: {e}")
        return None, None


def process_all_rows(driver: BrowserWrapper, excel_processor=None, stop_event=None):
    """
    Process all rows from Excel with proper tracking and stop event support

    Args:
        driver: BrowserWrapper instance
        excel_processor: ExcelDataProcessor instance
        stop_event: threading.Event object for stopping the process (optional)

    Returns:
        dict: Results containing successful_rows, failed_rows, skipped_rows, and stopped status
    """
    results = {
        'successful_rows': [],
        'failed_rows': [],
        'skipped_rows': [],
        'last_success_info': None,
        'last_failure_info': None,
        'stopped': False,
        'driver_closed_unexpectedly': False,
    }

    total_rows = len(excel_processor.data)
    logger.info(f"Starting to process {total_rows} rows from Excel")

    row_index = 0
    while row_index < total_rows:
        if stop_event and stop_event.is_set():
            logger.warning(f"STOP signal received at row {row_index + 1}/{total_rows}")
            results['stopped'] = True
            driver.quit()
            break

        row_data = excel_processor.get_row_data(row_index)

        if row_data is None:
            logger.warning(f"Skipping empty row {row_index + 1}")
            row_index += 1
            continue

        no_docket = row_data.get('No. Docket', 'Unknown')
        log_row_header(row_index + 1, total_rows, no_docket)

        if stop_event and stop_event.is_set():
            logger.warning(f"STOP signal received before processing row {row_index + 1}")
            results['stopped'] = True
            driver.quit()
            break

        try:
            success, processed_no_docket, error_message = process_excel_row_with_retry(
                driver, excel_processor, row_data, row_index, stop_event=stop_event
            )
        except Exception as e:
            logger.error(f"Driver error while processing row {row_index + 1}: {e}")
            success = False
            processed_no_docket = no_docket
            error_message = f"Driver error: {str(e)}"
            results['driver_closed_unexpectedly'] = True

        if stop_event and stop_event.is_set():
            logger.warning(f"STOP signal received after processing row {row_index + 1}")
            results['stopped'] = True
            driver.quit()
            break

        if success:
            row_index = handle_successful_row(
                driver, excel_processor, results,
                row_index, total_rows, processed_no_docket, stop_event
            )
        else:
            handle_failed_row(
                driver, results, row_index,
                processed_no_docket, error_message
            )

        row_index += 1

        if stop_event and stop_event.is_set():
            logger.warning(f"STOP signal received after row {row_index}")
            results['stopped'] = True
            driver.quit()
            break

        time.sleep(2)

    if row_index < total_rows and (not results['stopped'] or results['driver_closed_unexpectedly']):
        logger.warning(f"Driver closed or error occurred - marking {total_rows - row_index} remaining rows as failed")
        for remaining_row_idx in range(row_index, total_rows):
            remaining_row_data = excel_processor.get_row_data(remaining_row_idx)
            if remaining_row_data is not None:
                remaining_no_docket = remaining_row_data.get('No. Docket', 'Unknown')
                failure_info = create_error_info(
                    remaining_row_idx + 1,
                    remaining_no_docket,
                    "Driver closed before row could be processed",
                )
                results['failed_rows'].append(failure_info)
                logger.error(f"Row {remaining_row_idx + 1} marked as failed - No. Docket: {remaining_no_docket} - Driver closed unexpectedly")

    if results['stopped']:
        logger.warning(f"Processing stopped at row {row_index}/{total_rows}")
        logger.warning(f"Completed: {len(results['successful_rows'])} rows")
        logger.warning(f"Failed: {len(results['failed_rows'])} rows")

    return results


def handle_successful_row(driver: BrowserWrapper, excel_processor, results,
                          row_index, total_rows, processed_no_docket, stop_event=None):
    """Handle successful row processing and potential duplicates with stop event support"""
    success_info = create_row_info(row_index + 1, processed_no_docket)
    results['successful_rows'].append(success_info)
    results['last_success_info'] = success_info

    logger.info(f"Row {row_index + 1} successfully saved - No. Docket: {processed_no_docket}")
    logger_debug(f"Row {row_index + 1} successfully saved - No. Docket: {processed_no_docket}")

    if stop_event and stop_event.is_set():
        logger.warning(f"STOP signal received after successful row {row_index + 1}")
        results['stopped'] = True
        driver.quit()
        return row_index

    if row_index + 1 < total_rows:
        return handle_next_row_preparation(
            driver, excel_processor, results,
            row_index, total_rows, stop_event
        )
    else:
        logger.info("This is the last row - no next action needed")

    return row_index


def handle_next_row_preparation(driver: BrowserWrapper, excel_processor, results,
                                row_index, total_rows, stop_event=None):
    """Handle preparation for next row and potential duplicate processing with stop event support"""
    if stop_event and stop_event.is_set():
        logger.warning(f"STOP signal received before preparing row {row_index + 2}")
        results['stopped'] = True
        driver.quit()
        return row_index

    next_action = prepare_for_next_row(driver, excel_processor, row_index)

    if next_action == "duplicate":
        return process_duplicate_sequence(
            driver, excel_processor, results,
            row_index, total_rows, stop_event
        )
    elif next_action == "error":
        logger.error(f"Error preparing for next row after {row_index + 1}")

    return row_index


def process_duplicate_sequence(driver: BrowserWrapper, excel_processor, results,
                               row_index, total_rows, stop_event=None):
    """Process sequence of duplicate rows with stop event support"""
    current_row = row_index

    while current_row + 1 < total_rows:
        if stop_event and stop_event.is_set():
            logger.warning(f"STOP signal received during duplicate sequence at row {current_row + 1}")
            results['stopped'] = True
            driver.quit()
            break

        current_row += 1
        next_row_data = excel_processor.get_row_data(current_row)

        if next_row_data is None:
            logger.warning(f"Next row {current_row + 1} is empty - skipping duplicate")
            break

        next_no_docket = next_row_data.get('No. Docket', 'Unknown')
        log_duplicate_header(current_row + 1, total_rows, next_no_docket)

        if stop_event and stop_event.is_set():
            logger.warning(f"STOP signal received before duplicate row {current_row + 1}")
            results['stopped'] = True
            driver.quit()
            break

        duplicate_success, duplicate_no_docket, duplicate_error = process_duplicate_row_with_retry(
            driver, next_row_data, current_row, stop_event=stop_event
        )

        if stop_event and stop_event.is_set():
            logger.warning(f"STOP signal received after duplicate row {current_row + 1}")
            results['stopped'] = True
            driver.quit()
            break

        if duplicate_success:
            handle_successful_duplicate(results, current_row, duplicate_no_docket)

            if current_row + 1 < total_rows:
                if stop_event and stop_event.is_set():
                    logger.warning(f"STOP signal received before checking next duplicate")
                    results['stopped'] = True
                    driver.quit()
                    break
                next_action = prepare_for_next_row(driver, excel_processor, current_row)
                if next_action != "duplicate":
                    break
            else:
                break
        else:
            handle_failed_duplicate(driver, results, current_row,
                                    duplicate_no_docket, duplicate_error)
            break

    return current_row


def handle_successful_duplicate(results, row_index, no_docket):
    """Handle successful duplicate processing"""
    success_info = create_row_info(row_index + 1, no_docket)
    results['successful_rows'].append(success_info)
    results['last_success_info'] = success_info

    logger.info(f"Row {row_index + 1} successfully processed via duplicate - No. Docket: {no_docket}")
    logger_debug(f"Row {row_index + 1} successfully processed via duplicate - No. Docket: {no_docket}")


def handle_failed_duplicate(driver: BrowserWrapper, results, row_index, no_docket, error_message):
    """Handle failed duplicate processing"""
    if is_max_retry_error(error_message):
        skipped_info = create_error_info(row_index + 1, no_docket, error_message)
        results['skipped_rows'].append(skipped_info)
        logger.warning(f"Row {row_index + 1} skipped after max retries - No. Docket: {no_docket}")
    else:
        failure_info = create_error_info(row_index + 1, no_docket, error_message)
        results['failed_rows'].append(failure_info)
        results['last_failure_info'] = failure_info

    log_failed_duplicate(row_index + 1, no_docket, error_message)
    refresh_and_wait(driver)


def handle_failed_row(driver: BrowserWrapper, results, row_index, no_docket, error_message):
    """Handle failed row processing"""
    if is_max_retry_error(error_message) or "Duplicate Docket" in error_message or "Docket ini sudah pernah dibuat benda uji" in error_message or "No record found for" in error_message:
        skipped_info = create_error_info(row_index + 1, no_docket, error_message)
        results['skipped_rows'].append(skipped_info)
        logger.warning(f"Row {row_index + 1} skipped - No. Docket: {no_docket} - Reason: {error_message}")
    else:
        failure_info = create_error_info(row_index + 1, no_docket, error_message)
        results['failed_rows'].append(failure_info)
        results['last_failure_info'] = failure_info
        input("Press Enter to close the browser...")
        if driver:
            try:
                driver.quit()
            except Exception as e:
                logger.error(f"Error closing driver: {e}")


def cleanup_resources_no_input(driver: BrowserWrapper):
    """Clean up resources without user input (for automated runs)"""
    if driver:
        logger.info("Closing browser...")
        driver.quit()


# Helper functions for better code organization
def create_row_info(index, no_docket):
    """Create row info dictionary"""
    return {'index': index, 'no_docket': no_docket}


def create_error_info(index, no_docket, error):
    """Create error info dictionary"""
    return {'index': index, 'no_docket': no_docket, 'error': error}


def is_max_retry_error(error_message):
    """Check if error is due to max retry attempts"""
    return "after" in error_message and "attempts" in error_message


def log_row_header(row_num, total_rows, no_docket):
    """Log row processing header"""
    logger.info(f"{'='*100}")
    logger.info(f"Processing Row {row_num}/{total_rows} - No. Docket: {no_docket}")
    logger.info(f"{'='*100}")
    logger_debug(f"{'='*100}")


def log_duplicate_header(row_num, total_rows, no_docket):
    """Log duplicate row processing header"""
    logger.info(f"\n{'='*50}")
    logger.info(f"Processing Row {row_num}/{total_rows} (via duplicate) - No. Docket: {no_docket}")
    logger.info(f"{'='*50}")


def log_failed_row(row_num, no_docket, error_message):
    """Log failed row processing"""
    logger.error(f"Row {row_num} processing failed - No. Docket: {no_docket} - Error: {error_message}")
    logger.error(f"Skipped processing row {row_num} - No. Docket: {no_docket} - Error: {'Tidak ada No. Docket / Sudah Pernah diinput'}")
    logger_debug(f"Row {row_num} Skipped - Processing failed - No. Docket: {no_docket} - Error: {'Tidak ada No. Docket / Sudah Pernah diinput'}")


def log_failed_duplicate(row_num, no_docket, error_message):
    """Log failed duplicate processing"""
    logger.error(f"Row {row_num} duplicate processing failed - No. Docket: {no_docket} - Error: {error_message}")
    logger.error(f"Skipped processing row {row_num} - No. Docket: {no_docket} - Error: {'Tidak ada No. Docket / Sudah Pernah diinput'}")
    logger_debug(f"Row {row_num} Skipped - Duplicate Processing failed - No. Docket: {no_docket} - Error: {'Tidak ada No. Docket / Sudah Pernah diinput'}")


# Configuration class for better maintainability
class ProcessingConfig:
    """Configuration class for processing parameters"""
    EXCEL_FILE_PATH = "data.xlsx"
    WAIT_TIMEOUT = 10
    PROCESSING_DELAY = 2
    ERROR_MESSAGE_DUPLICATE = "Tidak ada No. Docket / Sudah Pernah diinput"


def main():
    """Main execution function - original entry point"""
    try:
        script_dir = Path(__file__).parent.parent
        excel_file_path = script_dir / 'Data Input Pengujian' / 'data.xlsx'

        results = run_with_custom_path_and_stop(excel_file_path, stop_event=None)

        if results:
            logger.info("="*60)
            logger.info("📊 FINAL RESULTS:")
            logger.info(f"✅ Successful: {results['successful_rows']}")
            logger.info(f"Failed: {results['failed_rows']}")
            logger.info(f"⏭️ Skipped: {results.get('skipped_rows', 0)}")
            logger.info(f"Stopped: {results.get('stopped', False)}")
            logger.info("="*60)

    except Exception as e:
        logger.error(f"Unexpected error in main: {e}")


def run_with_custom_path_and_stop(excel_path, stop_event=None):
    """
    Run the process with stop event support - COMPLETE IMPLEMENTATION

    Args:
        excel_path: Path to Excel file
        stop_event: threading.Event object for stopping the process

    Returns:
        dict: Results with successful_rows, failed_rows, and stopped status
    """
    driver = None
    excel_processor = None

    try:
        logger.info("="*60)
        logger.info("Starting Rencana Benda Uji process with stop event support")
        logger.info(f"Excel file: {excel_path}")
        logger.info("="*60)

        driver, excel_processor = initialize_components(excel_path)
        if not driver or not excel_processor:
            logger.error("Failed to initialize components")
            return {
                'successful_rows': 0,
                'failed_rows': 0,
                'stopped': False,
                'error': 'Initialization failed',
            }

        if stop_event and stop_event.is_set():
            logger.warning("STOP signal received before login")
            driver.quit()
            return {
                'successful_rows': 0,
                'failed_rows': 0,
                'stopped': True,
            }

        login(driver)

        if stop_event and stop_event.is_set():
            logger.warning("STOP signal received after login")
            driver.quit()
            return {
                'successful_rows': 0,
                'failed_rows': 0,
                'stopped': True,
            }

        results = process_all_rows(driver, excel_processor=excel_processor, stop_event=stop_event)

        return_results = {
            'successful_rows': len(results['successful_rows']),
            'failed_rows': len(results['failed_rows']),
            'skipped_rows': len(results['skipped_rows']),
            'stopped': results.get('stopped', False),
            'details': results,
        }

        log_processing_summary(
            results['successful_rows'],
            results['failed_rows'],
            results['skipped_rows'],
            results['last_success_info'],
            results['last_failure_info'],
        )

        if results.get('stopped'):
            logger.warning("="*60)
            logger.warning("PROCESS STOPPED BY USER")
            logger.warning("="*60)

        return return_results

    except Exception as e:
        logger.error(f"Fatal error in run_with_custom_path_and_stop: {e}")
        import traceback
        logger.error(traceback.format_exc())
        return {
            'successful_rows': 0,
            'failed_rows': 0,
            'stopped': False,
            'error': str(e),
        }

    finally:
        if driver:
            try:
                logger.info("Closing Playwright browser...")
                driver.quit()
                logger.info("Playwright browser closed successfully")
            except Exception as e:
                logger.error(f"Error closing driver: {e}")


if __name__ == "__main__":
    main()