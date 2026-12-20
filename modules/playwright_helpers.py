import re
import time
import logging
try:
    # pyrefly: ignore [missing-import]
    from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError, Error as PlaywrightError
except ImportError:  # pragma: no cover
    raise RuntimeError("playwright is required: pip install playwright && playwright install chromium")
from modules.exceptions import DuplicateDocketException, NoRecordFoundException

logger = logging.getLogger(__name__)


class FieldFillError(Exception):
    """Field/cell Odoo gagal terisi atau gagal terverifikasi setelah semua percobaan."""


class BrowserWrapper:
    """
    Wraps playwright + browser + page into a single object that exposes
    a .quit() method so existing callsites (shutdown_manager, etc.) work
    without modification.
    """

    def __init__(self, playwright, browser, page):
        self._playwright = playwright
        self._browser = browser
        self.page = page

    # --- Selenium-compatible surface ---

    def get(self, url: str):
        self.page.goto(url)

    def maximize_window(self):
        try:
            size = self.page.evaluate("({w: window.screen.width, h: window.screen.height})")
            self.page.set_viewport_size({"width": size["w"], "height": size["h"]})
        except Exception:
            self.page.set_viewport_size({"width": 1920, "height": 1080})

    @property
    def current_url(self) -> str:
        return self.page.url

    def refresh(self):
        self.page.reload()

    def find_elements(self, by, value):
        """Compatibility shim used by a few callsites that still call driver.find_elements."""
        locator = self._build_locator(value, by)
        try:
            return locator.all()
        except Exception:
            return []

    def find_element(self, by, value):
        """Compatibility shim."""
        locator = self._build_locator(value, by)
        return locator

    def execute_script(self, script: str, *args):
        """
        Playwright equivalent for driver.execute_script().
        Only the subset actually used in the codebase is supported.
        """
        # The only patterns used:
        #   "arguments[0].scrollIntoView(...);"  -> scroll_into_view_if_needed
        #   "arguments[0].click();"              -> force click
        if args and "scrollIntoView" in script:
            el = args[0]
            if hasattr(el, "scroll_into_view_if_needed"):
                el.scroll_into_view_if_needed()
            return
        if args and script.strip() in (
            "arguments[0].click();",
            "arguments[0].click()",
        ):
            el = args[0]
            if hasattr(el, "click"):
                el.click(force=True)
            return
        # Generic fallback
        js_args = list(args)
        return self.page.evaluate(script, js_args if js_args else None)

    def quit(self):
        try:
            self._browser.close()
        except Exception as e:
            logger.warning(f"Error closing browser: {e}")
        try:
            self._playwright.stop()
        except Exception as e:
            logger.warning(f"Error stopping playwright: {e}")

    # --- Internal ---

    def _build_locator(self, value: str, by: str):
        by = by.lower()
        if by in ("id", "by.id"):
            return self.page.locator(f"#{value}")
        if by in ("css selector", "by.css_selector"):
            return self.page.locator(value)
        if by in ("xpath", "by.xpath"):
            return self.page.locator(f"xpath={value}")
        if by in ("link text", "by.link_text"):
            return self.page.get_by_text(value, exact=True)
        if by in ("tag name", "by.tag_name"):
            return self.page.locator(value)
        return self.page.locator(value)


def setup_driver(session_token: str = None) -> BrowserWrapper:
    """
    Setup Playwright browser (Chrome/Chromium). Drop-in for Selenium setup_driver().
    
    Args:
        session_token: Optional session token for token-based auth. If provided,
                      sets the token as a cookie before navigating to the app.
    """
    pw = sync_playwright().start()
    browser = pw.chromium.launch(
        channel="chrome",  # uses installed Chrome; falls back to bundled Chromium if absent
        headless=False,
        args=["--no-sandbox", "--disable-dev-shm-usage", "--start-maximized"],
    )
    page = browser.new_page(no_viewport=True)
    
    # If token provided, set it as auth cookie before any navigation
    if session_token:
        logger.info("Setting session token as authentication cookie...")
        # Visit domain first to set cookie
        page.goto("https://rmc.adhimix.web.id/")
        page.context.add_cookies([
            {
                "name": "session_id",
                "value": session_token,
                "domain": "rmc.adhimix.web.id",
                "path": "/",
                "httpOnly": False,
                "secure": False,  # Set True for HTTPS only
                "sameSite": "Lax",
            }
        ])
        logger.info("✓ Session token cookie set successfully")
    
    wrapper = BrowserWrapper(pw, browser, page)
    wrapper.maximize_window()
    return wrapper


# ---------------------------------------------------------------------------
# Timeout helpers
# ---------------------------------------------------------------------------

def _ms(seconds: float) -> int:
    """Convert seconds to milliseconds for Playwright timeouts."""
    return int(seconds * 1000)


LOADING_SELECTORS = [
    "div.blockUI.blockMsg.blockPage",
    "div.blockUI.blockOverlay",
    "div.oe_blockui_spin_container",
]


def wait_for_loading_overlay_to_disappear(driver: BrowserWrapper, timeout: float = 15.0):
    """Tunggu overlay blockUI benar-benar hilang (maks `timeout` detik).

    Versi lama hanya menunggu 500 ms per selector lalu lanjut walau overlay masih tampil,
    sehingga isian dikirim saat Odoo masih memuat/render ulang dan hasilnya blank.
    """
    page = driver.page
    deadline = time.monotonic() + timeout
    try:
        while True:
            for selector in LOADING_SELECTORS:
                remaining = deadline - time.monotonic()
                if remaining <= 0:
                    break
                try:
                    page.wait_for_selector(selector, state="hidden", timeout=_ms(remaining))
                except PlaywrightTimeoutError:
                    pass
            time.sleep(0.5)  # beri waktu overlay berikutnya (RPC lanjutan) untuk muncul
            if not any(page.locator(sel).first.is_visible() for sel in LOADING_SELECTORS):
                return True
            if time.monotonic() >= deadline:
                logger.warning(f"Loading overlay masih tampil setelah {timeout}s, lanjut dengan risiko")
                return False
    except Exception as e:
        logger.warning(f"Error waiting for loading overlay: {e}")
        return False


def is_click_intercepted_error(error_message: str) -> bool:
    """Check if error is due to element click intercepted."""
    error_str = str(error_message).lower()
    return "element click intercepted" in error_str and (
        "blockui" in error_str or "blockoverlay" in error_str
    )


def handle_duplicate_docket_error(driver: BrowserWrapper):
    page = driver.page
    try:
        error_modal = page.locator("div.modal-content.o_error_dialog")
        error_modal.wait_for(state="visible", timeout=1000)
        modal_text = error_modal.inner_text()
        if "Docket ini sudah pernah dibuat benda uji !" in modal_text:
            logger.warning("Detected duplicate docket error!")
            close_btn = error_modal.locator(
                ".modal-footer button.btn-primary, .modal-footer button.btn-secondary"
            ).first
            close_btn.click()
            error_modal.wait_for(state="hidden")
            raise DuplicateDocketException("Docket ini sudah pernah dibuat benda uji !")
    except PlaywrightTimeoutError:
        pass
    except DuplicateDocketException:
        raise
    except Exception as e:
        logger.error(f"An unexpected error occurred while checking for modals: {e}")

def no_record_found(driver: BrowserWrapper, no_docket):
    page = driver.page
    try:
        no_record_selector = "li.o_m2o_no_result a#rel_docket_0_0_0"
        no_record_found = False
        try:
            # Short timeout because we are checking if it appears after typing
            page.wait_for_selector(no_record_selector, state="visible", timeout=1000)
            no_record_found = True
        except:
            no_record_found = False

        if no_record_found:
            logger.warning(f"No record found for '{no_docket}'. Skipping to next.")
            raise NoRecordFoundException(f"No record found for '{no_docket}'. Skipping to next.")
    except PlaywrightTimeoutError:
        pass
    except NoRecordFoundException:
        raise
    except Exception as e:
        logger.error(f"An unexpected error occurred while checking for modals: {e}")
    

def _values_match(actual, expected):
    """Cocok jika sama, mengandung, atau sama secara numerik (Odoo bisa memformat 12 -> 12.00)."""
    a = " ".join(str(actual or "").split())
    e = " ".join(str(expected or "").split())
    if not a:
        return False
    if a.lower() == e.lower() or e.lower() in a.lower():
        return True
    try:
        return abs(float(a.replace(",", "")) - float(e.replace(",", ""))) < 1e-9
    except ValueError:
        return False


def fill_field(driver: BrowserWrapper, locator: str = "", value="", field_name: str = "", retries: int = 3):
    """Isi field form (berbasis ID), commit ke Odoo, verifikasi stabil, ulangi jika blank."""
    page = driver.page
    value = str(value)
    logger.info(f"Filling {field_name} field with value: {value}")
    field = page.locator(f"#{locator}")
    last_actual, last_error = "", None

    for attempt in range(1, retries + 1):
        try:
            field.wait_for(state="visible", timeout=10000)
            field.scroll_into_view_if_needed()
            field.click()
            if attempt == 1:
                field.fill(value)
            else:  # percobaan ulang: ketik per karakter agar event Odoo pasti terpicu
                field.fill("")
                field.press_sequentially(value, delay=60)
            field.evaluate("el => el.blur()")   # commit (change) ke Odoo, tanpa bergantung pada klik berikutnya

            # Nilai harus bertahan: baca dua kali, dengan jeda untuk render ulang OWL / onchange
            first = field.input_value()
            time.sleep(0.4)
            last_actual = field.input_value()
            if _values_match(first, value) and _values_match(last_actual, value):
                logger.info(f"{field_name} value entered successfully")
                return
            logger.warning(f"{field_name}: percobaan {attempt}/{retries}, terbaca '{last_actual}' (diharapkan '{value}')")
        except PlaywrightError as e:
            last_error = e
            logger.warning(f"{field_name}: percobaan {attempt}/{retries} gagal: {str(e).splitlines()[0]}")
        time.sleep(0.3 * attempt)

    if last_actual.strip():
        # Ada isi tetapi formatnya beda dari yang diketik (mis. format tanggal/jam lokal Odoo)
        logger.warning(f"{field_name}: nilai terbaca '{last_actual}' berbeda format dari '{value}', dianggap terisi")
        return
    raise FieldFillError(f"Field '{field_name}' ({locator}) tetap blank setelah {retries} percobaan: {last_error}")


def verify_fields_filled(driver: BrowserWrapper, fields):
    """Cek akhir: tidak ada field yang blank (mis. direset onchange Odoo setelah diisi).
    `fields` = iterable of (locator_id, value, field_name)."""
    page = driver.page
    blank = []
    for locator, _value, name in fields:
        try:
            actual = page.locator(f"#{locator}").input_value(timeout=3000)
        except PlaywrightError:
            actual = ""
        if not str(actual).strip():
            blank.append(name or locator)
    if blank:
        raise FieldFillError(f"Field blank setelah pengisian: {blank}")


# ---------------------------------------------------------------------------
# Pemilihan docket (Many2one)
# ---------------------------------------------------------------------------
_DROPDOWN_LINK = "li.o-autocomplete--dropdown-item a.ui-menu-item-wrapper"
_SEARCH_MORE = ("li.o_m2o_dropdown_option_search_more, "
                "li.o-autocomplete--dropdown-item:has-text('Search More')")


def _wait_docket_dropdown(page, docket, timeout_s=10.0, search_more_grace_s=2.0):
    """Tunggu dropdown selesai dimuat. Return (hasil, locator): exact | none | more | timeout."""
    exact = page.locator(_DROPDOWN_LINK).filter(has_text=re.compile(rf"^\s*{re.escape(docket)}\s*$"))
    no_result = page.locator("li.o_m2o_no_result")
    more = page.locator(_SEARCH_MORE)
    deadline = time.monotonic() + timeout_s
    more_seen = None
    while time.monotonic() < deadline:
        if exact.count() > 0:
            return "exact", exact.first
        if no_result.count() > 0:
            return "none", None
        if more.count() > 0:
            # Bisa jadi daftar lama (sebelum hasil pencarian tiba): beri waktu item persis muncul
            more_seen = more_seen or time.monotonic()
            if time.monotonic() - more_seen >= search_more_grace_s:
                return "more", more.first
        time.sleep(0.15)
    return "timeout", None


def _pick_from_search_more_modal(page, docket):
    # Dibatasi ke dalam modal. Selector lama (tr.o_data_row page-wide) bisa mengenai baris
    # tabel benda_uji_ids di form utama dan merusak isinya.
    rows = page.locator("div.modal tr.o_data_row")
    rows.first.wait_for(state="visible", timeout=8000)
    matching = rows.filter(has_text=docket)
    row = matching.first if matching.count() > 0 else rows.first
    row.locator("td.o_data_cell").first.click()
    rows.first.wait_for(state="hidden", timeout=8000)


def select_docket(driver: BrowserWrapper, no_docket, field_id: str = "rel_docket_0", retries: int = 3):
    """Isi dan PILIH docket dari dropdown Many2one, lalu verifikasi field benar-benar terisi.

    Raise NoRecordFoundException / DuplicateDocketException seperti sebelumnya,
    dan FieldFillError jika docket tidak berhasil dipilih.
    """
    page = driver.page
    docket = str(no_docket).strip()
    field = page.locator(f"#{field_id}")
    last_error = None

    for attempt in range(1, retries + 1):
        try:
            field.wait_for(state="visible", timeout=10000)
            field.scroll_into_view_if_needed()
            field.click()
            if attempt == 1:
                field.fill(docket)
            else:
                field.fill("")
                field.press_sequentially(docket, delay=80)

            outcome, target = _wait_docket_dropdown(page, docket)
            if outcome == "none":
                logger.warning(f"No record found for '{docket}'. Skipping to next.")
                raise NoRecordFoundException(f"No record found for '{docket}'. Skipping to next.")
            if outcome == "exact":
                logger.info(f"Found {docket} in autocomplete dropdown")
                target.click()           # klik item yang COCOK, bukan item pertama (#..._0_0_0)
            elif outcome == "more":
                logger.info(f"'{docket}' tidak persis di dropdown, memakai 'Search More...'")
                target.click()
                _pick_from_search_more_modal(page, docket)
            else:
                raise ValueError("dropdown docket tidak muncul/selesai dimuat")

            handle_duplicate_docket_error(driver)   # raise DuplicateDocketException bila perlu

            deadline = time.monotonic() + 5
            while time.monotonic() < deadline:       # verifikasi Many2one benar-benar terisi
                if docket.lower() in field.input_value().lower():
                    wait_for_loading_overlay_to_disappear(driver)
                    return
                time.sleep(0.15)
            raise ValueError(f"field docket tidak berisi '{docket}' setelah dipilih")

        except (DuplicateDocketException, NoRecordFoundException):
            raise
        except (PlaywrightError, ValueError) as e:
            last_error = e
            logger.warning(f"Docket '{docket}': percobaan {attempt}/{retries} gagal: {str(e).splitlines()[0]}")
            time.sleep(0.5 * attempt)

    raise FieldFillError(f"Docket '{docket}' gagal dipilih setelah {retries} percobaan: {last_error}")


def select_first_row_in_modal_and_confirm(
    driver: BrowserWrapper,
    row_text: str | None = None,
    absolute_xpath: str | None = None,
):
    """Select first row in modal and confirm selection."""
    page = driver.page
    max_attempts = 1
    last_error = None

    for attempt in range(1, max_attempts + 1):
        try:
            # Find visible modal
            modal_sel = "div.modal.show, div.modal.in, div.modal-content, div.modal[style*='display: block']"
            modal = page.locator(modal_sel).last
            modal.wait_for(state="visible")

            # Find table in modal
            table = None
            for selector in [
                ".modal-content table.o_list_view",
                ".modal-content table.table.o_list_view",
                ".modal-content table.table-condensed.table-striped.o_list_view",
            ]:
                t = modal.locator(selector)
                if t.count() > 0:
                    table = t.first
                    break

            if table is None:
                t = modal.locator("xpath=.//table[contains(@class,'o_list_view')]")
                if t.count() == 0:
                    raise Exception("No list table found inside modal")
                table = t.first

            target_row = None

            # Search by row_text
            if row_text:
                row_xpath = f"xpath=.//tbody/tr[.//td[contains(normalize-space(), \"{row_text}\")] or contains(normalize-space(), \"{row_text}\") or contains(., \"{row_text}\")]"
                matching = table.locator(row_xpath)
                if matching.count() > 0:
                    target_row = matching.first

            # Fallback to absolute xpath
            if target_row is None and absolute_xpath:
                t = page.locator(f"xpath={absolute_xpath}")
                if t.count() > 0:
                    target_row = t.first

            # Fallback to first row
            if target_row is None:
                rows = table.locator("tbody tr")
                if rows.count() == 0:
                    raise Exception("No rows found inside the modal list view")
                target_row = rows.first

            # Scroll and click
            target_row.scroll_into_view_if_needed()
            time.sleep(0.05)

            # Find clickable element
            clickable = None
            for sel in [
                "td.o_list_record_selector input",
                "td.o_list_record_selector",
                "td a",
                "td",
            ]:
                c = target_row.locator(sel)
                if c.count() > 0:
                    clickable = c.first
                    break

            if clickable is None:
                clickable = target_row

            try:
                clickable.click()
            except PlaywrightError:
                clickable.click(force=True)

            # Click Select button
            try:
                select_btn = modal.locator(".modal-footer .btn.btn-primary, .modal-footer .o_select_button").first
                if select_btn.count() > 0:
                    try:
                        select_btn.click()
                    except PlaywrightError:
                        select_btn.click(force=True)
            except Exception:
                pass

            # Wait for modal to disappear
            gone_sel = "div.modal.show, div.modal.in, div.modal[style*='display: block']"
            try:
                page.wait_for_selector(gone_sel, state="hidden", timeout=5000)
            except PlaywrightTimeoutError:
                # Check if modal is already gone
                if page.locator(gone_sel).count() == 0:
                    return
            return

        except Exception as e:
            last_error = e
            logger.info(f"Retry selecting row in modal due to transient error: {e} (attempt {attempt}/{max_attempts})")
            time.sleep(0.2)
            continue

    # Check if modal is gone
    gone_sel = "div.modal.show, div.modal.in, div.modal[style*='display: block']"
    if page.locator(gone_sel).count() == 0:
        logger.info("Modal no longer visible; treating selection as successful.")
        return

    logger.error(f"Failed selecting row in modal after {max_attempts} attempts: {last_error}")
    if last_error is not None:
        raise last_error
    raise Exception("Failed selecting row in modal")


_DELETE_BTN = "div[name='benda_uji_ids'] td.o_list_record_remove button"


def _delete_one(page, which="last"):
    """Hapus satu baris dan tunggu sampai jumlah tombol benar-benar berkurang."""
    buttons = page.locator(_DELETE_BTN)
    before = buttons.count()
    if before == 0:
        return False
    btn = buttons.last if which == "last" else buttons.first
    btn.scroll_into_view_if_needed()
    btn.click()
    deadline = time.monotonic() + 5
    while time.monotonic() < deadline:
        if page.locator(_DELETE_BTN).count() < before:
            return True
        time.sleep(0.1)
    raise PlaywrightTimeoutError("baris tidak berkurang setelah klik hapus")


def quick_delete_all(driver: BrowserWrapper):
    """Delete all rows of benda_uji_ids by clicking delete buttons."""
    page = driver.page
    deleted_count = 0
    try:
        while _delete_one(page, "first"):
            deleted_count += 1
        logger.info(f"Quick delete: {deleted_count} rows deleted!")
    except Exception as e:
        logger.error(f"Error in quick_delete_all: {e}")
    return deleted_count


def quick_delete_excess_rows(driver: BrowserWrapper, rows_to_delete: int):
    """Delete specific number of excess rows starting from the last row."""
    page = driver.page
    deleted_count = 0
    try:
        for _ in range(rows_to_delete):
            if not _delete_one(page, "last"):
                break
            deleted_count += 1
        logger.info(f"Quick delete excess: {deleted_count} rows deleted from bottom!")
    except Exception as e:
        logger.error(f"Error in quick_delete_excess_rows: {e}")
    return deleted_count