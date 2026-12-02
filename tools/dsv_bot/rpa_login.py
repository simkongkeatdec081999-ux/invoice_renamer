"""
myDSV login bot (Playwright).

Runs as a standalone process. Credentials are read from environment
variables (DSV_USER / DSV_PASS) so they never appear in the process list.
Emits one JSON object per line on stdout so the Streamlit UI can show
live progress.
"""
import argparse
import json
import re
import os
import shutil
import subprocess
import sys
import time
from pathlib import Path

try:  # optional: lets the CLI read DSV_USER / DSV_PASS from .env
    from dotenv import load_dotenv
    load_dotenv(Path(__file__).parent / ".env")
except ImportError:
    pass

from playwright.sync_api import TimeoutError as PWTimeout
from playwright.sync_api import sync_playwright

START_URL = "https://mydsv.com"
DL_DIR = Path("downloads")   # set from --downloads in run()

# Selector lists are tried in order. If DSV changes its login page,
# just add/adjust selectors here.
SEL_COOKIE = [
    # Cookie Information popup: the green "OK" button (exact text, any case)
    "button:text-matches('^ *ok *$', 'i')",
    "[role=button]:text-matches('^ *ok *$', 'i')",
    "a:text-matches('^ *ok *$', 'i')",
    "#coi-banner-accept",
    "#onetrust-accept-btn-handler",
    "button:has-text('Accept all')",
    "button:has-text('Accept All')",
    "button:has-text('Allow all')",
    "button:has-text('Accept')",
]
SEL_LOGIN_BTN = [
    "button:text-matches('^ *log ?in *$', 'i')",
    "a:text-matches('^ *log ?in *$', 'i')",
    "[role=button]:text-matches('^ *log ?in *$', 'i')",
    "a:has-text('Login')",
    "button:has-text('Login')",
    "[role=button]:has-text('Login')",
    "a:has-text('Log in')",
    "button:has-text('Log in')",
]
SEL_USER = [
    "input[type=email]",
    "input[name=username]",
    "input[name=email]",
    "input[name=loginfmt]",
    "input[autocomplete=username]",
    "#username",
    "#email",
    "#signInName",
    "input[type=text]",
]
SEL_PASS = [
    "input[type=password]",
    "input[name=password]",
    "#password",
]
SEL_SUBMIT = [
    "button[type=submit]",
    "input[type=submit]",
    "button:has-text('Next')",
    "button:has-text('Continue')",
    "button:has-text('Sign in')",
    "button:has-text('Log in')",
    "button:has-text('Login')",
]
SEL_LOGGED_IN = [
    "text=Shipment Overview",
    "a:has-text('Logout')",
    "button:has-text('Logout')",
    "a:has-text('Log out')",
    "button:has-text('Log out')",
    "a:has-text('Sign out')",
    "button:has-text('Sign out')",
    "[data-testid*=user-menu]",
]
SEL_TUTORIAL = [
    "text=/Welcome to myDSV/i",
    "text=/Get started with a tutorial/i",
]
SEL_TUTORIAL_CANCEL = [
    "button:text-matches('^ *cancel *$', 'i')",
    "[role=button]:text-matches('^ *cancel *$', 'i')",
    "a:text-matches('^ *cancel *$', 'i')",
]
SEL_SIDEBAR_SHIPMENTS = [
    "nav a:text-matches('^ *shipments *$', 'i')",
    "a:text-matches('^ *shipments *$', 'i')",
    "[role=link]:text-matches('^ *shipments *$', 'i')",
    "li:text-matches('^ *shipments *$', 'i')",
]
SEL_SHIPMENT_SEARCH = [
    "input[placeholder*='earch' i]",
    "input[type=search]",
    "input[type=text]",
]
SEL_HEADER_SEARCH = [
    "input[placeholder*='multiple shipments' i]",
    "input[placeholder*='Search for' i]",
]
SEL_SEARCH_BTN = [
    "button:text-matches('^ *search *$', 'i')",
    "[role=button]:text-matches('^ *search *$', 'i')",
]
SEL_DETAILS_PAGE = [
    "text=/Shipment Progress/i",
    "[role=tab]:text-matches('^ *summary *$', 'i')",
    "a:text-matches('^ *track & trace *$', 'i')",
]
SEL_DOCS_TAB = [
    "[role=tab]:text-matches('^ *documents *$', 'i')",
    "a:text-matches('^ *documents *$', 'i')",
    "button:text-matches('^ *documents *$', 'i')",
    "li:text-matches('^ *documents *$', 'i')",
    "div:text-matches('^ *documents *$', 'i')",
    "span:text-matches('^ *documents *$', 'i')",
]
SEL_DOWNLOAD_ONE_PDF = [
    "button:text-matches('^ *download into one pdf *$', 'i')",
    "a:text-matches('^ *download into one pdf *$', 'i')",
    "[role=button]:text-matches('^ *download into one pdf *$', 'i')",
    "span:text-matches('^ *download into one pdf *$', 'i')",
    "text=/download into one pdf/i",
]
SEL_MERGE_DIALOG = [
    "text=/Merge into PDF file/i",
]
SEL_MERGE_BTN = [
    "button:text-matches('^ *merge *$', 'i')",
    "[role=button]:text-matches('^ *merge *$', 'i')",
    "a:text-matches('^ *merge *$', 'i')",
]
SEL_ERROR = [
    "[role=alert]",
    ".error",
    ".error-message",
    "[class*=error]:visible",
    "text=/incorrect|invalid|wrong|failed|locked/i",
]


def emit(kind, **kw):
    print(json.dumps({"type": kind, **kw}), flush=True)


def log(msg):
    emit("log", msg=msg, ts=time.strftime("%H:%M:%S"))


def settle(page, timeout_ms=15000):
    """Wait for the page to go idle, but never raise (busy sites may never reach 'networkidle')."""
    try:
        page.wait_for_load_state("networkidle", timeout=timeout_ms)
    except Exception:
        pass


def visible_match(target, sel):
    """Return the first *visible* element matching sel (checks every match)."""
    try:
        loc = target.locator(sel)
        for i in range(min(loc.count(), 20)):
            el = loc.nth(i)
            if el.is_visible():
                return el
    except Exception:
        pass
    return None


def find_visible(page, selectors, timeout_ms=15000):
    """Poll all selectors until one has a visible match; return that locator."""
    deadline = time.time() + timeout_ms / 1000
    while time.time() < deadline:
        for sel in selectors:
            el = visible_match(page, sel)
            if el:
                return el
        page.wait_for_timeout(250)
    return None


def try_click(page, selectors, timeout_ms=3000):
    loc = find_visible(page, selectors, timeout_ms)
    if loc:
        loc.click()
        return True
    return False


def accept_cookies(page, wait_ms=10000):
    """Wait for the cookie popup, click OK (also checks iframes), confirm it closed."""
    deadline = time.time() + wait_ms / 1000
    while time.time() < deadline:
        for target in [page] + list(page.frames):
            for sel in SEL_COOKIE:
                try:
                    loc = target.locator(sel).first
                    if loc.is_visible():
                        loc.click()
                        page.wait_for_timeout(800)
                        return True
                except Exception:
                    pass
        page.wait_for_timeout(300)
    return False


def click_login(page, context, timeout_ms):
    """Click the Login button (top right). Returns the page that shows the login form."""
    # make sure no cookie overlay is still blocking clicks
    for _ in range(10):
        if not find_visible(page, SEL_COOKIE, 300):
            break
        accept_cookies(page, 1500)

    btn = find_visible(page, SEL_LOGIN_BTN, 10000)
    if not btn:
        raise RuntimeError("Login button not found on home page.")
    btn.scroll_into_view_if_needed()

    start_url = page.url
    pages_before = len(context.pages)
    for attempt, mode in enumerate(("normal", "force", "js"), 1):
        log(f"Clicking Login (attempt {attempt}, {mode}).")
        try:
            if mode == "normal":
                btn.click(timeout=5000)
            elif mode == "force":
                btn.click(force=True, timeout=5000)
            else:
                btn.evaluate("el => el.click()")
        except Exception as e:
            log(f"  click failed: {str(e).splitlines()[0]}")
            continue
        # wait for navigation, new tab, or a login form to appear
        end = time.time() + 8
        while time.time() < end:
            page.wait_for_timeout(400)
            if len(context.pages) > pages_before:
                page = context.pages[-1]
                page.wait_for_load_state("domcontentloaded")
                return page
            if page.url != start_url or find_visible(page, SEL_USER + SEL_PASS, 300):
                return page
    raise RuntimeError("Clicked Login but the login page never opened.")


def tutorial_visible(page):
    return any(visible_match(t, sel) for t in [page] + list(page.frames)
               for sel in SEL_TUTORIAL)


def dismiss_tutorial(page, wait_ms=15000):
    """After login: if the 'Welcome to myDSV' tutorial popup shows, click Cancel."""
    deadline = time.time() + wait_ms / 1000
    while time.time() < deadline and not tutorial_visible(page):
        page.wait_for_timeout(300)
    if not tutorial_visible(page):
        return False
    log("Tutorial popup detected.")
    page.wait_for_timeout(500)  # let the open animation finish

    for attempt in range(1, 4):
        # find a visible Cancel button in the page or any iframe
        btn = None
        for t in [page] + list(page.frames):
            for sel in SEL_TUTORIAL_CANCEL:
                btn = visible_match(t, sel)
                if btn:
                    break
            if btn:
                break
        if not btn:
            try:
                cand = page.get_by_role("button", name="Cancel", exact=True)
                if cand.count() and cand.first.is_visible():
                    btn = cand.first
            except Exception:
                pass
        if btn:
            mode = ("normal", "force", "js")[attempt - 1]
            log(f"Clicking Cancel (attempt {attempt}, {mode}).")
            try:
                if mode == "normal":
                    btn.click(timeout=4000)
                elif mode == "force":
                    btn.click(force=True, timeout=4000)
                else:
                    btn.evaluate("el => el.click()")
            except Exception as e:
                log(f"  click failed: {str(e).splitlines()[0]}")
        else:
            log("Cancel button not found; pressing Escape.")
            page.keyboard.press("Escape")
        page.wait_for_timeout(1000)
        if not tutorial_visible(page):
            return True
    return not tutorial_visible(page)


def list_inputs(page):
    """Visible text-like inputs with their position (for picking + debugging)."""
    out = []
    loc = page.locator("input:not([type=hidden]):not([type=checkbox]):not([type=radio])"
                       ":not([type=password])")
    for i in range(min(loc.count(), 30)):
        el = loc.nth(i)
        try:
            if not el.is_visible():
                continue
            bb = el.bounding_box()
            if not bb:
                continue
            out.append({"el": el, "x": bb["x"], "y": bb["y"], "w": bb["width"],
                        "ph": el.get_attribute("placeholder") or ""})
        except Exception:
            pass
    return out


def pick_shipment_search_box(page, timeout_ms=15000):
    """The search field of the Shipments page: below the top bar, widest one."""
    deadline = time.time() + timeout_ms / 1000
    while time.time() < deadline:
        cands = [c for c in list_inputs(page)
                 if "multiple shipments" not in c["ph"].lower() and c["y"] > 100]
        if cands:
            cands.sort(key=lambda c: (c["y"], -c["w"]))  # topmost, then widest
            return cands[0]["el"]
        page.wait_for_timeout(500)
    return None


def type_into(page, box, text):
    """Type like a user (fires the key events React/Angular apps listen to)."""
    for attempt in range(3):
        box.click()
        box.press("Control+A")
        box.press("Delete")
        box.press_sequentially(text, delay=60)
        page.wait_for_timeout(300)
        if box.input_value().strip() == text:
            return True
        log(f"  search box shows {box.input_value()!r}, retrying…")
    return False


PASTE_KEY = "Meta+V" if sys.platform == "darwin" else "Control+V"


def paste_into(page, box, text, secret=False):
    """Copy `text` to the clipboard and paste it into `box` (instead of box.fill()).

    1) real clipboard + Ctrl+V (Cmd+V on macOS)
    2) fallback: dispatch a synthetic 'paste' event carrying the text
    The clipboard is cleared afterwards so a password does not stay in it.
    """
    shown = "*" * len(text) if secret else repr(text)
    for attempt in (1, 2, 3):
        box.click()
        box.press("Control+A")
        box.press("Delete")
        try:
            page.evaluate("t => navigator.clipboard.writeText(t)", text)   # COPY
            box.press(PASTE_KEY)                                           # PASTE
        except Exception as e:
            log(f"  clipboard paste failed ({str(e).splitlines()[0]}), using paste event.")
            box.evaluate(
                """(el, t) => {
                    el.focus();
                    const dt = new DataTransfer();
                    dt.setData('text/plain', t);
                    el.dispatchEvent(new ClipboardEvent('paste',
                        {clipboardData: dt, bubbles: true, cancelable: true}));
                }""", text)
        page.wait_for_timeout(300)
        try:
            if box.input_value() == text:
                break
        except Exception:
            pass
        log(f"  paste attempt {attempt} did not match ({shown}), retrying…")
    else:
        try:
            page.evaluate("navigator.clipboard.writeText('')")
        except Exception:
            pass
        return False
    try:
        page.evaluate("navigator.clipboard.writeText('')")   # wipe clipboard
    except Exception:
        pass
    return True


def search_shipment_and_open_documents(page, context, outdir, fcr, inv=""):
    """Shipments page -> search FCR/shipment no. -> click Documents of that result."""
    fcr = "".join(c for c in fcr.strip() if c.isalnum() or c in "-_")
    info = {"fcr": fcr, "found": False, "documents": None, "clicked": False}

    link_sels = [f"a:has-text('{fcr}')", f"[role=link]:has-text('{fcr}')",
                 f"button:has-text('{fcr}')"]
    row_link = None

    # ---- Route 1: top search bar ("Search for multiple shipments using , or ;") ----
    if dismiss_tutorial(page, 1500):
        log("Tutorial popup closed.")
    top = find_visible(page, SEL_HEADER_SEARCH, 10000)
    if top:
        log(f"Typing {fcr} into the top search bar.")
        if type_into(page, top, fcr):
            snap(page, outdir, "06a_typed")
            btn = find_visible(page, SEL_SEARCH_BTN, 3000)
            if btn:
                log("Clicking Search button.")
                btn.click()
            else:
                log("Search button not found; pressing Enter.")
                top.press("Enter")
            settle(page)
            row_link = find_visible(page, link_sels, 20000)
        else:
            log("Could not type into the top search bar.")
    else:
        log("Top search bar not found.")

    # ---- Route 2 (fallback): Shipments page search box ----
    if not row_link:
        log("No result yet - trying the Shipments page search box.")
        nav = find_visible(page, SEL_SIDEBAR_SHIPMENTS, 10000)
        if nav:
            nav.click()
            settle(page)
            find_visible(page, ["button:has-text('Filters')"], 15000)
            page.wait_for_timeout(1000)
            dismiss_tutorial(page, 1500)
            for c in list_inputs(page):
                log(f"  input found: placeholder={c['ph']!r} x={int(c['x'])} y={int(c['y'])}")
            box = pick_shipment_search_box(page)
            if box and type_into(page, box, fcr):
                snap(page, outdir, "06b_typed_shipments_page")
                box.press("Enter")
                settle(page)
                row_link = find_visible(page, link_sels, 20000)
    snap(page, outdir, "06_search_result")
    if not row_link:
        log(f"No result found for {fcr}.")
        return info
    info["found"] = True
    log(f"Found shipment {fcr}.")

    # nearest ancestor of the ID link that also contains the Documents field = result card
    card = row_link.locator("xpath=ancestor::*[contains(normalize-space(.),'Documents')][1]")
    label = card.get_by_text("Documents", exact=True).first
    if label.count() == 0:
        log("Documents column not found in the result.")
        return info
    box_el = label.locator("xpath=..")
    text = box_el.inner_text().replace("Documents", "").strip()
    info["documents"] = text or "-"
    log(f"Documents field shows: {info['documents']!r}")

    # Always click the "Documents" label of the result (as requested), even if it shows '-'
    log("Clicking Documents.")
    pages_before = len(context.pages)
    label.scroll_into_view_if_needed()
    try:
        label.click(timeout=5000)
    except Exception:
        try:
            label.click(force=True, timeout=5000)
        except Exception:
            label.evaluate("el => el.click()")
    info["clicked"] = True
    page.wait_for_timeout(1500)
    if len(context.pages) > pages_before:       # details opened in a new tab
        page = context.pages[-1]
        page.wait_for_load_state("domcontentloaded")
        log(f"Opened in new tab: {page.url}")

    # Make sure we are on the Shipment details page; otherwise open it via the shipment ID
    if not find_visible(page, SEL_DETAILS_PAGE, 8000):
        log("Details page not open yet - clicking the shipment ID.")
        try:
            row_link.click(timeout=5000)
        except Exception:
            row_link.click(force=True)
        settle(page)
        find_visible(page, SEL_DETAILS_PAGE, 15000)
    snap(page, outdir, "07_shipment_details")

    # Click the "Documents" tab (Summary | Track & Trace | Goods | Documents)
    log("Clicking the Documents tab.")
    tab = find_visible(page, SEL_DOCS_TAB, 10000)
    if not tab:
        snap(page, outdir, "07_no_documents_tab")
        raise RuntimeError("Documents tab not found on the shipment details page.")
    tab.scroll_into_view_if_needed()
    try:
        tab.click(timeout=5000)
    except Exception:
        try:
            tab.click(force=True, timeout=5000)
        except Exception:
            tab.evaluate("el => el.click()")
    settle(page)
    page.wait_for_timeout(2000)
    info["tab_clicked"] = True
    snap(page, outdir, "08_documents_tab")
    log("Documents tab opened.")

    doc_type = os.environ.get("DSV_DOC_TYPE", "FCC").strip()
    if doc_type:
        res = select_type_and_download(page, context, outdir, doc_type, inv)
        info["selected"] = res["selected"]
        info["download"] = res["download"]
    return info


def set_checkbox(el, want):
    """Make a (possibly custom-styled) checkbox checked/unchecked."""
    try:
        if el.is_checked() == want:
            return True
    except Exception:
        pass
    for how in ("check", "force", "parent", "js"):
        try:
            if how == "check":
                el.set_checked(want, timeout=2000)
            elif how == "force":
                el.set_checked(want, force=True, timeout=2000)
            elif how == "parent":
                el.locator("xpath=..").click(timeout=2000)
            else:
                el.evaluate("e => e.click()")
            if el.is_checked() == want:
                return True
        except Exception:
            pass
    return False


CHECKBOX_SEL = "input[type=checkbox], [role=checkbox], mat-checkbox"


def row_checkbox_state(row):
    """True/False if readable, None if the checkbox state can't be determined."""
    try:
        inp = row.locator("input[type=checkbox]").first
        if inp.count():
            return inp.is_checked()
        rc = row.locator("[role=checkbox]").first
        if rc.count():
            v = rc.get_attribute("aria-checked")
            if v in ("true", "false"):
                return v == "true"
    except Exception:
        pass
    return None


def tick_row_checkbox(page, row):
    """Tick the checkbox inside one attachment row. Returns True if ticked/likely ticked."""
    row.scroll_into_view_if_needed()
    if row_checkbox_state(row) is True:
        log("  checkbox already ticked.")
        return True

    # 1) real / ARIA checkbox element
    cb = row.locator(CHECKBOX_SEL).first
    if cb.count():
        if set_checkbox(cb, True):
            return True
        log("  standard tick failed, trying click on its label/parent.")
        for sel in ("xpath=ancestor::label[1]", "xpath=.."):
            try:
                cb.locator(sel).click(timeout=2000)
                page.wait_for_timeout(300)
                if row_checkbox_state(row) is not False:
                    return True
            except Exception:
                pass

    # 2) custom-drawn checkbox: click the small square at the left of the row
    pos = row.evaluate("""row => {
        const rb = row.getBoundingClientRect();
        let best = null;
        for (const e of row.querySelectorAll('*')) {
            const r = e.getBoundingClientRect();
            if (r.width >= 12 && r.width <= 36 && Math.abs(r.width - r.height) <= 5
                && r.left < rb.left + 150 && r.height > 0) {
                if (!best || r.left < best.left) best = r;
            }
        }
        return best ? [best.left + best.width / 2, best.top + best.height / 2] : null;
    }""")
    if pos:
        log(f"  clicking checkbox square at x={int(pos[0])}, y={int(pos[1])}.")
        page.mouse.click(pos[0], pos[1])
        page.wait_for_timeout(400)
        return row_checkbox_state(row) is not False
    return False


def find_merge_button(page, timeout_ms=10000):
    """Locate the 'Merge' button of the 'Merge into PDF file' popup, however it is built."""
    rx = re.compile(r"^\s*merge\s*$", re.I)
    deadline = time.time() + timeout_ms / 1000
    while time.time() < deadline:
        # a) proper button by accessible name
        try:
            c = page.get_by_role("button", name=rx)
            for i in range(c.count()):
                if c.nth(i).is_visible():
                    return c.nth(i)
        except Exception:
            pass
        # b) input buttons with value "Merge"
        for sel in ("input[type=button][value='Merge' i]", "input[type=submit][value='Merge' i]"):
            el = visible_match(page, sel)
            if el:
                return el
        # c) our selector list (button / role=button / a)
        for sel in SEL_MERGE_BTN:
            el = visible_match(page, sel)
            if el:
                return el
        # d) any element whose whole text is just "Merge" (div/span/etc.) - last one wins
        try:
            c = page.get_by_text(rx)
            vis = [c.nth(i) for i in range(min(c.count(), 10)) if c.nth(i).is_visible()]
            if vis:
                return vis[-1]
        except Exception:
            pass
        # e) inside the popup: the right-most clickable thing that is not Cancel / close
        try:
            title = page.get_by_text(re.compile(r"Merge into PDF file", re.I)).first
            dlg = title.locator("xpath=ancestor::*[.//*[normalize-space(text())='Cancel']][1]")
            items = dlg.locator("button, [role=button], a, input[type=button], input[type=submit]")
            best, bx = None, -1
            for i in range(min(items.count(), 20)):
                it = items.nth(i)
                if not it.is_visible():
                    continue
                txt = (it.inner_text() or it.get_attribute("value") or "").strip().lower()
                if txt in ("cancel", "") or txt == "x":
                    continue
                bb = it.bounding_box()
                if bb and bb["x"] > bx:
                    best, bx = it, bb["x"]
            if best:
                return best
        except Exception:
            pass
        page.wait_for_timeout(300)
    return None


def log_popup_contents(page):
    """Debug: list the clickable things in the popup."""
    try:
        title = page.get_by_text(re.compile(r"Merge into PDF file", re.I)).first
        dlg = title.locator("xpath=ancestor::*[.//*[normalize-space(text())='Cancel']][1]")
        items = dlg.locator("button, [role=button], a, input, [class*=btn], [class*=button]")
        for i in range(min(items.count(), 15)):
            it = items.nth(i)
            if it.is_visible():
                tag = it.evaluate("e => e.tagName.toLowerCase()")
                txt = (it.inner_text() or it.get_attribute("value") or "").strip()[:30]
                log(f"  popup item: <{tag}> {txt!r}")
    except Exception as e:
        log(f"  could not list popup items: {str(e).splitlines()[0]}")


def unique_path(folder, filename, inv=""):
    """<name>_<inv>.<ext> in folder; adds ' (1)', ' (2)'... if that file already exists."""
    stem, ext = os.path.splitext(filename)
    bad = set('\\/:*?"<>|')
    inv = "".join(c for c in inv if c not in bad).strip()
    if inv:
        stem = f"{stem}_{inv}"
    dest = Path(folder) / f"{stem}{ext}"
    n = 1
    while dest.exists():
        dest = Path(folder) / f"{stem} ({n}){ext}"
        n += 1
    return dest


def select_type_and_download(page, context, outdir, doc_type, inv=""):
    """Tick the attachment whose TYPE is doc_type (e.g. FCC),
    click 'Download into one PDF' and save the file."""
    result = {"selected": False, "download": None}
    find_visible(page, ["text=/^ *Attachments *$/"], 10000)
    page.wait_for_timeout(1000)

    # find the row whose TYPE ends with the wanted type (e.g. attachments.type.FCC)
    rx = re.compile(r"type[.]" + re.escape(doc_type) + r"\s*$", re.I)
    type_el = None
    cand = page.get_by_text(rx)
    for i in range(min(cand.count(), 20)):
        if cand.nth(i).is_visible():
            type_el = cand.nth(i)
            break
    if not type_el:
        snap(page, outdir, "09_type_not_found")
        log(f"No attachment with TYPE '{doc_type}' found.")
        return result
    log(f"Found attachment row with TYPE {doc_type}.")

    # the row = nearest ancestor that also holds the 'File name' label
    row = type_el.locator("xpath=ancestor::*[contains(normalize-space(.),'File name')][1]")

    # untick every other row first (so only the wanted file is downloaded)
    others = page.locator(CHECKBOX_SEL)
    try:
        row_handle = row.element_handle()
        for i in range(min(others.count(), 50)):
            cb = others.nth(i)
            inside = cb.evaluate("(e, r) => r.contains(e)", row_handle)
            if not inside:
                try:
                    if cb.is_checked():
                        set_checkbox(cb, False)
                except Exception:
                    pass
    except Exception:
        pass

    # TICK the checkbox of the wanted row
    log(f"Ticking the checkbox of the {doc_type} row.")
    if not tick_row_checkbox(page, row):
        snap(page, outdir, "09_checkbox_failed")
        raise RuntimeError("Could not tick the checkbox of the attachment.")
    result["selected"] = True
    page.wait_for_timeout(500)
    snap(page, outdir, "09_selected")

    # CLICK Download into one PDF
    btn = find_visible(page, SEL_DOWNLOAD_ONE_PDF, 10000)
    if not btn:
        snap(page, outdir, "09_no_download_button")
        raise RuntimeError("'Download into one PDF' button not found.")
    dl_dir = Path(DL_DIR)
    dl_dir.mkdir(parents=True, exist_ok=True)
    log("Clicking 'Download into one PDF'.")
    btn.scroll_into_view_if_needed()
    pages_before = len(context.pages)
    stamp = time.strftime("%Y%m%d_%H%M%S")
    got = []

    def on_download(d):                      # a real function (not list.append) for Playwright
        got.append(d)

    page.on("download", on_download)         # catches the download whenever it starts

    try:
        btn.click(timeout=5000)
    except Exception:
        btn.click(force=True, timeout=5000)

    # A "Merge into PDF file" popup opens: click Merge to start the download
    log("Waiting for the 'Merge into PDF file' popup.")
    end = time.time() + 10
    while time.time() < end and not got and not find_visible(page, SEL_MERGE_DIALOG, 300):
        page.wait_for_timeout(300)
    if not got and find_visible(page, SEL_MERGE_DIALOG, 500):
        log("Merge popup open.")
        page.wait_for_timeout(500)
        snap(page, outdir, "09b_merge_popup")
        merge = find_merge_button(page, 10000)
        if not merge:
            snap(page, outdir, "09b_no_merge_button")
            log_popup_contents(page)
            raise RuntimeError("'Merge' button not found in the popup.")
        log("Clicking Merge.")
        clicked = False
        for how in ("normal", "force", "mouse", "js"):
            try:
                if how == "normal":
                    merge.click(timeout=4000)
                elif how == "force":
                    merge.click(force=True, timeout=4000)
                elif how == "mouse":
                    bb = merge.bounding_box()
                    page.mouse.click(bb["x"] + bb["width"] / 2, bb["y"] + bb["height"] / 2)
                else:
                    merge.evaluate("el => el.click()")
                clicked = True
            except Exception as e:
                log(f"  Merge click ({how}) failed: {str(e).splitlines()[0]}")
            if clicked:
                break
            
    elif not got:
        log("Merge popup did not appear.")

    # wait for the file
    end = time.time() + 60
    while time.time() < end and not got:
        page.wait_for_timeout(500)
    if got:
        dl = got[0]
        dest = unique_path(dl_dir, dl.suggested_filename, inv)
        dl.save_as(str(dest))
        result["download"] = str(dest)
        log(f"Downloaded: {dest.name}")
        emit("download", path=str(dest), name=dest.name)
    else:
        # maybe the merged PDF opened in a new tab instead of downloading
        if len(context.pages) > pages_before:
            newp = context.pages[-1]
            url = newp.url
            log(f"PDF opened in a new tab: {url[:80]}")
            try:
                body = context.request.get(url).body()
                if body[:4] == b"%PDF":
                    dest = unique_path(dl_dir, f"{doc_type}.pdf", inv)
                    dest.write_bytes(body)
                    result["download"] = str(dest)
                    log(f"Saved PDF: {dest.name}")
                    emit("download", path=str(dest), name=dest.name)
            except Exception as e:
                log(f"  could not save PDF from tab: {str(e).splitlines()[0]}")
        if not result["download"]:
            snap(page, outdir, "10_no_download_event")
            log("No file download detected - see 10_no_download_event screenshot.")
    try:
        page.remove_listener("download", on_download)
    except Exception:
        pass
    return result


def snap(page, outdir, name):
    path = str(Path(outdir) / f"{name}.png")
    try:
        page.screenshot(path=path, full_page=True)
        emit("screenshot", path=path, name=name)
    except Exception as e:
        log(f"screenshot failed: {e}")
    return path


def load_jobs(args):
    """Jobs from --jobs JSON (Excel batch) or from DSV_FCR / DSV_INV (single run)."""
    if args.jobs and Path(args.jobs).exists():
        raw = json.loads(Path(args.jobs).read_text(encoding="utf-8"))
        return [j for j in raw if str(j.get("fcr", "")).strip()]
    fcr = os.environ.get("DSV_FCR", "").strip()
    if fcr:
        return [{"row": 1, "fcr": fcr, "invoice": os.environ.get("DSV_INV", "").strip()}]
    return []


def short_err(e):
    lines = str(e).strip().splitlines()
    return (lines[0] if lines else e.__class__.__name__)[:300]


def ensure_page(page, context):
    """Return a usable page: keep the current one if open, else open a fresh tab."""
    try:
        if page is not None and not page.is_closed():
            return page
    except Exception:
        pass
    log("  page was closed - opening a new tab.")
    return context.new_page()


def reset_to_dashboard(page, context):
    """Close extra tabs and return to the dashboard before the next shipment."""
    page = ensure_page(page, context)
    for pg in list(context.pages):
        if pg is not page:
            try:
                pg.close()
            except Exception:
                pass
    page.goto(START_URL, wait_until="domcontentloaded")
    settle(page, 20000)
    try:
        accept_cookies(page, 2500)
        dismiss_tutorial(page, 4000)
    except Exception as e:
        log(f"  dashboard cleanup skipped: {short_err(e)}")
    return page


def process_job(page, context, outdir, job):
    """Run one shipment. Never raises: every error becomes a 'Failed' result."""
    res = {"row": job.get("row"), "fcr": str(job.get("fcr", "")).strip(),
           "invoice": str(job.get("invoice", "") or "").strip(), "ok": False,
           "status": "Failed", "message": "", "file": ""}
    try:
        fcr = "".join(c for c in res["fcr"] if c.isalnum() or c in "-_")
        inv = res["invoice"]
        res["fcr"] = fcr
        doc_type = os.environ.get("DSV_DOC_TYPE", "FCC").strip()
        job_out = Path(outdir) / (fcr or "unknown")
        job_out.mkdir(parents=True, exist_ok=True)
        if not fcr:
            res.update(status="Skipped", message="Empty FCR number.")
            return res

        info = search_shipment_and_open_documents(page, context, job_out, fcr, inv)
        if not info["found"]:
            res.update(status="Not found", message=f"Shipment {fcr} not found.")
        elif not doc_type:
            res.update(ok=True, status="Done", message="Documents tab opened.")
        elif info.get("download"):
            res.update(ok=True, status="Done", file=info["download"],
                       message=f"Downloaded {Path(info['download']).name}")
        elif info.get("selected"):
            res.update(status="No download", message="Attachment ticked but no file was downloaded.")
        else:
            res.update(status=f"No {doc_type} file",
                       message=f"No attachment of type {doc_type} on this shipment.")
    except BaseException as e:           # includes Playwright timeouts / closed-browser errors
        if isinstance(e, (KeyboardInterrupt, SystemExit)):
            raise
        try:
            snap(page, Path(outdir) / (res["fcr"] or "unknown"), "error")
        except Exception:
            pass
        res.update(status="Failed", message=short_err(e))
    return res


def run_job_safely(page, context, outdir, job, n, retries):
    """process_job + automatic retry for 'Failed' results. Returns (page, result)."""
    res = None
    for attempt in range(1, retries + 2):
        if attempt > 1:
            log(f"  retry {attempt - 1}/{retries} for {job.get('fcr')}...")
            try:
                page = reset_to_dashboard(page, context)
            except Exception as e:
                log(f"  could not reset before retry: {short_err(e)}")
        try:
            page = ensure_page(page, context)
        except Exception as e:
            res = {"row": job.get("row"), "fcr": str(job.get("fcr", "")).strip(),
                   "invoice": str(job.get("invoice", "") or "").strip(), "ok": False,
                   "status": "Failed", "message": f"Browser unavailable: {short_err(e)}",
                   "file": ""}
            continue
        res = process_job(page, context, outdir, job)
        if res["status"] != "Failed":     # Done / Not found / No file are final - no retry
            break
    return page, res


def finish(page, context, outdir, args, message):
    """Run every job (Excel row / single FCR). One bad shipment never stops the batch."""
    try:
        jobs = load_jobs(args)
    except Exception as e:
        emit("result", ok=False, message=f"Could not read jobs: {short_err(e)}")
        return 1
    if not jobs:
        try:
            emit("result", ok=True, message=message, url=page.url, title=page.title())
        except Exception:
            emit("result", ok=True, message=message)
        return 0

    retries = max(getattr(args, "retries", 1), 0)
    done = 0
    for n, job in enumerate(jobs, 1):
        fcr = str(job.get("fcr", "")).strip()
        inv = str(job.get("invoice", "") or "").strip()
        emit("job_start", row=job.get("row"), fcr=fcr, invoice=inv, n=n, total=len(jobs))
        log(f"=== Shipment {n}/{len(jobs)}: {fcr}  (invoice {inv or '-'}) ===")
        try:
            if n > 1:
                try:
                    page = reset_to_dashboard(page, context)
                except Exception as e:
                    log(f"  could not reset to dashboard: {short_err(e)}")
            page, res = run_job_safely(page, context, outdir, job, n, retries)
        except Exception as e:           # last-resort guard around the whole iteration
            res = {"row": job.get("row"), "fcr": fcr, "invoice": inv, "ok": False,
                   "status": "Failed", "message": short_err(e), "file": ""}
        log(f"  -> {res['status']}: {res['message']}")
        emit("job", **res)
        done += 1 if res["ok"] else 0

    try:
        url = page.url
    except Exception:
        url = ""
    emit("result", ok=(done == len(jobs)),
         message=f"{message} {done}/{len(jobs)} shipment(s) completed.", url=url)
    return 0 if done == len(jobs) else 1


def no_display():
    """True on a server (Linux without a screen, e.g. Streamlit Cloud) -> must run headless."""
    return sys.platform.startswith("linux") and not (
        os.environ.get("DISPLAY") or os.environ.get("WAYLAND_DISPLAY"))


def launch_browser(p, headless, slow_mo):
    """Start Chromium. If it is not installed yet, install it automatically (no terminal needed)
    and, as a last resort, use a system Chromium/Chrome (e.g. the apt `chromium` package)."""
    kw = {"headless": headless, "slow_mo": slow_mo}
    if sys.platform.startswith("linux"):               # containers / cloud servers
        kw["args"] = ["--no-sandbox", "--disable-dev-shm-usage"]
    try:
        return p.chromium.launch(**kw)
    except Exception as e:
        first = short_err(e)
    log(f"Browser not ready ({first}). Installing Chromium automatically - first run only…")
    try:
        r = subprocess.run([sys.executable, "-m", "playwright", "install", "chromium"],
                           capture_output=True, text=True, timeout=900)
        if r.returncode == 0:
            return p.chromium.launch(**kw)
        log("  auto-install failed: " + (r.stderr or r.stdout or "").strip()[-200:])
    except Exception as e:
        log(f"  auto-install failed: {short_err(e)}")
    for name in ("chromium", "chromium-browser", "google-chrome", "google-chrome-stable"):
        path = shutil.which(name)
        if path:
            log(f"Using system browser: {path}")
            try:
                return p.chromium.launch(executable_path=path, **kw)
            except Exception as e:
                log(f"  {name} failed: {short_err(e)}")
    raise RuntimeError("No browser available. " + first)


def run(args):
    global DL_DIR
    DL_DIR = Path(args.downloads)
    user = os.environ.get("DSV_USER", "")
    pwd = os.environ.get("DSV_PASS", "")
    if not user or not pwd:
        emit("result", ok=False, message="Missing username or password.")
        return 2

    outdir = Path(args.out)
    outdir.mkdir(parents=True, exist_ok=True)
    timeout = args.timeout * 1000

    if no_display() and not args.headless:
        log("Server without a screen detected - running headless.")
        args.headless = True

    with sync_playwright() as p:
        try:
            browser = launch_browser(p, args.headless, args.slow_mo)
        except Exception as e:
            emit("result", ok=False, message=f"Could not start the browser: {short_err(e)}")
            return 1
        ctx_kwargs = {"viewport": {"width": 1440, "height": 900}}
        if args.state and Path(args.state).exists():
            ctx_kwargs["storage_state"] = args.state
            log("Loaded saved session state.")
        context = browser.new_context(**ctx_kwargs)
        try:  # needed so navigator.clipboard works for copy -> paste
            context.grant_permissions(["clipboard-read", "clipboard-write"])
        except Exception as e:
            log(f"Could not grant clipboard permission: {str(e).splitlines()[0]}")
        context.set_default_timeout(timeout)
        page = context.new_page()

        try:
            log(f"Opening {START_URL}")
            page.goto(START_URL, wait_until="domcontentloaded")
            page.wait_for_load_state("networkidle", timeout=timeout)
            if accept_cookies(page):
                log("Clicked OK on cookie popup.")
            else:
                log("No cookie popup appeared.")
            snap(page, outdir, "01_home")

            if find_visible(page, SEL_LOGGED_IN, 2000):
                log("Already logged in (saved session).")
                if dismiss_tutorial(page, 5000):
                    log("Clicked Cancel on the tutorial popup.")
                snap(page, outdir, "05_logged_in")
                return finish(page, context, outdir, args, "Already logged in.")

            page = click_login(page, context, timeout)
            page.wait_for_load_state("networkidle", timeout=timeout)
            if accept_cookies(page, 3000):
                log("Clicked OK on cookie popup (login page).")
            log(f"Login page: {page.url}")
            snap(page, outdir, "02_login_page")

            log("Entering username.")
            u = find_visible(page, SEL_USER, 20000)
            if not u:
                raise RuntimeError("Username field not found.")
            if not paste_into(page, u, user):
                raise RuntimeError("Could not paste the username.")

            # Some IdPs show the password on the same page, others on a 2nd step.
            pw = find_visible(page, SEL_PASS, 1500)
            if not pw:
                log("Two-step login: submitting username first.")
                if not try_click(page, SEL_SUBMIT, 3000):
                    u.press("Enter")
                pw = find_visible(page, SEL_PASS, 20000)
            if not pw:
                raise RuntimeError("Password field not found.")

            log("Entering password.")
            if not paste_into(page, pw, pwd, secret=True):
                raise RuntimeError("Could not paste the password.")
            snap(page, outdir, "03_credentials_pasted_masked")
            if not try_click(page, SEL_SUBMIT, 3000):
                pw.press("Enter")
            log("Submitted credentials.")

            # Optional manual MFA window (use with headed mode)
            if args.mfa_wait > 0:
                log(f"Waiting up to {args.mfa_wait}s for MFA / manual steps…")

            # Wait for success or error
            deadline = time.time() + max(args.mfa_wait, 0) + args.timeout
            while time.time() < deadline:
                page.wait_for_timeout(1000)
                if find_visible(page, SEL_LOGGED_IN, 500):
                    break
                host = page.url.split("/")[2] if "//" in page.url else ""
                if "mydsv.com" in host and not find_visible(page, SEL_LOGIN_BTN, 300):
                    break
                err = find_visible(page, SEL_ERROR, 300)
                if err and err.inner_text().strip():
                    snap(page, outdir, "04_error")
                    emit("result", ok=False,
                         message=f"Login rejected: {err.inner_text().strip()[:200]}")
                    return 1
            else:
                snap(page, outdir, "04_timeout")
                emit("result", ok=False, message="Timed out waiting for login to complete.")
                return 1

            page.wait_for_load_state("networkidle", timeout=timeout)
            log("Logged in. Checking for tutorial popup…")
            if dismiss_tutorial(page):
                log("Tutorial popup closed.")
            elif tutorial_visible(page):
                log("WARNING: tutorial popup is still open - see 05_logged_in screenshot.")
            else:
                log("No tutorial popup appeared.")
            snap(page, outdir, "05_logged_in")
            if args.state:
                context.storage_state(path=args.state)
                log(f"Session saved to {args.state}")
            return finish(page, context, outdir, args, "Login successful.")

        except PWTimeout as e:
            snap(page, outdir, "error_timeout")
            emit("result", ok=False, message=f"Timeout: {str(e).splitlines()[0]}")
            return 1
        except Exception as e:
            snap(page, outdir, "error")
            emit("result", ok=False, message=str(e))
            return 1
        finally:
            if not args.headless and args.keep_open > 0:
                log(f"Keeping browser open {args.keep_open}s…")
                time.sleep(args.keep_open)
            context.close()
            browser.close()


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--headless", action="store_true")
    ap.add_argument("--timeout", type=int, default=30, help="seconds per step")
    ap.add_argument("--mfa-wait", type=int, default=0)
    ap.add_argument("--slow-mo", type=int, default=0)
    ap.add_argument("--keep-open", type=int, default=0)
    ap.add_argument("--state", default="", help="path to save/load session JSON")
    ap.add_argument("--out", default="screenshots")
    ap.add_argument("--jobs", default="", help="JSON file with [{row, fcr, invoice}, ...]")
    ap.add_argument("--downloads", default="downloads", help="folder for downloaded PDFs")
    ap.add_argument("--retries", type=int, default=1, help="extra attempts per failed shipment")
    sys.exit(run(ap.parse_args()))
