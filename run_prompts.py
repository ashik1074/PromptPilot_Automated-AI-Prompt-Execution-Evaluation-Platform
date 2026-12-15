"""
Automated AI Assistant prompt runner for KONA CMS.

1. Logs in to the KONA portal, opens the Card Management System portal,
   then opens "AI Assistant" from the sidebar.
2. Copies the "Prompt Library" sheet of Responses.xlsx to a new sheet named
   "Run-dd-mm-yy" placed right after it (the original sheet is untouched).
3. Sends every prompt to the AI Assistant, one at a time, and writes the
   reply into the "Generated Response" column of the run sheet, saving after
   each prompt.

Excel is driven through COM (pywin32), so charts, tables and validation in the
sheet are copied exactly, and it works while the workbook is open in Excel.

Usage:
    python run_prompts.py              # run all prompts (resumes today's sheet if it exists)
    python run_prompts.py --fresh      # always start a new run sheet
    python run_prompts.py --limit 2    # only run the first 2 pending prompts
    python run_prompts.py --inspect    # log in, send 1 prompt, dump page HTML/screenshot for selector tuning
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import logging
import os
import sys
import time
from pathlib import Path

from playwright.sync_api import Page, TimeoutError as PWTimeout, sync_playwright

ROOT = Path(__file__).resolve().parent
RUNS_DIR = ROOT / "runs"
EXCEL_CELL_LIMIT = 32767
ERROR_PREFIX = "[ERROR]"

log = logging.getLogger("runner")


# --------------------------------------------------------------------------- config

def load_env(path: Path) -> None:
    """Minimal .env reader (KEY=VALUE lines); real environment variables win."""
    if not path.exists():
        return
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        os.environ.setdefault(key.strip(), value.strip().strip('"').strip("'"))


def load_config() -> dict:
    cfg = json.loads((ROOT / "config.json").read_text(encoding="utf-8"))
    load_env(ROOT / ".env")
    cfg["login_url"] = os.environ.get("KONA_LOGIN_URL", "").strip()
    cfg["email"] = os.environ.get("KONA_EMAIL", "").strip()
    cfg["password"] = os.environ.get("KONA_PASSWORD", "")
    missing = [k for k in ("login_url", "email", "password") if not cfg[k]]
    if missing:
        sys.exit(f"Missing {', '.join(missing)}: fill them in .env (see .env.example).")
    return cfg


# --------------------------------------------------------------------------- Excel (COM)

class ExcelRun:
    """Wraps the workbook through Excel COM so the sheet copy is exact."""

    def __init__(self, path: Path, isolated: bool = False):
        import pythoncom
        import win32com.client as win32

        pythoncom.CoInitialize()
        self.path = str(path.resolve())
        self.xl = win32.DispatchEx("Excel.Application") if isolated else win32.Dispatch("Excel.Application")
        self.wb = None
        for book in self.xl.Workbooks:
            if os.path.normcase(book.FullName) == os.path.normcase(self.path):
                self.wb = book  # already open in Excel: work on that copy
                break
        self.opened_here = self.wb is None
        if self.wb is None:
            self.wb = self.xl.Workbooks.Open(self.path)
        self.ws = None
        self.header_row = self.prompt_col = self.response_col = None

    # -- sheet setup

    def sheet_names(self) -> list[str]:
        return [s.Name for s in self.wb.Worksheets]

    def prepare_run_sheet(self, source: str, name: str, fresh: bool) -> tuple[str, bool]:
        """Returns (sheet name, resumed?)."""
        names = self.sheet_names()
        if source not in names:
            raise SystemExit(f"Sheet '{source}' not found. Sheets: {names}")
        if name in names and not fresh:
            self.ws = self.wb.Worksheets(name)
            return name, True
        if name in names:  # --fresh: pick "Run-14-12-26 (2)", "(3)", ...
            n = 2
            while f"{name} ({n})" in names:
                n += 1
            name = f"{name} ({n})"
        src = self.wb.Worksheets(source)
        src.Copy(None, src)  # Copy(Before, After): place right after the source sheet
        self.ws = self.wb.Worksheets(src.Index + 1)
        self.ws.Name = name
        self.save()
        return name, False

    def locate_columns(self, prompt_header: str, response_header: str, scan_rows: int = 40) -> None:
        used = self.ws.UsedRange
        last_col = used.Column + used.Columns.Count - 1
        for r in range(1, scan_rows + 1):
            row = {}
            for c in range(1, last_col + 1):
                v = self.ws.Cells(r, c).Value
                if isinstance(v, str):
                    row[v.strip().lower()] = c
            if prompt_header.lower() in row and response_header.lower() in row:
                self.header_row = r
                self.prompt_col = row[prompt_header.lower()]
                self.response_col = row[response_header.lower()]
                return
        raise SystemExit(f"Could not find header row with '{prompt_header}' and '{response_header}'.")

    def prompts(self) -> list[tuple[int, str, str]]:
        """(row, prompt, existing response) for every row with a prompt."""
        used = self.ws.UsedRange
        last_row = used.Row + used.Rows.Count - 1
        out = []
        for r in range(self.header_row + 1, last_row + 1):
            p = self.ws.Cells(r, self.prompt_col).Value
            if p is None or not str(p).strip():
                continue
            existing = self.ws.Cells(r, self.response_col).Value
            out.append((r, str(p).strip(), "" if existing is None else str(existing)))
        return out

    # -- writing

    def write_response(self, row: int, text: str) -> None:
        text = text.strip()
        if len(text) > EXCEL_CELL_LIMIT:
            text = text[: EXCEL_CELL_LIMIT - 20] + "\n...[truncated]"
        if text[:1] in ("=", "+", "-", "@"):
            text = "'" + text  # keep it as text, not a formula
        self.ws.Cells(row, self.response_col).Value = text
        self.save()

    def save(self, retries: int = 5) -> None:
        for attempt in range(retries):
            try:
                self.wb.Save()
                return
            except Exception as exc:  # Excel busy (e.g. user editing a cell)
                log.warning("Save failed (%s), retrying...", exc)
                time.sleep(3)
        raise RuntimeError("Could not save the workbook. Leave edit mode in Excel and re-run.")

    def close(self) -> None:
        if self.opened_here:
            self.wb.Close(SaveChanges=True)
            if self.xl.Workbooks.Count == 0:
                self.xl.Quit()


# --------------------------------------------------------------------------- browser helpers

def visible_count(page: Page, selector: str) -> int:
    if not selector:
        return 0
    loc = page.locator(selector)
    n = 0
    for i in range(loc.count()):
        try:
            if loc.nth(i).is_visible():
                n += 1
        except Exception:
            pass
    return n


def first_visible(page: Page, selector: str, timeout_s: float = 30):
    deadline = time.time() + timeout_s
    while time.time() < deadline:
        loc = page.locator(selector)
        for i in range(loc.count()):
            el = loc.nth(i)
            try:
                if el.is_visible() and el.is_enabled():
                    return el
            except Exception:
                pass
        time.sleep(0.5)
    raise PWTimeout(f"No visible element for selector: {selector}")


def click_text(page: Page, text: str, timeout_s: float = 30) -> None:
    """Clicks a visible element showing `text` (or with that title/aria-label)."""
    deadline = time.time() + timeout_s
    while time.time() < deadline:
        for loc in (
            page.get_by_text(text, exact=True),
            page.get_by_text(text),
            page.locator(f'[title="{text}"], [aria-label="{text}"]'),
        ):
            for i in range(loc.count()):
                el = loc.nth(i)
                try:
                    if el.is_visible():
                        el.click()
                        return
                except Exception:
                    pass
        time.sleep(0.5)
    raise PWTimeout(f"No visible element with text: {text}")


def make_fullscreen(page: Page) -> None:
    """Puts the browser window in true full screen (like F11): the page fills the whole monitor."""
    try:
        cdp = page.context.new_cdp_session(page)
        window_id = cdp.send("Browser.getWindowForTarget")["windowId"]
        cdp.send("Browser.setWindowBounds", {"windowId": window_id, "bounds": {"windowState": "fullscreen"}})
        time.sleep(0.5)
        size = page.evaluate("() => [window.innerWidth, window.innerHeight]")
        log.info("Browser full screen, page size %dx%d", *size)
    except Exception as exc:
        log.warning("Could not switch to full screen, staying maximized: %s", exc)


def save_debug(page: Page, tag: str) -> Path:
    RUNS_DIR.mkdir(exist_ok=True)
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    base = RUNS_DIR / f"{stamp}-{tag}"
    try:
        page.screenshot(path=str(base) + ".png", full_page=True)
        Path(str(base) + ".html").write_text(page.content(), encoding="utf-8")
    except Exception as exc:
        log.warning("Could not save debug files: %s", exc)
    return base


# --------------------------------------------------------------------------- navigation

def choose_portal(page: Page, cfg: dict, attempts: int = 4) -> Page:
    """Clicks the CMS logo on the portal picker and waits until the portal opens."""
    card_sel = cfg["selectors"]["portal_card"]
    context = page.context
    try:
        first_visible(page, card_sel, 45)
    except PWTimeout:
        log.info("Portal picker not shown, assuming the CMS portal opened directly")
        return page
    try:
        page.wait_for_load_state("networkidle", timeout=15000)
    except PWTimeout:
        pass
    time.sleep(1.5)  # let the cards finish animating in before clicking

    for attempt in range(1, attempts + 1):
        pages_before = len(context.pages)
        try:
            first_visible(page, card_sel, 10).click()
        except PWTimeout:
            pass  # picker already gone
        deadline = time.time() + 15
        while time.time() < deadline:
            if len(context.pages) > pages_before:  # portal opened in a new tab
                page = context.pages[-1]
                page.bring_to_front()
                page.wait_for_load_state("domcontentloaded")
                return page
            if visible_count(page, card_sel) == 0:  # picker left: portal is loading
                page.wait_for_load_state("domcontentloaded")
                return page
            time.sleep(0.5)
        log.warning("Portal did not open after clicking (attempt %d/%d), retrying", attempt, attempts)
    raise PWTimeout("Clicking the Card Management portal did not open it")


def open_ai_assistant(page: Page, cfg: dict) -> Page:
    sel = cfg["selectors"]
    log.info("Opening login page")
    page.goto(cfg["login_url"], wait_until="domcontentloaded")

    first_visible(page, sel["email_input"]).fill(cfg["email"])
    pwd = first_visible(page, sel["password_input"])
    pwd.fill(cfg["password"])
    try:
        first_visible(page, sel["login_button"], 5).click()
    except PWTimeout:
        pwd.press("Enter")
    log.info("Logged in, choosing the Card Management portal")
    page = choose_portal(page, cfg)

    log.info("Opening AI Assistant from the sidebar")
    click_text(page, cfg["sidebar_ai_assistant_text"], 60)
    first_visible(page, sel["chat_input"], 60)
    time.sleep(2)
    return page


# --------------------------------------------------------------------------- chat

def chat_text(page: Page) -> str:
    return page.evaluate("() => (document.querySelector('main') || document.body).innerText")


def diff_new_text(before: str, after: str, prompt: str) -> str:
    """Text that appeared in `after` compared with `before`, minus the echoed prompt."""
    i = 0
    limit = min(len(before), len(after))
    while i < limit and before[i] == after[i]:
        i += 1
    j = 0
    while j < limit - i and before[-1 - j] == after[-1 - j]:
        j += 1
    i = after.rfind("\n", 0, i) + 1  # snap to whole lines
    end = len(after) - j
    nl = after.find("\n", end)
    end = len(after) if nl == -1 else nl
    new = after[i:end].strip()
    idx = new.find(prompt)
    if idx != -1:
        new = new[idx + len(prompt):]
    return new.strip()


def last_message_text(page: Page, selector: str) -> tuple[int, str]:
    loc = page.locator(selector)
    n = loc.count()
    return n, (loc.nth(n - 1).inner_text().strip() if n else "")


def is_placeholder(text: str, cfg: dict) -> bool:
    t = text.strip().lower().rstrip(".… ")
    return len(t) < 40 and any(t.startswith(p.lower()) for p in cfg.get("placeholder_texts", []))


def ask(page: Page, prompt: str, cfg: dict) -> str:
    sel = cfg["selectors"]
    msg_sel = sel.get("assistant_message", "").strip()
    busy_base = visible_count(page, sel["busy_indicator"])
    if msg_sel:
        count_before, _ = last_message_text(page, msg_sel)
    else:
        before = chat_text(page)

    box = first_visible(page, sel["chat_input"], 30)
    box.click()
    box.fill(prompt)
    if sel.get("send_button"):
        first_visible(page, sel["send_button"], 10).click()
    else:
        box.press("Enter")

    def current() -> str:
        if msg_sel:
            n, text = last_message_text(page, msg_sel)
            return text if n > count_before else ""
        return diff_new_text(before, chat_text(page), prompt)

    start = time.time()
    last, changed_at = "", time.time()
    while True:
        now = time.time()
        text = current()
        if is_placeholder(text, cfg):
            text = ""
        busy = visible_count(page, sel["busy_indicator"]) > busy_base
        if text != last:
            last, changed_at = text, now
        elif text and not busy and now - changed_at >= cfg["response_stable_s"]:
            return text
        if not text and now - start > cfg["response_start_timeout_s"]:
            raise TimeoutError(f"No response within {cfg['response_start_timeout_s']}s")
        if now - start > cfg["response_max_wait_s"]:
            log.warning("Response still changing after %ss, keeping what is there", cfg["response_max_wait_s"])
            return text
        time.sleep(0.7)


# --------------------------------------------------------------------------- main

def setup_logging() -> Path:
    RUNS_DIR.mkdir(exist_ok=True)
    logfile = RUNS_DIR / f"run-{dt.datetime.now():%Y%m%d-%H%M%S}.log"
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        handlers=[logging.StreamHandler(sys.stdout), logging.FileHandler(logfile, encoding="utf-8")],
    )
    return logfile


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--fresh", action="store_true", help="start a new run sheet even if today's exists")
    ap.add_argument("--limit", type=int, default=0, help="run at most N pending prompts")
    ap.add_argument("--inspect", action="store_true", help="send one prompt and save page HTML/screenshot, no Excel writes")
    ap.add_argument("--headless", action="store_true", help="hide the browser window")
    args = ap.parse_args()

    logfile = setup_logging()
    cfg = load_config()

    excel = None
    rows: list[tuple[int, str, str]] = []
    if not args.inspect:
        excel = ExcelRun(ROOT / cfg["excel_path"])
        sheet = cfg["run_sheet_prefix"] + dt.date.today().strftime(cfg["run_sheet_date_format"])
        sheet, resumed = excel.prepare_run_sheet(cfg["source_sheet"], sheet, args.fresh)
        excel.locate_columns(cfg["prompt_header"], cfg["response_header"])
        all_rows = excel.prompts()
        rows = [r for r in all_rows if not r[2].strip() or r[2].startswith(ERROR_PREFIX)]
        if args.limit:
            rows = rows[: args.limit]
        log.info("%s sheet '%s': %d prompts, %d to run", "Resuming" if resumed else "Created",
                 sheet, len(all_rows), len(rows))
        if not rows:
            log.info("Nothing to do.")
            return

    with sync_playwright() as pw:
        headless = args.headless or cfg["headless"]
        w, h = cfg.get("window_width", 1920), cfg.get("window_height", 1080)
        if headless:  # no window: render at the configured size
            browser = pw.chromium.launch(headless=True, slow_mo=cfg["slow_mo_ms"])
            context = browser.new_context(viewport={"width": w, "height": h}, ignore_https_errors=True)
        else:  # real window: the page follows the window, so nothing is cut off
            browser = pw.chromium.launch(headless=False, slow_mo=cfg["slow_mo_ms"],
                                         args=["--start-maximized", "--window-position=0,0"])
            context = browser.new_context(no_viewport=True, ignore_https_errors=True)
        context.set_default_timeout(cfg["navigation_timeout_ms"])
        page = context.new_page()
        if not headless and cfg.get("fullscreen", True):
            make_fullscreen(page)
        try:
            page = open_ai_assistant(page, cfg)
        except Exception:
            base = save_debug(page, "navigation-failed")
            log.exception("Could not reach the AI Assistant. Page saved to %s.png/.html", base)
            sys.exit(1)

        if args.inspect:
            save_debug(page, "chat-before")
            reply = ask(page, "Hi", cfg)
            base = save_debug(page, "chat-after")
            log.info("Captured reply:\n%s", reply)
            log.info("Saved %s.png/.html: use it to set selectors in config.json if needed.", base)
            browser.close()
            return

        ok = failed = 0
        for n, (row, prompt, _) in enumerate(rows, 1):
            log.info("[%d/%d] row %d: %s", n, len(rows), row, prompt[:80].replace("\n", " "))
            try:
                if cfg.get("new_chat_per_prompt"):
                    click_text(page, cfg["new_chat_text"], 15)
                    time.sleep(1)
                reply = ask(page, prompt, cfg)
                excel.write_response(row, reply)
                log.info("    saved %d chars", len(reply))
                ok += 1
            except Exception as exc:
                failed += 1
                base = save_debug(page, f"row{row}-failed")
                log.error("    failed: %s (page saved to %s.png)", exc, base)
                excel.write_response(row, f"{ERROR_PREFIX} {exc}")
            time.sleep(cfg["pause_between_prompts_s"])

        browser.close()
    excel.close()
    log.info("Done: %d saved, %d failed. Log: %s", ok, failed, logfile)
    if failed:
        log.info("Re-run the script to retry the failed rows (they are marked %s).", ERROR_PREFIX)


if __name__ == "__main__":
    main()
