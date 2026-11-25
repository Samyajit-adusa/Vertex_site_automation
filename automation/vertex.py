import argparse
import csv
import json
import logging
import os
import re
import shutil
import sys
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import urlsplit
from uuid import uuid4

from dotenv import load_dotenv
from openpyxl import Workbook
from playwright.sync_api import Error as PlaywrightError, expect, sync_playwright, TimeoutError as PlaywrightTimeoutError

from . import modes
from .credentials import resolve_credentials
from .paths import application_root

BASE_DIR = application_root()
ARTIFACT_DIR = BASE_DIR / "artifacts"
load_dotenv(BASE_DIR / ".env")
if getattr(sys, "frozen", False):
    os.environ["PLAYWRIGHT_BROWSERS_PATH"] = str(BASE_DIR / "browsers")

HEADLESS = os.getenv("HEADLESS", "false").lower() == "true"
CHROME_CDP_URL = os.getenv("CHROME_CDP_URL", "").strip()

VERTEX_SETTINGS_FILE = BASE_DIR / "config" / "vertex_settings.json"
PARTITION_CHOICES = ("test", "dev", "sandbox", "admin")
DEFAULT_PARTITION = "test"
PARTITION_PATTERN = re.compile(r"[A-Za-z0-9][A-Za-z0-9 _.-]{0,63}")
LOGIN_REQUIRED = "No Vertex login found. Enter it on the GUI's Vertex Login tab."

LOG_FILE = ARTIFACT_DIR / "vertex_automation.log"
ERROR_SCREENSHOT = ARTIFACT_DIR / "error.png"
SCREENSHOT_DIR = ARTIFACT_DIR / "screenshots"
DOWNLOAD_DIR = ARTIFACT_DIR / "downloads"

logger = logging.getLogger("vertex")

USERNAME_SELECTOR = "input[type='email'], input[name='username'], input[name='identifier'], input[id*='user' i]"
PASSWORD_SELECTOR = "input[type='password']"
SUBMIT_SELECTOR = "button[type='submit'], input[type='submit']"


def validate_vertex_url(url):
    url = (url or "").strip().rstrip("/")
    parts = urlsplit(url)
    if parts.scheme != "https" or not parts.hostname or parts.username or parts.password:
        raise ValueError("Vertex URL must be an https:// address, e.g. https://company.ondemand.vertexinc.com")
    return url


def validate_partition(partition):
    partition = (partition or "").strip()
    if not PARTITION_PATTERN.fullmatch(partition):
        raise ValueError("Vertex partition must be a name such as test, dev, sandbox, or admin.")
    return partition


def _read_settings_file():
    if not VERTEX_SETTINGS_FILE.exists():
        return {}
    try:
        raw = json.loads(VERTEX_SETTINGS_FILE.read_text(encoding="utf-8-sig"))
        if not isinstance(raw, dict):
            raise ValueError("expected a JSON object")
        return raw
    except (ValueError, OSError) as error:
        raise RuntimeError(f"Cannot load {VERTEX_SETTINGS_FILE}: {error}") from error


def _sites(raw):
    """Per-mode site settings. A pre-mode file (flat url/partition) keeps its partition for every mode."""
    if isinstance(raw.get("sites"), dict):
        return {key: dict(value) for key, value in raw["sites"].items() if isinstance(value, dict)}
    if raw.get("partition"):
        return {key: {"partition": raw["partition"]} for key in modes.load_modes()[1]}
    return {}


def resolve_mode(mode=None):
    """Mode object for a Mode, key, or label; the saved selection (else configured default) when empty."""
    if isinstance(mode, modes.Mode):
        return mode
    return modes.get_mode(mode or load_selected_mode())


def load_selected_mode():
    default, available = modes.load_modes()
    try:
        selected = _read_settings_file().get("mode")
    except RuntimeError:
        selected = None
    return selected if selected in available else default


def load_vertex_settings(mode=None):
    mode = resolve_mode(mode)
    site = _sites(_read_settings_file()).get(mode.key, {})
    try:
        return {"url": validate_vertex_url(site.get("url") or mode.vertex_url),
                "partition": validate_partition(site.get("partition") or DEFAULT_PARTITION)}
    except (ValueError, AttributeError) as error:
        raise RuntimeError(f"Cannot load {VERTEX_SETTINGS_FILE} ({mode.label}): {error}") from error


def load_vertex_url(mode=None):
    return load_vertex_settings(mode)["url"]


def load_partition(mode=None):
    return load_vertex_settings(mode)["partition"]


def _write_settings(raw):
    temporary = VERTEX_SETTINGS_FILE.with_suffix(".tmp")
    temporary.write_text(json.dumps(raw, indent=2), encoding="utf-8")
    temporary.replace(VERTEX_SETTINGS_FILE)


def save_vertex_settings(url=None, partition=None, mode=None):
    mode = resolve_mode(mode)
    try:
        raw = _read_settings_file()
        current = load_vertex_settings(mode)
    except RuntimeError:
        raw, current = {}, {"url": mode.vertex_url, "partition": DEFAULT_PARTITION}
    settings = {"url": validate_vertex_url(url) if url is not None else current["url"],
                "partition": validate_partition(partition) if partition is not None else current["partition"]}
    sites = _sites(raw)
    sites[mode.key] = settings
    _write_settings({"mode": raw.get("mode") or mode.key, "sites": sites})
    return settings


def save_selected_mode(mode):
    mode = resolve_mode(mode)
    try:
        raw = _read_settings_file()
    except RuntimeError:
        raw = {}
    _write_settings({"mode": mode.key, "sites": _sites(raw)})
    return mode.key


def save_vertex_url(url, mode=None):
    return save_vertex_settings(url=url, mode=mode)["url"]


def save_partition(partition, mode=None):
    return save_vertex_settings(partition=partition, mode=mode)["partition"]


def login(page, vertex_url, username_value, password_value):
    page.goto(vertex_url, wait_until="domcontentloaded", timeout=120000)

    system = menu_item(page, "System")
    username = page.locator(USERNAME_SELECTOR).first
    if system.is_visible():
        logger.info("Native Chrome session is already authenticated.")
        return
    if not username.is_visible():
        page.wait_for_function(
            "selectors => selectors.some(selector => [...document.querySelectorAll(selector)].some(element => "
            "element.offsetParent !== null))",
            arg=[USERNAME_SELECTOR, "[title='System']"],
            timeout=120000,
        )
        if system.is_visible():
            logger.info("Native Chrome session is already authenticated.")
            return

    username.fill(username_value, timeout=30000)
    password = page.locator(PASSWORD_SELECTOR).first
    if not password.is_visible():
        page.locator(SUBMIT_SELECTOR).first.click(timeout=30000)
        password.wait_for(state="visible", timeout=30000)

    try:
        password.fill(password_value, timeout=30000)
    except PlaywrightError:
        # Playwright call logs can echo the typed value, so never surface the original error.
        raise RuntimeError("Could not enter the Vertex password.") from None
    page.locator(SUBMIT_SELECTOR).first.click(timeout=30000)
    try:
        system.wait_for(state="visible", timeout=120000)
    except PlaywrightTimeoutError:
        if page.locator(PASSWORD_SELECTOR).first.is_visible():
            raise RuntimeError("Vertex login failed. Check the username and password.") from None
        raise
    logger.info("Vertex application and System navigation rendered.")


def menu_item(page, name):
    return page.get_by_text(name, exact=True).first


def partition_field(page):
    # The home-page header shows a "Partition" label above a chip naming the current partition.
    return page.locator("xpath=//*[normalize-space(text())='Partition']/..").first


def select_partition(page, partition):
    partition = validate_partition(partition)
    field = partition_field(page)
    field.wait_for(state="visible", timeout=60000)
    if field.get_by_text(partition, exact=True).count():
        logger.info("Vertex partition already set to %s.", partition)
        return

    dialog = page.get_by_role("dialog").filter(has_text="Select a Partition")
    for trigger in (field.locator("[aria-label*='search' i]"), field.get_by_role("button"),
                    field.locator("[class*='search' i]")):
        if trigger.count() and trigger.first.is_visible():
            trigger.first.click(timeout=30000)
            break
    else:
        field.click(timeout=30000)
    dialog.wait_for(state="visible", timeout=30000)

    name = dialog.get_by_text(partition, exact=True).filter(visible=True)
    if not name.count():
        available = " ".join(dialog.inner_text().replace("Select a Partition", "").split())
        try:
            dialog.get_by_role("button", name=re.compile("close", re.I)).first.click(timeout=5000)
        except PlaywrightError:
            page.keyboard.press("Escape")
        raise RuntimeError(f"Vertex partition '{partition}' is not available. Dialog shows: {available}")
    # Find the adjacent action from the name, without requiring Select to have a button role.
    card = name.locator(
        "xpath=ancestor::*[.//*[normalize-space(.)='Select' or normalize-space(.)='Current' "
        "or (self::input and @value='Select')]][1]"
    )
    card.get_by_text("Select", exact=True).filter(visible=True).click(timeout=30000)
    dialog.wait_for(state="hidden", timeout=60000)
    expect(partition_field(page).get_by_text(partition, exact=True)).to_be_visible(timeout=60000)
    menu_item(page, "System").wait_for(state="visible", timeout=60000)
    logger.info("Selected Vertex partition: %s", partition)


def navigate_to_batch_client_interface(page):
    system = menu_item(page, "System")
    system.wait_for(state="visible", timeout=30000)

    # Menu sections toggle, so only click a parent if its child isn't already shown.
    data_management = menu_item(page, "Data Management")
    if not data_management.is_visible():
        system.click()
    data_management.wait_for(state="visible")

    batch_client = menu_item(page, "Batch Client Interface")
    if not batch_client.is_visible():
        data_management.click()
    batch_client.wait_for(state="visible")
    batch_client.click()
    page.wait_for_url("**/batch-client-interface", timeout=120000)


def is_file_list_response(response):
    return "/file-chooser/search" in response.url


def click_input_file_search(page):
    field = page.locator(".ant-form-item", has_text="Input File Name")
    with page.expect_response(is_file_list_response):
        field.locator("button.ant-input-search-button").click()


def upload_csv(page, file_path):
    # The dialog refreshes its file list after an upload; capture those refreshes to verify.
    refreshes = []
    page.on("response", lambda r: is_file_list_response(r) and refreshes.append(r))

    # Setting files on the hidden input skips the OS "Open" dialog entirely.
    with page.expect_response(lambda r: "/uploadFile" in r.url, timeout=60000) as resp_info:
        page.locator("input#fileUploadButton").set_input_files(file_path)
    if not resp_info.value.ok:
        raise RuntimeError(f"Upload failed with HTTP {resp_info.value.status}")

    for _ in range(60):
        if any(r.ok and file_path.name in r.text() for r in refreshes):
            return
        page.wait_for_timeout(500)
    raise RuntimeError(f"Upload returned OK but {file_path.name} is not in the file list")


def select_uploaded_file(page, file_path):
    dialog = page.locator(".ant-modal").last
    header = dialog.locator("th", has_text="Date Modified").first
    for _ in range(3):
        if header.get_attribute("aria-sort") == "descending":
            break
        header.click()
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(500)

    row = dialog.locator("tbody tr", has=page.get_by_text(file_path.name, exact=True)).first
    row.wait_for(state="visible", timeout=30000)
    radio = row.locator("input[type='radio']").first
    radio.check()


def save_selected_file(page, file_path):
    dialog = page.locator(".ant-modal:visible").last
    row = dialog.locator("tbody tr", has=page.get_by_text(file_path.name, exact=True))
    radio = row.get_by_role("radio")
    if not radio.is_checked():
        logger.warning("Uploaded file selection was lost before saving; selecting %s again.", file_path.name)
        radio.check()
    expect(radio).to_be_checked()
    dialog.get_by_role("button", name="Save", exact=True).click()
    dialog.wait_for(state="hidden", timeout=30000)
    field = page.locator(".ant-form-item", has_text="Input File Name")
    expect(field.locator("input")).to_have_value(file_path.name, timeout=30000)


PORTAL_CONFIG_FILE = BASE_DIR / "config" / "portal_options.json"
PORTAL_OPTIONS = {
    "posting": {
        "Block posting": "Block all transaction calculation results from posting to Vertex for reporting",
        "Allow posting to reporting": "Allow all transaction calculation results to post to Vertex for reporting",
    },
    "processing": {
        "Individual line items": "Process each line item individually regardless of document number",
        "Group shared document numbers": "Process consecutive line items with shared document numbers as a single transaction",
    },
    "existing_documents": {
        "Skip already posted IDs": "Skip calculations for line items with transaction ID numbers that have already been posted to Vertex for reporting",
        "Process every line item": "Process every line item",
    },
}
DEFAULT_PORTAL_OPTIONS = {key: next(iter(choices)) for key, choices in PORTAL_OPTIONS.items()}


def validate_portal_options(options):
    if not isinstance(options, dict) or set(options) != set(PORTAL_OPTIONS):
        raise RuntimeError("Portal configuration must contain posting, processing, and existing_documents.")
    for key, choices in PORTAL_OPTIONS.items():
        if options[key] not in choices:
            raise RuntimeError(f"Invalid portal option for {key}: {options[key]}")
    return dict(options)


def load_portal_options():
    if not PORTAL_CONFIG_FILE.exists():
        return dict(DEFAULT_PORTAL_OPTIONS)
    try:
        return validate_portal_options(json.loads(PORTAL_CONFIG_FILE.read_text(encoding="utf-8")))
    except (ValueError, OSError, RuntimeError) as error:
        raise RuntimeError(f"Cannot load {PORTAL_CONFIG_FILE}: {error}") from error


def save_portal_options(options):
    options = validate_portal_options(options)
    temporary = PORTAL_CONFIG_FILE.with_suffix(".tmp")
    temporary.write_text(json.dumps(options, indent=2), encoding="utf-8")
    temporary.replace(PORTAL_CONFIG_FILE)


def configure_batch_options(page, options=None):
    options = validate_portal_options(options) if options is not None else load_portal_options()
    option_labels = [PORTAL_OPTIONS[key][choice] for key, choice in options.items()]
    for label in option_labels:
        page.get_by_role("radio", name=label, exact=True).check(timeout=30000)
    for label in option_labels:
        expect(page.get_by_role("radio", name=label, exact=True)).to_be_checked()
        logger.info("Verified batch option: %s", label)


def run_batch(page):
    run_reference = f"BCI-{uuid4().hex}"
    description = page.locator(".ant-form-item", has_text="Description").locator("textarea")
    existing_description = description.input_value()
    description.fill(f"{existing_description}\n{run_reference}".strip())
    run_button = page.get_by_role("button", name="Run and return to Task Log list", exact=True)
    expect(run_button).to_be_enabled(timeout=30000)
    logger.info("Clicking Run to submit batch %s.", run_reference)
    run_button.click(timeout=30000)
    page.wait_for_url("**/task-log**", wait_until="domcontentloaded", timeout=120000)
    return run_reference


def open_task_detail(page, task_id):
    row = page.locator(f'tr[data-row-key="{task_id}"]')
    row.get_by_title("Action", exact=True).click(timeout=30000)
    page.get_by_text("View", exact=True).and_(page.locator(":visible")).click(timeout=30000)
    page.wait_for_url(f"**/task-log/{task_id}", timeout=30000)
    page.locator("tr", has=page.get_by_text("Status", exact=True)).wait_for(state="visible")


def task_detail_value(page, label):
    return page.locator("tr", has=page.get_by_text(label, exact=True)).locator("td").nth(1)


def open_submitted_task(page, run_reference, timeout_seconds=120):
    list_url = page.url
    deadline = time.monotonic() + timeout_seconds
    inspected = set()
    while time.monotonic() < deadline:
        header = page.get_by_role("columnheader", name="Start Time", exact=True)
        for _ in range(3):
            if header.get_attribute("aria-sort") == "descending":
                break
            header.click()
        expect(header).to_have_attribute("aria-sort", "descending")
        expect(page.locator(".ant-spin-spinning")).to_have_count(0, timeout=30000)
        rows = page.locator("tr[data-row-key]", has=page.get_by_role("cell", name="Batch Client Interface", exact=True))
        task_ids = rows.evaluate_all("elements => elements.map(element => element.getAttribute('data-row-key'))")
        for task_id in task_ids:
            if task_id in inspected:
                continue
            open_task_detail(page, task_id)
            description = task_detail_value(page, "Description").inner_text()
            if run_reference in description.split():
                logger.info("Opened submitted task %s (%s).", task_id, run_reference)
                return task_id
            inspected.add(task_id)
            page.goto(list_url, wait_until="domcontentloaded")
            page.get_by_role("columnheader", name="Start Time", exact=True).wait_for()
        remaining = deadline - time.monotonic()
        if remaining > 0:
            page.wait_for_timeout(min(2000, remaining * 1000))
            page.goto(list_url, wait_until="domcontentloaded")
    raise RuntimeError(f"Could not identify {run_reference} among the newest Task Log entries; no output downloaded.")


def wait_for_task_success(page, timeout_seconds=900, poll_seconds=5):
    deadline = time.monotonic() + timeout_seconds
    previous_status = None
    while True:
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            raise RuntimeError(f"Timed out waiting for task completion. Last status: {previous_status}. No output downloaded.")
        readiness_timeout = min(120000, max(1, int(remaining * 1000)))
        status = task_detail_value(page, "Status").inner_text(timeout=readiness_timeout).strip()
        if status != previous_status:
            logger.info("Task status: %s", status)
            previous_status = status
        normalized = status.casefold()
        if normalized == "completed successfully":
            return
        if normalized.startswith("completed") or any(
            word in normalized for word in ("fail", "error", "cancel", "abort", "stopped")
        ):
            raise RuntimeError(f"Task ended with status '{status}'; output download skipped.")
        remaining = deadline - time.monotonic()
        if remaining <= 0:
            raise RuntimeError(f"Timed out waiting for task completion. Last status: {status}. No output downloaded.")
        page.wait_for_timeout(min(poll_seconds, remaining) * 1000)
        remaining = deadline - time.monotonic()
        if remaining > 0:
            logger.info("Refreshing task details; allowing up to 120 seconds for Vertex to render Status.")
            page.reload(wait_until="domcontentloaded", timeout=min(120000, max(1, int(remaining * 1000))))


def reset_dir(directory):
    if directory.exists():
        shutil.rmtree(directory)
    directory.mkdir(parents=True)
    return directory


def reset_output_dir(name):
    return reset_dir(DOWNLOAD_DIR / name)


def run_output_dir(output_dir, name):
    """Subfolder of a run folder. It may hold another legacy's files, so it is never cleared."""
    if output_dir is None:
        return reset_output_dir(name)
    directory = Path(output_dir) / name
    directory.mkdir(parents=True, exist_ok=True)
    return directory


def labelled_name(name, label=None):
    """Prefix the legacy unless the name already contains it, so shared folders keep files apart."""
    return name if not label or label.lower() in Path(name).stem.lower() else f"{label}_{name}"


def unused_path(path):
    if path.exists():
        raise RuntimeError(f"Refusing to overwrite an existing result file: {path}")
    return path


def convert_to_excel(txt_path, output_dir=None):
    excel_dir = run_output_dir(output_dir, "excel")
    excel_path = excel_dir / f"{txt_path.stem}.xlsx"
    if output_dir is not None:
        unused_path(excel_path)
    workbook = Workbook()
    sheet = workbook.active
    with txt_path.open(newline="", encoding="utf-8-sig") as handle:
        for row in csv.reader(handle):
            sheet.append(row)
            for cell in sheet[sheet.max_row]:
                if cell.data_type == "f":
                    cell.data_type = "s"
    workbook.save(excel_path)
    logger.info("Converted output to Excel: %s", excel_path)
    return excel_path


def download_task_output(page, task_id, output_dir=None, label=None):
    expect(task_detail_value(page, "Status")).to_have_text("Completed successfully")
    output = task_detail_value(page, "Output File Name")
    with page.expect_download(timeout=60000) as download_info:
        output.get_by_role("button", name="Download File", exact=True).click()
    download = download_info.value
    failure = download.failure()
    if failure:
        raise RuntimeError(f"Output download failed: {failure}")
    txt_dir = run_output_dir(output_dir, "txt")
    path = txt_dir / labelled_name(Path(download.suggested_filename).name, label)
    if output_dir is not None:
        unused_path(path)
    download.save_as(path)
    logger.info("Downloaded task %s output: %s", task_id, path)
    excel_path = convert_to_excel(path, output_dir)
    return path, excel_path


def click_next_button(page):
    next_button = page.get_by_role("button", name="Next")
    next_button.wait_for(state="visible", timeout=30000)
    next_button.click()
    page.wait_for_load_state("networkidle")


def capture_upload_proof(page, file_path, screenshot_dir=None, label=None):
    dialog = page.locator(".ant-modal").last

    row = dialog.locator("tbody tr", has=page.get_by_text(file_path.name, exact=True))
    try:
        row.wait_for(state="visible", timeout=15000)
        row.scroll_into_view_if_needed()
        # Cells paint their own background, so the highlight must go on each td.
        row.evaluate(
            "el => el.querySelectorAll('td').forEach(td => {"
            " td.style.background = '#c8e6c9'; td.style.fontWeight = '600'; })"
        )
    except PlaywrightTimeoutError:
        logger.warning("%s is not on the first page of the sorted list; capturing the dialog anyway.", file_path.name)

    page.mouse.move(0, 0)
    page.wait_for_timeout(300)
    # A per-file folder already carries the file name; repeating it can exceed Windows' 260-character path limit.
    if screenshot_dir is None:
        folder, name = reset_dir(SCREENSHOT_DIR), f"upload_{file_path.stem}"
    else:
        folder = Path(screenshot_dir)
        folder.mkdir(parents=True, exist_ok=True)
        name = f"{label}_upload" if label else "upload"
    path = folder / f"{name}_{datetime.now():%Y%m%d_%H%M%S}.png"
    dialog.locator(".ant-modal-content").screenshot(path=path)
    logger.info("Saved upload proof screenshot: %s", path)
    return path


def setup_logging():
    if logger.handlers:
        return
    ARTIFACT_DIR.mkdir(parents=True, exist_ok=True)
    logger.setLevel(logging.INFO)
    fmt = logging.Formatter("%(asctime)s [%(levelname)s] [%(threadName)s] %(message)s", "%Y-%m-%d %H:%M:%S")
    for handler in (logging.StreamHandler(), logging.FileHandler(LOG_FILE, encoding="utf-8")):
        handler.setFormatter(fmt)
        logger.addHandler(handler)


def launch_isolated_browser(playwright, headless):
    if headless:
        browser = playwright.chromium.launch(headless=True)
        context = browser.new_context(
            viewport={"width": 1400, "height": 900},
            screen={"width": 1400, "height": 900},
        )
    else:
        browser = playwright.chromium.launch(headless=False, args=["--start-maximized"])
        context = browser.new_context(no_viewport=True)
    return browser, context


def connect_or_launch_browser(playwright, headless, cdp_url=CHROME_CDP_URL):
    if cdp_url:
        logger.info("Connecting to existing Chrome at %s.", cdp_url)
        try:
            browser = playwright.chromium.connect_over_cdp(cdp_url, timeout=5000)
            if browser.contexts:
                return browser, browser.contexts[0], True
            logger.warning("Connected Chrome has no browser context; launching isolated Playwright browser.")
        except PlaywrightError as error:
            logger.warning("Chrome CDP connection unavailable (%s); launching isolated Playwright browser.", error)
    browser, context = launch_isolated_browser(playwright, headless)
    return browser, context, False


def run_workflow(file_path, headless=HEADLESS, pause_before_close=False, portal_options=None, output_dir=None,
                 credentials=None, vertex_url=None, partition=None, output_label=None):
    """Return the upload screenshot and the downloaded text and Excel outputs."""
    portal_options = validate_portal_options(portal_options) if portal_options is not None else load_portal_options()
    vertex_url = validate_vertex_url(vertex_url) if vertex_url else load_vertex_url()
    partition = validate_partition(partition) if partition else load_partition()
    vertex_host = urlsplit(vertex_url).hostname
    output_dir = Path(output_dir) if output_dir is not None else None
    error_screenshot = (output_dir / labelled_name("error.png", output_label)
                        if output_dir is not None else ERROR_SCREENSHOT)
    if output_dir is not None:
        output_dir.mkdir(parents=True, exist_ok=True)
    username, password = resolve_credentials(credentials)
    if not username or not password:
        raise RuntimeError(LOGIN_REQUIRED)

    logger.info("Starting upload of %s to %s, partition %s (headless=%s)", file_path, vertex_url, partition, headless)
    with sync_playwright() as p:
        browser, context, attached = connect_or_launch_browser(p, headless)
        page = context.new_page()
        lifecycle = {"closing": False}
        page.on("crash", lambda: logger.error("Vertex browser page crashed."))
        page.on("close", lambda: logger.error("Vertex automation page closed before cleanup.")
                if not lifecycle["closing"] else None)
        browser.on("disconnected", lambda: logger.error("Chrome disconnected during the workflow.")
                   if not lifecycle["closing"] else None)
        page.on("pageerror", lambda error: logger.error("Vertex frontend JavaScript error: %s", str(error)[:500]))
        page.on("requestfailed", lambda request: logger.warning(
            "Vertex request failed: %s %s (%s)", request.method, request.url.split("?", 1)[0], request.failure
        ) if urlsplit(request.url).hostname == vertex_host else None)
        page.on("response", lambda response: logger.warning(
            "Vertex returned HTTP %s for %s", response.status, response.url.split("?", 1)[0]
        ) if urlsplit(response.url).hostname == vertex_host and response.status >= 400 else None)
        try:
            if not headless and not attached:
                session = context.new_cdp_session(page)
                try:
                    window = session.send("Browser.getWindowForTarget")
                    session.send("Browser.setWindowBounds", {
                        "windowId": window["windowId"],
                        "bounds": {"windowState": "maximized"},
                    })
                finally:
                    session.detach()
            login(page, vertex_url, username, password)
            logger.info("Logged in. Current URL: %s", page.url.split("?", 1)[0].split("#", 1)[0])
            select_partition(page, partition)
            navigate_to_batch_client_interface(page)
            logger.info("Opened Batch Client Interface.")
            click_input_file_search(page)
            logger.info("Opened Input File Name file dialog.")
            upload_csv(page, file_path)
            logger.info("Uploaded and verified %s.", file_path.name)
            select_uploaded_file(page, file_path)
            logger.info("Selected uploaded file row.")
            proof = capture_upload_proof(page, file_path, output_dir / "screenshots" if output_dir is not None else None,
                                         output_label)
            save_selected_file(page, file_path)
            logger.info("Saved selection and verified Input File Name: %s", file_path.name)
            configure_batch_options(page, portal_options)
            run_reference = run_batch(page)
            task_id = open_submitted_task(page, run_reference)
            wait_for_task_success(page)
            txt_path, excel_path = download_task_output(page, task_id, output_dir, output_label)
            if pause_before_close:
                input("Press Enter to close the browser...")
            return {"screenshot": proof, "outputs": [txt_path, excel_path]}
        except (PlaywrightError, RuntimeError, AssertionError) as e:
            if not page.is_closed():
                page.screenshot(path=error_screenshot)
            logger.error("Automation failed (screenshot saved to %s): %s", error_screenshot, e)
            raise RuntimeError(f"{e}\n\nScreenshot saved to {error_screenshot}") from e
        finally:
            lifecycle["closing"] = True
            if attached:
                page.close()
            else:
                context.close()
                browser.close()


def parse_args():
    parser = argparse.ArgumentParser(description="Upload a CSV to Vertex Batch Client Interface.")
    parser.add_argument("file", type=Path, help="Path to the CSV file to upload")
    args = parser.parse_args()
    if args.file is not None:
        if not args.file.is_file():
            parser.error(f"File not found: {args.file}")
        args.file = args.file.resolve()
    return args


def main():
    args = parse_args()
    setup_logging()

    try:
        run_workflow(args.file, headless=HEADLESS, pause_before_close=not HEADLESS)
    except RuntimeError as e:
        sys.exit(f"Automation failed: {e}")


if __name__ == "__main__":
    main()
