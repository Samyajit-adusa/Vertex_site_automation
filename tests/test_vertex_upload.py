"""Offline tests for selecting an uploaded file in the Vertex dialog."""
import logging
from pathlib import Path

import pytest
from playwright.sync_api import TimeoutError as PlaywrightTimeoutError, sync_playwright

from automation import vertex


FILE_DIALOG = """
<div class="ant-form-item">
  <label>Input File Name</label><input id="input-file-name">
</div>
<div class="ant-modal">
  <div class="ant-modal-content">
    <h2>Select File(s)</h2>
    <table>
      <thead><tr><th>Select</th><th>Name</th><th id="modified">Date Modified</th></tr></thead>
      <tbody></tbody>
    </table>
    <button id="save">Save</button>
  </div>
</div>
<script>
  const header = document.querySelector("#modified");
  const tbody = document.querySelector("tbody");
  window.sorts = 0;
  window.savedFile = null;
  function renderRows() {
    tbody.innerHTML = ["older.csv", "target.csv"].map(name =>
      `<tr><td><input type="radio" name="file" value="${name}" aria-label="Name = ${name}"></td>` +
      `<td>${name}</td><td>Today</td></tr>`).join("");
  }
  header.onclick = () => {
    window.sorts += 1;
    if (header.hasAttribute("aria-sort")) {
      header.setAttribute("aria-sort", header.getAttribute("aria-sort") === "ascending"
        ? "descending" : "ascending");
    }
    renderRows();
  };
  document.querySelector("#save").onclick = () => {
    const selected = tbody.querySelector("input:checked");
    if (!selected) return;
    window.savedFile = selected.value;
    document.querySelector("#input-file-name").value = selected.value;
    document.querySelector(".ant-modal").style.display = "none";
  };
  renderRows();
</script>
"""


@pytest.fixture(scope="module")
def browser():
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=True)
        yield browser
        browser.close()


@pytest.mark.parametrize("has_sort_attribute", [False, True], ids=["no-aria-sort", "aria-sort"])
def test_upload_proof_preserves_selected_file(browser, tmp_path, has_sort_attribute):
    page = browser.new_page()
    try:
        page.set_content(FILE_DIALOG)
        if has_sort_attribute:
            page.locator("#modified").evaluate("el => el.setAttribute('aria-sort', 'ascending')")
        file_path = Path("target.csv")

        vertex.select_uploaded_file(page, file_path)
        assert page.get_by_role("radio", name="Name = target.csv").is_checked()
        sorts_before_proof = page.evaluate("window.sorts")
        earlier = tmp_path / "screenshots" / "Ahold_upload_20260101_000000.png"
        earlier.parent.mkdir()
        earlier.write_bytes(b"earlier")
        proof = vertex.capture_upload_proof(page, file_path, tmp_path / "screenshots", "Delhaize")

        assert page.evaluate("window.sorts") == sorts_before_proof
        assert page.get_by_role("radio", name="Name = target.csv").is_checked()
        assert proof.is_file()
        assert proof.name.startswith("Delhaize_upload_2")
        assert earlier.read_bytes() == b"earlier"
        vertex.save_selected_file(page, file_path)
        assert page.evaluate("window.savedFile") == file_path.name
        assert page.locator("#input-file-name").input_value() == file_path.name
        assert page.locator(".ant-modal").is_hidden()
    finally:
        page.close()


def test_upload_proof_fits_windows_path_limit_in_deep_folder(browser, tmp_path):
    file_path = Path("ATC_100005_Other_Household_Products_BCI_Delhaize.csv")
    # Folder of 225 characters: the old "upload_<file name>_<time>.png" name would exceed 259, the new one fits.
    padding = 225 - len(str(tmp_path / "x" / file_path.stem / "screenshots")) + 1
    folder = tmp_path / ("x" * padding) / file_path.stem / "screenshots"
    old_name_length = len(str(folder / f"upload_{file_path.stem}_20261123_143603.png"))
    assert old_name_length > 259
    page = browser.new_page()
    try:
        page.set_content(FILE_DIALOG.replace("target.csv", file_path.name))
        proof = vertex.capture_upload_proof(page, file_path, folder)
        assert proof.is_file()
        assert len(str(proof)) < 260
    finally:
        page.close()


def test_save_reselects_uploaded_file_after_list_refresh(browser, caplog):
    page = browser.new_page()
    try:
        page.set_content(FILE_DIALOG)
        file_path = Path("target.csv")
        vertex.select_uploaded_file(page, file_path)
        page.locator("#modified").click()
        page.get_by_role("radio", name="Name = older.csv").check()

        with caplog.at_level(logging.WARNING, logger="vertex"):
            vertex.save_selected_file(page, file_path)

        assert page.evaluate("window.savedFile") == file_path.name
        assert "selection was lost before saving" in caplog.text
    finally:
        page.close()


def test_save_does_not_use_another_file_when_target_is_missing(browser):
    page = browser.new_page()
    try:
        page.set_default_timeout(250)
        page.set_content(FILE_DIALOG)
        page.get_by_role("radio", name="Name = older.csv").check()
        page.get_by_role("radio", name="Name = target.csv").locator("xpath=ancestor::tr").evaluate(
            "row => row.remove()"
        )

        with pytest.raises(PlaywrightTimeoutError):
            vertex.save_selected_file(page, Path("target.csv"))

        assert page.evaluate("window.savedFile") is None
        assert page.locator(".ant-modal").is_visible()
    finally:
        page.close()
