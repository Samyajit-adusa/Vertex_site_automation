"""Partition selection against an offline page shaped like the Vertex O Series home page."""
import json

import pytest
from playwright.sync_api import sync_playwright

from automation import vertex

HOME_PAGE = """
<nav><a title="System">System</a></nav>
<header>
  <div class="partition-group">
    <div>Partition</div>
    <div class="chip"><span id="current">dev</span><button aria-label="search">&#128269;</button></div>
  </div>
  <div><button>Change Tracking Status</button></div>
</header>
<div role="dialog" id="dialog" hidden>
  <div>Select a Partition</div><button aria-label="Close">x</button>
  <div class="cards"></div>
</div>
<script>
  const partitions = ["admin", "dev", "sandbox", "test"];
  window.selections = 0;
  function render() {
    const current = document.getElementById("current").textContent;
    document.querySelector(".cards").innerHTML = partitions.map(name =>
      `<div class="card"><span>${name}</span>` +
      (name === current ? `<span>Current</span>` : `<button data-name="${name}">Select</button>`) + `</div>`).join("");
  }
  document.querySelector("[aria-label=search]").onclick = () => { render(); document.getElementById("dialog").hidden = false; };
  document.querySelector("[aria-label=Close]").onclick = () => { document.getElementById("dialog").hidden = true; };
  document.querySelector(".cards").onclick = event => {
    const name = event.target.dataset.name;
    if (!name) return;
    window.selections += 1;
    document.getElementById("dialog").hidden = true;
    setTimeout(() => { document.getElementById("current").textContent = name; }, 200);
  };
</script>
"""


@pytest.fixture(scope="module")
def browser():
    with sync_playwright() as playwright:
        browser = playwright.chromium.launch(headless=True)
        yield browser
        browser.close()


@pytest.fixture
def page(browser):
    page = browser.new_page()
    page.set_content(HOME_PAGE)
    yield page
    page.close()


@pytest.mark.parametrize("partition", ["test", "sandbox", "admin"])
def test_selects_requested_partition(page, partition):
    vertex.select_partition(page, partition)
    assert page.locator("#current").text_content() == partition
    assert page.evaluate("window.selections") == 1


def test_current_partition_is_left_unchanged(page):
    vertex.select_partition(page, "dev")
    assert page.evaluate("window.selections") == 0
    assert page.locator("#dialog").is_hidden()


def test_unknown_partition_reports_available_choices(page):
    with pytest.raises(RuntimeError, match="'prod' is not available.*sandbox"):
        vertex.select_partition(page, "prod")
    assert page.locator("#dialog").is_hidden()
    assert page.locator("#current").text_content() == "dev"


@pytest.mark.parametrize("value", ["", "  ", "a/b", "<script>", "x" * 65])
def test_invalid_partition_names_are_rejected(value):
    with pytest.raises(ValueError):
        vertex.validate_partition(value)


def test_partition_defaults_to_test_and_persists_with_url(tmp_path, monkeypatch):
    settings = tmp_path / "vertex_settings.json"
    monkeypatch.setattr(vertex, "VERTEX_SETTINGS_FILE", settings)
    assert vertex.load_partition() == "test"
    settings.write_text(json.dumps({"url": "https://site.example.com"}), encoding="utf-8")
    assert vertex.load_partition() == "test"
    vertex.save_partition(" sandbox ")
    vertex.save_vertex_url("https://other.example.com/")
    assert json.loads(settings.read_text(encoding="utf-8")) == {
        "url": "https://other.example.com", "partition": "sandbox"}
