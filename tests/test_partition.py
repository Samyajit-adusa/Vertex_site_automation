"""Partition selection against an offline page shaped like the Vertex O Series home page."""
import json

import pytest
from playwright.sync_api import sync_playwright

from automation import modes, vertex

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
    const name = event.target.closest("[data-name]")?.dataset.name;
    if (!name) return;
    event.preventDefault();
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


@pytest.mark.parametrize("partition", ["test", "sandbox", "admin"])
@pytest.mark.parametrize("control", [
    '<a href="#" data-name="${name}"><span>Select</span></a>',
    '<span tabindex="0" data-name="${name}">Select</span>',
    '<button data-name="${name}"><span>Select</span></button>',
    '<input type="button" data-name="${name}" value="Select">',
], ids=["link", "text-control", "nested-button", "input-button"])
def test_selects_control_beside_requested_partition(page, partition, control):
    page.goto("about:blank")
    page.set_content(HOME_PAGE.replace('<button data-name="${name}">Select</button>', control))
    vertex.select_partition(page, partition)
    assert page.locator("#current").text_content() == partition
    assert page.evaluate("window.selections") == 1


def test_hidden_partition_labels_and_select_controls_are_ignored(page):
    markup = HOME_PAGE.replace(
        '<div class="card"><span>${name}</span>',
        '<div class="card"><span hidden>${name}</span><section><strong>${name}</strong></section>',
    ).replace(
        '<button data-name="${name}">Select</button>',
        '<button hidden>Select</button><a href="#" data-name="${name}"><span>Select</span></a>',
    )
    page.goto("about:blank")
    page.set_content(markup)
    vertex.select_partition(page, "test")
    assert page.locator("#current").text_content() == "test"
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
    vertex.save_partition(" sandbox ", mode="ecommerce")
    vertex.save_vertex_url("https://other.example.com/", mode="ecommerce")
    saved = json.loads(settings.read_text(encoding="utf-8"))
    assert saved["sites"]["ecommerce"] == {"url": "https://other.example.com", "partition": "sandbox"}
    assert vertex.load_vertex_settings("ecommerce") == {"url": "https://other.example.com", "partition": "sandbox"}


def test_each_mode_keeps_its_own_site_and_partition(tmp_path, monkeypatch):
    monkeypatch.setattr(vertex, "VERTEX_SETTINGS_FILE", tmp_path / "vertex_settings.json")
    _, available = modes.load_modes()
    assert vertex.load_selected_mode() == "brick_and_mortar"
    assert vertex.load_vertex_url("brick_and_mortar") == "https://adusa2.ondemand.vertexinc.com"
    assert vertex.load_vertex_url("ecommerce") == "https://peapoddigitallabs.ondemand.vertexinc.com"
    vertex.save_partition("dev", mode="Brick & Mortar")
    vertex.save_selected_mode("eCommerce")
    assert vertex.load_selected_mode() == "ecommerce"
    assert vertex.load_partition() == "test"
    assert vertex.load_partition("brick_and_mortar") == "dev"
    assert set(available) == {"brick_and_mortar", "ecommerce"}


def test_pre_mode_settings_keep_partition_but_use_mode_urls(tmp_path, monkeypatch):
    settings = tmp_path / "vertex_settings.json"
    monkeypatch.setattr(vertex, "VERTEX_SETTINGS_FILE", settings)
    settings.write_text(json.dumps({"url": "https://adusa2.ondemand.vertexinc.com", "partition": "sandbox"}))
    assert vertex.load_vertex_settings("ecommerce") == {
        "url": "https://peapoddigitallabs.ondemand.vertexinc.com", "partition": "sandbox"}
    assert vertex.load_partition("brick_and_mortar") == "sandbox"


def test_mode_config_defines_separate_folders_and_store_lists():
    default, available = modes.load_modes()
    assert default == "brick_and_mortar"
    bm, ecom = available["brick_and_mortar"], available["ecommerce"]
    assert (bm.store_list_sheet, ecom.store_list_sheet) == ("B&M Store List", "Prism Store List")
    assert bm.master_dir != ecom.master_dir and bm.artifact_dir != ecom.artifact_dir
    assert bm.downloads_dir.is_relative_to(bm.artifact_dir)
    assert all(path.parent.name == "references" for path in bm.references.values())
    with pytest.raises(ValueError, match="Unknown mode"):
        modes.get_mode("wholesale")
