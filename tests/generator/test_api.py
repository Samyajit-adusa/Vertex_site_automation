import importlib

import pytest

fastapi = pytest.importorskip("fastapi")
from fastapi.testclient import TestClient  # noqa: E402


@pytest.fixture
def client(settings, monkeypatch):
    import automation.bci.api as api
    importlib.reload(api)
    monkeypatch.setattr(api, "settings", settings)
    monkeypatch.setattr(api, "service", api.BCIService(settings))
    return TestClient(api.app)


def test_generate_and_download(client):
    r = client.post("/generate-bci-template",
                    json={"product_class_codes": ["100005"], "document_date": "2026-09-01", "use_current_date": False})
    assert r.status_code == 200
    body = r.json()
    path = body["results"][0]["templates"][0]["file_path"]
    d = client.get(f"/bci-templates/{path}")
    assert d.status_code == 200 and d.content[:2] == b"PK"


def test_bad_request_returns_400(client):
    r = client.post("/generate-bci-template", json={"product_class_codes": [], "use_current_date": True})
    assert r.status_code == 400 and r.json()["error"]["code"] == "EMPTY_PRODUCT_CLASS_CODES"


def test_list_codes_and_traversal_blocked(client):
    codes = client.get("/product-class-codes").json()["product_class_codes"]
    assert {c["code"] for c in codes} == {"100005"}
    assert client.get("/bci-templates/../config.json").status_code == 404
