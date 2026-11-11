import hashlib
from pathlib import Path
from zipfile import ZipFile

import pytest

from scripts import release


@pytest.fixture
def release_tree(tmp_path, monkeypatch):
    root = tmp_path / "repo"
    names = [*release.SHARED_FILES, "run.py", "requirements.txt", "automation/__init__.py"]
    for name in names:
        path = root / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text("1.0.0\n" if name == "VERSION" else "example\n", encoding="ascii")
    monkeypatch.setattr(release, "tracked_files", lambda _: names)
    return root, names


@pytest.mark.parametrize("value", ["1.0", "01.0.0", "1.0.0-rc.1", "v1.0.0", "../1.0.0"])
def test_invalid_versions_are_rejected(tmp_path, value):
    (tmp_path / "VERSION").write_text(value, encoding="ascii")
    with pytest.raises(ValueError, match="MAJOR.MINOR.PATCH"):
        release.version(tmp_path)


def test_tag_must_match_version(release_tree):
    root, _ = release_tree
    assert release.version(root, "v1.0.0") == "1.0.0"
    with pytest.raises(ValueError, match="must match VERSION"):
        release.version(root, "v1.0.1")


@pytest.mark.parametrize("name", [
    ".env", ".env.production", "config/.env.example",
    "build/source-release/run.py", "dist/release.zip",
    "data/masters/customer.json", "elsewhere/book.XLSX", "results.csv",
    "artifacts/screenshot.png", ".auth/state.json", "private.key",
])
def test_tracked_private_files_are_rejected(release_tree, name):
    root, names = release_tree
    names.append(name)
    with pytest.raises(ValueError, match="Local-only files are tracked"):
        release.check_repository(root)


def test_source_staging_uses_only_tracked_allowlist(release_tree, tmp_path):
    root, names = release_tree
    for name in (".env", "data/masters/customer.xlsx", "automation/local_debug.py"):
        path = root / name
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text("must not ship", encoding="ascii")
    stage = tmp_path / "stage"
    release.stage_source(root, stage)
    packaged = {
        path.relative_to(stage / "source").as_posix()
        for path in (stage / "source").rglob("*") if path.is_file()
    }
    assert packaged == set(names)
    with pytest.raises(FileExistsError):
        release.stage_source(root, stage)


def test_missing_tracked_release_input_is_rejected(release_tree, tmp_path):
    root, names = release_tree
    names.remove("config/generator.json")
    with pytest.raises(ValueError, match="Release inputs must be tracked"):
        release.stage_source(root, tmp_path / "stage")


def make_windows_payload(stage: Path) -> Path:
    windows = stage / "windows" / "VertexBCI"
    (windows / "browsers").mkdir(parents=True)
    (windows / "_internal").mkdir()
    (windows / "VertexBCI.exe").write_bytes(b"synthetic executable")
    (windows / "browsers" / "runtime.txt").write_text("synthetic browser", encoding="ascii")
    return windows


def test_archives_and_checksums_are_versioned_and_data_free(release_tree, tmp_path):
    root, names = release_tree
    stage = tmp_path / "stage"
    release.stage_source(root, stage)
    make_windows_payload(stage)
    output = tmp_path / "output"
    release.package(stage, output)
    assert {path.name for path in output.iterdir()} == {
        "VertexBCI-1.0.0-source.zip", "VertexBCI-1.0.0-Windows.zip", "SHA256SUMS.txt",
    }
    for line in (output / "SHA256SUMS.txt").read_text(encoding="ascii").splitlines():
        digest, name = line.split("  ")
        archive = output / name
        assert hashlib.sha256(archive.read_bytes()).hexdigest() == digest
        with ZipFile(archive) as bundle:
            assert bundle.testzip() is None
            assert bundle.read("VERSION") == (root / "VERSION").read_bytes()
            assert ".env.example" in bundle.namelist()
            assert all(not release.is_private_payload(member) for member in bundle.namelist())
            if name.endswith("-source.zip"):
                assert set(bundle.namelist()) == set(names)
            else:
                assert "VertexBCI.exe" in bundle.namelist()
                assert "run.py" not in bundle.namelist()
    with pytest.raises(FileExistsError):
        release.package(stage, output)


@pytest.mark.parametrize("bundle,name", [
    ("source", ".env.production"),
    ("source", "data/masters/customer.xlsx"),
    ("windows/VertexBCI", "artifacts/screenshot.png"),
    ("windows/VertexBCI", "data/references/customer.xlsx"),
    ("windows/VertexBCI", "browsers/chromium/debug.log"),
])
def test_packaging_rejects_private_data_before_writing_archives(release_tree, tmp_path, bundle, name):
    root, _ = release_tree
    stage = tmp_path / "stage"
    release.stage_source(root, stage)
    make_windows_payload(stage)
    private = stage / bundle / name
    private.parent.mkdir(parents=True, exist_ok=True)
    private.write_bytes(b"private")
    output = tmp_path / "output"
    with pytest.raises(ValueError, match="Private/local data"):
        release.package(stage, output)
    assert not output.exists()


def test_checked_in_tree_obeys_release_policy():
    release.check_repository(release.ROOT)
