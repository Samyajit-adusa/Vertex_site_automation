"""Build data-free release archives from an explicit set of tracked source files."""
from __future__ import annotations

import argparse
import hashlib
import re
import shutil
import subprocess
from pathlib import Path, PurePosixPath
from zipfile import ZIP_DEFLATED, ZipFile

ROOT = Path(__file__).resolve().parent.parent
VERSION_PATTERN = r"(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)\.(0|[1-9][0-9]*)"
SHARED_FILES = (
    "VERSION", "README.md", "CHANGELOG.md", ".env.example",
    "docs/release.md", "docs/security_review.md",
    "config/generator.json", "config/portal_options.json",
    "config/modes.json", "config/vertex_settings.json",
    "data/brick_and_mortar/masters/.gitkeep", "data/brick_and_mortar/references/.gitkeep",
    "data/ecommerce/masters/.gitkeep", "data/ecommerce/references/.gitkeep",
)
LOCAL_DIRECTORIES = {
    ".git", ".venv", "venv", "__pycache__", ".pytest_cache", ".auth",
    "artifacts", "browser-profile", "playwright-report", "test-results",
}
DATA_SUFFIXES = {".xlsx", ".xlsm", ".xls", ".csv", ".log"}


def version(root: Path, tag: str | None = None) -> str:
    value = (root / "VERSION").read_text(encoding="ascii").strip()
    if not re.fullmatch(VERSION_PATTERN, value):
        raise ValueError("VERSION must be MAJOR.MINOR.PATCH with no leading zeroes.")
    if tag is not None and tag != f"v{value}":
        raise ValueError(f"Release tag must match VERSION: expected v{value}.")
    return value


def tracked_files(root: Path) -> list[str]:
    result = subprocess.run(
        ["git", "ls-files", "-z"], cwd=root, check=True, capture_output=True,
    )
    return [name for name in result.stdout.decode("utf-8").split("\0") if name]


def is_private_payload(name: str) -> bool:
    path = PurePosixPath(name)
    return (
        any(part.lower() in LOCAL_DIRECTORIES for part in path.parts)
        or (path.name.lower().startswith(".env") and name != ".env.example")
        or path.suffix.lower() in DATA_SUFFIXES
        or (path.parts[0].lower() == "data" and path.name != ".gitkeep")
    )


def check_repository(root: Path) -> None:
    blocked = [
        name for name in tracked_files(root)
        if is_private_payload(name)
        or PurePosixPath(name).parts[0].lower() in {"build", "dist"}
        or PurePosixPath(name).suffix.lower() in {
            ".zip", ".7z", ".exe", ".key", ".pem", ".pfx", ".p12",
        }
    ]
    if blocked:
        raise ValueError("Local-only files are tracked:\n" + "\n".join(blocked))
    version(root)


def copy_file(source: Path, destination: Path) -> None:
    if source.is_symlink() or any(parent.is_symlink() for parent in source.parents):
        raise ValueError(f"Release inputs must not be symbolic links: {source}")
    destination.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(source, destination)


def stage_source(root: Path, stage: Path) -> None:
    check_repository(root)
    tracked = set(tracked_files(root))
    names = set(SHARED_FILES) | {"run.py", "requirements.txt"}
    names.update(name for name in tracked if name.startswith("automation/") and name.endswith(".py"))
    missing = names - tracked
    if missing:
        raise ValueError("Release inputs must be tracked:\n" + "\n".join(sorted(missing)))
    source = stage / "source"
    source.mkdir(parents=True, exist_ok=False)
    for name in sorted(names):
        copy_file(root / name, source / name)


def validate_payload(directory: Path) -> list[Path]:
    files = []
    for path in sorted(directory.rglob("*")):
        name = path.relative_to(directory).as_posix()
        if path.is_symlink():
            raise ValueError(f"Unexpected symbolic link in release: {name}")
        if path.is_file():
            if is_private_payload(name):
                raise ValueError(f"Private/local data in release: {name}")
            files.append(path)
    return files


def package(stage: Path, output: Path) -> None:
    source = stage / "source"
    windows = stage / "windows" / "VertexBCI"
    release_version = version(source)
    if not (windows / "VertexBCI.exe").is_file():
        raise ValueError("Windows executable is missing.")
    if not (windows / "browsers").is_dir():
        raise ValueError("Bundled Chromium is missing.")
    if not (windows / "_internal").is_dir():
        raise ValueError("PyInstaller runtime is missing.")
    for name in SHARED_FILES:
        copy_file(source / name, windows / name)
    payloads = [(source, "source"), (windows, "Windows")]
    validated = [(directory, label, validate_payload(directory)) for directory, label in payloads]
    output.mkdir(parents=True, exist_ok=False)
    checksums = []
    for directory, label, files in validated:
        archive = output / f"VertexBCI-{release_version}-{label}.zip"
        with ZipFile(archive, "w", compression=ZIP_DEFLATED) as bundle:
            for path in files:
                bundle.write(path, path.relative_to(directory).as_posix())
        with ZipFile(archive) as bundle:
            if bundle.testzip() is not None:
                raise ValueError(f"Archive integrity check failed: {archive.name}")
        with archive.open("rb") as stream:
            digest = hashlib.file_digest(stream, "sha256").hexdigest()
        checksums.append(f"{digest}  {archive.name}\n")
    (output / "SHA256SUMS.txt").write_text("".join(checksums), encoding="ascii")


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    version_parser = commands.add_parser("version")
    version_parser.add_argument("--tag")
    commands.add_parser("check")
    stage_parser = commands.add_parser("stage")
    stage_parser.add_argument("directory", type=Path)
    package_parser = commands.add_parser("package")
    package_parser.add_argument("directory", type=Path)
    package_parser.add_argument("output", type=Path)
    args = parser.parse_args()
    if args.command == "version":
        print(version(ROOT, args.tag))
    elif args.command == "check":
        check_repository(ROOT)
        print("Tracked-file policy and VERSION checks passed (not a secret-content scan).")
    elif args.command == "stage":
        stage_source(ROOT, args.directory)
    elif args.command == "package":
        package(args.directory, args.output)


if __name__ == "__main__":
    main()
