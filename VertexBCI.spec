from PyInstaller.utils.hooks import collect_data_files


analysis = Analysis(
    ["run.py"],
    pathex=[],
    binaries=[],
    datas=collect_data_files("customtkinter") + collect_data_files("playwright"),
    hiddenimports=["keyring.backends.Windows"],
    hookspath=[],
    runtime_hooks=[],
    excludes=["pytest", "bandit", "pip_audit", "fastapi", "uvicorn"],
    noarchive=False,
)
archive = PYZ(analysis.pure)
executable = EXE(
    archive,
    analysis.scripts,
    [],
    exclude_binaries=True,
    name="VertexBCI",
    debug=False,
    strip=False,
    upx=False,
    console=False,
)
distribution = COLLECT(
    executable,
    analysis.binaries,
    analysis.datas,
    strip=False,
    upx=False,
    name="VertexBCI",
)