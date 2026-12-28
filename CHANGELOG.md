# Changelog

## 1.2.1

- Comparison (from the updated ATC validation script): a numeric store-list Location Code (for example `02604`) is used directly as the store number; ATC Matrix cells with several plans (for example `2,3`) are validated using the first listed plan that has a rate (`MULTI_PLAN_RULE`); result sheets with a `Store Number` column reuse it instead of adding `Prism Store Number`.

## 1.2.0

- Keep earlier results: each run writes to a new `artifacts/<out>/downloads/<YYYYMMDD_HHMMSS>` folder instead of replacing `master_latest`.
- Ahold and Delhaize results for a product code are combined in one `<code>` folder, with legacy-named files (for example `Ahold_error.png` and `Delhaize_upload_<time>.png`). Existing result files are never overwritten.
- Update dependencies: Playwright 1.65.2, python-dotenv 1.2.4, pandas 3.1.1, FastAPI 0.165.0, Pydantic 2.14.4, pytest 9.2.0, certifi 2026.11.20, and pyinstaller-hooks-contrib 2026.10.
- Update pinned GitHub Actions: checkout v7.0.1, setup-python v7.1.0, upload-artifact v7.0.2, and download-artifact v8.0.2.

## 1.1.0

- Add Brick & Mortar (default) and eCommerce modes, configured in `config/modes.json`, with a GUI toggle and `--mode`.
- Each mode has its own Vertex URL, saved partition, store-list tab (`B&M Store List` / `Prism Store List`), `data/<mode>` workbook folders, and `artifacts/bm` or `artifacts/ecom` outputs.
- Keep result paths within the Windows 260-character limit: per-file result folders are named `<code>_<legacy>` and per-file upload screenshots are named `upload_<time>.png`.
- `config/vertex_settings.json` stores the selected mode and per-mode sites; older files keep their partition.
- Replace `config/comparison_options.json` with the per-mode references in `config/modes.json`.
- Comparison errors name the reference workbook, the step, and the tabs or columns that were found.
- Support numeric and alphanumeric location codes in comparison and preserve leading zeros; use the first duplicate reference column and log a warning.
- Accept lowercase alphanumeric location codes when validating generated document numbers.

## 1.0.1

- Click the visible Select control beside the exact partition name, including link-style controls.
- Preserve the selected upload while capturing its proof and reselect it if the file list refreshes.

## 1.0.0

- Initial versioned Python and Windows releases.
- Select the Vertex partition (test by default) after login, from the GUI or `--partition`.
- Install Chromium before browser tests in CI and release builds.
- Exclude operational workbooks, credentials, and run results from Git and release bundles.
- Validate changes in CI and build draft releases from matching version tags.
