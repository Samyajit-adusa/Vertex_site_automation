# BCI Template Generation – Backend

The generator is part of the master automation workflow. Start the application from the project root with `python run.py --gui`, or use `python run.py 100005 --current --generate-only` to generate without submitting Vertex jobs. API details are in `generator_api.md`.

Project layout:

```text
run.py                   Main CLI and GUI launcher
automation/workflow.py   Generation, scheduling, GUI, and comparison orchestration
automation/vertex.py     Browser login, uploads, task monitoring, and downloads
automation/comparison.py Tax-rate validation and report formatting
automation/bci/          Generator service, rules, API, and CLI
config/                  Generator, portal, mode, and Vertex site settings
data/<mode>/masters/     Approved generation workbooks (mode: brick_and_mortar or ecommerce)
data/<mode>/references/  Tax-rate comparison workbooks
artifacts/bm|ecom/       Generated files, downloads, and screenshots per mode; shared log in artifacts/
tests/                   Master integration and generator tests
docs/                    Generator documentation
```

Modes (Brick & Mortar, eCommerce) are defined in `config/modes.json`: each has its own Vertex URL, store-list tab (`B&M Store List` or `Prism Store List`), master and reference folders, and artifact folder. Choose the mode in the GUI or with `--mode`. The Vertex site URL and partition are set per mode on the GUI's **Vertex Login** tab and stored in `config/vertex_settings.json` as `{"mode": ..., "sites": {<mode>: {"url", "partition"}}}`. The Vertex username and password are entered on the same tab and, if remembered, stored in Windows Credential Manager; they are not kept in `.env`. The root `.env` holds only the SharePoint app credentials and browser options. Settings and data paths are resolved independently of the terminal working directory. Use `python -m automation.vertex path/to/file.csv` for standalone single-file uploads; it uses the saved login and the selected mode's URL.

### Reuse a signed-in Chrome session

Playwright cannot attach to an already-running Chrome unless it was started with remote debugging enabled. Start a dedicated Chrome profile from PowerShell:

```powershell
& "$env:ProgramFiles\Google\Chrome\Application\chrome.exe" --remote-debugging-port=9222 --user-data-dir="$env:LOCALAPPDATA\VertexAutomationChrome" "https://peapoddigitallabs.ondemand.vertexinc.com"
```

Sign in to Vertex in that window, then set `CHROME_CDP_URL=http://127.0.0.1:9222` in `.env` and start the workflow. The automation uses that signed-in browser context and closes only its own tab. If the debugging endpoint is unavailable, it logs a warning and falls back to its isolated Playwright browser. This dedicated profile is separate from a regular Chrome session; the existing Chrome process cannot be attached retroactively.

## 1. Setup

```
pip install -r requirements.txt
```

Put the master workbooks in `data/<mode>/masters/`, one per legacy. The legacy is read from the file name, so the name must contain `Ahold` or `Delhaize`, e.g. `ATC_100005_Other_Household_Products_BCI_Ahold.xlsx`. The workflow uses the selected mode's folder; the generator-only CLI and API use `master_dir` in `config/generator.json` (Brick & Mortar). Each workbook needs:

- **BCI Template** – the approved template. Its rows (stores, Division Codes, constants) are reused for every new code. The workbook must have been saved in Excel, so the formula columns (Division Code, Document Number) have their values stored.
- **ATC Matrix** (optional) – only used to put the code's description in the file name.

Location codes may be alphabetic, numeric, or alphanumeric. Store codes with leading zeros as text and use the same code in the master and reference workbooks. If a reference tab repeats a column header (case and whitespace are ignored), comparison logs a warning and uses the leftmost column, even when its value is blank.

## 2. Run

| How | Command |
|---|---|
| Optional generator API | `uvicorn automation.bci.api:app --reload` → docs at http://localhost:8000/docs |
| Generator-only CLI | `python -m automation.bci.cli 100005 100010 --date 2026-09-30` or `python -m automation.bci.cli 100005 --current` |
| List valid codes | `python -m automation.bci.cli --list-codes` |
| Tests | `python -m pytest` |

Generator files are written to `artifacts/<out>/generator_output/<document date>/`, where `<out>` is `bm` or `ecom`. Upload-ready CSVs are in `artifacts/<out>/generated/`; master results are kept per run in `artifacts/<out>/downloads/<YYYYMMDD_HHMMSS>/<code>/` (for example `20261125_130842/100005`), where Ahold and Delhaize files share the code folder. Folder names are kept short because Windows limits paths to 260 characters unless long paths are enabled.

## 3. Business rules

The approved **BCI Template** tab is the base. For each requested Product Class Code, every row is copied exactly, so each code gets the same store and Division Code combinations as 100005. Only these columns change:

| Column | New value |
|---|---|
| **E – Document Date** | Current date or the custom date |
| **I – Product Class Code** | The requested code |
| F – Document Number | Recalculated as `<Destination Location Code>-<Product Class Code>`. In the approved template it is a formula of H and I, so it follows column I. |

All other columns (A–D, G, H, J–L) stay exactly as in the approved template. The dynamic columns are listed in `config/generator.json` under `template.dynamic_columns`.

**Output modes.** `combine_legacies: false` (current configuration) generates separate Ahold and Delhaize files per code. With `combine_legacies: true`, each code gets one combined file: Ahold rows followed by Delhaize rows. Combined mode requires both masters. Separate outputs are required by the current comparison integration.

**Checked against the approved files.** Generating 100005 with date 2026-09-01 gives a file equal to the approved Ahold tab followed by the approved Delhaize tab, row for row. Generating any other code changes only columns E, F and I.

The Delhaize template has `HBS-100005` twice, because the approved tab has it twice. The copy keeps both rows and the response shows a warning. Set `duplicate_document_numbers` to `"error"` to make this fail the Delhaize template for that code instead.

## 4. Code structure

| Module | Responsibility |
|---|---|
| `bci/validation.py` | Product Class Code input checks: empty, blank, format, duplicates, request size |
| `bci/dates.py` | Current / Custom date, strict `YYYY-MM-DD` parsing, future/too-old rules |
| `bci/master_data.py` | Reads the approved BCI Template tab + optional ATC Matrix; caches until the file changes |
| `bci/rules.py` | Copies the base rows, sets the dynamic columns, validates before writing |
| `bci/writer.py` | File naming, idempotency (content hash), atomic save |
| `bci/service.py` | Orchestration; per-code and per-legacy error isolation; structured response |
| `bci/api.py` / `bci/cli.py` | Thin HTTP / command-line wrappers around `BCIService` |
| `bci/errors.py` | Error classes and codes |
| `bci/logging_setup.py` | Console + `logs/bci_YYYYMMDD.log` |

## 5. Error-handling strategy

1. **Request level → HTTP 400, nothing processed.** Empty code list, too many codes, missing/invalid/future date.
2. **Product Class Code level.** A bad or unknown code gets `FAILED` with an error code, and the other codes still run.
3. **Template (legacy) level.**
   - A broken master file, an empty BCI Template, a validation failure or a save failure fails only that legacy's file for that code.
   - Results roll up as `SUCCESS`, `PARTIAL_SUCCESS` or `FAILED`.
4. **No partial or corrupted files.**
   - Rows are validated before anything is written: columns, blanks, Document Number pattern, duplicates.
   - The file is saved to a temporary file and then swapped in with an atomic rename.
   - If the save fails, the temporary file is deleted.
5. **Unexpected exceptions** are caught per template, logged with a stack trace, and reported as `UNEXPECTED_ERROR`. One failure never stops the rest of the request.

## 6. Idempotency

- The output path is fixed by Product Class Code + document date.
- Before writing, the new content is hashed and compared with the content of any existing file:
  - identical → `UNCHANGED`, nothing is written;
  - different → `REPLACED`. Set `"on_existing": "error"` to refuse and report a conflict instead.
- Reruns never create duplicate files, and each response includes the `sha256` of the file content.

## 7. Logging strategy

Every line is tagged with the request id and the Product Class Code, e.g.

```
INFO  bci.service [8099bdf067e3] request: codes=['100010', '12AB'] date=2026-09-30 (CUSTOM)
WARNING bci.service [8099bdf067e3] PCC 12AB rejected: Invalid Product Class Code '12AB': must match ^\d{6}$
INFO  bci.service [8099bdf067e3] PCC 100010: CREATED ATC_100010_BCI.xlsx (2109 rows: Ahold 781, Delhaize 1328)
INFO  bci.service [8099bdf067e3] finished: PARTIAL_SUCCESS
```

Logs go to the console and to `logs/bci_YYYYMMDD.log`. Loading a master file logs its row count and base code.

## 8. UI integration (for the UI developer)

1. **Product Class Code input**: a field that accepts one or more 6-digit codes. `GET /product-class-codes` returns the allowed pattern and any codes with a description in the ATC Matrix, which can be offered as suggestions.
2. **Date choice**: a "Current date / Custom date" toggle.
   - Current date → send `use_current_date: true`.
   - Custom date → send `use_current_date: false` and `document_date` as `YYYY-MM-DD`.
3. **Generate**: `POST /generate-bci-template`.
   - On `400`, show `error.message` next to the relevant input.
   - On `200`, show one row per `results[]` item with its `status`.
   - Under each result, show its file from `templates[]`: file name, row count (with the per-legacy counts in `legacies`), action, and a **Download** link to `GET /bci-templates/{file_path}`.
4. **Messages**: show `warnings` (request level and per code) as non-blocking notices. Show each `error.message` for `FAILED` items.

## 9. Configuration reference (`config.json`)

| Key | Purpose |
|---|---|
| `product_class_code.pattern` | Valid format (default 6 digits) |
| `product_class_code.require_in_atc_matrix` | Reject codes not in the ATC Matrix (default `false`: any 6-digit code is allowed) |
| `product_class_code.max_codes_per_request` | Request size limit |
| `document_date.allow_future` | Allow future document dates (default `false`) |
| `document_date.max_days_in_past` | Optional age limit (`null` = none) |
| `template.columns` | Expected column order of the BCI Template |
| `template.dynamic_columns` | Columns that change per request (Document Date, Product Class Code) |
| `template.document_number_pattern` | How Document Number is rebuilt |
| `template.duplicate_document_numbers` | `warn` (default) or `error` |
| `output.combine_legacies` | `true` (default): one file per code with all legacies. `false`: one file per code per legacy. |
| `output.file_name_combined` / `output.file_name` / `output.subfolder` | Naming for combined / separate files. Placeholders: `{product_class_code}`, `{description}`, `{legacy}`, `{document_date}` |
| `output.on_existing` | `replace_if_changed` (default) or `error` |

**File names.** The description comes from the ATC Matrix when the code is listed there, e.g. `ATC_100005_Other_Household_Products_BCI.xlsx`. For other codes it is left out, e.g. `ATC_100010_BCI.xlsx`.
