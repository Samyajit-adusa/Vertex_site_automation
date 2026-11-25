# Vertex BCI Automation

Generate BCI inputs, submit them to Vertex, download outputs, and compare tax rates.
Choose either the Windows application or the Python script. Use your own authorized
Vertex account. SharePoint is optional and is OFF by default in the GUI.

## Option 1: Windows Application (No Python Needed)

1. Extract the entire `VertexBCI-<version>-Windows.zip` into a folder you can write to, such
   as Documents. Do not run it inside the ZIP or from Program Files.
2. Keep `VertexBCI.exe`, `_internal`, `browsers`, `config`, and `data` together.
3. Obtain approved master/reference workbooks separately and place them in the
   folder for their mode (see [Modes](#modes-brick--mortar-and-ecommerce)) using
   the configured filenames.
4. Double-click `VertexBCI.exe`. Chromium is included; no browser setup is needed.

Use a supported Windows 11 x64 computer with access to the company network/VPN
and Vertex. The app is not code-signed. If company security blocks it, contact IT;
do not disable antivirus or bypass company policy. Release checksums are supplied
for integrity checking, but are not a substitute for a trusted distribution channel.

## Option 2: Python Script

Install Python 3.14 x64 from your company's approved source, including Tcl/Tk.
Extract `VertexBCI-<version>-source.zip`, provision the approved workbooks separately,
open PowerShell in that folder, and run:

```powershell
py -3.14 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -m playwright install chromium
.\.venv\Scripts\python.exe run.py --gui
```

Activation is not required. If a download is blocked, ask IT about the approved
Python package index, proxy, and Playwright download access. Do not disable TLS
verification. This release was tested with Python 3.14 on Windows x64.

## Run a Workflow

1. Choose the **Mode** at the top of the window: **Brick & Mortar** (default) or
   **eCommerce**. The mode decides the Vertex site, the workbook folders, the
   results folder, and the store-list tab comparison reads. It is remembered.
2. Open **Vertex Login**. Verify the HTTPS site URL with your administrator before
   entering your username and password. Use a test/non-production site for demos.
   Choose the **Partition** to work in (default **test**; also dev, sandbox,
   admin). After login the automation switches to it from the home page before
   opening the Batch Client Interface, clicking **Select** beside the chosen
   partition when a switch is needed. **Save site** remembers the URL and
   partition for the current mode; each mode keeps its own.
3. Leave **Remember login** off on shared machines. When enabled, login details
   are stored using Windows Credential Manager, not a text file.
4. Enter six-digit product class codes, separated by commas, and choose the
   document date. Leave **Generator config** at its supplied value.
5. Leave **Use SharePoint** OFF while its app secret is revoked. No SharePoint
   authentication or uploads are attempted. Local results still work.
6. Review **Portal Options**. The supplied configuration blocks posting, but
   running a workflow still uploads files and submits calculation jobs to Vertex.
7. Click **Run workflow**, review the confirmation (it shows the mode and its
   folders), and wait for completion.
8. Click **Open results**. Review the comparison status and Excel reports; a
   completed workflow does not necessarily mean all tax rates matched.

**Generate only** creates inputs without contacting Vertex or SharePoint. Use
this first to check your setup. **Headless** hides the browser; leave it off when
demonstrating. Keep **Parallel (2)** off for a straightforward sequential run.

## Modes: Brick & Mortar and eCommerce

Modes are defined in `config/modes.json`. Each mode has its own Vertex site,
store-list tab, workbooks, and results:

| | Brick & Mortar (default) | eCommerce |
| --- | --- | --- |
| Vertex site | `https://adusa2.ondemand.vertexinc.com` | `https://peapoddigitallabs.ondemand.vertexinc.com` |
| Store-list tab in reference workbooks | `B&M Store List` | `Prism Store List` |
| Master workbooks | `data/brick_and_mortar/masters` | `data/ecommerce/masters` |
| Reference workbooks | `data/brick_and_mortar/references` | `data/ecommerce/references` |
| Results and outputs | `artifacts/bm/...` | `artifacts/ecom/...` |

Comparison only accepts the current mode's store-list tab, so a workbook placed
in the wrong mode's folder stops with an error that lists the tabs it has.
Location codes may contain letters, numbers, or both. Store codes with leading
zeros as text and use the same code in the master and reference workbooks.
If a reference tab has duplicate column headers (ignoring case and whitespace),
comparison uses the leftmost column and logs a warning.

## Files and Results

In `data/<mode>`, `<mode>` is `brick_and_mortar` or `ecommerce`. In
`artifacts/<out>`, `<out>` is the shorter `bm` or `ecom`, which keeps result
paths within the Windows 260-character limit. Install the application in a
short folder such as `C:\VertexBCI` or Documents; very deep folders can still
exceed the limit, and Excel cannot open files whose full path is longer than
218 characters.

- `data/<mode>/masters`: approved generation workbooks, one each for Ahold and Delhaize.
- `data/<mode>/references`: approved tax comparison workbooks.
- `artifacts/<out>/generated`: per-run generation manifest and CSV inputs.
- `artifacts/<out>/generator_output`: generated Excel inputs.
- `artifacts/<out>/downloads/<YYYYMMDD_HHMMSS>`: one folder per run, holding the
  run `manifest.json` and one folder per product code such as `100005`. Ahold and
  Delhaize results share that code folder (`txt`, `excel`, `screenshots`,
  `comparison`), with the legacy name in each file name. Earlier runs are kept;
  delete old run folders according to your retention policy.
- `artifacts/vertex_automation.log`: troubleshooting log.

Do not edit approved workbooks
without approval. Logs, screenshots, workbooks, and manifests contain business
information: keep them in an access-controlled location and share only with
authorized support staff. Do not send passwords, `.env`, or browser profiles.

## Troubleshooting

| Problem | What to do |
| --- | --- |
| SharePoint authentication fails | Turn **Use SharePoint** off and restart the run. Do not replace the revoked secret yourself. |
| Vertex login fails | Verify the approved URL, account access, VPN, and credentials. Follow company SSO/MFA policy; do not try to bypass it. |
| Partition is not available | The error lists the partitions shown to your account. Pick one of those or ask your Vertex administrator for access. |
| Missing master/reference workbook | Obtain approved workbooks separately and check the configured filenames and that they are in the selected mode's folder. Releases do not include business data. |
| "store list" tab not found | The reference workbook belongs to the other mode, or its tab is misnamed. Brick & Mortar needs `B&M Store List`; eCommerce needs `Prism Store List`. |
| Missing browser | EXE: restore the complete extracted folder. Script: rerun the Chromium install command. |
| Permission error | Extract to a writable local folder, not Program Files or a read-only share. |
| Comparison says REVIEW_REQUIRED | Inspect mismatches and unvalidated rows; refer them to the tax-data owner. |

For support, provide the error message, time, product codes, and a reviewed,
sanitized log. Never provide your password or SharePoint secret.

## Script Commands (Optional)

```powershell
# Generate inputs only, without contacting either service:
.\.venv\Scripts\python.exe run.py 100005 --generate-only

# Process and compare with no SharePoint requests:
.\.venv\Scripts\python.exe run.py 100005 --current --skip-sharepoint

# Use a specific Vertex partition (default: the saved one, otherwise test):
.\.venv\Scripts\python.exe run.py 100005 --current --skip-sharepoint --partition sandbox

# Choose the mode (default: the one last selected, otherwise brick_and_mortar):
.\.venv\Scripts\python.exe run.py 100005 --current --skip-sharepoint --mode ecommerce
```

Important: non-GUI script runs currently enable SharePoint unless you supply
`--skip-sharepoint`. The GUI always starts with SharePoint off.

## Maintainers

The current version is recorded in [VERSION](VERSION). See
[the release guide](docs/release.md) for what to commit, private GitHub setup,
version bumps, draft releases, build verification, and rollback. Changes are
recorded in [CHANGELOG.md](CHANGELOG.md) in the repository.

[The historical security review](docs/security_review.md) records the previous
local release review, not certification of future versions.
Distribute code through an approved private channel and
operational workbooks separately through approved access-controlled storage.