# Vertex BCI Automation

Generate BCI inputs, submit them to Vertex, download outputs, and compare tax rates.
Choose either the Windows application or the Python script. Use your own authorized
Vertex account. SharePoint is optional and is OFF by default in the GUI.

## Option 1: Windows Application (No Python Needed)

1. Extract the entire `VertexBCI-<version>-Windows.zip` into a folder you can write to, such
   as Documents. Do not run it inside the ZIP or from Program Files.
2. Keep `VertexBCI.exe`, `_internal`, `browsers`, `config`, and `data` together.
3. Obtain approved master/reference workbooks separately and place them in
   `data/masters` and `data/references` using the configured filenames.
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

1. Open **Vertex Login**. Verify the HTTPS site URL with your administrator before
   entering your username and password. Use a test/non-production site for demos.
   Choose the **Partition** to work in (default **test**; also dev, sandbox,
   admin). After login the automation switches to it from the home page before
   opening the Batch Client Interface, clicking **Select** beside the chosen
   partition when a switch is needed. **Save site** remembers the URL and partition.
2. Leave **Remember login** off on shared machines. When enabled, login details
   are stored using Windows Credential Manager, not a text file.
3. Enter six-digit product class codes, separated by commas, and choose the
   document date. Leave **Generator config** at its supplied value.
4. Leave **Use SharePoint** OFF while its app secret is revoked. No SharePoint
   authentication or uploads are attempted. Local results still work.
5. Review **Portal Options**. The supplied configuration blocks posting, but
   running a workflow still uploads files and submits calculation jobs to Vertex.
6. Click **Run workflow**, review the confirmation, and wait for completion.
7. Click **Open results**. Review the comparison status and Excel reports; a
   completed workflow does not necessarily mean all tax rates matched.

**Generate only** creates inputs without contacting Vertex or SharePoint. Use
this first to check your setup. **Headless** hides the browser; leave it off when
demonstrating. Keep **Parallel (2)** off for a straightforward sequential run.

## Files and Results

- `data/masters`: approved generation workbooks, one each for Ahold and Delhaize.
- `data/references`: approved tax comparison workbooks.
- `artifacts/generated`: per-run generation manifest and CSV inputs.
- `artifacts/generator_output`: generated Excel inputs.
- `artifacts/downloads/master_latest`: latest Vertex outputs, screenshots,
  comparison reports, and run manifest. This folder is replaced on the next run.
- `artifacts/vertex_automation.log`: troubleshooting log.

Archive results before starting another run. Do not edit approved workbooks
without approval. Logs, screenshots, workbooks, and manifests contain business
information: keep them in an access-controlled location and share only with
authorized support staff. Do not send passwords, `.env`, or browser profiles.

## Troubleshooting

| Problem | What to do |
| --- | --- |
| SharePoint authentication fails | Turn **Use SharePoint** off and restart the run. Do not replace the revoked secret yourself. |
| Vertex login fails | Verify the approved URL, account access, VPN, and credentials. Follow company SSO/MFA policy; do not try to bypass it. |
| Partition is not available | The error lists the partitions shown to your account. Pick one of those or ask your Vertex administrator for access. |
| Missing master/reference workbook | Obtain approved workbooks separately and check the configured filenames. Releases do not include business data. |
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