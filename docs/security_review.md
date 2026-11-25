# Security Review: 2026-11-05 Release

> Historical report for the previous local build, not a verification of the
> current version. The 2026-11-11 publication preparation identified business
> workbooks in staged build outputs and ZIPs. Generated outputs are now excluded
> from the index, and versioned bundles omit operational data entirely. Old local
> ZIPs and agent checkpoint refs can still contain that data; do not publish
> them. See [the release guide](release.md) for the current process and review
> limitations. Earlier statements below about included workbooks apply only to
> that historical build.

## Scope and Method

Reviewed the Python GUI/workflow, credential handling, SharePoint authentication,
browser login, Excel conversion, API download path, local files, and packaging.
Ran Bandit against `automation` and `run.py`, pip-audit against the installed
environment, dependency compatibility checks, and regression tests. Raw scanner
reports are retained locally in `artifacts/security-*.json`, not in the release.

Release verification: 70 tests passed. Both ZIPs passed CRC/integrity checks and
checks for the locally configured SharePoint secret and private run artifacts.
The extracted EXE generated both legacy inputs from a fresh temporary folder
without service credentials (781 Ahold rows; 1,328 Delhaize rows). The packaged
GUI opened and exited with code 0; the packaged Node/Playwright driver launched
included Chromium in visible and headless modes and rendered an offline page.
Windows Defender status checking was cancelled; endpoint antivirus scanning is
not verified. This workstation smoke test does not establish compatibility with
every end-user device.

This is a code and dependency review, not a penetration test, security
certification, or guarantee that the application is vulnerability-free. External
Vertex/SharePoint policies and services were not tested or changed for this release.

## Findings and Changes

- Fixed formula injection in downloaded text-to-Excel conversion: leading `=`
  fields are stored as literal strings, not executable Excel formulas. Added a
  regression test. Approved input/reference workbooks must still be trusted.
- Removed query strings and fragments from the logged post-login URL to reduce
  session-information exposure.
- The initial dependency audit reported 55 advisories in certifi, filelock,
  opentelemetry-api, and Pillow. Upgraded to certifi 2026.10.23, filelock 4.2.9,
  opentelemetry-api 1.45.2, and Pillow 13.0.0. The repeat audit reported no known
  vulnerabilities; `pip check` reported no dependency conflicts.
- Bandit reported three low-severity items: B105 flags the CSS password selector
  (not a credential); two B606 items open local folders using `os.startfile`
  (no shell command interpolation). No medium/high findings were reported.
- Packaging explicitly excludes `.env`, personal browser profiles, previous run
  data, screenshots, logs, and saved credentials. Config and approved business
  workbooks are copied separately using an allowlist.

## Existing Controls

- GUI password fields are masked; optional saved logins use the OS keyring and
  the packaged build includes the Windows Credential Manager backend.
- Password-entry Playwright errors are replaced by a generic error so typed
  passwords are not echoed. SharePoint OAuth diagnostics redact configured values.
- Vertex URLs require HTTPS and reject credentials embedded in the URL. Network
  clients use normal certificate verification; no TLS-bypass option is enabled.
- API file downloads resolve paths and enforce containment under the output root.
- SharePoint is off by default in the GUI. Its revoked secret is not distributed.
- PyInstaller uses no UPX compression; Chromium is the Playwright-managed runtime.

## Residual Risks and Release Conditions

- The GUI allows arbitrary HTTPS Vertex URLs. Obtain administrator confirmation
  before entering credentials; HTTPS alone does not establish that a site is trusted.
- Local artifacts, screenshots, approved workbooks, and manifests can expose
  business information. Use access-controlled storage and an approved retention
  policy. Each run keeps a new timestamped results folder, so delete old run
  folders under `artifacts/<out>/downloads` according to that policy.
- Configuration files are trusted local inputs and can redirect data paths.
  Keep the application folder writable only by the user and authorized administrators.
- The optional developer HTTP API has no authentication and is not started or
  included in the executable. Do not expose it to untrusted networks.
- Optional remote-debugging browser reuse gives the automation access to the
  browser session. It is not configured in the release; do not expose debugging
  endpoints or distribute authenticated browser profiles.
- CLI/API callers still default to SharePoint enabled; source CLI users must
  pass `--skip-sharepoint` while access is revoked.
- The executable is unsigned. Obtain organizational signing and endpoint-security
  approval before wider rollout. SHA-256 hashes establish file integrity only
  when received through a trusted channel.
- The included Chromium runtime is not covered by pip-audit. Keep Playwright and
  Chromium current and apply organizational endpoint scanning policies.
- No live Vertex job or SharePoint upload was run for release verification.
  Perform an authorized non-production acceptance run before production use.