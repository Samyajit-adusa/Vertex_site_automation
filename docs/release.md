# GitHub Publication and Releases

Use an organization-approved **private** GitHub repository. This automation
contains company-specific configuration and business rules; a data-free archive
is not permission to publish the code publicly. No open-source license is implied.

## What belongs in Git

Commit source under `automation`, `run.py`, tests with synthetic fixtures,
reviewed non-secret `config` defaults, `.env.example` with placeholders only,
requirements, the PyInstaller spec, build/release scripts, `VERSION`,
`CHANGELOG.md`, documentation, `.github`, `.gitignore`, `.gitattributes`, and
empty data-directory placeholders.

Never commit `.env` or its variants, credentials/certificates/private keys,
business workbooks/CSVs, browser authentication state/profiles, logs, screenshots,
run results, virtual environments, caches, `build`, `dist`, EXEs, or ZIPs.
Release bundles belong in GitHub Releases, not the Git history. Ignore rules
do not remove already tracked files; the CI tracked-file policy also blocks
these file categories, but **is not a secret-content scanner**.

Review changes to configuration and documentation too: credentials can leak in
any file, and a private repository still exposes them to every authorized reader.
Keep real master/reference workbooks in approved access-controlled storage.

## Before the first push

1. Obtain code/data-owner approval for the repository and its collaborators.
2. Review staged paths and content locally:

   ```powershell
   git status --short
   git diff --cached --stat
   git diff --cached
   .\.venv\Scripts\python.exe scripts\release.py check
   ```

3. Check `git config user.name` and `git config user.email` locally. Git commits
   expose author identity; use an organization-approved or GitHub noreply address
   if required. Do not copy identity/configuration output into public logs.
4. Preserve organization-installed Git security hooks and credential helpers.
   Do not commit `.git` or bypass hooks. Local `push.default=simple` and
   `push.followTags=false` help keep pushes explicit.
5. Local agent checkpoint refs may retain old workbooks and generated releases
   even after the index is cleaned. **Do not use `git push --mirror`, copy `.git`,
   or publish checkpoint refs.** The current `main` branch had no commits before
   this preparation; commit its cleaned index, then push only that branch.
   These instructions do not erase local checkpoint objects. If sensitive data
   was ever pushed elsewhere, revoke exposed credentials and coordinate history
   cleanup with the repository administrator; `.gitignore` is not remediation.
6. Create an empty approved private repository (no generated README/license),
   then replace `YOUR_ORG/YOUR_REPO` below. No remote, commit, tag, or push is
   created automatically by the local preparation.

   ```powershell
   git add .github .gitignore .gitattributes .env.example VERSION CHANGELOG.md README.md
   git add automation run.py tests config data\masters\.gitkeep data\references\.gitkeep
   git add scripts build_release.ps1 VertexBCI.spec requirements.txt requirements-build.txt pytest.ini docs
   git diff --cached --check
   git commit -m "Prepare versioned releases"
   git remote add origin https://github.com/YOUR_ORG/YOUR_REPO.git
   git push -u origin main
   ```

## GitHub settings (administrator action)

- Restrict repository access and keep it private.
- Protect `main`: require pull requests, review, and the CI `test` check; block
  force pushes and deletion. Restrict creation/update/deletion of `v*` tags to
  release maintainers; never move a released tag.
- Create the `release` environment and configure required reviewers and tag
  deployment rules where your GitHub plan supports them. Merely naming the
  environment in YAML does **not** configure approval protection. If unavailable,
  require maintainer review before manually publishing the draft.
- Enable secret scanning and push protection where available under the
  organization's GitHub plan, plus dependency alerts. Use the organization's
  approved scanner before the first push if GitHub scanning is unavailable.
- Allow the pinned official checkout/setup-python/artifact Actions and release
  creation with `GITHUB_TOKEN` under organization policy. Build/CI jobs are
  read-only; only the separate draft-release job has `contents: write`.
  No Vertex/SharePoint secret, PAT, or workbook is needed in Actions.

## Changing and releasing a version

1. Branch from `main`, change the script, and add/update tests and documentation.
2. Update the single `VERSION` file and `CHANGELOG.md`. Use `MAJOR.MINOR.PATCH`:
   patch for compatible fixes, minor for compatible features, major for breaking
   changes. The initial version is `1.0.0`; prerelease suffixes are not supported.
3. Open a pull request. CI checks the tracked-file policy, tests, dependency
   compatibility, and medium/high Bandit findings on Windows/Python 3.14.
   Real-workbook regression tests skip in CI; synthetic fixtures run without
   credentials or business data.
4. Merge after CI/review. From the merged commit, tag and push **only that tag**:

   ```powershell
   git switch main
   git pull --ff-only origin main
   $Version = (Get-Content VERSION -Raw).Trim()
   git tag -a "v$Version" -m "Vertex BCI $Version"
   git push origin "refs/tags/v$Version"
   ```

5. The release workflow rejects tags that do not exactly match `VERSION`,
   commits outside `main`, or public repositories. It tests, runs pip-audit and
   Bandit, builds both bundles, verifies ZIP CRCs, and computes SHA-256 hashes.
   A failed check blocks upload/release creation; do not bypass audit failures.
6. After environment approval (if configured), Actions creates a **draft** release
   containing `VertexBCI-<version>-Windows.zip`,
   `VertexBCI-<version>-source.zip`, and `SHA256SUMS.txt`.
   Review generated release notes against `CHANGELOG.md`, perform the acceptance
   checks below, then publish the draft manually. Existing releases are never
   overwritten by the workflow.

Dependabot proposes weekly requirement and pinned-Action updates; review and test
them like other changes. A version bump alone never publishes anything.

## Building locally

Build on Windows x64 with Python 3.14 and the complete Git checkout. Stage any new
source files first: the source allowlist uses Git-tracked Python modules.
No live-service credentials or real workbooks are required.

```powershell
py -3.14 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements-build.txt
.\build_release.ps1
```

Activation is unnecessary. If scripts/downloads are blocked, ask IT for an
approved execution path or proxy; do not bypass execution policy or TLS checks.
Use a short checkout path (for example `C:\src\vertex`) if Windows long-path
support is disabled; Chromium contains deeply nested runtime files.
Builds use a fresh, uniquely named staging directory under `build`, never an old
application folder under `dist`. Before testing, Chromium is installed into the
normal Playwright browser cache. A separate fresh copy is downloaded into the
staging directory for the bundle, not copied from a previously used cache that
may contain debug logs or local data.
The old `-SkipBuild` option was removed to
prevent packaging stale executables or run data.

Outputs are in `dist\releases\<version>`. An existing version directory stops
the build; archive that exact output directory elsewhere before a local retry.
Build intermediates and audit reports remain local and ignored. Never upload
old, unversioned release ZIPs: they may still contain operational workbooks.

Direct requirements are pinned except the certifi lower bound; transitive
dependencies are not fully locked. `BUILD-DEPENDENCIES.json` records installed
versions in the Windows bundle. Builds are not byte-for-byte reproducible, and
the browser runtime needs separate endpoint scanning beyond pip-audit.

## Acceptance and distribution

1. Verify the downloaded ZIP hashes against `SHA256SUMS.txt` through a trusted
   channel (`Get-FileHash <archive> -Algorithm SHA256`).
2. Extract into a fresh writable folder. Keep the Windows EXE, `_internal`,
   `browsers`, `VERSION`, `config`, and `data` together.
3. Supply approved master/reference workbooks separately and verify configured
   filenames and the authorized Vertex HTTPS URL. Bundles deliberately contain
   **no operational workbooks**, saved credentials, or prior run results.
4. Test **Generate only** with those workbooks. Confirm the GUI opens with
   SharePoint off and the included Chromium starts visibly and headlessly.
5. Obtain organizational endpoint scanning and, if required, IT code signing.
   Recreate ZIPs/checksums after signing; do not disable endpoint protection.
6. Complete an authorized non-production workflow with SharePoint off before
   production handoff. Mocked tests do not establish live-service compatibility.
7. Publish the approved draft. Users extract a new release into a new folder,
   provision approved workbooks/configuration, and retain the previous folder
   for rollback. Never copy old artifacts, browser profiles, or credentials into
   a release ZIP.
