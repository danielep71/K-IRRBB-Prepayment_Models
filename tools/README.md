# Repository tooling

## Portable baseline

Run `python tools/check.py` from a fresh clone with Git, Python 3.10+ and Node.js 22+. No Python packages are required. Stage new files before checking: the gate inspects Git's tracked file list and current working contents.

The baseline enforces required layout guides and policies, UTF-8, final newlines, trailing whitespace, JSON parsing, Python syntax, tracked relative Markdown file targets, unapproved workbook/archive binaries (with one digest-pinned PNG exception documented in [assets](../docs/assets/README.md)) and full-SHA action pins. Filename checks reject spaces, case-insensitive collisions and Windows device names. The operational guides (`CONTRIBUTING.md`, `RELEASING.md`, `SECURITY.md`, `INSTALLATION.md`, `docs/GOVERNANCE.md`, `docs/REPOSITORY_SETTINGS.md`, `docs/TRAFFIC.md`) must not say "the owner" or "the maintainer": they state my rules in the first person. The structured [provenance register](../docs/provenance.json) requires immutable reference revisions, treatment notes and tracked paths for imported setup materials. These checks establish traceability, not ownership or permission to distribute; my separate confirmation for the inspected snapshots is recorded in [provenance](../docs/PROVENANCE.md). New material still requires provenance and permission review.

It runs metadata regressions, negative integrity/source fixtures, workbook-tooling tests, the independent DATA reference cases and both label-script self-tests. `tools/check_links.py` checks every relative link and anchor in the tracked Markdown files and rejects a plain `http://` link, through `tools/test_check_links.py`. External link availability is checked weekly instead, by the *Link check* workflow (`python tools/check_links.py --external`), because external sites change without a commit; it requests over HTTPS only and fails a redirect to another protocol. VBA compilation and numerical correctness are outside this gate.

## Full quality gate

Create a virtual environment and install the hash-locked dependencies. Both requirement files list the SHA-256 of every wheel PyPI publishes for each pinned version, so the install verifies every download and never builds from source; the repository checks reject a requirement without a pin and hash, and a `pip install` without both flags. Dependabot proposes updates to them:

```sh
python -m venv .venv-quality
# Windows: use .venv-quality\Scripts\python.exe below.
.venv-quality/bin/python -m pip install --require-hashes --only-binary=:all: -r tools/requirements-quality-ci.txt
.venv-quality/bin/python tools/quality.py
```

Install **actionlint 1.7.12** from its [official release](https://github.com/rhysd/actionlint/releases/tag/v1.7.12) and put it on PATH before the last command. Choose the archive for your operating system and verify its release checksum. CI uses the Linux amd64 archive with a literal SHA-256 checksum. No downloaded installer script is executed.

The full gate includes the portable baseline, duplicate-key-safe YAML parsing, issue form labels/priorities/assignee/field IDs, Dependabot branch/labels, workflow steps that run Python or Node.js only after a setup action installs an exact version, workflow branch filters that include the default branch (from the event in CI, `main` locally), Ruff lint, import and complexity checks (no function above a complexity of 15, except in the independent reference reader under `tests/reference/`), strict mypy checking with unreachable-code warnings, and actionlint workflow syntax/expression validation. Negative fixtures verify invalid configuration and an invalid workflow actually fail. `pyproject.toml` states the selected rules and their exemptions: test modules are type-checked but need not annotate every test method, and each new test module is added to that list. Actionlint's optional ShellCheck and Pyflakes integrations are disabled for consistent local/CI behaviour; Python is checked separately.

`Repository integrity` runs on pushes to main and `release/**` branches, on all PRs and on manual dispatch. Its stable job ID is `integrity`. Logs include the exact source SHA, tool versions and check output and follow the repository's retention (`retention_days` in the settings baseline); the integrity report artifact is kept for 30 days. Runner OS patch levels are managed by GitHub; action revisions, Python packages (including transitive dependencies) and the actionlint archive are pinned. Update pins deliberately and run the full gate. Passing checks is not Excel or model certification.

Dependabot checks GitHub Actions and the hash-locked Python requirements weekly on Monday, assigns danielep71 and applies ci/P3. Its `target-branch` is the one place that names the active release branch: every entry must name the same `release/X.Y.Z` (`tools/check_config.py`), and CI fails if that branch does not exist. GitHub reads the Dependabot configuration only from main, so a new target takes effect only after integration into main. At most five dependency PRs remain open; updates require review and passing checks, never automatic merge. Python/tool pins are maintained through reviewed changes to the requirements file and workflow.

## Workbook build

The workbook is generated, never committed ([workbook contract](../docs/WORKBOOK_CONTRACT.md)). The tools are build tooling only; the workbook never depends on them.

| Tool | Runs on | Does |
| --- | --- | --- |
| `workbook_layout.py` | Any | The sheets, CodeNames, tables, settings and defined names of the workbook contract, as data |
| `build_template.py` | Any, with `requirements-build.txt` | Generates the macro-free `.xlsx` template of a `production` or `test` build, in the K-SACCR visual style (bands, fonts, a row 3 description, a linked navigation bar in column A, frozen panes; #281); refuses outputs in the checkout outside `build/` and `out/` |
| `components.py stage` | Any, Git | Lists the components of a build from the commit object, checks prefixes, `VB_Name`, ASCII and name clashes, adds the generated fixture modules to a test build, and writes `manifest.json` with CRLF copies |
| `vba_fixtures.py` | Any | Generates `TEST_Fixtures` (dispatch) and `TEST_FixtureData<n>` (hex data, about 48,000 characters each) from a commit's `tests/fixtures/` and `tests/expected/`; called by `components.py stage`, never committed |
| `components.py compare` | Any | Compares an export with a manifest: missing, extra or changed components, a wrong VBA type (a sheet's module must be a document module), code in document modules and non-default references fail |
| `Build-Workbook.ps1` | Windows Excel | Stage 1: stages, generates the template, imports the components with macros disabled, saves, exports again and compares; writes the `.xlsm` and its `.build.json` record only on `PASS` |
| `Export-Workbook.ps1` | Windows Excel | Stage 6: exports every component, its VBA type and the reference names of a saved workbook into a new folder, without saving it |
| `Build-Workbook.cmd` | Windows Excel | Double-click launcher for stage 1: asks for the build (Test by default) and runs `Build-Workbook.ps1` into `build\prepay-test.xlsm` or `build\prepay.xlsm`, replaced on every run |
| `Certify-Workbook.ps1` | Windows Excel | Every stage of the [Excel evidence](../docs/EXCEL_EVIDENCE.md#procedure) on the checked-out commit, test and production builds, with the host and security context as found; runs the [example](../examples/README.md) after stage 4 and records its lines in a section of their own, outside the result; writes `evidence.md` and `session.log` in a new `build\evidence-<sha>-<time>` folder; exit code 0 only when every stage passes on 64-bit Excel (2 for a best-effort pass on 32-bit or undetermined Excel) |
| `Certify-Workbook.cmd` | Windows Excel | Double-click launcher of `Certify-Workbook.ps1`: finds Python 3.10+, offers to install `requirements-build.txt` with hash checks, and keeps the window open at the end |
| `Compare-Workbook.cmd` | Windows Excel | Launcher for stage 6: drag the closed workbook onto it; it reads the build and commit from the `.build.json` record and runs `Export-Workbook.ps1`, `components.py stage` and `components.py compare` into a new `build\compare-<build>-<time>` folder |

The **test build** adds `tests/modules/` (`TEST_`), the generated fixture modules, the examples of `examples/` (`EXAMPLE_`, #44) and the `Tests` sheet; the **production build** excludes them. Source folders map to prefixes: `src/core/` `CORE_`, `src/modules/` `PREPAY_`, `src/workbook/` `WB_`, `tests/modules/` `TEST_`, `examples/` `EXAMPLE_`; `src/classes/` holds `.cls` files. UserForms are rejected until a reviewed `.frx` binary exception exists. VBA source must be ASCII, because Git holds UTF-8 and the VBE imports Windows-1252.

On Windows, from a clean checkout of the candidate commit:

```powershell
python -m pip install --require-hashes --only-binary=:all: -r tools/requirements-build.txt
powershell.exe -NoProfile -File .\tools\Build-Workbook.ps1 -Build Test -OutputPath C:\Work\prepay-test.xlsm
powershell.exe -NoProfile -File .\tools\Export-Workbook.ps1 -WorkbookPath C:\Work\prepay-test.xlsm -OutputFolder C:\Work\export
python tools/components.py stage --build test --commit HEAD --out C:\Work\stage
python tools/components.py compare --manifest C:\Work\stage\manifest.json --export C:\Work\export
```

The whole evidence run is one double-click on `tools\Certify-Workbook.cmd`; it needs *Trust access to the VBA project object model* on, and asks the operator to click *Enable Content* when Excel does. For single stages, double-click `tools\Build-Workbook.cmd` (stage 1) and, after the run, drag the closed workbook onto `tools\Compare-Workbook.cmd` (stage 6). Both work from the checkout they sit in, keep their outputs in the ignored `build\` folder, show where they wrote and wait for a key before closing; the exit code is that of the step that failed. A workbook without a `.build.json` record is compared with the checked-out commit, after asking for its build. The launchers run PowerShell with `-ExecutionPolicy Bypass` for that process only; they change no Trust Center or macro setting.

```bat
tools\Build-Workbook.cmd Production
tools\Compare-Workbook.cmd build\prepay.xlsm
```

Importing and exporting need *Trust access to the VBA project object model*. The scripts never change it or any macro setting; when access is refused they stop. Record in the [Excel evidence](../docs/EXCEL_EVIDENCE.md) whether it had to be enabled and that it was turned off afterwards. Offline tests cover the layout, staging and comparison logic and the generated template's sheets, CodeNames, names, row 3 descriptions, navigation links and frozen panes; the PowerShell scripts have no automated test and run only on a real Excel host. A tool `PASS` is not compile, run or numerical evidence.

Metadata tests mock GitHub; normal local checks do not write issues. The live metadata workflow uses GitHub's scoped token and chooses the open milestone with the earliest due date after today. `tools/check_issues.py` is the read-only triage check (`--check-config` checks the issue forms and label catalogue offline; `--repository` audits the live issues), unit-tested by `tools/test_check_issues.py`. See [governance](../docs/GOVERNANCE.md).

## Import timing

Two tools time the import staging on synthetic data (#255). Neither is part of a build, and no figure from them is a claim of the documentation until a run is recorded on its issue.

| Tool | Runs on | Does |
| --- | --- | --- |
| `make_perf_import.py` | Any | Writes one synthetic import per size into `n<loans>` folders (`--loans 250,500,1000,2000`, `--months 120`, `--seed 255`): `loans.csv`, `loan_panel.csv`, `market_rates.csv` and `perf_import.txt` with the data window and the currency allowlist. The same arguments write the same bytes; loan IDs, balances, rates and events are generated, never taken from a portfolio, and `tools/test_make_perf_import.py` checks that the independent reference reader accepts them without error or warning |
| `PERF_ImportStaging.bas` | Windows Excel | Imported by hand into a built workbook, never staged (`components.py` stages `src/`, `tests/modules/` and `examples/` only). The macro `PERF_ImportStaging_Run` asks for the folder of the sizes, times every size in ascending order and writes `perf-result-<time>.txt` there: per size, a time line (`PREPAY_ValidateImport`, the three SHA-256 alone and `CORE_DatasetStage` alone, in seconds from the VBA `Timer`) and a result line (errors, rows of each staged kind and the SHA-256 of their text). Once a size takes more than 900 s, the larger ones are skipped |

To compare two commits, time both on the same host and data; the result lines must be the same:

1. In the checkout of the newer commit, run `python tools/make_perf_import.py --out build\perf-import` and copy `tools\PERF_ImportStaging.bas` to `build\`. The `build\` folder is ignored, so both survive a switch.
2. For each commit, check it out, build it with `tools\Build-Workbook.cmd` (the production build is enough), open the workbook with macros enabled, import `build\PERF_ImportStaging.bas` in the VBE (*File → Import File*), run `PERF_ImportStaging_Run` and accept the proposed folder. Close the workbook without saving.
3. Compare the two `perf-result-*.txt` files.
