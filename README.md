# K-IRRBB Prepayment Models

![K-IRRBB Prepayment Models: prototype development; planned loan-prepayment modelling and independent challenge, no validated outputs](docs/assets/prepayment-social-preview.png)

### Transparent loan-prepayment assumptions in Excel/VBA

[![Status](https://img.shields.io/badge/Status-Prototype_development-6e7781?style=for-the-badge)](docs/Milestones/README.md)
[![Target](https://img.shields.io/badge/Target-Excel_Windows_64--bit-217346?style=for-the-badge)](INSTALLATION.md)
[![License](https://img.shields.io/badge/License-MPL--2.0-2ea44f?style=for-the-badge)](LICENSE)

[![Repository integrity](https://github.com/danielep71/K-IRRBB-Prepayment_Models/actions/workflows/static-checks.yml/badge.svg)](https://github.com/danielep71/K-IRRBB-Prepayment_Models/actions/workflows/static-checks.yml)

[![Clones](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FK-IRRBB-Prepayment_Models%2Ftraffic-history%2Fdata%2Fbadges%2Fclones.json)](docs/TRAFFIC.md) [![Visitors (14d)](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FK-IRRBB-Prepayment_Models%2Ftraffic-history%2Fdata%2Fbadges%2Fvisitors.json)](docs/TRAFFIC.md) [![Visits](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FK-IRRBB-Prepayment_Models%2Ftraffic-history%2Fdata%2Fbadges%2Fvisits.json)](docs/TRAFFIC.md)

**Source-first · Synthetic examples · Explicit assumptions · Reproducible evidence**

## Purpose and status

This project is intended to provide transparent tools for developing and independently challenging loan-prepayment assumptions used in IRRBB and ALM. The intended Excel/VBA workflow covers input checks, behavioural assumptions, calibration, scenarios, backtesting and controlled export of parameters or behavioural cash flows.

**Current status: prototype development.** Repository setup (v0.1.0) closed on 2026-10-21 and prototype setup (v0.2.0) on 2026-12-11; workbook and GUI (v0.3.0) is open. Committed source includes workbook build/export tooling and a one-step Excel evidence runner, SMM/CPR conversions, a VBA importer with its facade and workbook adapter, `WB_ClearOutputs`, a 17-case VBA harness and a facade example. Every registered case has an independent Python reference that runs offline. The VBA compiles and passes its harness on Windows Excel 64-bit (latest Excel evidence: [record of `78bd8aa`](https://github.com/danielep71/K-IRRBB-Prepayment_Models/issues/44#excel-evidence--2026-12-11)); calibration, projections, EVE and gap calculations are not yet implemented in VBA. No workbook or validated model output has been released.

## Scope and boundaries

| Area | Intended scope |
| --- | --- |
| Loan prepayments | Partial and full early repayments, distinguished from scheduled principal |
| Assumptions | Explicit CPR/SMM conventions, segmentation and rate incentives, subject to agreed model contracts |
| Independent challenge | Synthetic benchmarks, documented tolerances and out-of-time validation |
| EVE and repricing gap | Loan book's contribution to EVE per supervisory scenario, ΔEVE / Tier 1 indicator and repricing gap; specified in [#72](https://github.com/danielep71/K-IRRBB-Prepayment_Models/issues/72), accepted 2026-10-21, not implemented |
| Downstream use | Controlled ALM export; model acceptance remains outside the toolkit |

The implemented scope is rate conversion and data import, validation and reconciliation (#41, #42); its VBA compiles and passes its test harness on Windows Excel 64-bit (Excel evidence [record of `4024d25`](https://github.com/danielep71/K-IRRBB-Prepayment_Models/issues/42#excel-evidence--2026-12-11), #42), which validates no model output. Even with the accepted EVE extension (#72) it will not calculate NII, the bank-level supervisory outlier test, option values or market prices. It does not approve models or establish regulatory compliance. Deposit stability, decay and rate pass-through belong to [K-IRRBB-NMDs](https://github.com/danielep71/K-IRRBB-NMDs). Both sit within [K-Risk-Engines](https://github.com/danielep71/K-Risk-Engines).

## Navigation

| Resource | Purpose |
| --- | --- |
| [Installation](INSTALLATION.md) | Current prerequisites and checks |
| [Structure](docs/REPOSITORY_STRUCTURE.md) | Core, facade and Excel boundaries |
| [Excel evidence](docs/EXCEL_EVIDENCE.md) | What a real Excel run must record (none exists yet) |
| [Workbook contract](docs/WORKBOOK_CONTRACT.md) | Accepted sheet, name and output layout (#38); template tooling exists, Excel build unverified (#43) |
| [Methodology contracts](docs/methodology/README.md) | Accepted contracts; data references and initial VBA delivered, regulatory sources verified (#45) |
| [Foundation closeout](docs/FOUNDATION_CLOSEOUT.md) | Setup gates, NMD comparison and deferred gaps |
| [Milestones](docs/Milestones/README.md) | Closed setup milestone and the open successor |
| [Governance](docs/GOVERNANCE.md) | Metadata, review and closure rules |
| [Contributing](CONTRIBUTING.md) | How to propose and verify changes |
| [Labels](docs/LABELS.md) | Priorities and catalogue automation |
| [VBA style](docs/VBA_HOUSE_STYLE.md) | VBA implementation conventions |
| [Traffic analytics](docs/TRAFFIC.md) | Aggregate traffic history and badge definitions |
| [Tooling](tools/README.md) | Static checks and their limits |
| [Security](SECURITY.md) | Private reporting and data handling |
| [Conduct](CODE_OF_CONDUCT.md) | Participation and reporting |
| [Releasing](RELEASING.md) | Future release gates |
| [Changelog](CHANGELOG.md) | Actual, unreleased changes |

```sh
git clone https://github.com/danielep71/K-IRRBB-Prepayment_Models.git
cd K-IRRBB-Prepayment_Models
python tools/check.py
```

Git, Python 3.10+ and Node.js 22+ are needed for the offline checks. Excel is not needed. Passing them does not establish VBA compilation, Excel execution or model validity.

Every issue needs **danielep71**, a milestone and **one priority label**. Track [v0.3.0 - Workbook and GUI](https://github.com/danielep71/K-IRRBB-Prepayment_Models/milestone/3). Use synthetic examples only: no borrower, bank, client or vendor data, credentials or proprietary models.

Original content uses [MPL-2.0](LICENSE). See [provenance](docs/PROVENANCE.md) for adaptations and the recorded ownership review.
