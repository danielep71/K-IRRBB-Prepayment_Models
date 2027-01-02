# Numerical test cases

Status: **accepted on 2026-10-21 (issue #15). Every `DATA-*` case is `Built (Python)` (#41, #42), and every one of them except `DATA-PIT-02`, a property test of the point-in-time view, is also built in VBA, `Built (Python, VBA)` (#42), `DATA-REJECT-01` through the import adapter; every `RATE-*` case is `Built (Python)` (#41), and also built in VBA, `Built (Python, VBA)`: `RATE-CONV-01` and `RATE-CONV-02` (#42), `RATE-POOL-01`, `RATE-POOL-02` and `RATE-PERIOD-01` (#238); every `INC-*` case is `Built (Python)` (#41) and also built in VBA, `Built (Python, VBA)` (#238); `SCN-FLOOR-01` and `SCN-GAMMA-01` are `Built (Python)` (#41); every EVE, repricing-gap and measure case is `Built (Python)` (#41); every model case is `Built (Python)` (#41); every `CF-*` case, `SCN-BASE-01` and `SCN-MONO-01` are `Built (Python)` (#41); every `OOS-*` case, `SEG-ISO-01`, `REPEAT-01`, `PARAM-01` and `SCN-LAYER-01` are `Built (Python)` (#41); no case remains `Registered`. The thirteen cases built in VBA are also `Executed (Excel)`: they passed in the Excel evidence [record of `4024d25`](https://github.com/danielep71/K-IRRBB-Prepayment_Models/issues/42#excel-evidence--2026-12-11) on Windows Excel 64-bit (#42).** Cases under [EVE sensitivity and repricing gap](#eve-sensitivity-and-repricing-gap-72) test decisions accepted on 2026-10-21 (#72). `DATA-RENEG-01` tests decision D11, accepted on 2026-10-26 (#49).

This register is authoritative for which numerical cases test the prepayment contracts, where their expected values must come from, and how closely an implementation must match them. The evidence protocol and status vocabulary are in the [validation plan](VALIDATION_PLAN.md); the specifications under test are the [data contract](DATA_CONTRACT.md) and [model contracts](MODEL_CONTRACTS.md).

## Provenance rules

- Expected values are produced **outside the toolkit**: by hand, or by an independent script run offline. Reference tooling is never a runtime dependency.
- Each expected file records the producing tool and version, the script or steps, the date and the producer. A script that produces reference values is committed next to its expected file.
- Fixtures are synthetic. A generated fixture records its process, parameters and seed.
- An expected value is never copied from toolkit output. When the toolkit and the reference disagree, the disagreement is investigated; the reference is not edited to match.

## Tolerances

| Kind | Rule |
| --- | --- |
| `exact` | Identical after the stated rounding; for counts, codes, events and hand-constructed identities |
| `abs e` | `abs(x - x_ref) <= e` |
| `rel e` | `abs(x - x_ref) <= e x max(1, abs(x_ref))` |

Tolerances cover numerical-method differences only, never sampling error. Whether an estimator recovers a known generating process is a separate statistical check.

## Register

### Data contract

| ID | Checks | Reference | Tolerance | Status |
| --- | --- | --- | --- | --- |
| `DATA-VALID-01` | Totals per date, segment and currency, with the reported balance of terminal rows (D12); warnings `W01`–`W05`; all three files accepted | Hand computation from a small synthetic register and panel covering every event | `abs 0.005` amounts; `exact` counts and codes | Built (Python, VBA), Executed (Excel) |
| `DATA-INVALID-01` | First error per line for every error code, including file-level `E01` and `E12` at `loan_panel.csv` line 0 (D14) | Hand construction, one invalid line per rule | `exact` | Built (Python, VBA), Executed (Excel) |
| `DATA-REJECT-01` | All-or-nothing import: one invalid row in any of the three files rejects all three; the previously accepted dataset stays unchanged and its outputs are marked stale. Through the import adapter (VBA): a workbook without a used name or without the attestation fails the preflight, and an import with a missing name writes and logs nothing; a table that would pass the last row of its sheet fails the import before the dataset is committed or any table written, at the boundary (exact fit accepted, one row short failed) for an accepted and a rejected import; a validation that raises an argument error drops the dataset such a failure left prepared, so a later commit is refused | Hand construction: an accepted import followed by one rejected import per file | `exact` | Built (Python, VBA), Executed (Excel) |
| `DATA-EVENT-01` | Event/flow consistency (`E14`) for every event, at and around each boundary; `RENEG` accepts zero residual without a successor (D15) and rejects scheduled principal above opening balance, including opening 100, scheduled 120, `other_change = 20`, closing 0 | Hand construction | `exact` | Built (Python, VBA), Executed (Excel) |
| `DATA-IDENT-01` | Balance identity (`E13`) accepted at a difference of 0.005 and rejected just above it | Hand construction | `exact` | Built (Python, VBA), Executed (Excel) |
| `DATA-EXPO-01` | Prepayment above exposure (`E15`): accepted at `P = A` including a same-month drawdown, rejected at the smallest positive input excess (0.0001), with no tolerance; `A = 0.0001`, `P = 0.0051` is rejected even when `E13` passes; the review example of #24 (opening 100, drawdown 100, prepayment 150) is accepted with `A = 200` and `SMM = 0.75` | Hand construction | `exact` | Built (Python, VBA), Executed (Excel) |
| `DATA-RENEG-01` | RENEG successor reconciliation (`E16`, `W06`; D11, #49): match at exactly 0.005 accepted and 0.0051 rejected; missing successor; two successors; successor in the next month or another currency; successor whose predecessor ended `FULL`; segment change accepted with `W06`; `RENEG` outside the data window not reconciled, and a successor originated before or after the window not reverse-linked | Hand construction | `exact` | Built (Python, VBA), Executed (Excel) |
| `DATA-PIT-01` | Risk-set outcome of every loan-month: observed by event, gap, censored, past maturity, end of window | Hand assignment | `exact` | Built (Python, VBA), Executed (Excel) |
| `DATA-PIT-02` | Leakage: changing information after an origin leaves the point-in-time view at that origin unchanged; negative control without the filter | Property test | `exact` | Built (Python) |
| `DATA-RECON-01` | Reconciliation against user control totals; a mismatch, a key on one side only or an invalid control row rejects the import with `E17` (D13) | Hand construction | `abs 0.005`; `exact` counts | Built (Python, VBA), Executed (Excel) |
| `DATA-SHA-01` | SHA-256 fingerprint of each input file | Published FIPS 180 examples and an independent digest | `exact` | Built (Python, VBA), Executed (Excel) |
| `DATA-PARSE-01` | ISO dates, month ends, decimals and codes; locale-like forms rejected | [File format](DATA_CONTRACT.md#file-format) | `exact` | Built (Python, VBA), Executed (Excel) |

### Prepayment rates

| ID | Checks | Reference | Tolerance | Status |
| --- | --- | --- | --- | --- |
| `RATE-CONV-01` | `SMM -> CPR -> SMM` and `CPR -> SMM -> CPR` round trips on a grid including 0, 1e-8, 0.02, 0.5, 0.999999 and 1. At SMM 0.999999 the CPR, `1 - 1e-72`, rounds to 1 in double precision, so no round trip exists; that point checks `CPR = 1` exactly | Independent script using `log1p`/`expm1`; expected values derived exactly in rationals and decimals (`tests/reference/derive_rates.py`) | `rel 1e-12` | Built (Python, VBA), Executed (Excel) |
| `RATE-CONV-02` | The worked check of the model contracts: `A = 99,000`, `SMM = 2,000 / 99,000`, `CPR = 1 - (1 - SMM)^12` | Hand computation and independent script; the expected file derives CPR exactly in rationals. The VBA test's values, from Python `decimal` at 50 digits (2026-10-26), stay in `tests/modules/TEST_Rates.bas` | `abs 1e-12` | Built (Python, VBA), Executed (Excel) |
| `RATE-POOL-01` | Pool SMM is `sum P / sum A`, not the mean of loan SMMs; `SMM = SMM_partial + SMM_full`; `A <= 0` excluded; a positive `other_change` counted in `A` | Hand computation on three loans with different balances | `abs 1e-12` | Built (Python, VBA) |
| `RATE-POOL-02` | `DEFAULT` and `SALE` excluded from numerator and denominator; `RENEG` excluded by default, and when the run setting includes it, `P = -other_change` reported as `SMM_reneg` | Hand computation | `abs 1e-12` | Built (Python, VBA) |
| `RATE-PERIOD-01` | Realised CPR over `n` months compounds monthly SMM; never the average of monthly CPRs | Hand computation over 3 and 12 months | `abs 1e-12` | Built (Python, VBA) |

### Rate incentive

| ID | Checks | Reference | Tolerance | Status |
| --- | --- | --- | --- | --- |
| `INC-CALC-01` | Incentive with lag, margin and each penalty type; remaining term below one year uses `max(T, 1)` | Hand computation, with `T` given in years because the year fraction is not decided, on zero, positive and negative curves at `t - L` with `R` as quoted (M19) | `abs 1e-12` | Built (Python, VBA) |
| `INC-CURVE-01` | Linear interpolation between curve tenors, flat extrapolation, compounding per decision M3, `R` as quoted (M19) | Hand computation; conversion controls in decimal at 60 digits | `abs 1e-12` | Built (Python, VBA) |
| `INC-LAG-01` | Changing market rates after `t - L` leaves the incentive at `t` unchanged | Property test | `exact` | Built (Python, VBA) |

### Models

| ID | Checks | Reference | Tolerance | Status |
| --- | --- | --- | --- | --- |
| `PM0-CALC-01` | `PM0` equals the realised CPR of the estimation window | Hand computation | `abs 1e-12` | Built (Python) |
| `PM1-FORM-01` | S-curve, ramp, seasonality, burnout and clamp evaluated at fixed parameters | Independent script; the lower clamp is reachable only with a negative season factor, which the contract neither allows nor rules out, and is not yet pinned | `rel 1e-12` | Built (Python) |
| `PM1-FIT-01` | Weighted least-squares fit on synthetic bucket data, with predicted bucket values per decision M11: parameters and objective | Independent optimiser on the same objective, offline | Decision V5 | Built (Python) |
| `PM1-FAIL-01` | Non-convergence, a parameter at a numerical boundary or a non-finite objective gives "not estimated" and stores no parameters | Hand-constructed samples; boundaries per M20 with `eps = 1e-6` and `K_max = 1e4`, reached by data where possible and by constructed optima otherwise; a start on a saturated plateau and restarts that never settle (#230); `x0` outside the incentives of the sample (#229) | `exact` | Built (Python) |
| `PM1-MIN-01` | A segment below the minimum sample is not estimated | Hand construction | `exact` | Built (Python) |
| `PM1-DGP-01` | Recovery of known generating parameters from a large synthetic sample; reported, not a tolerance test | Generated fixture with recorded seed | Statistical, reported | Built (Python) |

### Cash-flow projection

| ID | Checks | Reference | Tolerance | Status |
| --- | --- | --- | --- | --- |
| `CF-SCHED-01` | Annuity, linear and bullet schedules for each payment frequency, including rate near zero | Independent script; annuities paid every 3, 6 or 12 months at `client_rate x p / 12` (M21) | `abs 1e-8` | Built (Python) |
| `CF-PREPAY-01` | After a partial prepayment an annuity keeps its maturity and its instalment falls | Hand computation | `abs 1e-8` | Built (Python) |
| `CF-RESET-01` | `RESET` and `FLOAT` balances leave as repricing cash flows at the next reset | Hand computation; the reset month projected per M22 | `abs 1e-8` | Built (Python) |
| `CF-CONS-01` | `opening = scheduled + prepaid + repricing + closing` every month; lifetime principal equals the opening balance | Identity on every projected month | `abs 0.005` | Built (Python) |

### Scenarios and overlay

| ID | Checks | Reference | Tolerance | Status |
| --- | --- | --- | --- | --- |
| `SCN-BASE-01` | A zero shock reproduces `BASE` cash flows exactly | Property test | `exact` | Built (Python) |
| `SCN-MONO-01` | Parallel up gives CPR no higher than `BASE` at every month; parallel down no lower | Property test on a synthetic book; required per loan (M23); a pool counterexample shows the pool CPR is not | `exact` (sign) | Built (Python) |
| `SCN-FLOOR-01` | Post-shock floor as a lower bound, `max(shocked, min(observed, min(0, -150bp + 3bp x m)))`: binding and non-binding cases, a positive shocked rate left unchanged | Hand computation with synthetic shock sizes | `abs 1e-12` | Built (Python) |
| `SCN-GAMMA-01` | Multiplier overlay `min(1, gamma x CPR_BASE)` (`REG-1` SRP31.119, Table 5) | Hand computation | `abs 1e-12` | Built (Python) |
| `SCN-LAYER-01` | Overlays change no fitted parameter, and every output is labelled with its layer | Property test; labels `INTERNAL` and `STANDARDISED`, `CONTRACT` and user shocks only in `INTERNAL` (M24) | `exact` | Built (Python) |

### EVE sensitivity and repricing gap (#72)

| ID | Checks | Reference | Tolerance | Status |
| --- | --- | --- | --- | --- |
| `EVE-PV-01` | PV of hand-built cash flows on a two-tenor zero curve: linear interpolation, flat extrapolation, `k/12` grid | Independent script | `rel 1e-12` | Built (Python) |
| `EVE-DELTA-01` | ΔEVE sign, worst over the six supervisory scenarios, `CONTRACT` and user shocks excluded, currencies never added; internal-model and standardised-multiplier layers reported separately with the same `PV_BASE` | Hand computation | `rel 1e-12` | Built (Python) |
| `EVE-RATIO-01` | Ratio and indicator at exactly 0.15 (not raised) and just above (raised); Tier 1 in another currency gives no ratio; invalid Tier 1 stops the run | Hand construction | `exact` | Built (Python) |
| `GAP-BUCKET-01` | Cash flows at each bucket's upper bound fall in that bucket; reset balances fall in the bucket of the next reset | Hand construction | `exact` | Built (Python) |
| `GAP-CONS-01` | Sum over buckets equals the outstanding balance at the as-of date for `CONTRACT`, `BASE` and every scenario | Identity | `abs 0.005` | Built (Python) |
| `MEAS-01` | Weighted average repricing time (with `RESET` and `FLOAT` loans repricing at the next reset), effective duration and projected CPR over 12 months and over the projection, including a final month with zero exposure that is excluded from `n` | Hand computation | `abs 1e-12` | Built (Python) |

### Common

| ID | Checks | Reference | Tolerance | Status |
| --- | --- | --- | --- | --- |
| `OOS-WINDOW-01` | Reject test windows overlapping, equal to or earlier than estimation; accept a strictly later disjoint window subject to V1 and complete-horizon requirements | Hand-constructed month-end boundaries | `exact` | Built (Python) |
| `OOS-FREEZE-01` | Parameters identical across all forecast origins in the test window | Property test | `exact` | Built (Python) |
| `OOS-LEAK-01` | A forecast from origin `t` is unchanged when rows or market rates dated after `t` are altered; rates at `t` are not altered; negative control | Property test | `exact` | Built (Python) |
| `OOS-SCORE-01` | Bias, MAE and cumulative prepaid error on a small hand case, including an `INCOMPLETE` pair at the end of the data window and a `ZERO_REALISED` pair | Hand computation; signs per V7 | `abs 1e-12` | Built (Python) |
| `SEG-ISO-01` | Altering one segment leaves other segments' parameters and forecasts unchanged; currencies never pooled | Property test | `exact` | Built (Python) |
| `REPEAT-01` | Same inputs, settings and commit give identical outputs and fingerprints | Two runs compared | `exact` | Built (Python) |
| `PARAM-01` | A parameter set is immutable; exporting never re-estimates | Property test | `exact` | Built (Python) |

## Adding or building a case

1. Register the ID, what it checks, its reference and tolerance here.
2. Commit the synthetic fixture under `tests/fixtures/` and the expected file under `tests/expected/`, with the provenance fields above and any reference script.
3. Raise the status in the same pull request, using the [validation plan's vocabulary](VALIDATION_PLAN.md#planned-versus-executed).
