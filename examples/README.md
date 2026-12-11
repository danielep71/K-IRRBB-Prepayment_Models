# Examples

Examples show supported use of the public facade. Each one calls only entry points listed in the [public API register](../docs/PUBLIC_API.txt), uses synthetic inputs whose provenance it states, and states its expected result and limitations. None makes a claim of regulatory compliance. `tools/test_workbook_tools.py` fails when an example names any `CORE_`, `WB_` or `TEST_` procedure, or a `PREPAY_` procedure missing from the register.

## Packaging

Examples are VBA modules named `EXAMPLE_<Name>.bas`. They belong to the **test build** only, next to the test harness, so they run against the same components as the tests; the production build `prepay.xlsm` never contains them ([workbook contract](../docs/WORKBOOK_CONTRACT.md#build-components), decision W8; `tools/components.py`).

## `EXAMPLE_Rates`: SMM and CPR of a synthetic month

[`EXAMPLE_Rates.bas`](EXAMPLE_Rates.bas) computes the pool SMM of one month, converts it to a CPR, converts a target CPR back to an SMM and shows the range error of the facade (#44). It calls `PREPAY_CprFromSmm` and `PREPAY_SmmFromCpr` only, writes no cell and changes no Excel setting.

### Inputs

One month of two loans, in one segment and currency, written in the module. They were made up for this example on 2026-12-11 and come from no portfolio, client or third party.

| Loan | Balance at `t-1` | Scheduled principal | Other change | Prepaid principal | `A` |
| --- | ---: | ---: | ---: | ---: | ---: |
| L1 | 150,000 | 1,500 | 0 | 4,950 (`PARTIAL`) | 148,500 |
| L2 | 100,000 | 1,000 | 0 | 0 | 99,000 |

`A` is the amount available to prepay of the [model contracts](../docs/methodology/MODEL_CONTRACTS.md#cpr-and-smm).

### Steps and expected values

The expected values were computed outside the toolkit with the Python 3 `decimal` module at 50 digits on 2026-12-11 and rounded to double. Each numerical step passes within an absolute 1e-12.

| Step | Computation | Expected |
| ---: | --- | --- |
| 1 | Pool SMM, balance weighted: (4,950 + 0) / (148,500 + 99,000) | 0.02 |
| 2 | `PREPAY_CprFromSmm(0.02)` = 1 − 0.98^12 | 0.21528327626519997 |
| 3 | `PREPAY_SmmFromCpr(0.1)` = 1 − 0.9^(1/12) | 0.008741610954696706 |
| 4 | `PREPAY_CprFromSmm(1.2)`, a rate outside [0, 1] | Error `vbObjectError + 1001`, source `PREPAY_Rates` |

### Run it

1. Build the test workbook of the checked-out commit: double-click `tools\Build-Workbook.cmd` and accept the Test build ([tooling](../tools/README.md#workbook-build)). It writes `build\prepay-test.xlsm`.
2. Open that workbook and enable its macros through your usual trust mechanism.
3. Press Alt+F11, then Ctrl+G for the Immediate window, type `?EXAMPLE_Rates_Run` and press Enter.
4. Close the workbook without saving.

The expected output is exactly:

```text
PASS 1 pool SMM = 0.02 (abs 1e-12)
PASS 2 CPR of SMM 0.02 = 0.21528327626519997 (abs 1e-12)
PASS 3 SMM of CPR 0.1 = 0.008741610954696706 (abs 1e-12)
PASS 4 SMM 1.2 rejected: vbObjectError + 1001 from PREPAY_Rates
EXAMPLE_Rates_Run: 4 of 4 as expected
```

A `PASS` line shows the expected value as written in the module, so the text does not depend on the regional settings; a `FAIL` line adds the value the step gave. The [evidence runner](../docs/EXCEL_EVIDENCE.md#procedure) runs the example after stage 4 and copies these lines into the section *Example run (#44)* of `evidence.md`, outside the result of the record.

### Execution evidence

Executed in Excel on 2026-12-11: the [record of `78bd8aa`](https://github.com/danielep71/K-IRRBB-Prepayment_Models/issues/44#excel-evidence--2026-12-11), the commit that added the example, ran it on Windows Excel 16 (64-bit) in the test build. Its section *Example run (#44)* is `PASS`, and its five lines are exactly the expected output above. The record covers that commit only; a later change to the example or to the facade it calls needs a new run.

### Limitations

The example illustrates the conversions of the facade on two made-up loans. It does not calibrate, project or validate a model, and its numbers say nothing about any real portfolio.
