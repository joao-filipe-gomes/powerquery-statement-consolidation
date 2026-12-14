<img src="assets/banner.png" alt="Power Query Statement Consolidation" width="100%">

Turn a folder of bank or custodian statements (one `.xlsx` per currency) into a clean, import-ready transaction table, with no manual typing and no guessed values.

> **What this shows:** A repeatable ETL pattern in Power Query: many statement files in, one clean table out, with control totals so nothing is lost or guessed.

Everything in this repository is **fictional**: invented issuers, identifiers, amounts and account names.

## What it does

1. **Reads** every statement in an input folder. The first three letters of the file name are the currency (`EUR Account.xlsx`, `USD Account.xlsx`).
2. **Validates** headers, stops on repeated transactions (it never de-duplicates silently).
3. **Classifies** each line (dividend, interest, fee, FX, security trade, redemption) with a rules table. Approved exceptions are kept per `Order Id` in an overrides table.
4. **Resolves the ISIN** from the text the bank prints, using a mapping table. Two different ISINs for the same text become `To Check`.
5. **Builds the import table**: portfolio, instrument, cash account, units, and one row per FX swap (the redundant leg is marked `DELETE`).
6. **Controls**: counts of `To Check`, `DELETE` and clean rows, so the batch is only exported when the counts are right.

Design rule: if the data does not prove it, the cell says `To Check`. Nothing is invented.

## Repository layout

| Path | Content |
|---|---|
| `queries/Transactions.pq` | Query 1: statements to classified transactions |
| `queries/Import_Query.pq` | Query 2: transactions to import table |
| `sample/Config.xlsx` | Configuration tables (as Excel tables) |
| `sample/Input/` | Two fictional statements (EUR, USD) |
| `sample/expected_output.csv` | What the queries should return for the sample |
| `tools/reference_pipeline.py` | Python version of the same logic, to check the M output |

## Set-up in Excel

1. Copy `sample/Config.xlsx` and keep its tables: `InputSettings`, `PortfolioConfig`, `PortfolioMaster`, `CashAccounts`, `TypeRules`, `SecurityMap`, `TransactionOverrides`, `FXOverrides`.
2. In `InputSettings`, set **Input Folder** to the folder that contains `sample/Input` (and the currencies you use).
3. Data > Get Data > Blank Query > Advanced Editor. Paste `queries/Transactions.pq`; name it `Transactions`.
4. Create a second blank query with `queries/Import_Query.pq`; name it `Import_Query`. Load it to a sheet.
5. Data > Refresh All.

Per batch: put only the current statements in the input folder, refresh, fix exceptions **in the configuration tables** (never by typing over results), refresh again.

## Configuration tables

| Table | Purpose |
|---|---|
| `TypeRules` | Ordered rules: `STARTS WITH`, `CONTAINS` or `FALLBACK` on the bank text |
| `SecurityMap` | Bank text to ISIN (`Status` = Active) |
| `PortfolioMaster` | ISIN to instrument and ID; `Priority` breaks ties; `Unit Divisor` for bonds quoted in thousands |
| `CashAccounts` | Currency to cash account and ID |
| `TransactionOverrides` | Exceptions by `Order Id`; a `Scope` containing "Pending" blocks the line from import |
| `FXOverrides` | Only for FX swaps whose other leg is missing from the statements |

## Expected result on the sample

Ten statement lines give nine importable rows. The two FX lines share one `Order Id`: the EUR line carries the trade (5,000 EUR to 5,400 USD) and the USD line is marked `DELETE`. One redemption is deliberately left **pending** in `TransactionOverrides`, so its instrument and units show `To Check` and the control fails until it is resolved. That is the intended behaviour.

```
python tools/reference_pipeline.py sample/Config.xlsx sample/Input expected_output.csv
```

## Notes

- The M code was adapted from a working Excel workbook and generalized here. It has not been run against the fictional sample in Excel, only mirrored in Python. Use `expected_output.csv` to compare your first refresh.
- Requires Excel with Power Query (Microsoft 365 or 2016+).
