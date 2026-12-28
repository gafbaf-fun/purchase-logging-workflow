---
name: budget-excel-editor
description: >-
  Dedicated Excel-editing playbook for logging validated purchases into the
  editable budget workbook via the deterministic log_purchases.py engine,
  enforcing Master workbook read-only protection, lock-file deferral, backup
  rotation, yearly PurchaseLog table expansion on dedicated Purchase Tracker
  sheets, and Cash Flow Dashboard chart preservation.
---

# Budget Excel Editor

Use this skill when writing validated purchase records to the active budget workbook or computing a live budget snapshot.

## 1. Strict Target & Tooling Lock

- **ONLY writable workbook:** the file configured as `workbook_path` in `config.json` (e.g. `Budget-Editable.xlsx`)
- **STRICTLY READ-ONLY workbook:** any file matching `master_path` in `config.json` or containing `Master` in its filename (never edit, overwrite, rename, move, or delete)
- **ONLY permitted write mechanism:** `<REPO_DIR>/.venv/bin/python3 <REPO_DIR>/scripts/log_purchases.py`
- **NEVER** perform ad-hoc `openpyxl` edits, raw ZIP/XML edits, or manual cell mutations outside `log_purchases.py`.

## 2. Workbook Layout & Controlled Categories

The workbook separates budgets and purchase logs by year:
- **Budget sheets:** `Budget+Expenses 2026`, `Budget+Expenses 2027`, etc. (Monthly Variable Budget table in `O1:T15`, categories in `O3:O13`, monthly caps in `P3:P13`).
- **Purchase tracker sheets:** `Purchase Tracker 2026` (Excel Table `PurchaseLog2026`), `Purchase Tracker 2027` (Excel Table `PurchaseLog2027`), with title in row 1, headers in `A2:I2`, data starting at row 3 (`A3:I...`), `freeze_panes = A3`, and `DataValidation` on `E3:E5000` pointing to `'Budget+Expenses {year}'!$O$3:$O$13`.
- **Year routing:** `log_purchases.py` routes each purchase automatically by its parsed date year (`config.json` `years` map). Mixed-year batches save atomically, and unconfigured/missing years are held in `held_items` (`unsupported_year_{year}`).

Every logged row uses one of these 11 exact strings (matching `config.json` and `DataValidation` on `E3:E5000`):

1. `Groceries`
2. `Dining & Coffee`
3. `Gas & Transit`
4. `Shopping & Personal`
5. `Entertainment & Social`
6. `Travel & Vacation`
7. `Health & Fitness`
8. `Home & Household`
9. `Gifts & Misc`
10. `SE / Business Expense`
11. `Unreviewed`

## 3. CLI Invocation

### Log Validated Purchases
```bash
<REPO_DIR>/.venv/bin/python3 <REPO_DIR>/scripts/log_purchases.py --input /tmp/validated_purchases.json --output /tmp/log_result.json
```

### Dry Run (Validate & Preview Without Saving)
```bash
<REPO_DIR>/.venv/bin/python3 <REPO_DIR>/scripts/log_purchases.py --input /tmp/validated_purchases.json --dry-run
```

### Snapshot Only (Read Live MTD Budget Without Writing)
```bash
<REPO_DIR>/.venv/bin/python3 <REPO_DIR>/scripts/log_purchases.py --snapshot-only
```

### Recategorize Existing Rows
```bash
<REPO_DIR>/.venv/bin/python3 <REPO_DIR>/scripts/log_purchases.py --recategorize /tmp/recat.json
```

## 4. Exit Code Contract

| Exit Code | Meaning | Required Action |
| :--- | :--- | :--- |
| `0` | Success (or `--dry-run` / `--snapshot-only` completed) | Parse stdout JSON, verify counts and alerts, return result to orchestrator (`budget-inbox-sync`). |
| `2` | `DEFERRED_LOCKED` (Excel lock file `~$...` present or `lsof` open handle detected) | **Abort write safely.** Do NOT retry by force, do NOT edit XML, and do NOT mark items `[LOGGED]` in Google Docs. |
| `3` | Safety violation (target resolves to Master workbook or contains `Master`) | **Hard abort.** Report the violation immediately; never bypass. |
| Non-zero (other) | Unexpected validation or runtime error | Do NOT mark items `[LOGGED]`; surface stderr/JSON error details. |

## 5. Structured JSON Output Verification Checklist

After exit code `0`, confirm:
1. `status` is `"OK"` or `"NO_CHANGES"` (or `"DRY_RUN"` / `"SNAPSHOT_ONLY"`).
2. `committed`, `skipped_duplicates`, `held_items`, and `warnings` match expectations.
3. `backup_path` is populated for live writes (rotated to `max_backups = 30`).
4. `snapshot` contains the active month (`YYYY-MM`), per-category MTD spent vs. cap, and `alerts` (`>=80%` `WATCH`, `>=100%` `OVER BUDGET`).
5. **Chart & Table Integrity:** `log_purchases.py` expands each modified year's Excel Table (`PurchaseLog{year}`), preserves `Month` formulas (`=IF(B{r}="","",TEXT(B{r},"yyyy-mm"))`) and `DataValidation` on `E3:E5000`, verifies `xl/tables/table*.xml` parts matched by table `name`, and verifies `Cash Flow Dashboard 2026` charts remain intact.
