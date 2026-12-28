---
name: budget-inbox-sync
description: >-
  Orchestrator playbook for syncing purchases from the live Purchase Inbox
  Google Doc into the editable budget workbook and updating the Google Doc
  with [LOGGED] receipts and live MTD budget snapshots. Use for both scheduled
  daily runs and manual on-demand triggers like "sync my purchases" or
  "update my budget".
---

# Budget Inbox Sync

Use this skill for both scheduled daily syncs and manual user requests such as `"sync my purchases"`, `"log my receipts"`, or `"update my budget"`.

## Canonical System References

Replace `<REPO_DIR>` and `<PURCHASE_INBOX_DOC_ID>` with your local paths and Google Doc ID from `config.json`:

- **Config:** `<REPO_DIR>/config.json`
- **Live `Purchase Inbox` Google Doc ID:** `<PURCHASE_INBOX_DOC_ID>`
- **Editable Workbook:** configured via `workbook_path` in `config.json` (e.g. `Budget-Editable.xlsx`)
- **Master Workbook (STRICTLY READ-ONLY):** configured via `master_path` in `config.json` (never edited)
- **Sync CLI:** `<REPO_DIR>/scripts/sync_purchase_inbox.py`
- **Parser CLI:** `<REPO_DIR>/scripts/inbox_parser.py`
- **Excel Logger CLI:** `<REPO_DIR>/scripts/log_purchases.py`
- **Python interpreter:** `<REPO_DIR>/.venv/bin/python3` (must have `openpyxl` installed)
- **`gdocs` CLI:** invokes `gdocs` on `PATH` (or `~/.local/bin/gdocs`) with OAuth credentials stored in your home directory.

## Command Execution Rule (Unattended Automation Compatibility)
To stay within pre-approved automation permission grants:
- **NEVER** chain commands with `&&`, `;`, or `|`.
- **NEVER** use shell redirection (`>`, `>>`) or shell utilities (`head`, `cat`, `rm`).
- Run every `gdocs` and `python3` invocation as its own **standalone single command** using `--output <file>`, and inspect/write temporary files using file tools.

## Default: Run One Command

`sync_purchase_inbox.py` does every step below in code: fetch, parse, log to Excel, update the Google Doc, and report. Run it and relay its output:
```bash
<REPO_DIR>/.venv/bin/python3 <REPO_DIR>/scripts/sync_purchase_inbox.py
```
- Add `--dry-run` to preview without writing to the workbook or the Doc.
- Exit code `0`: done. `2`: the workbook is open in Excel, nothing changed, purchases stay queued. `1`: failed, or a workbook row does not match the Doc; relay the whole output.
- **Row check:** after saving, every purchase is read back from the workbook and compared with the Doc. One that does not match stays under `UNPROCESSED` with the reason in `notes` instead of being marked `[LOGGED]`.
- **Second opinion (optional):** if the local Ollama specialist model is running, it picks a category for each new purchase without seeing the Doc's, and disagreements are listed without changing anything. Use `log_purchases.py --recategorize` to apply any agreed changes.
- Rerunning is safe: purchases already in the workbook are skipped by `entry_id`.
- The optional local model (`BUDGET_SPECIALIST_MODEL`, default `budget-specialist-lfm3`) fills only blank or invalid categories, payment methods, and descriptions, and records that in `notes`. Valid values in the Doc always win. It never sets a date, merchant, or amount.

Use the manual steps below only for a forced snapshot refresh (Step 3) or if the orchestrator script itself is broken.

## Step-by-Step Workflow (Manual Fallback)

### Step 1: Load Config & Fetch `Purchase Inbox`
1. Read `<REPO_DIR>/config.json` to confirm paths, controlled categories, and thresholds (`watch_pct: 0.8`, `over_pct: 1.0`, `snapshot_retention_days: 14`).
2. Fetch the live Google Doc using a **standalone** command:
   ```bash
   gdocs readonly export <PURCHASE_INBOX_DOC_ID> --format txt --output /tmp/purchase_inbox.txt
   ```
3. **STOP if the download fails.** NEVER reuse an existing `/tmp/purchase_inbox.txt` from an earlier run: pushing stale text would overwrite newer entries in the live Purchase Inbox.

### Step 2: Parse Unprocessed `PURCHASE_LOG` Blocks
```bash
<REPO_DIR>/.venv/bin/python3 <REPO_DIR>/scripts/inbox_parser.py parse --input /tmp/purchase_inbox.txt --output /tmp/parsed_inbox.json
```

### Step 3: Fast Empty-Queue Exit
Inspect `unprocessed_count` from `/tmp/parsed_inbox.json`:
- If `unprocessed_count == 0` and no forced snapshot refresh was requested, report `"No new purchases in Purchase Inbox"` and **exit**.
- For a forced snapshot refresh with `unprocessed_count == 0`, run:
  ```bash
  <REPO_DIR>/.venv/bin/python3 <REPO_DIR>/scripts/log_purchases.py --snapshot-only --output /tmp/log_result.json
  ```
  and skip to Step 7.

### Step 4: Review Parsed Items & Commit Policy
- **Controlled Categories (10 + `Unreviewed`):** `Groceries`, `Dining & Coffee`, `Gas & Transit`, `Shopping & Personal`, `Entertainment & Social`, `Travel & Vacation`, `Health & Fitness`, `Home & Household`, `Gifts & Misc`, `SE / Business Expense`, `Unreviewed`.
- **High-confidence items** with valid `amount` and controlled `category`: stage for auto-commit.
- **Low-confidence or ambiguous category items:** coerce `category` to `Unreviewed` and append the reason to `notes`.
- **Missing or invalid `amount` items:** hold in `held_items` (keep under `## UNPROCESSED` in the Doc).
- Save the validated payload to `/tmp/validated_purchases.json`.

### Step 5: Delegate Excel Write (`budget-excel-editor`)
```bash
<REPO_DIR>/.venv/bin/python3 <REPO_DIR>/scripts/log_purchases.py --input /tmp/validated_purchases.json --output /tmp/log_result.json
```

### Step 6: Handle Exit Code `2` (`DEFERRED_LOCKED`)
- If `log_purchases.py` exits with code `2` (`"status": "DEFERRED_LOCKED"`): **STOP.** Do **NOT** mark items `[LOGGED]` or mutate the Google Doc. Notify the user that the workbook is open in Excel and purchases remain queued.
- On exit code `3` (safety violation) or any other non-zero error: **ABORT** without modifying the Doc.

### Step 7: Render & Update `Purchase Inbox` Google Doc (On Exit Code `0`)
1. Render updated Markdown:
   ```bash
   <REPO_DIR>/.venv/bin/python3 <REPO_DIR>/scripts/inbox_parser.py render --snapshot-json /tmp/log_result.json --existing-doc /tmp/purchase_inbox.txt --output /tmp/purchase_inbox_updated.md
   ```
2. Push to the live Google Doc:
   ```bash
   gdocs mutate import-md /tmp/purchase_inbox_updated.md --update <PURCHASE_INBOX_DOC_ID> --auto-fit-tables
   ```

### Step 8: Concise Run Summary
Output a concise summary with:
- Newly logged rows (and any skipped duplicate `entry_id`s)
- Any `Unreviewed` items requiring category confirmation or `held_items` missing an amount
- Any category alerts (`>=80%` `WATCH` or `>=100%` `OVER BUDGET`)
