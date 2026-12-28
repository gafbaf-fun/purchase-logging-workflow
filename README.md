# Purchase Logging Script & Workflow

End-to-end automated purchase logging from mobile receipts to an Excel budget workbook, using a Google Doc as a two-way inbox and live budget dashboard.

## How the workflow works

```
Receipt photo / quick note on phone
  -> Gemini Skill (`budget-logger`) formats a clean PURCHASE_LOG block
  -> 1-tap "Export to Docs" creates a temporary Google Doc
  -> Google Apps Script (`apps_script_consolidator.gs`, every 15 min)
       consolidates temp docs into the canonical `Purchase Inbox` Doc under UNPROCESSED
       with deterministic `entry_id`s and moves temp docs to Trash
  -> Local sync script (`scripts/sync_purchase_inbox.py`, scheduled or on-demand)
       1. Exports `Purchase Inbox` via `gdocs`
       2. Parses unprocessed `PURCHASE_LOG` blocks (`scripts/inbox_parser.py`)
       3. Optionally asks a local Ollama model to fill missing/invalid fields
          (and report second-opinion category suggestions without modifying rows)
       4. Writes validated rows atomically into yearly Excel Tables (`scripts/log_purchases.py`),
          keeping backups, DataValidation dropdowns, and dashboard charts intact
       5. Reads every row back from the saved workbook to verify it matches the Doc
       6. Updates `Purchase Inbox` with `[LOGGED]` history (14-day retention) and a fresh
          `LIVE BUDGET SNAPSHOT` table so Gemini can answer live budget Q&A from mobile
```

## Safety guarantees

- **Read-only Master protection (exit `3`):** refuses to write to any file matching `master_path` or containing `Master` in its filename.
- **Excel lock deferral (exit `2`):** checks for `~$...` lock files and `lsof` open handles; if Excel has the workbook open, exits cleanly without mutating the workbook or marking Doc items `[LOGGED]`.
- **Idempotent & duplicate-safe:** deduplicates by `entry_id` across all yearly tracker sheets and flags potential soft-duplicates (same date, merchant, and amount).
- **Read-back verification:** every logged purchase is read back from the saved `.xlsx` and compared field-by-field against the Doc before being marked `[LOGGED]`.
- **Atomic writes + backup rotation:** saves to a temporary file, verifies XML table definitions, `DataValidation`, and dashboard chart formulas before replacing the workbook, and rotates timestamped backups (leaving manual snapshots untouched).
- **Zero data loss on messy Doc edits:** unparseable notes or partial blocks under `UNPROCESSED` are preserved across syncs rather than overwritten.

## Repository layout

| Path | Purpose |
| :--- | :--- |
| `scripts/sync_purchase_inbox.py` | Main end-to-end sync orchestrator (`fetch -> parse -> optional local model -> Excel -> verify -> update Doc`). |
| `scripts/log_purchases.py` | Deterministic Excel backend (`--input`, `--recategorize`, `--snapshot-only`, `--dry-run`). |
| `scripts/inbox_parser.py` | Parser and Markdown renderer for the `Purchase Inbox` Google Doc. |
| `scripts/create_template_workbook.py` | Generates a blank starter `.xlsx` workbook matching the expected schema. |
| `mobile-relay/apps_script_consolidator.gs` | Google Apps Script (15-min trigger) that consolidates exported Gemini Docs into `Purchase Inbox`. |
| `mobile-relay/budget_logger_gem_prompt.md` | Prompt for the two-mode `budget-logger` Gemini Skill (receipt logging + live budget Q&A). |
| `mobile-relay/SETUP_GUIDE.md` | Step-by-step setup guide for the Gemini Skill and Apps Script relay. |
| `skills/budget-inbox-sync/SKILL.md` | Agent skill playbook for scheduled or on-demand inbox syncing. |
| `skills/budget-excel-editor/SKILL.md` | Agent skill playbook for deterministic workbook updates via `log_purchases.py`. |
| `extensions/budget-specialist.ts` | Optional Pi / T3 Code extension wiring a local Ollama model and `"sync my purchases"` trigger. |
| `config.example.json` | Configuration template (copy to `config.json`, which is gitignored). |
| `tests/` | Unit and integration tests running purely on temporary synthetic workbooks and mocked Google/Ollama calls. |

## Setup

Requires Python 3.11+ on macOS or Linux.

1. **Create a virtualenv and install dependencies:**
   ```bash
   python3 -m venv .venv
   .venv/bin/pip install -r requirements.txt
   ```

2. **Create your local config:**
   ```bash
   cp config.example.json config.json
   ```
   Edit `config.json` with your `Purchase Inbox` Google Doc ID/URL, workbook path, timezone, categories, and payment methods (and optional `payment_hints` regexes if using a local Ollama specialist).

3. **Create or connect your Excel workbook:**
   Generate a blank workbook matching the expected sheet/table layout:
   ```bash
   .venv/bin/python3 scripts/create_template_workbook.py --config config.json --output Budget-Editable.xlsx
   ```
   Then set your monthly category caps in column `P` (`P3:P13`) of `Budget+Expenses 2026` / `Budget+Expenses 2027`.

4. **Set up the mobile relay:**
   Follow [`mobile-relay/SETUP_GUIDE.md`](mobile-relay/SETUP_GUIDE.md) to configure the Gemini Skill and deploy `mobile-relay/apps_script_consolidator.gs`.

5. **Run a dry run or live sync:**
   ```bash
   # Preview against the live Purchase Inbox Doc (requires `gdocs` CLI on PATH)
   .venv/bin/python3 scripts/sync_purchase_inbox.py --dry-run

   # Live sync
   .venv/bin/python3 scripts/sync_purchase_inbox.py

   # Offline test against a local text export and a copy of your workbook
   .venv/bin/python3 scripts/sync_purchase_inbox.py --inbox-file sample_inbox.txt --workbook /tmp/copy.xlsx
   ```

## Running the test suite

Tests run strictly against disposable synthetic workbooks in `/tmp` with mocked Google Docs and Ollama calls:

```bash
.venv/bin/python3 -m unittest discover -s tests -v
```
