# Mobile & Cloud Relay — 5-Minute Setup Guide

Before starting, create a Google Doc named **`Purchase Inbox`** containing these three headings:

- `LIVE BUDGET SNAPSHOT (Auto-Updated)`
- `UNPROCESSED`
- `RECENTLY LOGGED (Last 14 Days)`

Copy its Document ID from the URL (`https://docs.google.com/document/d/<YOUR_PURCHASE_INBOX_DOC_ID>/edit`) into both `config.json` and `mobile-relay/apps_script_consolidator.gs`.

---

## Step 1: Create the `budget-logger` Gemini Skill (2 min)

1. Open **Gemini** (`gemini.google.com` or the Gemini mobile app) signed in to your Google account.
2. Open **Customize → Skills → Create** (or **Gems** depending on your Gemini UI).
3. Set **Name** to: `budget-logger`
4. Set **Description** to:
   > `Use when logging a purchase from a receipt photo, screenshot, or short expense description (outputs a clean PURCHASE_LOG block ready for 1-tap Export to Docs), OR when answering questions about your live monthly budget, remaining category caps, or spending alerts from the Purchase Inbox Google Doc.`
5. Copy the instructions from [`budget_logger_gem_prompt.md`](budget_logger_gem_prompt.md), replace `<YOUR_PURCHASE_INBOX_DOC_ID>` and customize the `payment_method` list to match your `config.json`, then paste them into **Instructions**.
6. Under **Knowledge / Files**, attach/link your **`Purchase Inbox`** Google Doc.
7. Click **Save**.

---

## Step 2: Deploy `apps_script_consolidator.gs` (2 min)

1. Open [`script.google.com`](https://script.google.com) signed in to the same Google account.
2. Click **New project** and rename it to **`Purchase Inbox Consolidator`**.
3. Replace the default `Code.gs` contents with [`apps_script_consolidator.gs`](apps_script_consolidator.gs), set `INBOX_DOC_ID` to your `Purchase Inbox` Doc ID, and save (`Cmd + S`).
4. In the function selector at the top, select **`testConnection`** and click **Run**.
   - Grant Google Docs and Google Drive permissions when prompted.
   - Confirm the Execution Log prints `PASS: UNPROCESSED heading found`.
5. In the function selector, select **`setupTrigger`** and click **Run**.
   - Confirm the Execution Log reports that the 15-minute trigger for `consolidatePurchaseDocs` was created.

---

## Step 3: Verify the Daily Workflow (1 min)

1. **Log a test purchase:** In any Gemini chat on your phone, invoke **`/budget-logger`** (or let it auto-trigger) and send a receipt photo or type:
   > `/budget-logger Trader Joe's 64.20 Primary Card groceries`
2. **Confirm clean output:** Verify Gemini replies with **only** a plain-text `PURCHASE_LOG` block (no code fences or intro/outro text).
3. **Export to Docs:** Tap **Share & export** → **Export to Docs**.
4. **Verify consolidation:** Wait up to 15 minutes (or run `consolidatePurchaseDocs` once manually in Apps Script), then open your **`Purchase Inbox`** Doc:
   - The `PURCHASE_LOG` block appears under **`UNPROCESSED`** with an injected `entry_id: PL-YYYYMMDD-xxxx`.
   - `LIVE BUDGET SNAPSHOT` is untouched.
   - The temporary exported Doc was moved to Drive Trash (disappears from Docs Home immediately, recoverable for 30 days).
5. **Test two-way budget Q&A:** In Gemini, ask:
   > `/budget-logger How much dining budget do I have left?` (or include `@Google Docs Purchase Inbox` to force a live lookup)
   - Verify it reads `LIVE BUDGET SNAPSHOT` from `Purchase Inbox`, cites the `Last Updated` timestamp, and answers concisely without emitting a `PURCHASE_LOG` block.
