---
name: aut-google-workspace-appscript
description: >-
  Use when: Automating report generation, invoice/template merging into Google Docs/PDF, or custom Sheet workflows. Develops reliable Google Apps Script automations for Sheets, Docs, and Gmail using batch range operations, LockService concurrency control, PropertiesService config, and trigger quota management. Produces: Apps Script `.gs` code using batch `getValues()`/`setValues()` and header-name lookups. | Kích hoạt khi cần: Tự động hóa Google Sheets, Docs và Gmail bằng Google Apps Script - Phát triển script tự động hóa Google Apps Script ổn định cho Sheets, Docs và Gmail với thao tác vùng dữ liệu theo lô, khóa LockService, PropertiesService và quản lý hạn mức trigger..
---

# Automating Google Sheets, Docs, and Gmail with Google Apps Script (Tự động hóa Google Sheets, Docs và Gmail bằng Google Apps Script)

> **Language Rule / Quy tắc ngôn ngữ:** Respond in the user's language (English or Vietnamese) or bilingually when requested.
> **Category / Danh mục:** Workflow Automation & Scripting | **Repository:** `vbc-official/aut-google-workspace-appscript`
> **VI Summary:** Phát triển script tự động hóa Google Apps Script ổn định cho Sheets, Docs và Gmail với thao tác vùng dữ liệu theo lô, khóa LockService, PropertiesService và quản lý hạn mức trigger.

## 1. When to Use / Khi nào kích hoạt
- Automating report generation, invoice/template merging into Google Docs/PDF, or custom Sheet workflows.
- Processing labeled Gmail threads into structured Google Sheets rows or daily summary emails.
- Fixing slow Apps Script functions that time out at the 6-minute execution limit due to cell-by-cell API calls.
- Hardening time-driven or `onEdit` triggers against concurrent edits and duplicate runs.

## 2. Core Principles & Standards / Nguyên tắc & Tiêu chuẩn
- Batch all Spreadsheet reads and writes (`getValues()` / `setValues()`) in memory; never call `getValue()` or `setValue()` inside a loop.
- Guard mutating triggers and web apps with `LockService.getScriptLock()` to prevent race conditions.
- Respect Apps Script quotas (6-minute execution limit, daily Gmail/UrlFetch limits) by checkpointing progress in `PropertiesService`.
- Store API keys and configuration in `PropertiesService.getScriptProperties()`, never hardcoded in `.gs` source files.

## 3. Required Inputs / Dữ liệu đầu vào
| Input Field | Requirement & Format |
| :--- | :--- |
| **Workspace Services Used** | Target Google services (`SpreadsheetApp`, `DocumentApp`, `GmailApp`, `DriveApp`, `UrlFetchApp`). |
| **Trigger Type** | Time-driven schedule, `onOpen`/`onEdit` simple or installable trigger, custom menu action, or Web App. |
| **Data Volume & Quotas** | Expected row/email count per run and whether Google Workspace Business or consumer Gmail quotas apply. |
| **Idempotency Marker** | How processed items are marked (e.g., `Processed` column timestamp, Gmail label `Processed`, or Drive folder move). |

## 4. Step-by-Step Workflow / Quy trình thực hiện
### Step 1: Structure Project and Secrets
  - Organize code cleanly (with `clasp` for local Git versioning if applicable) and specify minimal OAuth scopes in `appsscript.json`.
  - Load secrets and environment IDs from `PropertiesService.getScriptProperties()`.

### Step 2: Acquire Lock and Batch-Read Data
  - Acquire `LockService.getScriptLock().tryLock(10000)` at the start of any mutating trigger and release in `finally`.
  - Read entire ranges in one call (`sheet.getDataRange().getValues()`) and map column headers dynamically by name instead of fragile numeric indexes.

### Step 3: Process in Memory with Time-Budget Guard
  - Track `const startMs = Date.now()`; if elapsed time exceeds ~4.5 minutes (270,000 ms), save cursor/state and exit cleanly for the next trigger.
  - Mark each processed Gmail thread (add label / remove trigger label) or Sheet row immediately after its side effect succeeds.

### Step 4: Flush Batch Writes and Handle Errors
  - Write updated arrays back in one `range.setValues(rows)` call followed by `SpreadsheetApp.flush()` if generating PDFs from the sheet.
  - Wrap external `UrlFetchApp.fetch` calls with `muteHttpExceptions: true` and inspect `getResponseCode()`.

### Step 5: Test Triggers and Review Execution Logs
  - Run a dry-run mode (logging planned emails/writes via `Logger.log` or `console.log`) before enabling installable triggers.
  - Verify trigger ownership, OAuth consent scopes, and Cloud/Apps Script execution logs.

## 5. Rules, Formulas & Guardrails / Quy tắc kiểm soát
- 6-minute ceiling: Apps Script executions abort hard at 6 minutes (30 min for some Workspace Enterprise triggers); stop gracefully at 4.5 minutes.
- Header-based indexing: `const col = headers.indexOf('Status')` prevents column insertions from silently corrupting data.
- Simple trigger restriction: `onEdit(e)` cannot send emails or call external APIs; use an installable `onEdit` trigger for those.
- Spreadsheet flush: always call `SpreadsheetApp.flush()` before exporting a modified sheet as PDF via `DriveApp`.

## 6. Common Pitfalls & Verification Checklist / Lỗi thường gặp & Checklist nghiệm thu
### Common Pitfalls to Avoid
- [!] Calling `sheet.getRange(i, j).setValue(...)` inside a 1,000-row loop, hitting the 6-minute timeout.
- [!] Hardcoding column numbers (`row[4]`) that break the moment a user inserts a column.
- [!] Triggering infinite `onEdit` loops by writing back to the sheet without checking `e.range` or script lock.

### Verification Checklist
- [ ] Apps Script `.gs` code using batch `getValues()`/`setValues()` and header-name lookups.
- [ ] `LockService` + `PropertiesService` configuration with zero hardcoded secrets.
- [ ] Time-budget checkpointing and idempotent row/label marking.
- [ ] Documented `appsscript.json` scopes and verified dry-run execution.
