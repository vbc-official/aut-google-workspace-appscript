import fs from "node:fs";
import path from "node:path";

export interface SkillInputSpec {
  field: string;
  detail: string;
}

export interface WorkflowStepSpec {
  stepTitle: string;
  actions: string[];
}

export interface SkillSpecification {
  id: string;
  slug: string;
  title: string;
  description: string;
  category: string;
  language: string;
  inputsRequired: SkillInputSpec[];
  workflowSteps: WorkflowStepSpec[];
  rules: string[];
  pitfalls: string[];
  checklist: string[];
}

export interface ValidationSummary {
  slug: string;
  ready: boolean;
  readinessPercent: number;
  presentFields: string[];
  missingFields: string[];
}

export const SKILL_SPEC: SkillSpecification = {
  "id": "238",
  "slug": "aut-google-workspace-appscript",
  "title": "Automating Google Sheets, Docs, and Gmail with Google Apps Script",
  "description": "Develops reliable Google Apps Script automations for Sheets, Docs, and Gmail using batch range operations, LockService concurrency control, PropertiesService config, and trigger quota management.",
  "category": "Workflow Automation & Scripting",
  "language": "en",
  "nd30Compliant": false,
  "inputsRequired": [
    {
      "field": "Workspace Services Used",
      "detail": "Target Google services (`SpreadsheetApp`, `DocumentApp`, `GmailApp`, `DriveApp`, `UrlFetchApp`)."
    },
    {
      "field": "Trigger Type",
      "detail": "Time-driven schedule, `onOpen`/`onEdit` simple or installable trigger, custom menu action, or Web App."
    },
    {
      "field": "Data Volume & Quotas",
      "detail": "Expected row/email count per run and whether Google Workspace Business or consumer Gmail quotas apply."
    },
    {
      "field": "Idempotency Marker",
      "detail": "How processed items are marked (e.g., `Processed` column timestamp, Gmail label `Processed`, or Drive folder move)."
    }
  ],
  "workflowSteps": [
    {
      "stepTitle": "Structure Project and Secrets",
      "actions": [
        "Organize code cleanly (with `clasp` for local Git versioning if applicable) and specify minimal OAuth scopes in `appsscript.json`.",
        "Load secrets and environment IDs from `PropertiesService.getScriptProperties()`."
      ]
    },
    {
      "stepTitle": "Acquire Lock and Batch-Read Data",
      "actions": [
        "Acquire `LockService.getScriptLock().tryLock(10000)` at the start of any mutating trigger and release in `finally`.",
        "Read entire ranges in one call (`sheet.getDataRange().getValues()`) and map column headers dynamically by name instead of fragile numeric indexes."
      ]
    },
    {
      "stepTitle": "Process in Memory with Time-Budget Guard",
      "actions": [
        "Track `const startMs = Date.now()`; if elapsed time exceeds ~4.5 minutes (270,000 ms), save cursor/state and exit cleanly for the next trigger.",
        "Mark each processed Gmail thread (add label / remove trigger label) or Sheet row immediately after its side effect succeeds."
      ]
    },
    {
      "stepTitle": "Flush Batch Writes and Handle Errors",
      "actions": [
        "Write updated arrays back in one `range.setValues(rows)` call followed by `SpreadsheetApp.flush()` if generating PDFs from the sheet.",
        "Wrap external `UrlFetchApp.fetch` calls with `muteHttpExceptions: true` and inspect `getResponseCode()`."
      ]
    },
    {
      "stepTitle": "Test Triggers and Review Execution Logs",
      "actions": [
        "Run a dry-run mode (logging planned emails/writes via `Logger.log` or `console.log`) before enabling installable triggers.",
        "Verify trigger ownership, OAuth consent scopes, and Cloud/Apps Script execution logs."
      ]
    }
  ],
  "rules": [
    "6-minute ceiling: Apps Script executions abort hard at 6 minutes (30 min for some Workspace Enterprise triggers); stop gracefully at 4.5 minutes.",
    "Header-based indexing: `const col = headers.indexOf('Status')` prevents column insertions from silently corrupting data.",
    "Simple trigger restriction: `onEdit(e)` cannot send emails or call external APIs; use an installable `onEdit` trigger for those.",
    "Spreadsheet flush: always call `SpreadsheetApp.flush()` before exporting a modified sheet as PDF via `DriveApp`."
  ],
  "pitfalls": [
    "Calling `sheet.getRange(i, j).setValue(...)` inside a 1,000-row loop, hitting the 6-minute timeout.",
    "Hardcoding column numbers (`row[4]`) that break the moment a user inserts a column.",
    "Triggering infinite `onEdit` loops by writing back to the sheet without checking `e.range` or script lock."
  ],
  "checklist": [
    "Apps Script `.gs` code using batch `getValues()`/`setValues()` and header-name lookups.",
    "`LockService` + `PropertiesService` configuration with zero hardcoded secrets.",
    "Time-budget checkpointing and idempotent row/label marking.",
    "Documented `appsscript.json` scopes and verified dry-run execution."
  ]
};

export function createInputTemplate(): Record<string, string> {
  const template: Record<string, string> = {};
  for (const item of SKILL_SPEC.inputsRequired) {
    template[item.field] = "";
  }
  return template;
}

export function validateSkillInput(payload: Record<string, unknown>): ValidationSummary {
  const presentFields: string[] = [];
  const missingFields: string[] = [];
  for (const item of SKILL_SPEC.inputsRequired) {
    const raw = payload[item.field];
    const hasValue = raw !== undefined && raw !== null && String(raw).trim().length > 0;
    if (hasValue) presentFields.push(item.field);
    else missingFields.push(item.field);
  }
  const total = SKILL_SPEC.inputsRequired.length;
  const readinessPercent = total > 0 ? Math.round((presentFields.length / total) * 1000) / 10 : 100;
  return { slug: SKILL_SPEC.slug, ready: missingFields.length === 0, readinessPercent, presentFields, missingFields };
}

function runCli(): void {
  const args = process.argv.slice(2);
  if (args.includes("--checklist")) {
    console.log(SKILL_SPEC.checklist.map((item, idx) => `${idx + 1}. [ ] ${item}`).join("\n"));
    return;
  }
  const tplIdx = args.indexOf("--template");
  if (tplIdx !== -1 && args[tplIdx + 1]) {
    const outPath = path.resolve(args[tplIdx + 1]);
    fs.writeFileSync(outPath, JSON.stringify(createInputTemplate(), null, 2) + "\n", "utf8");
    console.log("Wrote template:", outPath);
    return;
  }
  const valIdx = args.indexOf("--validate");
  if (valIdx !== -1 && args[valIdx + 1]) {
    const parsed = JSON.parse(fs.readFileSync(path.resolve(args[valIdx + 1]), "utf8")) as Record<string, unknown>;
    const result = validateSkillInput(parsed);
    console.log(JSON.stringify(result, null, 2));
    if (!result.ready) process.exitCode = 2;
    return;
  }
  console.log(JSON.stringify({
    id: SKILL_SPEC.id,
    slug: SKILL_SPEC.slug,
    title: SKILL_SPEC.title,
    category: SKILL_SPEC.category,
    inputs: SKILL_SPEC.inputsRequired.map((x) => x.field),
  }, null, 2));
}

if (process.argv[1] && process.argv[1].endsWith("skill_runner.ts")) {
  runCli();
}
