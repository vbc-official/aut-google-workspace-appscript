#!/usr/bin/env python3
"""Python runner and input validator for aut-google-workspace-appscript."""

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Dict, List

SKILL_SPEC: Dict[str, Any] = json.loads(r"""{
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
}""")


def build_template() -> Dict[str, str]:
    """Create starter JSON keyed by every required field."""
    return {item["field"]: "" for item in SKILL_SPEC["inputsRequired"]}


def validate_payload(payload: Dict[str, Any]) -> Dict[str, Any]:
    """Validate input JSON against required fields."""
    missing: List[str] = []
    present: List[str] = []
    for item in SKILL_SPEC["inputsRequired"]:
        field = item["field"]
        val = payload.get(field)
        if val is None or (isinstance(val, str) and not val.strip()):
            missing.append(field)
        else:
            present.append(field)
    total = len(SKILL_SPEC["inputsRequired"])
    score = round((len(present) / total) * 100, 1) if total else 100.0
    return {
        "skill": SKILL_SPEC["slug"],
        "ready": len(missing) == 0,
        "readinessPercent": score,
        "presentFields": present,
        "missingFields": missing,
    }


def render_runbook(payload: Dict[str, Any]) -> str:
    """Render structured Markdown runbook from supplied inputs."""
    lines = [
        f"# Runbook: [{SKILL_SPEC['id']}] {SKILL_SPEC['title']}",
        f"- Category: {SKILL_SPEC['category']}",
        "",
        "## Provided Inputs",
    ]
    for item in SKILL_SPEC["inputsRequired"]:
        field = item["field"]
        lines.append(f"- **{field}**: {payload.get(field, '<missing>')}")
    lines.append("")
    lines.append("## Workflow Steps")
    for idx, step in enumerate(SKILL_SPEC["workflowSteps"], start=1):
        lines.append(f"{idx}. **{step['stepTitle']}**")
        for act in step["actions"]:
            lines.append(f"   - {act}")
    lines.append("")
    lines.append("## Checklist")
    for chk in SKILL_SPEC["checklist"]:
        lines.append(f"- [ ] {chk}")
    return "\n".join(lines)


def main() -> int:
    parser = argparse.ArgumentParser(description=f"Runner for {SKILL_SPEC['slug']}")
    parser.add_argument("--info", action="store_true")
    parser.add_argument("--checklist", action="store_true")
    parser.add_argument("--template", metavar="FILE")
    parser.add_argument("--validate", metavar="FILE")
    parser.add_argument("--runbook", metavar="FILE")
    args = parser.parse_args()

    if args.template:
        out_path = Path(args.template)
        out_path.write_text(json.dumps(build_template(), indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
        print(f"Wrote starter input template to {out_path}")
        return 0
    if args.validate:
        data = json.loads(Path(args.validate).read_text(encoding="utf-8"))
        report = validate_payload(data)
        print(json.dumps(report, indent=2, ensure_ascii=False))
        return 0 if report["ready"] else 2
    if args.runbook:
        data = json.loads(Path(args.runbook).read_text(encoding="utf-8"))
        print(render_runbook(data))
        return 0
    if args.checklist:
        for idx, chk in enumerate(SKILL_SPEC["checklist"], start=1):
            print(f"{idx}. [ ] {chk}")
        return 0

    print(json.dumps({
        "id": SKILL_SPEC["id"],
        "slug": SKILL_SPEC["slug"],
        "title": SKILL_SPEC["title"],
        "category": SKILL_SPEC["category"],
        "requiredInputCount": len(SKILL_SPEC["inputsRequired"]),
        "workflowStepCount": len(SKILL_SPEC["workflowSteps"]),
    }, indent=2, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
