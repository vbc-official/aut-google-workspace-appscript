#!/usr/bin/env bash
set -euo pipefail

SKILL_ID="238"
SKILL_SLUG="aut-google-workspace-appscript"
REPO_URL="https://github.com/vbc-official/aut-google-workspace-appscript.git"
SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

show_help() {
  cat <<EOF
Usage: bash scripts/quickstart.sh [--info | --inputs | --checklist | --template FILE | --validate FILE | --install DIR]
Skill: [${SKILL_ID}] ${SKILL_SLUG}
EOF
}

show_info() {
  printf 'Skill ID: %s\n' "${SKILL_ID}"
  printf 'Slug:     %s\n' "${SKILL_SLUG}"
  printf 'Repo:     %s\n' "${REPO_URL}"
}

show_inputs() {
  printf 'Required inputs for %s:\n' "${SKILL_SLUG}"
  printf '  - %s: %s\n' "Workspace Services Used" "Target Google services (`SpreadsheetApp`, `DocumentApp`, `GmailApp`, `DriveApp`, `UrlFetchApp`)."
  printf '  - %s: %s\n' "Trigger Type" "Time-driven schedule, `onOpen`/`onEdit` simple or installable trigger, custom menu action, or Web App."
  printf '  - %s: %s\n' "Data Volume & Quotas" "Expected row/email count per run and whether Google Workspace Business or consumer Gmail quotas apply."
  printf '  - %s: %s\n' "Idempotency Marker" "How processed items are marked (e.g., `Processed` column timestamp, Gmail label `Processed`, or Drive folder move)."
}

show_checklist() {
  printf 'Verification checklist for %s:\n' "${SKILL_SLUG}"
  printf '%s\n' "1. [ ] Apps Script `.gs` code using batch `getValues()`/`setValues()` and header-name lookups."
  printf '%s\n' "2. [ ] `LockService` + `PropertiesService` configuration with zero hardcoded secrets."
  printf '%s\n' "3. [ ] Time-budget checkpointing and idempotent row/label marking."
  printf '%s\n' "4. [ ] Documented `appsscript.json` scopes and verified dry-run execution."
}

MODE="${1:---info}"
case "${MODE}" in
  --help|-h) show_help ;;
  --info) show_info ;;
  --inputs) show_inputs ;;
  --checklist) show_checklist ;;
  --template)
    OUT_FILE="${2:-input-template.json}"
    if command -v python >/dev/null 2>&1; then python "${SCRIPT_DIR}/run_skill.py" --template "${OUT_FILE}"; else node "${SCRIPT_DIR}/validate_skill.js" --template "${OUT_FILE}"; fi
    ;;
  --validate)
    IN_FILE="${2:?Missing input JSON file path}"
    if command -v python >/dev/null 2>&1; then python "${SCRIPT_DIR}/run_skill.py" --validate "${IN_FILE}"; else node "${SCRIPT_DIR}/validate_skill.js" --validate "${IN_FILE}"; fi
    ;;
  --install)
    TARGET_DIR="${2:-.agents/skills/${SKILL_SLUG}}"
    git clone "${REPO_URL}" "${TARGET_DIR}"
    ;;
  *)
    show_help
    exit 1
    ;;
esac
