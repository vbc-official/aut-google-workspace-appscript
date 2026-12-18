<#
.SYNOPSIS
PowerShell runner for standalone skill repository aut-google-workspace-appscript.
#>
[CmdletBinding()]
param(
    [ValidateSet('Info', 'Checklist', 'Template', 'Validate', 'InstallLocal')]
    [string]$Mode = 'Info',
    [string]$Path = '',
    [string]$TargetDir = '.agents/skills/aut-google-workspace-appscript'
)

$ErrorActionPreference = 'Stop'
$SkillId = '238'
$SkillSlug = 'aut-google-workspace-appscript'
$RepoUrl = 'https://github.com/vbc-official/aut-google-workspace-appscript.git'

$RequiredInputs = @(
    @{ Field = 'Workspace Services Used'; Detail = 'Target Google services (`SpreadsheetApp`, `DocumentApp`, `GmailApp`, `DriveApp`, `UrlFetchApp`).' },
    @{ Field = 'Trigger Type'; Detail = 'Time-driven schedule, `onOpen`/`onEdit` simple or installable trigger, custom menu action, or Web App.' },
    @{ Field = 'Data Volume & Quotas'; Detail = 'Expected row/email count per run and whether Google Workspace Business or consumer Gmail quotas apply.' },
    @{ Field = 'Idempotency Marker'; Detail = 'How processed items are marked (e.g., `Processed` column timestamp, Gmail label `Processed`, or Drive folder move).' }
)
$Checklist = @(
    'Apps Script `.gs` code using batch `getValues()`/`setValues()` and header-name lookups.',
    '`LockService` + `PropertiesService` configuration with zero hardcoded secrets.',
    'Time-budget checkpointing and idempotent row/label marking.',
    'Documented `appsscript.json` scopes and verified dry-run execution.'
)

switch ($Mode) {
    'Info' {
        [PSCustomObject]@{
            Id = $SkillId
            Slug = $SkillSlug
            Title = 'Automating Google Sheets, Docs, and Gmail with Google Apps Script'
            Category = 'Workflow Automation & Scripting'
            RequiredInputs = $RequiredInputs.Count
            ChecklistItems = $Checklist.Count
            CloneCommand = "git clone $RepoUrl $TargetDir"
        } | Format-List
    }
    'Checklist' {
        for ($i = 0; $i -lt $Checklist.Count; $i++) {
            Write-Output ("{0}. [ ] {1}" -f ($i + 1), $Checklist[$i])
        }
    }
    'Template' {
        $outPath = if ($Path) { $Path } else { "$SkillSlug-input.json" }
        $tpl = [ordered]@{}
        foreach ($item in $RequiredInputs) { $tpl[$item.Field] = '' }
        $tpl | ConvertTo-Json -Depth 4 | Set-Content -Path $outPath -Encoding UTF8
        Write-Output "Created template at $outPath"
    }
    'Validate' {
        if (-not $Path -or -not (Test-Path $Path)) { throw "Provide an existing JSON file via -Path." }
        $payload = Get-Content -Path $Path -Raw -Encoding UTF8 | ConvertFrom-Json
        $missing = @()
        $present = @()
        foreach ($item in $RequiredInputs) {
            $f = $item.Field
            $val = $payload.$f
            if ($null -eq $val -or [string]::IsNullOrWhiteSpace([string]$val)) { $missing += $f } else { $present += $f }
        }
        [PSCustomObject]@{ Skill = $SkillSlug; Ready = ($missing.Count -eq 0); Present = $present; Missing = $missing } | ConvertTo-Json -Depth 4
        if ($missing.Count -gt 0) { exit 2 }
    }
    'InstallLocal' {
        git clone $RepoUrl $TargetDir
    }
}
