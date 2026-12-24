# Closing a dirty tab must ask before it closes, and each answer must do what it says.
#
# Guards the 2026-08-05 close-confirm feature, developer-confirmed live: a tab whose module
# text differs from the workbook's saved text gets a Save / Don't Save / Cancel question;
# Save saves the workbook and closes, Don't Save reverts the module to its saved baseline
# and closes, Cancel keeps the tab. Two legs, PASS/FAIL:
#
#   1. Seams - the contract's load-bearing pieces exist in the sources, in the BUILT page
#      bundle, and in the PUBLISHED bundle (the stale-deploy tripwire: a rebuilt page that
#      never reached the publish tree has bitten before).
#   2. Page behaviour - close-confirm-page-probe.mjs drives the built page headless through
#      the whole flow: ask, Escape, dedupe, queue, Don't Save, Cancel, middle-click, Save.
#   3. Engine behaviour - engine-live-probe.mjs walks the built engine over its own pipe
#      through the stale-problems story (2026-08-05): the live copy outranks the seed, a
#      reseed alone cannot heal it, the corrective didChange the revert now sends does.
#
# Needs no Excel and touches none. The host half (baseline compare, workbook save, module
# revert) lives in AddInSession and speaks in the shim log during live tests:
#   close: <module> differs from <workbook>'s saved text; asking
#   close: saved <workbook> / close: <module> reverted to <workbook>'s saved text
#   write: <module> ... (host rewrite; the engine's live copy follows)
$ErrorActionPreference = 'Continue'

$here = $PSScriptRoot
$repo = Split-Path -Parent (Split-Path -Parent $here)
$failures = 0

# The session is a partial class across AddInSession.cs and AddInSession.DebugApi.cs, so a
# seam is looked for across `AddInSession*.cs` rather than in whichever file it was in on the
# day the check was written. Select-String and Test-Path both take the wildcard (2026-08-09).
function Test-Seam {
    param([string] $Label, [string] $Path, [string[]] $Patterns)

    if (-not (Test-Path $Path)) {
        Write-Output "seam: FAIL - $Label - missing file $Path"
        $script:failures += 1
        return
    }

    foreach ($pattern in $Patterns) {
        if (-not (Select-String -Path $Path -Pattern $pattern -Quiet)) {
            Write-Output "seam: FAIL - $Label - no match for '$pattern'"
            $script:failures += 1
            return
        }
    }

    Write-Output "seam: ok - $Label"
}

Test-Seam 'page shell asks and dedupes' (Join-Path $repo 'ui\editor\src\shell\modalsAndMenus.ts') @(
    'confirmClose\(', 'askedCloseConfirm', 'close-confirm-backdrop')
Test-Seam 'bridge carries the question and the answer' (Join-Path $repo 'ui\editor\src\bridge*.ts') @(
    'type: "confirmClose"', 'action\?: string')
Test-Seam 'surface message is registered' (Join-Path $repo 'src\Xlide.Vbe.Shim\Editor\EditorMessages.cs') @(
    'ConfirmCloseMessage', 'JsonSerializable\(typeof\(ConfirmCloseMessage\)\)')
Test-Seam 'surface can ask and can drop edits' (Join-Path $repo 'src\Xlide.Vbe.Shim\Editor\EditorSurface*.cs') @(
    'public void ConfirmClose', 'public void DiscardEdits')
Test-Seam 'session gates, saves, and reverts' (Join-Path $repo 'src\Xlide.Vbe.Shim\AddIn\AddInSession*.cs') @(
    'OnModuleCloseRequested', 'case "save"', 'case "discard"', 'SaveWorkbookOf', 'ModuleDiffersFromSaved')
Test-Seam 'a revert corrects the engine live copy (stale problems)' (Join-Path $repo 'src\Xlide.Vbe.Shim\AddIn\AddInSession*.cs') @(
    'hostRewrite: true', 'NotifyLiveText')
# The host's own copy of the findings goes stale the same way, for a different reason: a live
# answer is only accepted while its module is the one on screen, and a discarded module is
# closing. Nothing replaced the findings computed from the text that had just been thrown away,
# so the panel reported errors in code that no longer existed (developer, 2026-08-06).
Test-Seam 'a revert drops the findings it invalidated (stale problems)' (Join-Path $repo 'src\Xlide.Vbe.Shim\AddIn\AddInSession*.cs') @(
    'private void DropFindingsFor', 'DropFindingsFor\(component, display\)')
# Ctrl+W is a SURFACE command, and the seam moved with it.
#
# This asserted `OnModuleCloseRequested(shown` - the host closing whatever module it believed was
# shown. That was deliberately removed in 0d48e94, because with two workbooks open the belief
# drifts: the host held a null module and the other workbook's project while the page had a
# different tab active, so the key was claimed and nothing closed. The key is answered in the
# page now, which is what has tabs, and the close arrives back through the pane route into the
# same gate.
#
# The check asserted the old shape for every commit since, and failed for every one of them,
# unnoticed because this probe was not in the gate then (2026-08-08). It is now: verify.ps1 runs
# this file headless on every gate run, so a seam that goes stale goes red the same day.
Test-Seam 'Ctrl+W is answered by the page, and its close lands in the same gate' (Join-Path $repo 'src\Xlide.Vbe.Shim\AddIn\AddInSession*.cs') @(
    'The closing keys are handled above, as SURFACE commands',
    'OnModuleCloseRequested\(',
    'paneModule')
Test-Seam 'built bundle carries the modal' (Join-Path $repo 'ui\editor\dist\editor.js') @(
    'close-confirm-backdrop', 'confirmClose')

$published = Join-Path $repo 'artifacts\publish\Xlide.Vbe.Shim\debug_win-x64\ui\editor\dist\editor.js'
if (Test-Path $published) {
    Test-Seam 'PUBLISHED bundle carries the modal (stale deploy)' $published @('close-confirm-backdrop')
} else {
    Write-Output 'seam: skip - no publish tree on this machine; the stale-deploy tripwire has nothing to check'
}

function Invoke-NodeProbe {
    param([string] $Leg, [string] $Script)

    $verdictText = & node (Join-Path $script:here $Script) 2>$null | Select-Object -Last 1

    if (-not $verdictText) {
        Write-Output "${Leg}: FAIL - the probe printed no verdict"
        $script:failures += 1
        return
    }

    try {
        $verdict = $verdictText | ConvertFrom-Json
        foreach ($check in $verdict.checks) {
            if ($check.ok) {
                Write-Output "${Leg}: ok - $($check.name)"
            } else {
                $detail = if ($check.detail) { " ($($check.detail))" } else { '' }
                Write-Output "${Leg}: FAIL - $($check.name)$detail"
                $script:failures += 1
            }
        }
    } catch {
        Write-Output "${Leg}: FAIL - unreadable verdict: $verdictText"
        $script:failures += 1
    }
}

Write-Output 'page: driving the built bundle headless (Edge + DevTools protocol)...'
Invoke-NodeProbe 'page' 'close-confirm-page-probe.mjs'

Write-Output 'engine: walking the built engine through the stale-problems story...'
Invoke-NodeProbe 'engine' 'engine-live-probe.mjs'

if ($failures -eq 0) {
    Write-Output 'RESULT: PASS - the close question, its answers, the engine live-copy correction, and the deploy are as pinned'
} else {
    Write-Output "RESULT: FAIL - $failures check(s) down; the close-confirm behaviour has drifted"
}
