<#
.SYNOPSIS
    Everything that must hold before a commit, in one command.

.DESCRIPTION
    The gate was being assembled by hand each time - page typecheck here, page build there,
    dotnet build, dotnet test, a Release publish, a string check for the api door - and a
    hand-assembled gate is one someone eventually runs four fifths of. This runs the lot and
    says PASS or FAIL once, naming what failed.

    It does NOT need an editor: everything here is buildable and checkable on any machine.
    The live probes are a separate act, because they need a host - `-Live` runs them too,
    which requires an editor already open (tools\dev.ps1 -KeepOpen).

.EXAMPLE
    tools\verify.ps1
    The pre-commit gate.

.EXAMPLE
    tools\verify.ps1 -Live
    The gate, plus the standing probes against a running editor.

.EXAMPLE
    tools\verify.ps1 -Quick
    Skip the Release publish, which is the slowest step by far.
#>
[CmdletBinding()]
param(
    # Also run the standing probes against an already-open editor.
    [switch] $Live,

    # The pre-release tier: everything -Live runs, then the suites that earn depth rather than
    # speed - a third fixture launch, half a minute of deliberate settle sleeps, a randomized
    # walk. Run before a release, not before a commit.
    [switch] $Deep,

    # Skip the ahead-of-time Release publish.
    [switch] $Quick
)

if ($Deep) { $Live = $true }

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Continue'

$repoRoot = Split-Path -Parent $PSScriptRoot
$pageRoot = Join-Path $repoRoot 'ui\editor'

# The SDK and the native linker are not necessarily on the machine PATH - the same reason
# dev.ps1 does this. A verify that cannot find the compiler is not a verdict about the code.
$localDotnet = Join-Path $env:LOCALAPPDATA 'Microsoft\dotnet'
if (Test-Path (Join-Path $localDotnet 'dotnet.exe')) {
    $env:PATH = "$localDotnet;$env:PATH"
}

$vsInstaller = "${env:ProgramFiles(x86)}\Microsoft Visual Studio\Installer"
if (Test-Path $vsInstaller) {
    $env:PATH = "$vsInstaller;$env:PATH"
}

$results = [ordered] @{}

function Step([string] $name, [scriptblock] $work) {
    Write-Host ''
    Write-Host "==> $name" -ForegroundColor Cyan

    $clock = [Diagnostics.Stopwatch]::StartNew()
    try {
        $detail = & $work
        $clock.Stop()
        $results[$name] = [pscustomobject] @{
            Ok = $true
            Seconds = $clock.Elapsed.TotalSeconds
            Detail = $detail
        }
    } catch {
        $clock.Stop()
        $results[$name] = [pscustomobject] @{
            Ok = $false
            Seconds = $clock.Elapsed.TotalSeconds
            Detail = $_.Exception.Message
        }
        Write-Host "FAILED: $($_.Exception.Message)" -ForegroundColor Red
    }
}

Step 'vendored spec' {
    # The page bundles the spec repo's typing helpers from a copy in ui/editor/vendor so that CI can
    # build without a neighbouring checkout. This is the step that notices when the copy and the
    # spec have parted ways -- which only this machine can notice, since CI has no spec repo to
    # compare against. With XLIDE_ANALYZER_ROOT set it compares against the pin, as the engine
    # build does, so a release's page and engine are held to the same analyzer commit.
    Push-Location $pageRoot
    try {
        $out = npm run spec:check 2>&1
        $out | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the vendored spec copy is out of step' }
    } finally { Pop-Location }
    if ($out -match 'not present') { 'manifest only' }
    elseif ($env:XLIDE_ANALYZER_ROOT) { 'matches the analyzer pin' }
    else { 'matches the spec repo' }
}

Step 'engine executable is current' {
    # The add-in launches engine\dist\xlide-engine.exe, NOT engine\dist\engine.cjs. `npm run build`
    # writes only the bundle; only `npm run package` rebuilds the executable. So an engine change
    # can be built, tested against the bundle, committed, and published, while the thing that
    # actually runs is hours old and refuses every new method as unknown.
    #
    # That happened on 2026-08-06, and the only reason it surfaced was a live session's log. This
    # step is the cheap version of that log: if any engine source is newer than the executable, the
    # executable is stale, and no amount of green elsewhere means anything.
    # Asked through the shared check, so the release path cannot answer this differently - it used
    # to answer it not at all when run with -SkipGate.
    $engineRoot = Join-Path $repoRoot 'engine'
    $exe = Join-Path $engineRoot 'dist\xlide-engine.exe'
    $builtAt = if (Test-Path $exe) { (Get-Item $exe).LastWriteTimeUtc } else { [datetime]::MinValue }

    $newer = @(& (Join-Path $PSScriptRoot 'Test-EngineCurrent.ps1') -RepoRoot $repoRoot)

    # The pin when one was used, the checkout next door otherwise; Test-EngineCurrent.ps1 reads
    # the same variable, so the answer here names whatever it actually compared against.
    $analyzerPath = if ($env:XLIDE_ANALYZER_ROOT) {
        $env:XLIDE_ANALYZER_ROOT
    } else {
        Join-Path (Split-Path -Parent $repoRoot) 'xlide_vscode\src'
    }
    $covers = if (-not (Test-Path $analyzerPath)) {
        'the analyzer checkout was not found'
    } elseif ($env:XLIDE_ANALYZER_ROOT) {
        'analyzer pinned'
    } else {
        'analyzer included'
    }

    if ($newer.Count -eq 0) {
        return "packaged after every engine source, $covers"
    }

    <#
        PACKAGED, NOT COMPLAINED ABOUT.

        This threw and told the developer to run `npm run package` themselves, which is a gate
        naming a command it could have run. It fired on four runs where nothing was wrong, and the
        cost of that is not the reading: it is that a step which is usually noise gets answered by
        rerunning it, and once it meant the measurements had been taken against an engine older
        than the analyzer under test.

        Packaging only when something IS newer, rather than on every run: the injection writes a
        90 MB executable and takes the better part of a minute, which is most of this gate's whole
        runtime to spend on the common case where nothing changed.
    #>
    $names = ($newer | Select-Object -First 4 | ForEach-Object { $_.Name }) -join ', '
    Write-Host "  $($newer.Count) engine source(s) newer than the executable ($names); packaging" -ForegroundColor Yellow

    # TYPECHECKED BEFORE IT IS PACKAGED, because this gate ships the result.
    #
    # The page is typechecked here and the solution is compiled here; the engine was the one layer
    # that went into the installer without either. esbuild strips types and does not check them, so
    # a type error in engine\src bundled cleanly, packaged cleanly, and passed every step of this
    # gate - and the language matrix below only exercises the paths it happens to call. CI does run
    # `check-types`, which means the local gate could ship an installer that CI would then refuse.
    Push-Location (Join-Path $repoRoot 'engine')
    try {
        npm run check-types 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the engine does not typecheck; it will not be packaged' }
    }
    finally {
        Pop-Location
    }

    # A HOST HOLDS THE EXECUTABLE IT IS RUNNING, and the injection fails with EBUSY behind whatever
    # is filtering npm's output. Named here rather than left as a copy error two hundred lines up
    # (2026-08-10: two rounds spent diagnosing a fix that had simply never been built).
    $holders = @(Get-Process EXCEL, xlide-engine -ErrorAction SilentlyContinue)
    if ($holders.Count -gt 0) {
        $who = ($holders | ForEach-Object { "$($_.ProcessName) $($_.Id)" }) -join ', '
        throw ("the engine is stale and cannot be packaged while it is running ($who holds it). " +
            'Close the editor and run the gate again.')
    }

    npm run package --prefix (Join-Path $repoRoot 'engine') 2>&1 | Out-Host
    if ($LASTEXITCODE -ne 0) { throw 'packaging the engine failed' }

    # Read back rather than assumed: npm can exit zero having written nothing when the injection
    # step is the part that failed.
    $rebuiltAt = (Get-Item $exe).LastWriteTimeUtc
    if ($rebuiltAt -le $builtAt) {
        throw 'packaging reported success and the executable did not change'
    }

    "packaged $($newer.Count) newer source(s) into the executable, $covers"
}

Step 'no variant is read as an object' {
    # THE ONE LEAK THE SWEEP CANNOT SEE.
    #
    # `variant.As<object>()` asks the runtime for a managed wrapper over whatever interface the
    # variant holds. That wrapper is nobody's: it is not taken through ComRuntime, so the live
    # count never sees it, and it is never disposed, so the FINALIZER thread releases it - which
    # for an apartment-threaded editor object is an access violation the runtime cannot throw. It
    # FailFasts, and Excel goes with it.
    #
    # It has killed Excel twice, months apart in code terms: once as the fallback of the
    # variant-to-text conversion (2026-08-07), and once more as the DEFAULT branch of the same
    # switch, which the first fix did not cover because a variant carrying an interface with a
    # flag on it - `VT_BYREF | VT_DISPATCH`, `VT_ARRAY | VT_VARIANT` - matches neither
    # `VT_DISPATCH` nor `VT_UNKNOWN` by name and fell through (2026-08-08).
    #
    # com-leak.mjs cannot catch either one. It measures the wrappers this product TOOK, and these
    # are taken behind its back; it read a balanced 13 through both. So the guard is here, on the
    # SHAPE of the code, because that is the only place this particular defect is visible before
    # it is a crash report.
    $offenders = Get-ChildItem (Join-Path $repoRoot 'src') -Recurse -Include *.cs |
        Select-String -Pattern '\.As<\s*object\s*>\s*\(' |
        Where-Object { $_.Line -notmatch '^\s*(//|\*|/\*)' }

    if ($offenders) {
        $where = ($offenders | ForEach-Object { "$($_.Filename):$($_.LineNumber)" }) -join ', '
        throw ("a variant is being read as an object ($where). That builds a COM wrapper nothing " +
            'owns and the finalizer thread releases it, which ends Excel. Name the variant type ' +
            'and describe it, or take it through ComRuntime.')
    }

    'no path materialises a wrapper the counter cannot see'
}

Step 'page typecheck' {
    Push-Location $pageRoot
    try {
        npm run typecheck 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the page does not typecheck' }
    } finally { Pop-Location }
    'clean'
}

# CI runs this and the local gate did not, so a dispatcher type error passed the whole local
# ladder - bundling does not typecheck - and failed only on the push (2026-08-13). The gate
# covers what CI covers, or the gate's PASS is a claim about a different build.
Step 'engine typecheck' {
    Push-Location (Join-Path $repoRoot 'engine')
    try {
        npm run check-types 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the engine does not typecheck' }
    } finally { Pop-Location }
    'clean'
}

Step 'page build' {
    Push-Location $pageRoot
    try {
        $out = npm run build 2>&1
        $out | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the page bundle would not build' }
        $warnings = ($out | Select-String 'warnings: (\d+)').Matches.Groups[1].Value
        if ($warnings -ne '0') { throw "the bundle built with $warnings warning(s)" }
    } finally { Pop-Location }
    'no warnings'
}

Step 'page tests' {
    # The page's own list, whole: the split tree's arithmetic, Format Module, the tokenizer run
    # through monaco's lexer, and the bundle's structure among them.
    Push-Location $pageRoot
    try {
        npm test 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the page tests failed' }
    } finally { Pop-Location }
    'tree algebra, Format Module, the tokenizer, bundle structure'
}

Step 'engine language matrix' {
    # Non-ASCII through the real engine over the real pipe, for every script the companion
    # product supports. This repo's risk is not the companion's: it never decodes the .xlsm's
    # bytes, so the exposure is OFFSET ARITHMETIC. Every language feature names a position as a
    # number of units into the source, and a byte count or a code-point count anywhere in the
    # chain drifts by the width of the non-ASCII text to its left -- invisible in an English
    # module, and it corrupts an edit rather than failing.
    #
    # A gate step because it cannot be noticed any other way: the fixtures are English.
    Push-Location (Join-Path $repoRoot 'engine')
    try {
        node test/language.mjs 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the engine language matrix failed' }
    } finally { Pop-Location }
    '18 scripts through open, diagnose, outline, definition and rename'
}

Step 'engine host-supplied facts' {
    # THE FACTS A CODE PANE CANNOT CARRY, and the analyzer therefore has to be told: a form's
    # designer-declared controls, and a class module's default-instance flag. The host reads
    # them and the engine passes them through (xlide_vscode#17..#20, #47..#50). The middle link
    # of that chain is this repo's, and this holds it headlessly - the call-colouring acceptance
    # table, the Control base-class merge, and the meType gate - so a break fails a commit
    # rather than a live run.
    #
    # Every one of them is THREE-STATE, and every defect in the family has been the same
    # mistake: reading absent as the negative one, and reporting correct code as broken.
    Push-Location (Join-Path $repoRoot 'engine')
    try {
        node test/forms.mjs 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the engine form suite failed' }

        # A form whose designer could not be READ is a form whose control names cannot be
        # judged, and that is not the same as a form with no controls. Showing a UserForm makes
        # the VBE withhold its designer, so the host seeds no list - and the rule treated the
        # unknown as an emptiness and turned the form's own code-behind red (#5, fixed upstream
        # as xlide_vscode#48). Held here because the seed is this repo's middle link.
        node test/form-unvouched.mjs 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the unvouched-form suite failed' }

        # And a CLASS module's `VB_PredeclaredId`, which decides whether its own bare name is a
        # value or a type - so whether `Ticket.ChangeTest` compiles or is `Variable not defined`.
        # The attribute never appears in a code pane, so the host reads it out of the saved
        # package (Core/Vba/SavedModules.cs) and it rides the seed. Held here because the wrong
        # answer is not a missed finding: it is a red squiggle under working code, once for every
        # use of every predeclared singleton in the project.
        node test/class-predeclared.mjs 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the predeclared-class suite failed' }
    } finally { Pop-Location }
    'the #20 acceptance table, the Control base merge, the unvouched form, the predeclared class'
}

Step 'engine knowledge routes' {
    # WHAT THE LANGUAGE SERVICE KNOWS, SERVED AS DATA: the rule catalogue answering before
    # initialize, a host's object model by type name, and the host registry switching whole -
    # a project opened as word answers WORD's model, and an unmodelled host says known:false
    # rather than wearing Excel's types. The suite existed with 21 green checks and NOTHING
    # collected them - not this gate, not CI - found on the 2026-08-28 hunt. The api's model
    # and analyzer routes answer FROM these routes, so a break here is an agent taught wrong
    # terrain by a door that sounds sure of itself.
    Push-Location (Join-Path $repoRoot 'engine')
    try {
        node test/knowledge.mjs 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the knowledge-route suite failed' }
    } finally { Pop-Location }
    'the catalogue before initialize, per-host models, the registry switching whole'
}

Step 'engine inline comment features' {
    # THE TWO INLINE COMMENT SYNTAXES the shared analyzer defines, held through this engine's
    # wrapper: `' @xlide-analysis-disable-*` suppression directives (every scope, plus the
    # directive diagnostics for malformed ones) and `'''` XML doc comments riding hover,
    # completion and signature help. Both could be dropped by this repo's glue without upstream
    # noticing - the worker filter, the `documentation` field, and the suppression quick fix all
    # cross it - and the owner's rule for this library is that everything stays INLINE, with no
    # sidecar metadata files, so the inline route is the whole feature.
    Push-Location (Join-Path $repoRoot 'engine')
    try {
        node test/inline-comments.mjs 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the inline-comment suite failed' }

        # And the machine-wide layer beside the inline one: the rule catalog with each rule's
        # LEGAL moves, an override silencing a warning rule, the permitted error-to-warning
        # downgrade, and the illegal move the engine ignores - which is why the shim refuses it
        # in words before it gets there.
        node test/rule-overrides.mjs 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the rule-override suite failed' }
    } finally { Pop-Location }
    'suppression scopes, doc comments, the suppression fix, and the guarded rule overrides'
}

Step 'engine tests, the whole list the engine keeps' {
    # THE ENGINE'S OWN `npm test`, whatever is in it. The steps around this one name particular
    # suites, which reads well in the summary and rots quietly: on 2026-09-17 the analyzer's new
    # dead-code rules turned smoke, freshness and conditional-constants red - three suites this
    # gate named nowhere - and every step here stayed green. Their fixtures had declared
    # variables they never read, which those rules correctly report, so each suite that asserted
    # "no findings" was failing on a true statement about its own text.
    #
    # Running the engine's own list means a suite ADDED there is covered here without anyone
    # remembering to come back. It re-runs a handful the named steps above already ran; that
    # costs about twenty seconds and buys the twelve they never mentioned.
    Push-Location (Join-Path $repoRoot 'engine')
    try {
        npm test 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw "the engine's own test list failed" }
    } finally { Pop-Location }
    'npm test: every suite the engine ships, named by the engine rather than by this gate'
}

Step 'engine refactorings' {
    # EVERY PLANNER, AND WHAT THE LIGHTBULB ASKS OF THEM. The seven refactorings each have a
    # headless suite over the real pipe, and until 2026-09-10 nothing ran them: not this gate,
    # and not CI, which runs the engine's tests by name and had named none of these. They matter
    # more since the lightbulb began asking the planners before it offers anything - a planner
    # that regresses now also changes what the bulb shows, silently (refactorings.mjs holds the
    # verdicts, starting from the End Function the owner reported).
    Push-Location (Join-Path $repoRoot 'engine')
    try {
        foreach ($suite in 'extract-method', 'implement-interface', 'encapsulate-field', 'extract-variable',
            'inline-variable', 'move-to-module', 'introduce-parameter', 'refactorings') {
            node "test/$suite.mjs" 2>&1 | Out-Host
            if ($LASTEXITCODE -ne 0) { throw "the engine's $suite suite failed" }
        }
    } finally { Pop-Location }
    'seven planners over the pipe, and the verdicts the lightbulb offers from'
}

Step 'generated VBA module casing' {
    # VBA cases identifiers project-wide to the latest declaration it sees, so a lowercase
    # parameter in a module this product INSTALLS re-spells the developer's own code - every
    # `.Value` to `.value`, every `Err.Number` to `Err.number` - permanently, because
    # XlideAssert stays in the workbook. It happened (xlide_vscode#38), and the four names in
    # that report were not the whole set: two more were found only by measuring
    # (xlide_vbide#3).
    #
    # So it is measured, against the analyzer's own tables - the four host object models and
    # the VBA runtime, the same oracle the sibling product's test uses. A gate step because
    # nothing else can see it: the module compiles and runs perfectly while it is renaming
    # the project around it.
    Push-Location (Join-Path $repoRoot 'engine')
    try {
        node test/module-casing.mjs 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'a generated VBA module re-cases names the host models own' }
    } finally { Pop-Location }
    'three generated modules held to 15k canonical names'
}

Step 'page probes (headless)' {
    # close-confirm-page-probe.mjs is not missing: it runs inside the close-confirm step below,
    # which drives the same file as one of its three legs. Listing it here too would launch
    # Edge twice for the same answer.
    $probes = 'objbrowser-page-probe.mjs', 'tree-page-probe.mjs', 'folders-page-probe.mjs', 'designer-explorer-page-probe.mjs', 'problems-badge-page-probe.mjs', 'boot-error-page-probe.mjs', 'sole-project-page-probe.mjs', 'drop-page-probe.mjs', 'pane-drag-page-probe.mjs', 'tab-order-page-probe.mjs', 'scm-page-probe.mjs', 'scm-ready-page-probe.mjs', 'scm-folder-page-probe.mjs', 'search-scopes-page-probe.mjs', 'localization-page-probe.mjs', 'i18n-completeness-probe.mjs', 'starfall-ui-audit.mjs', 'watch-panel-page-probe.mjs', 'word-navigation-page-probe.mjs', 'hover-popup-page-probe.mjs', 'line-continuation-completion-page-probe.mjs', 'select-case-indent-page-probe.mjs'
    foreach ($probe in $probes) {
        $answer = node (Join-Path $repoRoot "tools\harness\$probe") 2>&1 | Select-Object -Last 1
        if ($answer -notmatch '"pass":true') { throw "$probe did not pass" }
    }
    'object browser, tree rows, folder layout, boot failure, sole workbook'
}

# THE CLOSE-CONFIRM WRAPPER, which needs no Excel: seam greps across the page, the shim and the
# PUBLISHED bundle (the stale-deploy tripwire), the page's modal flow headless, and the engine's
# live-copy contract over its own pipe. Two of its three legs ran NOWHERE before this step: the
# seams - one of which asserted a shape that had been deliberately removed and failed on every
# commit for weeks, unnoticed, precisely because nothing ran it - and engine-live-probe.mjs, the
# only suite anywhere that sends didChange over the engine pipe. That is the contract that keeps
# the Problems pane following a revert, and the nearest live suite passed with the fix disabled,
# so this is the one discriminating check for it (triaged 2026-08-12).
Step 'close confirm, seams to engine' {
    $answer = powershell -NoProfile -ExecutionPolicy Bypass `
        -File (Join-Path $repoRoot 'tools\harness\Test-CloseConfirm.ps1') 2>&1
    $answer | Where-Object { $_ -match 'FAIL|skip' } | ForEach-Object { Write-Host "  $_" }
    $verdict = $answer | Select-String 'RESULT: (PASS|FAIL)' | Select-Object -Last 1
    if ("$verdict" -notmatch 'PASS') {
        $broken = @($answer | Select-String 'FAIL' | ForEach-Object { $_.Line.Trim() })
        $named = if ($broken.Count -gt 0) { ': ' + ($broken -join '; ') } else { '' }
        throw "Test-CloseConfirm.ps1 did not pass$named"
    }
    'seams, page modal flow, engine live-copy contract'
}

# A route table is complete on the day it is written and quietly is not, six routes later. This
# reads the routes out of the shim itself, so the documents and the client cannot fall behind the
# door without the gate saying so (2026-08-07: the reference had all of them, the driving guide
# had twenty, and one route had no client method at all).
Step 'xlide api is documented and driven' {
    $answer = node (Join-Path $repoRoot 'tools\harness\audit-routes.mjs') 2>&1
    $answer | Where-Object { $_ -notmatch '^ok ' } | ForEach-Object { Write-Host "  $_" }
    if ($LASTEXITCODE -ne 0) { throw 'a xlide api route is undocumented, unreachable, or driven by nothing' }
    ($answer | Select-Object -Last 1) -replace '^ok\s+', ''
}

# Named, not left to whichever directory the gate was started from. Both of these used to be
# bare `dotnet build` / `dotnet test`, which pick the solution out of the CURRENT directory - so
# the gate passed from the repo root and failed with MSB1003 from anywhere else (2026-08-07). A
# check whose answer depends on where you are standing is not a check.
$solution = Join-Path $repoRoot 'xlide_vbide.slnx'

Step 'solution build (Release)' {
    dotnet build $solution -c Release --nologo -v q 2>&1 | Out-Host
    if ($LASTEXITCODE -ne 0) { throw 'the solution does not build in Release' }
    'clean'
}

Step 'unit tests' {
    # THROUGH THE SIGNED HOST, not the generated exe. `dotnet test` has xUnit v3's adapter
    # launch Xlide.Vbe.Core.Tests.exe, and that launch is what Smart App Control judges - a
    # fresh hash with no reputation on every rebuild. On 2026-08-12 it started blocking the
    # exe in BOTH configurations ("An Application Control policy has blocked this file"),
    # turning this step red on code that had passed hours earlier byte for byte. A v3 test
    # assembly also runs as `dotnet exec <dll>` inside dotnet.exe, which is Microsoft-signed,
    # so no unsigned process is launched and the per-build lottery ends. The machine's policy
    # is the developer's choice and stays; CI keeps plain `dotnet test`, because runners have
    # no such policy and the standard tooling is worth keeping where it works.
    $testsDll = Join-Path $repoRoot 'artifacts\bin\Xlide.Vbe.Core.Tests\release\Xlide.Vbe.Core.Tests.dll'
    if (-not (Test-Path $testsDll)) { throw "no test assembly at $testsDll; the build step above writes it" }

    $out = dotnet exec $testsDll 2>&1
    $out | Out-Host
    if ($LASTEXITCODE -ne 0) { throw 'unit tests failed' }

    $summary = $out | Select-String 'Total:\s*(\d+), Errors:\s*(\d+), Failed:\s*(\d+)' | Select-Object -Last 1
    if (-not $summary) { throw 'the test run reported no summary' }
    $total = [int] $summary.Matches[0].Groups[1].Value
    $errors = [int] $summary.Matches[0].Groups[2].Value
    $failed = [int] $summary.Matches[0].Groups[3].Value
    if ($total -eq 0 -or $errors -ne 0 -or $failed -ne 0) {
        throw "unit tests: $total total, $errors errors, $failed failed"
    }

    "$total passed"
}

Step 'Release ships the api shut, and ships no unauthenticated door' {
    # THE ONE THING ABOUT THE API WORTH PROVING MECHANICALLY. The api is in the release build now
    # by design, so the old check - that none of it shipped - would fail for the right reason and
    # tell nobody anything. What matters instead is which way the shipped build LEANS, and that
    # is a `#if` somebody could write the wrong way round without any test noticing.
    #
    # It is readable because the lean is a const and the log line is a ternary over it: the
    # compiler folds it, so exactly one of the two phrases is in the binary. Proving the absent
    # one is absent is what makes this a real check rather than a search that always succeeds.
    $shim = Join-Path $repoRoot 'artifacts\bin\Xlide.Vbe.Shim\release_win-x64\Xlide.Vbe.Shim.dll'
    if (-not (Test-Path $shim)) { throw "no Release assembly at $shim" }

    # BOTH ALIGNMENTS. A .NET string literal lives in the #US heap as UTF-16, and nothing makes it
    # start on an even byte: decoding from offset 0 alone garbles every literal that happens to
    # land on an odd one, which reads as "not found". This scan had one alignment, so a needle that
    # WAS in the binary could report absent and the step would pass having checked nothing. Caught
    # 2026-08-22 by a needle known to be present reading False in both builds.
    $bytes = [IO.File]::ReadAllBytes($shim)
    $text = [Text.Encoding]::Unicode.GetString($bytes) +
        [Text.Encoding]::Unicode.GetString($bytes, 1, $bytes.Length - 1) +
        [Text.Encoding]::ASCII.GetString($bytes)

    $shut = 'this build keeps the door shut unless told otherwise'
    $open = 'this build opens the door unless told otherwise'
    if (-not $text.Contains($shut)) { throw "Release does not say it ships the api shut" }
    if ($text.Contains($open)) { throw "RELEASE SHIPS THE API OPEN: found '$open'" }

    # And the api arrived, rather than the whole thing having been compiled out by accident.
    if (-not $text.Contains('xlide-api-')) { throw 'Release carries no api at all' }

    # The DevTools protocol is NOT part of the api and must never ship: it takes no token at all,
    # and `--remote-allow-origins=*` means anything local that reaches the port drives the page.
    foreach ($needle in '--remote-debugging-port', '--remote-allow-origins') {
        if ($text.Contains($needle)) { throw "Release carries an unauthenticated door: found '$needle'" }
    }

    # AND IT CARRIES THE SIGN-IN WORKAROUND (#29). WebView2 runtimes 152 to 154 make a failed
    # Windows sign-in each time an environment is created unless this feature is off, and ten in
    # ten minutes lock the account. A Release without it costs the developer one per surface.
    if (-not $text.Contains('--disable-features=AutofillAiWalletPrivatePasses')) {
        throw 'Release does not turn off AutofillAiWalletPrivatePasses: every surface would cost a failed Windows sign-in (#29)'
    }
    'shut by default, no devtools, sign-in workaround in'
}

if (-not $Quick) {
    Step 'native publish (Release)' {
        dotnet publish (Join-Path $repoRoot 'src\Xlide.Vbe.Shim\Xlide.Vbe.Shim.csproj') `
            -c Release -r win-x64 --nologo -v q 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the ahead-of-time publish failed' }

        $published = Join-Path $repoRoot 'artifacts\publish\Xlide.Vbe.Shim\release_win-x64'
        foreach ($needed in 'ui\editor\dist\index.html', 'ui\editor\dist\editor.js') {
            if (-not (Test-Path (Join-Path $published $needed))) {
                throw "the published shim is missing $needed; it would show the native pane"
            }
        }

        if (Test-Path (Join-Path $published 'hostfxr.dll')) {
            throw 'a runtime was published beside the shim; the build is no longer ahead-of-time'
        }

        '{0:N1} MB' -f ((Get-Item (Join-Path $published 'Xlide.Vbe.Shim.dll')).Length / 1MB)
    }

    Step 'the 32-bit shim, in a 32-bit process' {
        # THE ONLY HOST THIS MACHINE HAS FOR IT. 32-bit and 64-bit Office cannot be installed side
        # by side, so the live half of this gate, which drives the Office that is here, never
        # touches the 32-bit shim at all. A process of that width can still load it and run its
        # own code, and every 64-bit Windows has one: the 32-bit Windows PowerShell. The 64-bit
        # run beside it is what says the checks are sound, and what both must say alike is
        # compared. Nothing here opens an editor, in either width.
        $shimProject = Join-Path $repoRoot 'src\Xlide.Vbe.Shim\Xlide.Vbe.Shim.csproj'
        $loadCheck = Join-Path $PSScriptRoot 'harness\Test-ShimLoad.ps1'

        dotnet publish $shimProject -c Release -r win-x86 --nologo -v q 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the 32-bit Release publish failed' }

        & powershell -NoProfile -ExecutionPolicy Bypass -File $loadCheck -Configuration Release | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'a Release shim did not load, or did not answer, in a process of its own width' }

        dotnet publish $shimProject -c Debug -r win-x86 --nologo -v q 2>&1 | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the 32-bit Debug publish failed' }

        # The 64-bit Debug shim is the one the dev loop registers, and an open editor holds it.
        # It is published here only when nothing does; held, it is used as it stands, and one
        # built before the self-check existed fails the run below by saying it exports none.
        $debug64 = Join-Path $repoRoot 'artifacts\publish\Xlide.Vbe.Shim\debug_win-x64\Xlide.Vbe.Shim.dll'
        $held = $false
        if (Test-Path $debug64) {
            try { [IO.File]::Open($debug64, 'Open', 'ReadWrite', 'None').Close() } catch { $held = $true }
        }

        if (-not $held) {
            dotnet publish $shimProject -c Debug -r win-x64 --nologo -v q 2>&1 | Out-Host
            if ($LASTEXITCODE -ne 0) { throw 'the 64-bit Debug publish failed' }
        }

        & powershell -NoProfile -ExecutionPolicy Bypass -File $loadCheck -InstalledLayout | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'the self-check failed in a process of one width, or the two disagreed' }

        if ($held) { 'both widths, laid out as installed; the 64-bit Debug shim was in use and taken as it stood' }
        else { 'both widths, laid out as installed' }
    }
}

$priorPreferenceRoot = $env:XLIDE_TEST_PREFERENCES_ROOT
$script:preferenceHosts = [Collections.Generic.List[object]]::new()
function New-TestPreferenceRoot {
    $env:XLIDE_TEST_PREFERENCES_ROOT = Join-Path $repoRoot ("artifacts\verification-preferences\" + [guid]::NewGuid().ToString('N'))
}
try {
if ($Live) {
    <#
        EACH SUITE GETS THE FIXTURE IT WAS WRITTEN FOR.

        The live half used to run every probe and suite against whatever workbook happened to be
        open, and they do not want the same one: the api probe and the Immediate suite need the
        debug fixture's Runner, and the format and three-copies suites need the rename fixture's
        HelpersExtra. Whichever was open, the others failed - so the live gate could not pass, and
        a gate that cannot pass is a gate that gets skipped rather than read (2026-08-08).

        Opening a fixture costs an Excel restart, which is why this is grouped rather than done
        per suite: two launches, not six.
    #>
    function Use-Fixture([string] $fixture) {
        New-TestPreferenceRoot
        # A name may join several workbooks with ' + ': they open on one command line into ONE
        # Excel, which is what makes them one session and one door - the state the
        # cross-workbook defect class lives in, and the state no gate session had until
        # 2026-08-12 (two of that week's defects lived exactly there).
        $books = @($fixture -split ' \+ ' | ForEach-Object {
            Join-Path $repoRoot (Join-Path 'artifacts\fixtures' $_.Trim())
        })
        # THE PID THE LAUNCHER PRINTS, never the first EXCEL in the process list: an automation
        # Excel that another session's tests summoned sorts first there (2026-09-08), and a
        # suite aimed at it refuses with "no instance with pid".
        $said = @(& (Join-Path $repoRoot 'tools\harness\Start-Excel.ps1') -Workbook $books -Fresh *>&1)
        $said | Out-Host
        $started = $said | ForEach-Object { "$_" } | Select-String 'pid=(\d+)' | Select-Object -Last 1
        $excel = if ($started) { Get-Process -Id ([int]$started.Matches[0].Groups[1].Value) -ErrorAction SilentlyContinue }
        if (-not $excel) { throw "Excel did not start on $fixture" }
        $script:preferenceHosts.Add([pscustomobject]@{Id=$excel.Id; Started=$excel.StartTime})

        return $excel
    }

    # The Excel that has the shim in it, named by its door file rather than by its place in the
    # process list, which an automation Excel of somebody else's may head. A door file older than
    # the process it names is one a dead instance left behind a reused pid.
    function Find-DoorExcel {
        $doors = Get-ChildItem (Join-Path $env:LOCALAPPDATA 'xlide_vbide') -Filter 'xlide-api-*.json' -ErrorAction SilentlyContinue |
            Sort-Object LastWriteTime -Descending
        foreach ($door in $doors) {
            if ($door.BaseName -notmatch 'xlide-api-(\d+)$') { continue }
            $excel = Get-Process -Id ([int]$Matches[1]) -ErrorAction SilentlyContinue
            if ($excel -and $excel.ProcessName -eq 'EXCEL' -and $excel.StartTime -le $door.LastWriteTime) { return $excel }
        }

        return $null
    }

    # THE GATE NAMES ITS OWN SESSION, for exactly as long as it drives it. A bare open() refuses
    # to guess between two live hosts, which is right for a hand-run script and fatal for a
    # gate: the owner opened an Access database beside a -Deep run on 2026-09-05, its add-in
    # opened a door, and four steps reported "several instances are live" with nothing wrong in
    # any of them. Both clients honour XLIDE_PID when a caller names nothing, so the suites of a
    # group are aimed at the Excel the group launched. SCOPED to the work, never left in the
    # environment: a step that launches its own Excel (the macros-disabled probe) and connects
    # bare would otherwise be sent to the previous group's session, which is how the first
    # attempt at this failed the very next step.
    function Invoke-Aimed([int] $processId, [scriptblock] $work) {
        $env:XLIDE_PID = $processId
        try { & $work } finally { Remove-Item Env:XLIDE_PID -ErrorAction SilentlyContinue }
    }

    # One fixture group: a fresh launch, then each node suite, each held to the ONE verdict
    # spelling. A suite may name arguments after its file, which is how module-sync says which
    # planner a run is about and the walk names its step count.
    # The Access database a group asks for, opened the way its own launcher opens one. Access is
    # not a workbook: one database per process, no ' + ' joining, and its own -Fresh guard.
    function Use-AccessFixture([string] $fixture) {
        New-TestPreferenceRoot
        $database = Join-Path $repoRoot (Join-Path 'artifacts\fixtures' $fixture.Trim())
        & (Join-Path $repoRoot 'tools\harness\Start-Access.ps1') -Database $database -Fresh | Out-Host

        $access = Get-Process MSACCESS -ErrorAction SilentlyContinue | Select-Object -First 1
        if (-not $access) { throw "Access did not start on $fixture" }
        $script:preferenceHosts.Add([pscustomobject]@{Id=$access.Id; Started=$access.StartTime})

        return $access
    }

    # The Word document a group asks for, opened the way its own launcher opens one. THE PID THE
    # LAUNCHER PRINTS, never the first WINWORD in the process list: that may be the developer's
    # own Word with their own document up, and in that state the launcher gives the fixture a
    # process of its own (`/w`), so the census is the only thing that knows which one is the
    # gate's.
    function Use-WordFixture([string] $fixture) {
        New-TestPreferenceRoot
        $document = Join-Path $repoRoot (Join-Path 'artifacts\fixtures' $fixture.Trim())
        $said = @(& (Join-Path $repoRoot 'tools\harness\Start-Word.ps1') -Document $document -Fresh *>&1)
        $said | Out-Host
        $started = $said | ForEach-Object { "$_" } | Select-String 'pid=(\d+)' | Select-Object -Last 1
        $word = if ($started) { Get-Process -Id ([int]$started.Matches[0].Groups[1].Value) -ErrorAction SilentlyContinue }
        if (-not $word) { throw "Word did not start on $fixture" }
        $script:preferenceHosts.Add([pscustomobject]@{Id=$word.Id; Started=$word.StartTime})

        return $word
    }

    function Invoke-SuiteGroup([string] $fixture, [string[]] $suites, [string] $hostName = 'excel') {
        if ($hostName -eq 'word') {
            # CLOSED WHEN THE GROUP ENDS, like the Access group and for the same reason: nothing
            # later in this plan closes a Word, and a session left running would still be
            # answering when a later step connects without naming a pid. Its owner file goes
            # with it, or the next open of the document reads as locked by another user.
            $word = Use-WordFixture $fixture
            try {
                return Invoke-Aimed $word.Id { Invoke-SuiteList $suites }
            }
            finally {
                Stop-Process -Id $word.Id -Force -ErrorAction SilentlyContinue
                Start-Sleep -Seconds 2
                $document = Join-Path $repoRoot (Join-Path 'artifacts\fixtures' $fixture.Trim())
                $leaf = Split-Path -Leaf $document
                Get-ChildItem (Split-Path -Parent $document) -Filter '~$*.docm' -Force -ErrorAction SilentlyContinue |
                    Where-Object { $leaf.EndsWith($_.Name.Substring(2), [StringComparison]::OrdinalIgnoreCase) } |
                    Remove-Item -Force -ErrorAction SilentlyContinue
            }
        }

        if ($hostName -eq 'access') {
            # CLOSED WHEN THE GROUP ENDS, unlike the Excel groups, whose next -Fresh launch closes
            # the last one. Nothing later in this plan closes an Access, so a session left running
            # here would still be answering when a later step connects without naming a pid.
            $access = Use-AccessFixture $fixture
            try {
                return Invoke-Aimed $access.Id { Invoke-SuiteList $suites }
            }
            finally {
                Stop-Process -Id $access.Id -Force -ErrorAction SilentlyContinue
                Start-Sleep -Seconds 2
                $lock = [System.IO.Path]::ChangeExtension(
                    (Join-Path $repoRoot (Join-Path 'artifacts\fixtures' $fixture.Trim())), '.laccdb')
                if (Test-Path $lock) { Remove-Item $lock -Force -ErrorAction SilentlyContinue }
            }
        }

        $excel = Use-Fixture $fixture
        Invoke-Aimed $excel.Id { Invoke-SuiteList $suites }
    }

    function Invoke-SuiteList([string[]] $suites) {
        $ran = @()
        foreach ($suite in $suites) {
            $parts = $suite -split ' '
            $answer = node (Join-Path $repoRoot "tools\harness\$($parts[0])") @($parts | Select-Object -Skip 1) 2>&1
            $exitCode = $LASTEXITCODE
            $answer | Out-Host

            $verdict = $answer | Select-String '(\d+) passed, (\d+) failed' | Select-Object -Last 1
            if (-not $verdict) { throw "$suite reported no verdict" }

            # A GREEN VERDICT AND A NON-ZERO EXIT DISAGREE, and the verdict is the one that lies.
            # A suite that dies after its first check prints what it managed - "1 passed, 0
            # failed" - and every guard below reads that as a pass, because they only ever look
            # at the text. write-rollback did exactly that on 2026-08-29: it threw on its second
            # step, reported one passing check out of four, and the gate went green over a suite
            # that never reached the defect it exists to pin (#15). The exception it died on set
            # the exit code, which nothing was reading.
            if ($exitCode -ne 0 -and "$verdict" -match ', 0 failed') {
                throw ("$suite exited $exitCode while reporting '$("$verdict".Trim())' - it died " +
                    'after its checks rather than failing one, so the verdict is only what it ' +
                    'reached, not what it set out to do')
            }
            # "0 passed, 0 failed" is not a verdict either: it is what a suite prints when it
            # died before its first check, and reading it as green is how a run that checked
            # NOTHING passed a gate (2026-08-12, properties-pane refused at its first add).
            if ("$verdict" -match '^\s*0 passed, 0 failed') { throw "$suite ran zero checks, which is not a pass" }
            if ("$verdict" -notmatch ', 0 failed') {
                # The failing checks by name: at the end of a run the one line that matters has
                # usually scrolled away.
                $broken = @($answer | Select-String '^\s*FAIL' | ForEach-Object { $_.Line.Trim() })
                $named = if ($broken.Count -gt 0) { ': ' + ($broken -join '; ') } else { '' }
                throw "$suite did not pass$named"
            }

            $ran += "$suite $("$verdict".Trim())"
        }
        return $ran
    }

    Step 'live probes' {
        $excel = Use-Fixture 'DebugFixture.xlsm'

        # A session that has only just launched is still seeding: the engine is starting, the
        # first analysis pass has not run, and the ghost readers may not be attached. Probes
        # that assert a healthy session then fail on the truth that it is not healthy YET  -
        # which is a real answer to the wrong question (2026-08-06, on a release gate).
        Import-Module (Join-Path $repoRoot 'tools\harness\XlideApi.psm1') -Force
        $found = $null
        try { $found = Get-XlideApi -ProcessId $excel.Id -TimeoutSeconds 10 } catch { }
        if ($found) {
            $door = $found.Base
            $ready = $false
            $deadline = (Get-Date).AddSeconds(30)
            do {
                try {
                    $doctor = Invoke-RestMethod "$door/doctor" -TimeoutSec 5
                    $ready = $doctor.engineUp -and $doctor.surfaceReady -and $doctor.ghostReadersUp
                } catch { $ready = $false }
                if (-not $ready) { Start-Sleep -Milliseconds 500 }
            } while (-not $ready -and (Get-Date) -lt $deadline)

            if (-not $ready) { throw 'the session never became healthy enough to probe' }
        }

        # The tail of this list is ORDERED, not alphabetical. objbrowser-live-probe asserts no
        # palette is SHOWING before its summons and navigates the editor, so it runs after
        # everything that would mind and before Test-ResizeFollow - which runs LAST because it
        # closes every pane and leaves the frame resized, and the next step's fresh relaunch is
        # what puts that back. ResizeFollow is the only thing anywhere that RESIZES the host
        # window, so the twice-shipped placement chain (frame -> overlay -> Chromium child) is
        # exercised by it alone; the palette probe is the Object Browser's live coverage - its
        # summons, real-data panes, member navigation, the native browser staying retired
        # (both triaged 2026-08-12), and the icon its window wears (2026-09-10).
        # window-routes, in the next step, holds its lifecycle.
        # AIMED, like every other live step: these probes connect bare, and a bare connection
        # refuses to guess between two live sessions. Every Excel of the harness's is closed by
        # the launch above, but a Word or an Access with the editor open - the developer's own,
        # or a fixture session left standing by a builder - is a second door, and the step failed
        # on "several xlide sessions are live" with nothing wrong in any of them (2026-09-10, a
        # Word fixture session beside the gate's Excel). XLIDE_PID reaches the PowerShell probes
        # through the child process's environment and the node probe through its own client.
        Invoke-Aimed $excel.Id {
            foreach ($probe in 'Test-DebugApi.ps1', 'Test-SplitWorkspace.ps1', 'Test-DiscardProblems.ps1', 'Test-Churn.ps1', 'objbrowser-live-probe.mjs', 'Test-ResizeFollow.ps1') {
                $answer = if ($probe.EndsWith('.mjs')) {
                    node (Join-Path $repoRoot "tools\harness\$probe") 2>&1
                } else {
                    powershell -NoProfile -ExecutionPolicy Bypass `
                        -File (Join-Path $repoRoot "tools\harness\$probe") 2>&1
                }
                $answer | Out-Host
                $verdict = $answer | Select-String 'RESULT: (PASS|FAIL)' | Select-Object -Last 1
                if ("$verdict" -notmatch 'PASS') {
                    # Name the checks, not just the file. A summary that says only "did not pass"
                    # sends the reader back through the scrollback for the one line that matters,
                    # and at the end of a run that line has usually scrolled away (2026-08-06).
                    $broken = @($answer | Select-String '\s+FAIL' | ForEach-Object { $_.Line.Trim() })
                    $named = if ($broken.Count -gt 0) { ': ' + ($broken -join '; ') } else { '' }
                    throw "$probe did not pass$named"
                }
            }
        }
        'xlide api, split workspace, churn'
    }

    # THE NODE SUITES, which existed and passed and which nothing ran.
    #
    # A suite nobody runs is a suite that rots, and these three cover the defects that cost the
    # most this week: where a squiggle lands after Format Module, whether the workbook, the surface
    # and the analyzer are holding the same text after every operation that touches a module, and
    # whether the Immediate window answers what a line came to. All three were written against
    # bugs that had already shipped.
    #
    # They report "N passed, M failed" rather than a RESULT line, so they are read that way.
    Step 'language and editor suites' {
        $ran = @()
        # analysis-freshness runs against whatever workbook is open: it brings its own two
        # modules, uniquely named per run, and takes them away again. It guards a SILENT failure -
        # a squiggle that should be drawn and is not, because a module's findings were reused
        # after another module changed the signature it calls.
        #
        # It was out of this list while it was flaky. Every cause turned out to be in the suite or
        # next to it, the last two being fixed module names that let one run inherit the previous
        # run's answers, and a helper that dropped the field its own timing bound was built from.
        # Nine checks, four runs clean on the rename fixture and three on the one holding a module
        # at VBA's line ceiling (2026-08-08).
        # Grouped by the fixture each needs, so the gate opens a handful rather than failing
        # nineteen. AN ARRAY OF GROUPS, not a map keyed by fixture: two groups may open the
        # SAME fixture on purpose - write-rollback's own launch below is the case - and a key
        # cannot say that twice.
        $plan = @(
            # ACCESS RUNS FIRST, AND ALONE, and it is the only group that is not Excel.
            #
            # Every other suite here runs in Excel, which for a year meant the three places this
            # product asks which host it is in were only ever answered one way - and the test
            # runner had therefore never once run a test in Access without anyone knowing
            # (2026-09-06, finding 72). This group is the other answer, and its database is built
            # by tools\New-AccessFixture.ps1 the way every other fixture here is built by its own.
            #
            # First, so that everything after it is Excel and the last session standing at the end
            # of the plan - which the leak sweep and the deep steps connect to - is an Excel one.
            # Its own launcher closes every Access rather than every Excel, so it disturbs nothing
            # around it, and the group closes the session it opened: a live Access left beside the
            # Excel ones is how four steps once reported "several instances are live" with nothing
            # wrong in any of them (2026-09-05).
            @{ Fixture = 'AccessFixture.accdb'; Host = 'access'; Suites = @('access.mjs') }

            # WORD RUNS SECOND, AND ALONE, for Access's reasons and one of its own: Word's Normal
            # template is a project in every session, so this is the one group in which the
            # editor holds two projects for one file - and the one place a write aimed at "the
            # active project" could land in the developer's own template. Its document is built
            # by tools\New-WordFixture.ps1; its launcher closes only the Words this harness
            # started and gives the fixture a process of its own beside anyone else's Word; the
            # group closes the session it opened (2026-09-10).
            @{ Fixture = 'WordFixture.docm'; Host = 'word'; Suites = @('word.mjs') }

            # module-sync writes into a temporary folder of its own and takes back every module it
            # adds. Its last section is the one worth having: it applies the same import through
            # the DIALOG and through the route and compares the result byte for byte, which is the
            # only check that would notice the api growing its own idea of what an import means.
            # module-sync runs TWICE, once per planner. The two are meant to decide identically,
            # and the only way to know they still do is to put the same 32 checks through both.
            # It is also the one thing that catches a silent fall back to the built-in planner,
            # which is how a green run against the wrong implementation happened (2026-08-09).
            # import-guard runs FIRST on this fixture, before the sync suites open and close
            # anything: it needs a module on the surface with edits pending, and that precondition
            # stops holding once the surface has been worked over (2026-08-09).
            # THE DEBUGGER SUITES RUN HERE, and until 2026-08-11 they ran nowhere. Both need a
            # project that COMPILES, which is this fixture and no other: debugger-features drives
            # run, break, reset, stepping and breakpoints, and step-into-features covers the one
            # direction nothing else does - the HOST moving on its own and the surface following,
            # which is what a developer meets when Step Into crosses into a module the page was
            # not showing. write-rollback used to run LAST in this group - the only thing that
            # drives the `mark` route, and a refused write that half-lands is the defect that
            # costs a developer their module's previous text. Last-in-group protected the
            # suites after it from the session it spends, and could not protect the probe
            # itself from the eighteen suites before it: their adds and removes wear the same
            # identifier table the refused-body write is about to punch, and on 2026-08-31
            # that composition took VBE7 down a recursion instead of its clean refusal - a
            # 0xc00000fd stack overflow in oleaut32, two sessions in one gate, where the same
            # write against a fresh session answers "Out of memory" and rolls back (#19). It
            # has a one-suite group of its own directly after this one.
            # window-routes drives the three 2026-08-12 routes (palette hide, frame close and
            # show, pane closeNative) and their follow contracts - the palette going down with
            # the frame, staying away on its return, and coming back as the same palette on the
            # next summons; the hidden pane's tab leaving the strip.
            # designer-features builds a whole UserForm through the designer routes, verifies
            # the read against the plan that built it, round-trips the mutations, and removes
            # the component.
            # write-fidelity is here because it needs nothing of the fixture but a project to
            # add a module to. It pins one property the rest of this list cannot see: that a
            # whole-module write puts back exactly the text it was given. The editor appends a
            # line reading `()` to any module holding a `Declare` broken over a continuation
            # when it is filled with AddFromString, which cost the owner a module that would
            # not compile, pasted from a file that was fine (2026-08-21).
            # inline-comments-live and analysis-rules-live both ADD components (the carrier
            # modules their checks write on), so nothing in this group may spend the session's
            # identifier budget. For one day they sat wired after write-rollback, where a full
            # -Live pass fed them a session it had already spent: both died on "no xlide
            # instance is answering" and the gate read it as their failure (2026-08-28, found
            # the first time the full pass ran after they landed).
            @{ Fixture = 'DebugFixture.xlsm'
               Suites  = @('import-guard.mjs', 'immediate-watch.mjs', 'native-immediate.mjs',
                                     # immediate-panel types into the page itself and raises the
                                     # compile box with no request in flight, the one way the door
                                     # does not claim the box and press it first. The two before
                                     # it evaluate through the door, and were green over #30.
                                     'immediate-panel.mjs',
                                     'issues-452-453-454.mjs',
                                     'community-bugs-482-497.mjs',
                                     'debug-productivity-live.mjs',
                                     'issue-528-immediate-live.mjs',
                                     'issue-573-callstack-marker-live.mjs',
                                     'issue-574-loop-iterator-sync-live.mjs',
                                     'issue-607-break-edits-torture-live.mjs',
                                     'issue-608-locals-watch-arrays-live.mjs',
                                     'issue-638-break-locals-crash-live.mjs',
                                     'issue-639-locals-2d-array-speed-live.mjs',
                                     'issue-644-find-display-live.mjs',
                                     'issue-649-broken-continuation-live.mjs',
                                     'issue-650-line-continuation-completion-live.mjs',
                                     'issue-652-select-case-indent-live.mjs',
                                    'issue-667-keyword-prefix-outdent-live.mjs',
                                    'issue-669-typing-keyword-prefix-live.mjs',
                                    'issue-671-wrapped-params-live.mjs',
                                     'analysis-freshness.mjs', 'menu-bar.mjs',
                                     # menu-keys reads the editor's context menu off the page and
                                     # holds every key it shows to one the page actually gets (#90).
                                     'menu-keys.mjs',
                                     # explorer-members reads an unfolded module's rows off the
                                     # tree under each of the header's three orders (#92).
                                     'explorer-members.mjs',
                                     # immediate-completions asks the Immediate entry line for
                                     # the code window's lists, in design and in break mode (#97).
                                     'immediate-completions.mjs',
                                     # code-bar picks in the Object and Procedure lists above the
                                     # editor and reads the handlers they write back (#101).
                                     'code-bar.mjs',
                                     # editor-keys presses Enter, Up and Down as real keys in the
                                     # code editor and the Immediate entry line (#103).
                                     'editor-keys.mjs',
                                     # vim turns Vim mode on and presses its keys as keys: modes,
                                     # an edit and its undo reaching the project, the repeat, the
                                     # Ctrl keys, the : and / lines, :w and :q, and off (#173).
                                     'vim.mjs',
                                     # text-mirror holds the page, the shadow, the engine's mirror and
                                     # the workbook to one text through the paths that split them (#105).
                                     'text-mirror.mjs',
                                     # unsaved-dot holds a code tab's dot to the saved text around
                                     # a save: the first edit after one, that edit taken back, and
                                     # the save that clears it.
                                     'unsaved-dot.mjs',
                                     # commit-rewrite holds the page to the VBE's rewrite of a line
                                     # once it is left: spacing, a closed string, 1# for 1.0.
                                     'commit-rewrite.mjs',
                                     # closer-typeover types a closer over the one Smart Enter wrote
                                     # and holds the code to one, or to both where it needs both.
                                     'closer-typeover.mjs',
                                     # theme drives the Theme setting through every choice under
                                     # both Windows modes, and reads the light surface for AA
                                     # contrast (#114), and a name typed into the Rename
                                     # box in both themes (#128).
                                     'theme.mjs',
                                     # update drives the self-updater end to end against a feed
                                     # of its own on a loopback port: the check, the dialog, a
                                     # download verified by length and SHA-256, the installer
                                     # started, and every refusal. Installs nothing.
                                     'update.mjs',
                                     'write-fidelity.mjs',
                                     'module-sync.mjs xlide', 'module-sync.mjs builtIn',
                                     'debugger-features.mjs', 'step-into-features.mjs',
                                     # locals-hidden-rows expands the objects whose members the
                                     # Locals window's accessibility tree loses the rows after,
                                     # and holds every row and depth to what the window paints.
                                     'locals-hidden-rows.mjs',
                                     'properties-pane.mjs', 'window-routes.mjs',
                                     'designer-features.mjs', 'test-runner.mjs',
                                     # lenses reads the lines above procedures - Run test, Debug
                                     # test, a count of uses - as planned and as drawn, presses
                                     # them, and holds a count to the references list. After
                                     # test-runner, which has the tests' support module installed.
                                     'lenses.mjs',
                                     # minimap flips the one switch from the palette, the dialog
                                     # and the route, across split groups and a reload, and
                                     # leaves one group and the switch as it found them.
                                     'minimap.mjs',
                                     'pane-scope.mjs',
                                     'inline-comments-live.mjs', 'analysis-rules-live.mjs',
                                     # references brings its own module and needs nothing of the
                                     # fixture. Its one question the engine's own suite cannot
                                     # ask is whether the reference goes ON: adding one is a COM
                                     # call into the VBE's References collection rather than a
                                     # text edit, and because no module's text changes when it
                                     # lands, every cheap gate between the click and the squiggle
                                     # sees identical inputs. It takes the reference off again.
                                     'references.mjs',
                                     # extract-method adds a carrier module too, and it is here
                                     # rather than beside rename-features because it needs
                                     # nothing of any fixture: it writes the code it extracts
                                     # from. Its one question the engine's own suite cannot ask
                                     # is whether the HOST's module ends up holding the result -
                                     # the page can show a perfect extraction over a module the
                                     # VBE still compiles the old text of, and that failure looks
                                     # identical from the page's side.
                                     'extract-method.mjs',
                                     # implement-interface builds its own interface and class, so
                                     # like the one above it needs nothing of any fixture. Its one
                                     # question the engine cannot ask is whether the class the VBE
                                     # compiles ends up holding the stubs.
                                     'implement-interface.mjs',
                                     # fallback-activation builds a pair and a class of its own,
                                     # like the one above, and asks what the page shows after the
                                     # host has closed two tabs and added a class - with the page
                                     # held back, so its answers to the closing lists arrive late.
                                     # Obeyed, they took the surface back to the module before;
                                     # the leak sweep met it by chance (2026-09-22).
                                     'fallback-activation.mjs',
                                     # encapsulate-field brings a SECOND module that uses the
                                     # field, which is the one thing neither its engine suite nor
                                     # a single-module check can ask: the property keeps the
                                     # variable's name, so the module full of call sites must
                                     # still compile without a line of it being rewritten.
                                     'encapsulate-field.mjs',
                                     # extract-variable asks the one thing its engine suite
                                     # cannot: whether the analyzer's type and its Set survive
                                     # into a real project, where the symbols are the
                                     # workbook's rather than a synthetic pair of modules'.
                                     'extract-variable.mjs',
                                     # The quick fixes' dry run, where only the live product can
                                     # ask it: does a fix the engine withheld stay withheld
                                     # through the host and the page, in the lightbulb and in
                                     # the Problems pane's right-click (#187).
                                     'fix-dry-run.mjs',
                                     # A project that references another VBA project: is the
                                     # VBE's reference read as one, and do the findings follow
                                     # the library's code when only the library changes (#207).
                                     'referenced-projects.mjs',
                                     # The Add-In Manager's Loaded box, cleared and ticked
                                     # again in one Excel: the editor has to come back (#209).
                                     'addin-reconnect.mjs',
                                     # the code zoom: a real Ctrl+wheel and the three keys,
                                     # read on the bar, the drawn lines and the store (#201).
                                     'editor-zoom.mjs',
                                     # the interface text size: everything outside the code
                                     # scales, the code and a form on the canvas do not (#202).
                                     'ui-text-size.mjs',
                                     # inline-variable is extract-variable's pair, and runs the
                                     # round trip neither can run alone: extract a value back out
                                     # of what was inlined and the module comes back.
                                     'inline-variable.mjs',
                                     # move-to-module is the first refactoring to write MORE THAN
                                     # ONE module, so it brings three of its own: the one losing a
                                     # procedure, the one gaining it, and the one whose qualified
                                     # call has to follow.
                                     'move-to-module.mjs',
                                     # introduce-parameter brings a caller in ANOTHER module,
                                     # which is the half that fails quietly: a signature that grew
                                     # while a caller elsewhere still passes the old argument list
                                     # compiles nowhere and reports somewhere else entirely.
                                     'introduce-parameter.mjs',
                                     'unsaved-project.mjs',
                                     # The api's own switch, read from outside the page: the card
                                     # says whether the door is open, hands out THIS session's
                                     # address, and says what turning it on costs. It presses
                                     # copy and close and never the toggle, which is what makes
                                     # it safe here - turning the door off would sever the
                                     # connection every suite after it drives over, and that half
                                     # is Test-ApiSwitch.ps1's, by hand. Written with care and
                                     # run by nothing until 2026-08-29.
                                     'agent-card.mjs') }
            # write-rollback ALONE, on a launch of its own: the fresh session is the suite's
            # PRECONDITION now, not a courtesy. The refused-body write it provokes meets a clean
            # identifier table - the state it is proven green against in isolation - instead of
            # one eighteen suites have worn, which is where VBE7 recursed to a stack overflow
            # rather than refusing (2026-08-31, #19). One extra launch, about fifteen seconds.
            # The relaunch AFTER it stays what it always was: the restart the suite's own
            # header demands, because the session it leaves cannot add a component.
            @{ Fixture = 'DebugFixture.xlsm'; Suites = @('write-rollback.mjs') }
            # colouring runs here because it declares its own module and needs nothing of the
            # fixture. It pins the one visible feature that had no check at all: a tokenizer
            # rebuilt per project, whose two defects on 2026-08-09 were both found by eye.
            # rename-features runs here for the fixture it was built against, and it is NOT
            # covered by three-copies.mjs beside it, which was the reason given for leaving it
            # out. That suite asks one question - do the workbook, the surface and the analyzer
            # hold the same text - across eight operations, one of which happens to be a rename.
            # A rename that wrongly rewrote Rival's own Recalculate would leave all three copies
            # in perfect agreement and pass. This is the suite that asks whether the rename
            # touched the right things and left the wrong ones alone, which is the whole of what
            # rename has to get right.
            #
            # THE TWIN IS OPEN ON PURPOSE. This whole group runs with TwinFixture beside the
            # rename fixture, because two workbooks holding same-named modules is the state
            # three defect classes have lived in and no gate session ever had - every one of
            # those defects was found by hand. Opening both costs zero extra launches, all six
            # suites were proven green in the double session before the widening (2026-08-12),
            # and rename-boundary.mjs runs last: the one question only two workbooks can ask,
            # whether a rename crosses modules and STOPS at the workbook, byte for byte,
            # through the rename and its undo.
            #
            # sync-scope joins them for the same reason rename-boundary is here: it asks the one
            # question only two workbooks can ask. Import and export used to name no project, and
            # the host filled the gap with the SHOWN project for the plan's identity and the
            # ACTIVE one for its modules - routinely different with two open, so a plan titled one
            # workbook listed the other's modules and applying it would have written the folder
            # over the wrong code (2026-08-21).
            @{ Fixture = 'RenameFixture.xlsm + TwinFixture.xlsm'
               Suites  = @(
                                     'format-positions.mjs', 'three-copies.mjs', 'colouring.mjs',
                                     'settings-bite.mjs', 'rename-features.mjs', 'sync-scope.mjs',
                                     'search-features.mjs', 'snippets.mjs', 'overflow-tips.mjs',
                                     'rename-boundary.mjs') }
            # TWO FILES OF TESTS, which is the only state the runner's file dimension exists in.
            # The runner reads every open project, XlideAssert lives per file, and both fixtures
            # hold a module called InvoiceTests on purpose - so a result filed by module name
            # alone lands on the wrong file's test, and a gate that read support once for the
            # session refuses the file that has it. None of that is askable with one file open,
            # which is why the pair exists (tools\New-TestTwinFixture.ps1).
            #
            # AND A THIRD FILE WITH NOTHING TO SAY, which costs no extra launch and buys the
            # other half of the file dimension: a project holding neither tests nor XlideAssert.
            # The pane's cache had two writers with two rules about such a file, and all three
            # symptoms - no install offered for the file being worked in, the file vanishing
            # mid-typing, and a full COM walk of the session on every tree publish - were
            # invisible while every open file held tests (2026-08-21).
            #
            # tests-support joins them because it needs files that DISAGREE about XlideAssert, and
            # this is the only session that has them by construction: two test fixtures carrying
            # it and one file that does not. The install chip used to read green over a file that
            # plainly had none - the pane listed a file only while it held tests or was being
            # worked in, nothing republished it when the developer moved, and the session's answer
            # counted only files holding tests, which with none open is vacuously satisfied
            # (2026-08-21).
            #
            # bookmarks-pane drives the toolbar's Bookmarks group and the Bookmarks pane with real
            # pointer and keys (#111). It is here because the pane's file filter is only there with
            # two or more files open, and DebugFixture brings the Helper and Runner it marks.
            @{ Fixture = 'TestFixture.xlsm + TestTwinFixture.xlsm + DebugFixture.xlsm'
               Suites  = @('multi-file.mjs', 'tests-support.mjs', 'bookmarks-pane.mjs') }
            # THE ATTRIBUTE ANNOTATIONS GET A WORKBOOK OF THEIR OWN (tools\New-AttributesFixture.ps1),
            # because the suite re-imports modules and saves the file to prove the saved package
            # carries what was written, and no other fixture may be saved with attributes it did
            # not start with. The suite puts the file back to the shape it was built in.
            @{ Fixture = 'AttributesFixture.xlsm'; Suites = @('attributes.mjs') }
            # THE FOLDER LAYOUT (#23) GETS TWO WORKBOOKS OF ITS OWN (tools\New-FolderFixture.ps1
            # and tools\New-FolderTwinFixture.ps1), because a folder is a name and so is a
            # module, and the pair collides on both by construction: a Helpers in a different
            # folder, a Ledger in no folder, and a Shared folder in each. The suite also holds
            # the status bar's current procedure to the editor's own ProcOfLine on every line
            # of a module built for it. BEFORE the change log's group, which stays last: the
            # leak sweep runs on whatever session is standing after these and was written
            # against that one - on the folder pair its LeakOwner's Post collides with the
            # fixture's Ledger.Post and the project stops compiling under it (2026-09-05).
            @{ Fixture = 'FolderFixture.xlsm + FolderTwinFixture.xlsm'; Suites = @('folders.mjs') }
            # SOURCE CONTROL GETS ITS OWN WORKBOOK (tools\New-ScmFixture.ps1), because its suite
            # commits, checks a branch out over the workbook, SAVES it, and imports into it -
            # every one of which rewrites modules and the file on disk, which no fixture another
            # suite reads could survive. The repository is not in the workbook: the suite
            # initialises one in a temporary folder and deletes it at the end. It NEEDS git.exe,
            # on PATH or in Git for Windows' standard folders, and it fails out loud naming git
            # rather than skipping: a gate that excused a suite when a tool was missing would
            # report green on a machine that cannot run the feature. Before the change log's
            # group, which stays last for the leak sweep.
            @{ Fixture = 'ScmFixture.xlsm'; Suites = @('scm.mjs') }
            # THE CHANGE LOG GETS ITS OWN WORKBOOK (tools\New-ChangeFixture.ps1), because its
            # suite edits modules and then asserts on what the log says was edited. Any fixture
            # another suite reads would be either useless for that or a landmine for the other
            # suite - DebugFixture alone is read by nine. Its Untouched module is edited by
            # nobody, which is how "the log did not over-report" is a real question.
            @{ Fixture = 'ChangeFixture.xlsm'; Suites = @('change-log.mjs', 'powerquery.mjs') }
        )

        foreach ($group in $plan) {
          $inHost = if ($group.ContainsKey('Host')) { $group.Host } else { 'excel' }
          $ran += Invoke-SuiteGroup $group.Fixture $group.Suites $inHost
        }

        $ran -join '; '
    }

    # NO LEAKS, AS A RELEASE-BLOCKING PROPERTY rather than a quality aspiration (the developer,
    # 2026-08-07). A leaked COM wrapper in this product does not waste memory, it kills the host:
    # the editor's objects are apartment-threaded, and one released by the finalizer thread is an
    # access violation the runtime cannot throw, so it FailFasts Excel. One missing Dispose leaked
    # 441 wrappers per project() call and killed Excel four times in a day, reported as three
    # different faults against three different libraries with nothing connecting them.
    #
    # Every read route, many rounds, live count before and after. See lessons.md entry 36.
    Step 'no leaks' {
        # Whatever the suites left open is fine: the sweep brings its own state and puts it back.
        $excel = Find-DoorExcel
        if (-not $excel) { $excel = Use-Fixture 'DebugFixture.xlsm' }

        $answer = Invoke-Aimed $excel.Id { node (Join-Path $repoRoot 'tools\harness\com-leak.mjs') 2>&1 }
        $answer | Out-Host

        $verdict = $answer | Select-String '(\d+) passed, (\d+) failed' | Select-Object -Last 1
        if (-not $verdict) { throw 'the leak sweep reported no verdict' }
        if ("$verdict" -notmatch ', 0 failed') {
            $leaking = @($answer | Select-String '^FAIL' | ForEach-Object { $_.Line.Trim() })
            throw ('wrappers are being leaked: ' + ($leaking -join '; '))
        }

        "$verdict".Trim()
    }

    # THE LAST STEP OF THE LIVE HALF, by construction: what this guards is Excel DYING when
    # the developer closes the editor window (lesson 27, shipped once), so a regression takes
    # the session with it and nothing may SHARE a session behind it. Three SC_CLOSE and reopen
    # cycles; ~10 seconds on the session the sweep above leaves open. The -Deep phase after
    # this is safe because every deep group relaunches fresh.
    Step 'closing the editor leaves Excel standing' {
        $excel = Find-DoorExcel
        if (-not $excel) { throw 'no Excel to close the editor of; the live half should have left one open' }

        $answer = Invoke-Aimed $excel.Id {
            powershell -NoProfile -ExecutionPolicy Bypass `
                -File (Join-Path $repoRoot 'tools\harness\Test-CloseVbe.ps1') 2>&1
        }
        $answer | Out-Host
        $verdict = $answer | Select-String 'RESULT: (PASS|FAIL)' | Select-Object -Last 1
        if ("$verdict" -notmatch 'PASS') { throw 'Test-CloseVbe.ps1 did not pass' }
        'three close and reopen cycles, Excel standing'
    }

    # BEHIND IT, and for a reason of the same kind: this one saves the session's workbook under
    # a new name in the temp folder, so the session holds a different file afterwards and
    # nothing may share it. The editor is closed, the file saved as, and the editor must stay
    # closed (#190); ~20 seconds.
    Step 'a Save As leaves a closed editor closed' {
        $excel = Find-DoorExcel
        if (-not $excel) { throw 'no Excel to save a workbook in; the step before should have left one open' }

        $answer = Invoke-Aimed $excel.Id {
            powershell -NoProfile -ExecutionPolicy Bypass `
                -File (Join-Path $repoRoot 'tools\harness\Test-SaveAsKeepsEditorClosed.ps1') 2>&1
        }
        $answer | Out-Host
        $verdict = $answer | Select-String 'RESULT: (PASS|FAIL)' | Select-Object -Last 1
        if ("$verdict" -notmatch 'PASS') { throw 'Test-SaveAsKeepsEditorClosed.ps1 did not pass' }
        'the editor stayed closed, and opened again when asked'
    }
}

if ($Deep) {
    <#
        THE PRE-RELEASE TIER. Everything here earns depth rather than speed, which is why it is
        not in -Live: a third fixture launch for the completion questions, half a minute of
        deliberate settle sleeps in the non-ASCII round trip, and a randomized walk whose whole
        value is the action orders nobody scripts. Run it before a release; a commit does not
        owe it (triaged 2026-08-12, one agent per suite, cost grounded line by line).

        Two triaged suites are NOT here although they are unique cover - Test-GhostLocalsPanel's
        setLocals push and Test-WatchPanel's populated Watch panel - because both reach through
        the VBA project object model, and this machine runs with that trust OFF, as does
        everything api-driven by design. Their path into a tier is a route that can populate a
        watch. Until then they are hand-run documentation of what the api cannot yet do. The
        third, Test-ObjectBrowser's window-lifecycle trio and its icon, took that path: the
        frame routes carry the trio in window-routes.mjs and state.paletteIcon carries the
        icon in objbrowser-live-probe.mjs, both in -Live, and its live leg is retired
        (2026-09-10).
    #>
    Step 'deep: completion menus, signature help, and the shutdown revival' {
        # The dot menu is the feature a developer touches most, and nothing in -Live asks it
        # anything: its receivers (a project class, a UDT, an enum, the host's type libraries)
        # exist only in LanguageFixture. Tolerates the two upstream analyzer defects filed as
        # xlide_vscode#11, and announces the day they start passing.
        #
        # session-lifecycle runs LAST and alone in its session for a reason of its own: it
        # drives a cancelled shutdown - OnBeginShutdown without a process exit - and proves the
        # watchdog revives the session, which is the 2026-08-02 field failure (the add-in came
        # back dead inside a living Excel) and had no test because reaching it meant closing
        # Excel by hand and pressing Cancel. It costs ~30s: a teardown, two 1500ms watchdog
        # ticks, and the revived session reseeding. That is depth, not speed, so it earns the
        # -Deep tier rather than the per-commit gate. It leaves a healthy session behind, but
        # a fresh one on a new port, so nothing may share its session after it - last is right.
        (Invoke-SuiteGroup 'LanguageFixture.xlsm' @('language-features.mjs', 'session-lifecycle.mjs')) -join '; '
    }

    Step 'deep: the reconstruction path, both sides of the old 64k' {
        # Every keystroke's shadow rebuild, held at a small size and a large one - and the
        # pin that the whole-text copy stays dropped: it hid this path below 64,000
        # characters for the product's whole life, which is why nothing had tested it
        # (the audit's C14). Its own session: the suite seeds two ~60KB modules and churns
        # them.
        (Invoke-SuiteGroup 'DebugFixture.xlsm' @('reconstruct-branch.mjs')) -join '; '
    }

    Step 'deep: a workbook Excel will not run' {
        # THE STATE ISSUE #9 IS MADE OF. Excel puts itself into design mode for a workbook whose
        # macros are disabled and will not come out: every Reset control greys, the Design Mode
        # toggle stays pressed however often it is pressed, and nothing the product offers clears
        # it - the way out is closing the workbook and opening it again with macros enabled.
        #
        # Its own Excel, built and torn down by the script, because it has to open a workbook a
        # particular way and no shared session can be in that state. It builds its probe through
        # the VBA project object model, so it SKIPS out loud when that trust is off rather than
        # failing - nothing this product ships requires the switch.
        $answer = powershell -NoProfile -ExecutionPolicy Bypass `
            -File (Join-Path $repoRoot 'tools\harness\Test-MacrosDisabled.ps1') 2>&1
        $answer | Where-Object { $_ -match 'FAIL|SKIPPED|passed' } | ForEach-Object { Write-Host "  $_" }
        if ($answer -match 'SKIPPED') { return 'skipped: VBA project object model trust is off' }
        if (($answer | Select-String '^PASS' | Select-Object -Last 1) -eq $null) {
            # The tail of what it said, because a probe that dies before its first check prints
            # no line the filter above keeps, and "did not pass" then hides the cause entirely
            # (2026-09-05: nothing to read but the verdict).
            $answer | Select-Object -Last 20 | ForEach-Object { Write-Host "  | $_" }
            throw 'Test-MacrosDisabled.ps1 did not pass'
        }
        'design mode Excel will not leave, and the product names why'
    }

    Step 'deep: non-ASCII round trip, then the randomized walk' {
        # language-live-probe writes 14 scripts through COM, the door, the page and the outline
        # (23s of settles by construction); surface-walk runs last because it churns the whole
        # workspace and ends with resetLayout - the two-workbook session it needs is the same
        # one, opened once. The walk fails on vacuity now: a run that never held both
        # workbooks' colliding tabs is a run that proved nothing.
        (Invoke-SuiteGroup 'RenameFixture.xlsm + TwinFixture.xlsm' @(
            'language-live-probe.mjs', 'surface-walk.mjs --steps 80')) -join '; '
    }
}

if ($Live) {
    Step 'shared user preferences across Office restarts' {
        foreach ($owned in $script:preferenceHosts) {
            $process = Get-Process -Id $owned.Id -ErrorAction SilentlyContinue
            if ($process -and $process.StartTime -eq $owned.Started) {
                Stop-Process -Id $owned.Id -Force -ErrorAction SilentlyContinue
            }
        }
        New-TestPreferenceRoot
        $answer = powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $repoRoot 'tools\harness\Test-UserPreferences.ps1') 2>&1
        $answer | Out-Host
        if ($LASTEXITCODE -ne 0 -or "$answer" -notmatch 'RESULT: PASS') { throw 'Cross-host preferences did not restore' }
        'pane state, code groups, splitters, settings, and native window geometry across Excel, Word, Access and PowerPoint'
    }
    Step 'editor-adjacent tool pane split' {
        $answer = powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $repoRoot 'tools\harness\Test-EditorPaneSplit.ps1') 2>&1
        $answer | Out-Host
        if ($LASTEXITCODE -ne 0 -or "$answer" -notmatch 'RESULT: PASS') { throw 'Editor-adjacent pane split did not pass' }
        'real pointer drop, separate Immediate and Problems rows, independent resize, and fresh-process restoration'
    }
    Step 'restore pane defaults confirmation' {
        $answer = powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $repoRoot 'tools\harness\Test-EditorPaneSplit.ps1') -RestoreDefaults 2>&1
        $answer | Out-Host
        if ($LASTEXITCODE -ne 0 -or "$answer" -notmatch 'RESULT: PASS') { throw 'Pane defaults confirmation did not pass' }
        'confirmation gate, safe cancellation, default layout restoration, and fresh-process persistence'
    }
}
} finally {
    # The live gate leaves no host able to rewrite its isolated state after the environment
    # is restored, and never carries a harness's layout into the developer's next session.
    foreach ($owned in $script:preferenceHosts) {
        $process = Get-Process -Id $owned.Id -ErrorAction SilentlyContinue
        if ($process -and $process.StartTime -eq $owned.Started) {
            Stop-Process -Id $owned.Id -Force -ErrorAction SilentlyContinue
        }
    }
    if ($null -eq $priorPreferenceRoot) { Remove-Item Env:XLIDE_TEST_PREFERENCES_ROOT -ErrorAction SilentlyContinue }
    else { $env:XLIDE_TEST_PREFERENCES_ROOT = $priorPreferenceRoot }
}

Write-Host ''
Write-Host '---------------------------------------------------------------' -ForegroundColor DarkGray
foreach ($entry in $results.GetEnumerator()) {
    $mark = if ($entry.Value.Ok) { 'PASS' } else { 'FAIL' }
    $colour = if ($entry.Value.Ok) { 'Green' } else { 'Red' }
    Write-Host ("  {0,-32} {1,-5} {2,6:N1}s  {3}" -f
        $entry.Key, $mark, $entry.Value.Seconds, $entry.Value.Detail) -ForegroundColor $colour
}

$failed = @($results.Values | Where-Object { -not $_.Ok })
Write-Host ''
if ($failed.Count -eq 0) {
    Write-Host "RESULT: PASS - $($results.Count) steps" -ForegroundColor Green
    exit 0
}

Write-Host "RESULT: FAIL - $($failed.Count) of $($results.Count) steps" -ForegroundColor Red
exit 1
