# Notes for agents

## Modal presentation

Every modal must keep its title, explanation, fields, and action buttons comfortably inset
from the card border. Use the shared modal scaffold and consistent spacing; plain confirmation
cards receive 16px padding through `.modal-card[role="alertdialog"]`. Do not assume that a
new dialog ID inherits another dialog's padding. Check computed spacing and the actual live
appearance, including narrow windows and light/dark themes when relevant.

Modals with tabs, live filters, zoom controls, or dynamic option fields must keep their frame,
filter inputs, tab strips, and footer buttons completely stationary (`0px` movement) while the
user interacts with them:

- **Fixed clamped shells (or top-anchored palettes):** Give tabbed, filterable, or multi-view
  centered modals fixed clamped `width` and `height` with `@include xl-fixed-modal-shell-rules()`
  instead of auto-sizing to content or toggling modal widths per tab. For palette-style search
  pickers whose list should shrink cleanly underneath a stationary input (such as Quick Open),
  top-anchor the backdrop (`align-items: flex-start; padding-block-start: ...`) rather than
  vertically centering.
- **Scroll only the body with a reserved gutter:** Keep header, filter/tab controls, and footer
  bars `flex: 0 0 auto`, scroll the inner list/body with `@include xl-scroll-list-rules()` and
  `scrollbar-gutter: stable` so scrollbars appearing or disappearing never shift content widths,
  and give direct form rows inside a scrolling flex-column body `flex: 0 0 auto` so they do not
  compress on short viewports.
- **Constant tab font weight:** Do not raise `font-weight` on active tabs or toggles (for
  example from `400`/`500` to `600`); the wider active glyph run shifts sibling buttons under
  the pointer. Distinguish active tabs with color, border/underline, or background instead.
- **Sticky header interaction on fixed-shell cards:** Base `.modal-head` in `modals.sf.css` sets
  `position: sticky; top: 0` for cards that scroll themselves. When a padded card uses
  `@include xl-fixed-modal-shell-rules()` (`overflow: hidden`) with a negative-margin header,
  set `position: static` on that card's `.modal-head` so sticky positioning does not push the
  header down over the top of the body.
- **Regression and visual verification:** Assert `0px` card, tab, filter, and footer movement
  across Dark/Light themes, RTL (`dir="rtl"`), and narrow viewports (`480x720`) in
  `tools\harness\starfall-ui-audit.mjs`, and inspect live screenshots to catch spacing or
  header-offset issues that geometry deltas alone can miss.

## Text that runs out of room

A row, a label, a tab or a button keeps to one line and ends in an ellipsis when it runs out
of room. It does not wrap. Give it `white-space: nowrap; overflow: hidden; text-overflow:
ellipsis`, and make sure the flex or grid item holding it can shrink (`min-width: 0`). The
whole text is then one hover away without any further work: `ui/editor/src/overflowtips.ts`
answers every hover on the page, and gives whatever is actually cut a `title` with its full
text. A `title` you set yourself is left alone, so set one only when it says more than the
text does.

Text wraps only where cutting it defeats it: an explanation (an empty pane's sentence about
itself, a refusal, a dialog's description), a log or transcript, and code. Say so in a comment
beside the rule. Check a new surface narrow, not only at the width you built it:
`node tools\harness\overflow-tips.mjs` shows how to squeeze the page and read the line boxes.

<!-- repo-standards:begin. Copied from WilliamSmithEdward/repo-standards, templates/agents/AGENTS-block.md. Change it there; the weekly rescan fails a copy that differs. -->
## Releases, CI and security

These rules are the same in every WilliamSmithEdward repository.

- **How a release happens here:** pushing a `vX.Y.Z` tag runs Publish, which builds the release files in CI and creates the GitHub release with them, their signed provenance and the security reports. Any other step, such as a marketplace upload, is described elsewhere in this file.
- **Starting a workflow by hand never releases anything.** Publish and every
  release report are dry runs when started with `gh workflow run` or the Run
  workflow button. They build, scan and assemble the release files exactly
  as a release would, and upload them as the `release-preview` artifact
  instead. Run one after changing anything on the release path:
  `gh workflow run <file> --ref main`, then
  `gh run download <run-id> -n release-preview`.
- **Do not create, publish, edit or delete a release or a `v*` tag** unless
  the owner asks for it. A `v*` tag cannot be moved or deleted once pushed.
- **Every change to `main` goes through a pull request** that passes CI
  passed, Security passed and Malware scan passed. No one can push to `main`
  directly or skip the checks, admins included. Push a branch, open a pull
  request, and let it merge itself: `gh pr merge --auto --squash <number>`.
- **Pins.** Actions by full commit SHA with the version as a comment. Images
  by digest, in `.github/security/<tool>/Dockerfile`. Python tools from the
  hash-locked `.github/requirements/<purpose>.txt`, compiled from the `.in`
  beside it with
  `uv pip compile <purpose>.in --universal --generate-hashes --python-version 3.12 -o <purpose>.txt`.
  Runners are named releases, never `-latest`.
- **Updates merge themselves.** Dependabot and the Update YARA rules workflow
  open pull requests that merge once the three checks pass, except a
  third-party major version, which waits for the owner. Leave them alone
  unless asked.
- **A scanner finding is fixed or accepted with a written reason** in the
  repository's accepted list. Never silence a scanner without one.
<!-- repo-standards:end -->

## Verifying issue reports and live testing rigor

When troubleshooting a bug or implementing a feature that touches Excel, the VBE, settings,
formatting, or workbench UI, treat unit tests as a baseline and verify against the built
add-in in a real host whenever the host is available:

- **Reproduce and verify observable outcomes:** For issue reports, reproduce the
  contributor's concrete case before the fix when possible, then test the same case against
  the built add-in in a real host. Check the observable result (for example, the actual
  completion menu, Problems finding, VBA compilation/execution via Immediate, rendered UI,
  or persisted settings), not only an engine response or a successful build.
- **Full editor surface and host parity:** For changes touching code edits, formatting,
  auto-style, quick fixes, save flows, or tab lifecycle, verify parity across the native VBE
  `CodeModule`, the Monaco surface, the analyzer engine (`api.engineSource`), direct COM
  reads, and all open background panes (`api.parityAll()`), including Undo/Redo,
  close/reopen round-trips, shifted diagnostic coordinates, and host caret parity.
- **Concurrency and settle torture testing:** For major features, state-sync changes, or
  async pipelines, stress zero-delay UI bursts (stale host-echo / lost-update races),
  overlapping Format-on-Save + tab switches, mid-debounce typing + formatting, multi-tab
  switching, settings/locale storms, external VBE writes vs surface edits, large-module
  perf + Undo/Redo, and host write-back quiet-settle checks (`quietWrites === 0`, no
  commit-rewrite ping-pong loops).
- **Visual and localization checks:** For UI changes, inspect live rendered screenshots in
  headless Edge across Dark/Light themes, narrow viewports, and LTR/RTL locales alongside
  `starfall-ui-audit.mjs` and `localization-page-probe.mjs`.
- **Keep standing gate tests free of SendKeys and foreground-focus dependencies:** Prefer
  door/API routes, DOM interactions, and unit tests first; raw Win32 keystrokes or SendKeys may
  be used for ad-hoc live troubleshooting if necessary, and must never be enabled in standing
  gate suites (`tools\verify.ps1`, keeping any raw keystroke/focus edge-case probes behind an
  opt-in flag such as `--win32-keys`, disabled by default).
- **Isolation, cleanup, and regression tests:** Use a disposable workbook or module (via the
  invariant `node tools\harness\run-live.mjs` runner reading `artifacts\live-suites.txt` so live
  runs stay auto-approvable without conversation-specific paths), isolate preferences via
  `XLIDE_TEST_PREFERENCES_ROOT` when verifying default-baseline behavior so machine-local
  settings do not skew results, clean up all harness-owned state, and stop only newly spawned
  harness Excel PIDs (never kill user-opened Excel instances). Pair every live-caught bug with a
  permanent automated regression test and record both the live results and any verification
  limits in the outcome. Keep scope proportional to the change (focused live repro + parity
  check for targeted fixes; full surface, parity, and concurrency torture suites for major
  features); the full live release gate (`tools\verify.ps1 -Deep`) belongs to releases.

## Releasing

1. Set `<Version>` in `Directory.Build.props`, write the release notes in
   `docs/releases/vX.Y.Z.md`, and set `.github/analyzer.json` to the
   xlide_vscode release the engine ships with: `ref` its tag, `commit` the
   commit that tag names
   (`gh api repos/WilliamSmithEdward/xlide_vscode/git/ref/tags/<tag>`).
2. Run the live gate on that commit, pinned the same way:
   `$env:XLIDE_ANALYZER_ROOT = (tools\Pin-Analyzer.ps1 -Ref <commit>)`, then
   `tools\verify.ps1 -Deep`. CI cannot run it: it drives a real Excel.
3. Merge to `main`. Optionally dry-run Publish:
   `gh workflow run publish.yml --ref main`, then
   `gh run download <run-id> -n release-preview`.
4. The owner pushes the `vX.Y.Z` tag on that commit. Publish builds the
   installer from it on a Windows runner, runs Security and Malware scan,
   and only when both pass signs the installer and creates the release.

## Styling Rules (StarfallCSS)

- Author new or updated workbench UI styles in `ui/editor/src/starfall/*.sf.css` via `data-sf` templates, Twig-style `extends` / `@block` (`@parent;`), `@macro` / `@include`, donut-scoped `@slot`s (`data-sf="@slotName"`), `@variant`, `@state`, `@rtl`, semantic `$z.*` layering tokens, and `| alpha(...)` pipes. Project compiler and strict lint rules are centralized in `ui/editor/starfall.config.json`.
- Keep all StarfallCSS theme colors and `$z.*` layers bridged through `ui/editor/src/starfall/tokens.sf.css` (`@theme bridge`, single source without a mirrored `@theme dark` block) to XLIDE's live `--vscode-*` / `--xl-*` variables so Dark, Light, all 75 palettes, High Contrast, and Custom Themes stay synchronized.
- Keep Monaco-specific overrides (`.monaco-editor`, `.shadow-root-host`, `.action-widget`, glyph margin decorations, indent guides) isolated in `ui/editor/src/monaco-bridge.css`.
- Never place `.codicon` directly on a `data-sf` `<button>` (unlayered Monaco `.codicon` rules beat `@layer sf.*`); render `<span class="codicon codicon-..." aria-hidden="true"></span>` inside the button instead.
- Before authoring `.sf.css` or `data-sf` changes, inspect existing templates with `npx starfall schema --json` in `ui/editor`. After editing, refresh generated types (`npm run types:sf`) and formatting (`npm run format:sf`) if templates or tokens changed, then run `npm test` in `ui/editor` (which runs `starfall check --strict --json`, `starfall format --check`, `starfall types --check`, `starfall audit --budget`, `starfall audit --z-index`, `starfall contrast --theme`, `styles.mjs`, `palettes.mjs`, `starfall-metrics.mjs`, and `dry-ui-guard.mjs`), `npm run verify:sf`, and `node tools\harness\starfall-ui-audit.mjs`.
- **Always run the DRY UI & Control Guardrail after any UI change:** Run `node test/dry-ui-guard.mjs` in `ui/editor` (also enforced in CI `page-lint` and `page-tests`) after any change touching styles, templates, controls, modals, panels, or graph views. It immediately flags unregistered `.sf.css` files, new bespoke CSS class prefixes, unstyled or hand-rolled ad-hoc DOM controls, broad safelist wildcards, and cross-view style drift. Reuse existing StarfallCSS `@template` and `@macro` primitives (`primitives.sf.css`, `modals.sf.css`) instead of adding bespoke control CSS or loosening ratchets.

