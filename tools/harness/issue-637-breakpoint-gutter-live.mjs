/*
 * Issue #637: "IDE not updated on breakpoint activation" live Excel VBE verification.
 *
 * Reproduces @yarecky1's exact 5-step gutter hover + click workflow inside a real Excel VBE
 * session (with real host VBE breakpoint toggling and Breakpoints pane updates), without moving
 * the cursor 1 pixel between clicks, plus C# CanCarry parity, rule glyph rendering, cross-tab
 * breakpoint retention, and rapid stationary multi-click bursts:
 *   1. Hovering a breakable line's glyph margin paints the dimmed preview dot (opacity 0.4).
 *   2. Clicking the dimmed dot immediately replaces it with the bright breakpoint dot (opacity 1),
 *      increments the Breakpoints pane (+1) and VBE host breakpoint set, and activates the
 *      "Breakpoint" tooltip without moving the pointer.
 *   3. Clicking the bright dot again (stationary pointer) removes the VBE breakpoint (-1),
 *      dismisses the tooltip, and immediately restores the dimmed preview dot (never blank).
 *   4. Clicking a third time (stationary pointer) immediately restores the bright dot (+1).
 *   5. Pressing F9 (host toggleBreakpoint) while hovering the margin also transitions bright <-> dim
 *      in place.
 *   6. Hovering/clicking non-breakable lines (comment, #Const directive, standalone Else, standalone
 *      label, and physical _ continuation line) displays the refused cross + explanatory tooltip
 *      and adds 0 breakpoints in the VBE.
 *   7. Configuring a conditional/logpoint rule updates the live WebView2 gutter glyph and tooltip,
 *      switching tabs to another module and back preserves the breakpoint in both the Breakpoints
 *      pane and gutter, and a rapid 4-click stationary burst settles deterministically in parity.
 *
 * Run via:
 *   node tools\harness\run-live.mjs issue-637-breakpoint-gutter-live.mjs
 */

import { open, reporter, scratchModule, wait, waitFor } from "./xlide-api.mjs";

const api = await open();
const projects = (await api.ui()).explorer?.projects ?? [];
const debugProject = projects.find((one) =>
  one.modules?.some((m) => m.name === "Helper"),
);
const project = debugProject ?? (await api.project());
const { check, done } = reporter();
const projectId = project.projectId ?? project.name;

const modName = `BpGutterProbe${process.pid % 100000}`;
const scratch = scratchModule(api, projectId, modName);

const PROBE_SOURCE = [
  "Option Explicit",
  "#Const BP_PROBE_FLAG = 1",
  "' Non-breakable comment row",
  "Public Sub BpGutterDemo()",
  "    Dim total As Long",
  "    total = 42",
  "    If total > 0 Then",
  "        total = total + _",
  "            10",
  "    Else",
  "        total = 0",
  "    End If",
  "CleanExit:",
  "    Debug.Print total",
  "End Sub",
  "",
  "Public Sub BpRuntimeRuleDemo()",
  "    Dim stepIdx As Long",
  "    Dim acc As Long",
  "    For stepIdx = 1 To 3",
  "        acc = stepIdx * 10",
  "    Next stepIdx",
  "End Sub",
  "",
].join("\r\n");

// Line 2: "#Const BP_PROBE_FLAG = 1" (refused)
// Line 3: "' Non-breakable comment row" (refused)
// Line 6: "    total = 42" (breakable)
// Line 9: "            10" (physical continuation, refused)
// Line 10: "    Else" (standalone Else, refused)
// Line 13: "CleanExit:" (standalone label, refused)
const EXEC_LINE = 6;

const hostBreakpointsInMod = async () =>
  ((await api.breakpoints())?.breakpoints ?? []).find(
    (r) => (r.module ?? "").toLowerCase() === modName.toLowerCase(),
  )?.lines ?? [];

async function readLineGutterState(needleText, exactTrim = false) {
  return api.ask(`(() => {
    const ed = document.querySelector(".editor-group.active .monaco-editor") ?? document.querySelector(".editor-group .monaco-editor");
    const lines = [...(ed?.querySelectorAll(".view-lines .view-line") ?? [])];
    const lineEl = lines.find((el) => {
      const normalized = (el.textContent ?? "").replace(/\\u00a0/g, " ");
      return ${exactTrim} ? normalized.trim() === ${JSON.stringify(needleText)} : normalized.includes(${JSON.stringify(needleText)});
    });
    const margin = ed?.querySelector(".glyph-margin");
    if (!lineEl || !margin) return null;
    const lRect = lineEl.getBoundingClientRect();
    const mRect = margin.getBoundingClientRect();
    const x = Math.round(mRect.left + Math.min(10, mRect.width / 2));
    const y = Math.round(lRect.top + lRect.height / 2);
    const glyphs = [...(ed?.querySelectorAll(".glyph-margin-widgets .cgmr, .margin-view-overlays .cgmr") ?? [])];
    const hit = glyphs.find((el) => {
      const r = el.getBoundingClientRect();
      return r.height > 0 && y >= r.top - 2 && y <= r.bottom + 2;
    });
    const badge = document.querySelector('.panel-tab[data-panel="breakpoints"] .tab-badge')?.textContent?.trim() ?? "0";
    const hovers = [...(ed?.querySelectorAll(".monaco-hover:not(.hidden)") ?? [])];
    const hoverText = hovers.map((el) => el.textContent?.trim() ?? "").filter(Boolean).join(" | ");
    if (!hit) {
      return { x, y, present: false, hasHover: false, hasBright: false, hasDisabled: false, hasConditional: false, hasLogpoint: false, hasRefused: false, afterOpacity: null, badge: Number(badge) || 0, hoverText };
    }
    return {
      x,
      y,
      present: true,
      classes: hit.className,
      hasHover: hit.classList.contains("xlide-breakpoint-hover"),
      hasBright: hit.classList.contains("xlide-breakpoint-glyph"),
      hasDisabled: hit.classList.contains("xlide-breakpoint-disabled"),
      hasConditional: hit.classList.contains("xlide-breakpoint-conditional"),
      hasLogpoint: hit.classList.contains("xlide-breakpoint-logpoint"),
      hasRefused: hit.classList.contains("xlide-breakpoint-refused"),
      afterOpacity: getComputedStyle(hit, "::after").opacity,
      badge: Number(badge) || 0,
      hoverText,
    };
  })()`);
}

async function dispatchGutterMouseMove(x, y) {
  return api.ask(`(() => {
    const target = document.elementFromPoint(${x}, ${y}) ?? document.querySelector(".editor-group .monaco-editor .glyph-margin");
    if (!target) return false;
    const opts = { bubbles: true, cancelable: true, view: window, clientX: ${x}, clientY: ${y}, button: 0, buttons: 0 };
    target.dispatchEvent(new PointerEvent("pointermove", opts));
    target.dispatchEvent(new MouseEvent("mousemove", opts));
    return true;
  })()`);
}

async function dispatchStationaryGutterClick(
  x,
  y,
  shiftKey = false,
  altKey = false,
) {
  return api.ask(`(() => {
    const target = document.elementFromPoint(${x}, ${y}) ?? document.querySelector(".editor-group .monaco-editor .glyph-margin");
    if (!target) return false;
    const down = { bubbles: true, cancelable: true, view: window, clientX: ${x}, clientY: ${y}, button: 0, buttons: 1, shiftKey: ${shiftKey}, altKey: ${altKey} };
    const up = { bubbles: true, cancelable: true, view: window, clientX: ${x}, clientY: ${y}, button: 0, buttons: 0, shiftKey: ${shiftKey}, altKey: ${altKey} };
    target.dispatchEvent(new PointerEvent("pointerdown", down));
    target.dispatchEvent(new MouseEvent("mousedown", down));
    target.dispatchEvent(new PointerEvent("pointerup", up));
    target.dispatchEvent(new MouseEvent("mouseup", up));
    target.dispatchEvent(new MouseEvent("click", up));
    return true;
  })()`);
}

try {
  console.log(
    "issue #637: breakpoint gutter stationary hover + click sync in live Excel\n",
  );
  await api.guard(true, { forget: true });

  await api.component("add", {
    kind: "module",
    name: modName,
    project: projectId,
  });
  await api.writeModule(modName, PROBE_SOURCE, projectId);
  await api.pane("open", { module: modName, project: projectId });
  await waitFor(
    "scratch module rendered in active editor",
    async () => {
      const ui = await api.ui();
      return ui.focus.model?.toLowerCase().endsWith(`/${modName.toLowerCase()}`)
        ? ui
        : null;
    },
    { budgetMs: 10000, pollMs: 150 },
  );
  await api.act("reveal", { line: 1 });
  await wait(250);

  // Clear any pre-existing breakpoints in the workbook and let initial analysis / CodeLens
  // view zones settle so line Y coordinates remain stationary throughout the pointer sequence.
  await api.command("clearAllBreakpoints").catch(() => {});
  await api.problems(modName).catch(() => {});
  await wait(800);

  // Place caret on EXEC_LINE up front so F9 (toggleBreakpoint) acts on EXEC_LINE without scrolling.
  await api.act("select", { clear: 1, line: EXEC_LINE, column: 5 });
  await wait(150);

  const baseline = await waitFor(
    "executable row visible in viewport at settled Y",
    async () => {
      const first = await readLineGutterState("total = 42");
      if (!first) return null;
      await wait(150);
      const second = await readLineGutterState("total = 42");
      return second && second.y === first.y ? second : null;
    },
    { budgetMs: 6000, pollMs: 100 },
  );
  const baseBadge = baseline.badge;

  // Step 1: Hover executable line margin -> dimmed icon (opacity 0.4).
  await dispatchGutterMouseMove(baseline.x, baseline.y);
  const step1 = await waitFor(
    "Step 1 dimmed hover icon",
    async () => {
      const s = await readLineGutterState("total = 42");
      return s?.hasHover && !s.hasBright ? s : null;
    },
    { budgetMs: 5000, pollMs: 80 },
  );
  check(
    "Step 1: hovering breakable line margin displays dimmed icon (opacity 0.4)",
    step1.afterOpacity === "0.4",
    JSON.stringify(step1),
  );

  // Step 2: Click WITHOUT moving pointer -> bright icon (opacity 1), Breakpoints +1, VBE host records line 6, tooltip activates.
  await dispatchStationaryGutterClick(baseline.x, baseline.y);
  const step2 = await waitFor(
    "Step 2 bright breakpoint icon and Breakpoints +1",
    async () => {
      const s = await readLineGutterState("total = 42");
      return s?.hasBright && !s.hasHover && s.badge === baseBadge + 1
        ? s
        : null;
    },
    { budgetMs: 6000, pollMs: 80 },
  );
  const hostBpsAfterAdd = await hostBreakpointsInMod();
  check(
    "Step 2a: clicking dim icon immediately updates to bright (opacity 1), Breakpoints +1, and syncs VBE breakpoint",
    step2.afterOpacity === "1" && hostBpsAfterAdd.includes(EXEC_LINE),
    JSON.stringify({ step2, hostBpsAfterAdd }),
  );

  const step2Tooltip = await waitFor(
    "Step 2b Breakpoint tooltip under stationary cursor",
    async () => {
      const s = await readLineGutterState("total = 42");
      return s?.hoverText.includes("Breakpoint") ? s : null;
    },
    { budgetMs: 4000, pollMs: 80 },
  );
  check(
    "Step 2b: Breakpoint tooltip activates under stationary pointer without 1px move",
    Boolean(step2Tooltip),
    step2Tooltip?.hoverText,
  );

  // Step 4: Click AGAIN WITHOUT moving pointer -> breakpoint cleared (-1), tooltip dismissed, dim preview icon restored!
  await dispatchStationaryGutterClick(baseline.x, baseline.y);
  const step4 = await waitFor(
    "Step 4 dim preview icon restored and Breakpoints -1",
    async () => {
      const s = await readLineGutterState("total = 42");
      return s?.hasHover &&
        !s.hasBright &&
        s.badge === baseBadge &&
        !s.hoverText.includes("Breakpoint")
        ? s
        : null;
    },
    { budgetMs: 6000, pollMs: 80 },
  );
  const hostBpsAfterRemove = await hostBreakpointsInMod();
  check(
    "Step 4: clicking active breakpoint removes VBE breakpoint (-1), dismisses tooltip, and restores dim preview icon",
    step4.afterOpacity === "0.4" && !hostBpsAfterRemove.includes(EXEC_LINE),
    JSON.stringify({ step4, hostBpsAfterRemove }),
  );

  // Step 5: Click a THIRD time WITHOUT moving pointer -> immediately bright again (+1).
  await dispatchStationaryGutterClick(baseline.x, baseline.y);
  const step5 = await waitFor(
    "Step 5 bright breakpoint icon re-activated (+1)",
    async () => {
      const s = await readLineGutterState("total = 42");
      return s?.hasBright &&
        !s.hasHover &&
        s.afterOpacity === "1" &&
        s.badge === baseBadge + 1
        ? s
        : null;
    },
    { budgetMs: 6000, pollMs: 80 },
  );
  check(
    "Step 5: clicking again under stationary pointer immediately activates bright icon (+1)",
    Boolean(step5),
    JSON.stringify(step5),
  );

  // Keyboard F9 (toggleBreakpoint) while pointer remains hovered over line 6's margin -> transitions bright -> dim!
  await api.command("toggleBreakpoint");
  const afterF9Off = await waitFor(
    "F9 toggle off restores dim hover preview under stationary pointer",
    async () => {
      const s = await readLineGutterState("total = 42");
      return s?.hasHover &&
        !s.hasBright &&
        s.afterOpacity === "0.4" &&
        s.badge === baseBadge
        ? s
        : null;
    },
    { budgetMs: 6000, pollMs: 80 },
  );
  check(
    "F9 toggle off while pointer hovers margin immediately transitions bright -> dim",
    Boolean(afterF9Off),
    JSON.stringify(afterF9Off),
  );

  // Non-breakable rows (comment, #Const directive, standalone Else, standalone label, and _ continuation):
  // hovering displays refused cross + tooltip, clicking keeps cross and adds 0 VBE breakpoints.
  const refusedCases = [
    { label: "comment", needle: "Non-breakable comment row", exact: false },
    {
      label: "#Const directive",
      needle: "#Const BP_PROBE_FLAG = 1",
      exact: true,
    },
    { label: "physical _ continuation", needle: "10", exact: true },
    { label: "standalone Else", needle: "Else", exact: true },
    { label: "standalone label", needle: "CleanExit:", exact: true },
  ];
  const refusedOutcomes = [];
  for (const c of refusedCases) {
    const row = await readLineGutterState(c.needle, c.exact);
    await dispatchGutterMouseMove(row.x, row.y);
    const hovered = await waitFor(
      `refused cross on ${c.label}`,
      async () => {
        const s = await readLineGutterState(c.needle, c.exact);
        return s?.hasRefused ? s : null;
      },
      { budgetMs: 5000, pollMs: 80 },
    );
    await dispatchStationaryGutterClick(row.x, row.y);
    await wait(150);
    const afterClick = await readLineGutterState(c.needle, c.exact);
    refusedOutcomes.push({
      label: c.label,
      refused: Boolean(
        hovered?.hasRefused && afterClick?.hasRefused && !afterClick.hasBright,
      ),
      badge: afterClick?.badge,
    });
  }
  const commentTooltip = await waitFor(
    "explanatory tooltip on refused line",
    async () => {
      const s = await readLineGutterState("CleanExit:", true);
      return s?.hoverText.includes("Breakpoint not allowed on this line")
        ? s
        : null;
    },
    { budgetMs: 4000, pollMs: 80 },
  );
  const hostBpsAfterRefused = await hostBreakpointsInMod();
  check(
    "comment, #Const, _ continuation, standalone Else, and standalone label all show refused cross + tooltip with 0 added VBE breakpoints",
    refusedOutcomes.every((o) => o.refused && o.badge === baseBadge) &&
      Boolean(commentTooltip) &&
      hostBpsAfterRefused.length === 0,
    JSON.stringify({
      refusedOutcomes,
      tooltip: commentTooltip?.hoverText,
      hostBpsAfterRefused,
    }),
  );

  // Shift+Click on EXEC_LINE toggles breakpoint on and opens Condition / Logpoint modal; saving
  // condition renders .xlide-breakpoint-conditional and updates gutter tooltip.
  const execRow = await readLineGutterState("total = 42");
  await dispatchGutterMouseMove(execRow.x, execRow.y);
  await dispatchStationaryGutterClick(execRow.x, execRow.y, true);
  await waitFor(
    "Shift+Click opened #bp-rule-card",
    () => api.ask(`Boolean(document.querySelector("#bp-rule-card"))`),
    { budgetMs: 5000, pollMs: 80 },
  );
  await api.ask(`(() => {
    const cond = document.querySelector("#bp-rule-condition");
    if (cond) cond.value = "total > 10";
    document.querySelector("#bp-rule-save")?.click();
    return true;
  })()`);
  await dispatchGutterMouseMove(execRow.x, execRow.y);
  const conditionalLive = await waitFor(
    "live conditional breakpoint glyph + tooltip",
    async () => {
      const s = await readLineGutterState("total = 42");
      return s?.hasConditional && s.hoverText.includes("if: total > 10")
        ? s
        : null;
    },
    { budgetMs: 5000, pollMs: 80 },
  );
  check(
    "Shift+Click rule modal stages condition onto in-flight VBE breakpoint and renders conditional glyph + tooltip",
    Boolean(conditionalLive) &&
      (await hostBreakpointsInMod()).includes(EXEC_LINE),
    JSON.stringify(conditionalLive),
  );

  // Cross-module tab switch round-trip (modName -> Helper -> modName) preserves breakpoint in
  // Breakpoints pane (badge = baseBadge + 1), conditional rule, and gutter decoration.
  const hasHelper = Boolean(debugProject);
  if (hasHelper) {
    await api.pane("open", { module: "Helper", project: projectId });
    await waitFor(
      "Helper active",
      async () =>
        (await api.ui()).focus.model?.toLowerCase().endsWith("/helper")
          ? true
          : null,
      { budgetMs: 6000, pollMs: 100 },
    );
    const badgeWhileOnHelper = await api.ask(
      `Number(document.querySelector('.panel-tab[data-panel="breakpoints"] .tab-badge')?.textContent?.trim() ?? "0")`,
    );
    await api.pane("open", { module: modName, project: projectId });
    await waitFor(
      "scratch module active again",
      async () =>
        (await api.ui()).focus.model
          ?.toLowerCase()
          .endsWith(`/${modName.toLowerCase()}`)
          ? true
          : null,
      { budgetMs: 6000, pollMs: 100 },
    );
    const afterReturn = await waitFor(
      "conditional breakpoint decoration restored on scratch module",
      async () => {
        const s = await readLineGutterState("total = 42");
        return s?.hasBright && s.hasConditional && s.badge === baseBadge + 1
          ? s
          : null;
      },
      { budgetMs: 5000, pollMs: 80 },
    );
    check(
      "switching to another module and back preserves Breakpoints pane count and conditional gutter glyph",
      badgeWhileOnHelper === baseBadge + 1 && Boolean(afterReturn),
      JSON.stringify({ badgeWhileOnHelper, afterReturn }),
    );
  }

  // Inserting a line above the active conditional breakpoint shifts VBE line 6 -> 7 while
  // preserving the condition rule ("if: total > 10") and .xlide-breakpoint-conditional glyph!
  await api.act("select", { clear: 1, line: 5, column: 1 });
  await api.type("    ' shifted line above breakpoint\n");
  const shiftedHost = await waitFor(
    "VBE breakpoint shifted from line 6 to line 7 after inserting a line above",
    async () => {
      const lines = await hostBreakpointsInMod();
      return lines.includes(EXEC_LINE + 1) ? lines : null;
    },
    { budgetMs: 8000, pollMs: 120 },
  );
  const shiftedRow = await readLineGutterState("total = 42");
  await dispatchGutterMouseMove(shiftedRow.x, shiftedRow.y);
  const shiftedConditional = await waitFor(
    "conditional rule preserved on shifted line 7",
    async () => {
      const s = await readLineGutterState("total = 42");
      return s?.hasBright &&
        s.hasConditional &&
        s.hoverText.includes("if: total > 10")
        ? s
        : null;
    },
    { budgetMs: 5000, pollMs: 80 },
  );
  check(
    "inserting a line above an active conditional breakpoint shifts line 6 -> 7 and preserves its condition rule and glyph",
    Boolean(shiftedHost && shiftedConditional),
    JSON.stringify({ shiftedHost, shiftedConditional }),
  );

  // Rapid 4-click stationary burst on shifted line 7 (currently ON -> OFF -> ON -> OFF -> ON) settles in parity.
  const burstRow = await readLineGutterState("total = 42");
  await dispatchGutterMouseMove(burstRow.x, burstRow.y);
  for (let i = 0; i < 4; i++) {
    await dispatchStationaryGutterClick(burstRow.x, burstRow.y);
    await wait(35);
  }
  const settledBurst = await waitFor(
    "4-click stationary burst settled back to active bright breakpoint",
    async () => {
      const s = await readLineGutterState("total = 42");
      const hostLines = await hostBreakpointsInMod();
      return s?.hasBright &&
        !s.hasHover &&
        s.afterOpacity === "1" &&
        s.badge === baseBadge + 1 &&
        hostLines.includes(EXEC_LINE + 1)
        ? { s, hostLines }
        : null;
    },
    { budgetMs: 6000, pollMs: 100 },
  );
  check(
    "rapid 4-click stationary burst settles with 1:1 parity across gutter opacity, Breakpoints badge, and VBE host",
    Boolean(settledBurst),
    JSON.stringify(settledBurst),
  );

  // Live VBA Break-Mode runtime execution:
  // 1) Conditional breakpoint `stepIdx = 3` on `acc = stepIdx * 10` skips stepIdx = 1, 2 and pauses at stepIdx = 3.
  // 2) IDE brace-template logpoint `step={stepIdx}` logs step=1, step=2, step=3 to Immediate and finishes in Design Mode.
  await api.command("clearAllBreakpoints");
  await waitFor(
    "all breakpoints cleared before runtime rule test",
    async () => ((await hostBreakpointsInMod()).length === 0 ? true : null),
    { budgetMs: 5000, pollMs: 80 },
  );
  await api.act("reveal", { line: 18 });
  await wait(250);
  const loopRow = await waitFor(
    "loop body line visible at settled Y",
    async () => readLineGutterState("acc = stepIdx * 10"),
    { budgetMs: 5000, pollMs: 100 },
  );
  await dispatchGutterMouseMove(loopRow.x, loopRow.y);
  await dispatchStationaryGutterClick(loopRow.x, loopRow.y, true);
  await waitFor(
    "rule modal opened for loop line",
    () => api.ask(`Boolean(document.querySelector("#bp-rule-card"))`),
    { budgetMs: 5000, pollMs: 80 },
  );
  await api.ask(`(() => {
    const cond = document.getElementById("bp-rule-condition");
    if (cond) {
      cond.value = "stepIdx = 3";
      cond.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true }));
    }
    return true;
  })()`);
  await waitFor(
    "loop breakpoint armed in VBE",
    async () => ((await hostBreakpointsInMod()).length === 1 ? true : null),
    { budgetMs: 5000, pollMs: 80 },
  );

  // Place caret inside BpRuntimeRuleDemo and launch Run.
  await api.act("select", { clear: 1, line: 19, column: 5 });
  await wait(100);
  await api.command("run");
  const pausedAtThree = await waitFor(
    "VBA paused in Break Mode at stepIdx = 3",
    async () => {
      const st = await api.state();
      if (st.debugMode !== "break") return null;
      const localsSnap = await api.ask(`(() => {
        const ctx = document.getElementById("locals-context")?.textContent?.trim() ?? "";
        const rows = [...document.querySelectorAll("#locals-table tr, #locals-table [role='row'], #locals .row")]
          .map((el) => (el.textContent ?? "").replace(/\\s+/g, " ").trim())
          .filter(Boolean);
        const allText = document.getElementById("locals")?.textContent?.replace(/\\s+/g, " ").trim() ?? "";
        return { ctx, rows, allText };
      })()`);
      return localsSnap?.rows.some((r) => /stepIdx\s*3\s*Long/.test(r))
        ? localsSnap
        : null;
    },
    { budgetMs: 12000, pollMs: 120 },
  );
  // Resume out of Break Mode back to Design Mode.
  await api.command("run");
  await waitFor(
    "VBA returned to Design Mode after conditional breakpoint continue",
    async () => ((await api.state()).debugMode === "design" ? true : null),
    { budgetMs: 8000, pollMs: 100 },
  );
  check(
    "live VBA runtime conditional breakpoint (stepIdx = 3) skips iterations 1..2 and pauses in Break Mode at stepIdx = 3",
    Boolean(pausedAtThree),
    JSON.stringify(pausedAtThree),
  );

  // Convert the same breakpoint into a `{expr}` brace-template logpoint (`step={stepIdx}`) and run.
  const loopRow2 = await readLineGutterState("acc = stepIdx * 10");
  await dispatchGutterMouseMove(loopRow2.x, loopRow2.y);
  await dispatchStationaryGutterClick(loopRow2.x, loopRow2.y, true);
  await waitFor(
    "rule modal reopened for logpoint test",
    () => api.ask(`Boolean(document.querySelector("#bp-rule-card"))`),
    { budgetMs: 5000, pollMs: 80 },
  );
  await api.ask(`(() => {
    const cond = document.getElementById("bp-rule-condition");
    const log = document.getElementById("bp-rule-log");
    if (cond) cond.value = "";
    if (log) {
      log.value = "step={stepIdx}";
      log.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true }));
    }
    document.getElementById("immediate-clear")?.click();
    return true;
  })()`);
  await wait(150);
  await api.act("select", { clear: 1, line: 19, column: 5 });
  await wait(100);
  await api.command("run");
  const loggedOutput = await waitFor(
    "logpoint printed step=1, step=2, step=3 to Immediate and finished in Design Mode",
    async () => {
      const st = await api.state();
      if (st.debugMode !== "design") return null;
      const immText = await api.ask(
        `document.getElementById("immediate-log")?.textContent ?? ""`,
      );
      return immText.includes("step=1") &&
        immText.includes("step=2") &&
        immText.includes("step=3")
        ? immText
        : null;
    },
    { budgetMs: 15000, pollMs: 150 },
  );
  check(
    "live VBA runtime {expr} logpoint prints step=1..3 to Immediate and completes back to Design Mode without halting",
    Boolean(loggedOutput),
    loggedOutput?.trim(),
  );

  // Live hit-count readout ("hits: 2 / 2") in Break Mode + Alt+Click mute/unmute disarming real VBE:
  // Configure hitCount = 2 (no logpoint) on `acc = stepIdx * 10`, run into Break Mode, and verify
  // both Breakpoints pane and gutter hover report `hits: 2 / 2` while paused!
  const loopRow3 = await readLineGutterState("acc = stepIdx * 10");
  await dispatchGutterMouseMove(loopRow3.x, loopRow3.y);
  await dispatchStationaryGutterClick(loopRow3.x, loopRow3.y, true);
  await waitFor(
    "rule modal reopened for hit-count test",
    () => api.ask(`Boolean(document.querySelector("#bp-rule-card"))`),
    { budgetMs: 5000, pollMs: 80 },
  );
  await api.ask(`(() => {
    const cond = document.getElementById("bp-rule-condition");
    const hit = document.getElementById("bp-rule-hitcount");
    const log = document.getElementById("bp-rule-log");
    if (cond) cond.value = "";
    if (log) log.value = "";
    if (hit) {
      hit.value = "2";
      hit.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true }));
    }
    return true;
  })()`);
  await wait(150);
  await api.act("select", { clear: 1, line: 19, column: 5 });
  await wait(100);
  await api.command("run");
  const hitCountPause = await waitFor(
    "paused in Break Mode at hit 2 with live hits: 2 / 2 pill in Breakpoints pane",
    async () => {
      const st = await api.state();
      if (st.debugMode !== "break") return null;
      const paneText = await api.ask(
        `document.getElementById("breakpoints")?.textContent?.replace(/\\s+/g, " ").trim() ?? ""`,
      );
      return paneText.includes("hits: 2 / 2") ? paneText : null;
    },
    { budgetMs: 12000, pollMs: 120 },
  );
  const hitHoverRow = await readLineGutterState("acc = stepIdx * 10");
  await dispatchGutterMouseMove(hitHoverRow.x, hitHoverRow.y);
  const hitHover = await waitFor(
    "gutter tooltip displays hits: 2 / 2 in Break Mode",
    async () => {
      const s = await readLineGutterState("acc = stepIdx * 10");
      return s?.hoverText.includes("hits: 2 / 2") ? s : null;
    },
    { budgetMs: 4000, pollMs: 80 },
  );
  await api.command("run");
  const hitCountPause3 = await waitFor(
    "continuing into iteration 3 advances live pill to hits: 3 / 2",
    async () => {
      const st = await api.state();
      if (st.debugMode !== "break") return null;
      const paneText = await api.ask(
        `document.getElementById("breakpoints")?.textContent?.replace(/\\s+/g, " ").trim() ?? ""`,
      );
      return paneText.includes("hits: 3 / 2") ? paneText : null;
    },
    { budgetMs: 8000, pollMs: 100 },
  );
  await api.command("run");
  await waitFor(
    "returned to Design Mode after final loop iteration",
    async () => ((await api.state()).debugMode === "design" ? true : null),
    { budgetMs: 8000, pollMs: 100 },
  );
  check(
    "live VBA Break Mode displays real-time 'hits: 2 / 2' -> 'hits: 3 / 2' readout in Breakpoints pane and gutter hover tooltip",
    Boolean(hitCountPause && hitHover && hitCountPause3),
    JSON.stringify({
      hitCountPause,
      hoverText: hitHover?.hoverText,
      hitCountPause3,
    }),
  );

  // Alt+Click on `acc = stepIdx * 10` mutes (disables) the breakpoint:
  // VBE disarms the line (`hostBreakpointsInMod()` becomes []), hollow ring preserves `hit >= 2`,
  // and Run executes straight through without pausing!
  const muteRow = await readLineGutterState("acc = stepIdx * 10");
  await dispatchGutterMouseMove(muteRow.x, muteRow.y);
  await dispatchStationaryGutterClick(muteRow.x, muteRow.y, false, true);
  const mutedLive = await waitFor(
    "Alt+Click disarmed VBE breakpoint while keeping hollow disabled ring + rule",
    async () => {
      const s = await readLineGutterState("acc = stepIdx * 10");
      const hostLines = await hostBreakpointsInMod();
      return s?.hasDisabled &&
        hostLines.length === 0 &&
        s.hoverText.includes("Disabled") &&
        s.hoverText.includes("2")
        ? { s, hostLines }
        : null;
    },
    { budgetMs: 6000, pollMs: 100 },
  );
  await api.act("select", { clear: 1, line: 19, column: 5 });
  await wait(100);
  await api.command("run");
  await wait(500);
  const stayedDesignWhileMuted = (await api.state()).debugMode === "design";

  // Alt+Click again re-enables and re-arms the breakpoint in VBE!
  const unmuteRow = await readLineGutterState("acc = stepIdx * 10");
  await dispatchGutterMouseMove(unmuteRow.x, unmuteRow.y);
  await dispatchStationaryGutterClick(unmuteRow.x, unmuteRow.y, false, true);
  const unmutedLive = await waitFor(
    "Alt+Click re-armed VBE breakpoint with hit-count rule intact",
    async () => {
      const s = await readLineGutterState("acc = stepIdx * 10");
      const hostLines = await hostBreakpointsInMod();
      return s?.hasBright &&
        !s.hasDisabled &&
        s.hasConditional &&
        hostLines.length === 1
        ? { s, hostLines }
        : null;
    },
    { budgetMs: 6000, pollMs: 100 },
  );
  check(
    "Alt+Click mutes breakpoint (disarming VBE so Run completes unimpeded while keeping rule) and Alt+Click re-arms VBE",
    Boolean(mutedLive && stayedDesignWhileMuted && unmutedLive),
    JSON.stringify({ mutedLive, stayedDesignWhileMuted, unmutedLive }),
  );

  // Cross-session persistence round-trip via C# ui.json:
  // Add a second breakpoint on `total = 42` and mute it (so we have 1 disabled + 1 enabled conditional),
  // confirm `"breakpoints"` persisted, disarm VBE + clear WebView localStorage cache + reload WebView2,
  // and verify C# LoadUiState() restores both breakpoints and re-arms the enabled one in VBE!
  await api.act("reveal", { line: 1 });
  await wait(200);
  const totalRowForPersist = await waitFor(
    "total = 42 row visible for persistence setup",
    () => readLineGutterState("total = 42"),
    { budgetMs: 5000, pollMs: 100 },
  );
  await dispatchGutterMouseMove(totalRowForPersist.x, totalRowForPersist.y);
  await dispatchStationaryGutterClick(
    totalRowForPersist.x,
    totalRowForPersist.y,
  );
  await waitFor(
    "total = 42 armed before muting",
    async () => ((await hostBreakpointsInMod()).length === 2 ? true : null),
    { budgetMs: 5000, pollMs: 80 },
  );
  await dispatchStationaryGutterClick(
    totalRowForPersist.x,
    totalRowForPersist.y,
    false,
    true,
  );
  await waitFor(
    "total = 42 muted (1 host breakpoint left)",
    async () => ((await hostBreakpointsInMod()).length === 1 ? true : null),
    { budgetMs: 5000, pollMs: 80 },
  );
  await wait(300);

  const rawSavedBp = await api.ask(
    `localStorage.getItem("xlide.breakpoints.v1") ?? ""`,
  );
  const savedBpJson =
    typeof rawSavedBp === "string" ? rawSavedBp : JSON.stringify(rawSavedBp);
  const expectedArmedLine = (await hostBreakpointsInMod())[0];
  await api.command("clearAllBreakpoints");
  await waitFor(
    "VBE native breakpoints empty before simulated session reload",
    async () => ((await hostBreakpointsInMod()).length === 0 ? true : null),
    { budgetMs: 5000, pollMs: 80 },
  );
  await api.ask(`(() => {
    window.chrome?.webview?.postMessage({
      type: "uiStateChanged",
      key: "breakpoints",
      value: ${JSON.stringify(savedBpJson)},
    });
    localStorage.removeItem("xlide.breakpoints.v1");
    setTimeout(() => window.location.reload(), 60);
    return true;
  })()`);
  await wait(400);

  let lastPersistDiag = null;
  const restoredSession = await waitFor(
    "reloaded session hydrated C# ui.json breakpoints, re-armed enabled conditional line in VBE, and restored muted hollow ring",
    async () => {
      const hostLines = await hostBreakpointsInMod().catch(() => []);
      const snap = await api
        .ask(
          `(() => {
          const paneText = document.getElementById("breakpoints")?.textContent?.replace(/\\s+/g, " ").trim() ?? "";
          const disabledRows = document.querySelectorAll("#breakpoints-list .bp-row.bp-disabled").length;
          const totalRows = document.querySelectorAll("#breakpoints-list .bp-row").length;
          const ls = localStorage.getItem("xlide.breakpoints.v1");
          const focus = window.xlideUi?.state?.()?.focus?.model ?? "";
          return { paneText, disabledRows, totalRows, ls, focus };
        })()`,
        )
        .catch((e) => ({ err: String(e) }));
      lastPersistDiag = { expectedArmedLine, savedBpJson, hostLines, snap };
      if (hostLines.length !== 1 || hostLines[0] !== expectedArmedLine) {
        return null;
      }
      return snap &&
        snap.totalRows >= 2 &&
        snap.disabledRows >= 1 &&
        snap.paneText.includes("2")
        ? { hostLines, snap }
        : null;
    },
    { budgetMs: 15000, pollMs: 150 },
  ).catch((err) => {
    console.error(
      "Persistence reload diagnostic:",
      JSON.stringify(lastPersistDiag),
    );
    throw err;
  });
  check(
    "cross-session persistence round-trips through C# ui.json, auto-re-arms enabled breakpoint + rule in VBE, and restores disabled breakpoint",
    Boolean(restoredSession && savedBpJson.includes(modName)),
    JSON.stringify({ savedLen: savedBpJson.length, restoredSession }),
  );

  // Exact hit-count mode (`= 2`) driven via DevSurface `act("breakpointsPane", ...)` + `ui.breakpointsPane`:
  // Row 0 is `total = 42` (disabled) and Row 1 is `acc = stepIdx * 10` (enabled). Configure `hitCount: "= 2"`
  // on Row 1, run `BpRuntimeRuleDemo` (`For stepIdx = 1 To 3`), verify it pauses ONLY on iteration 2
  // (`stepIdx = 2`, `hit = 2`), and pressing Run auto-resumes past iteration 3 straight back to Design Mode!
  const uiBeforeEq = await api.ui();
  const loopRowIdx = (uiBeforeEq.breakpointsPane?.rows ?? []).findIndex((r) =>
    r.text.includes("acc = stepIdx * 10"),
  );
  const setEqRes = await api.act("breakpointsPane", {
    row: loopRowIdx >= 0 ? loopRowIdx : 0,
    condition: "",
    hitCount: "= 2",
    logMessage: "",
  });
  const uiAfterEq = await api.ui();
  const eqRowSnap =
    uiAfterEq.breakpointsPane?.rows?.[loopRowIdx >= 0 ? loopRowIdx : 0] ?? null;

  await api.act("select", { clear: 1, line: 20, column: 5 });
  await wait(100);
  await api.command("run");
  const pausedOnlyAtTwo = await waitFor(
    "exact hitCount (= 2) skipped stepIdx = 1 and paused in Break Mode at stepIdx = 2",
    async () => {
      const st = await api.state();
      if (st.debugMode !== "break") return null;
      const rows = await api.ask(`(() =>
        [...document.querySelectorAll("#locals-table tr, #locals-table [role='row'], #locals .row")]
          .map((el) => (el.textContent ?? "").replace(/\\s+/g, " ").trim())
          .filter(Boolean)
      )()`);
      return rows?.some((r) => /stepIdx\s*2\s*Long/.test(r)) ? rows : null;
    },
    { budgetMs: 12000, pollMs: 120 },
  );
  // Continuing from stepIdx = 2 skips stepIdx = 3 (since 3 != 2!) and lands directly in Design Mode!
  await api.command("run");
  const finishedPastThree = await waitFor(
    "continuing past exact hit (= 2) auto-resumed iteration 3 back to Design Mode",
    async () => ((await api.state()).debugMode === "design" ? true : null),
    { budgetMs: 8000, pollMs: 100 },
  );
  check(
    "DevSurface breakpointsPane configures exact hit-count mode (= 2), pausing only on hit 2 and auto-resuming hit 3 to Design Mode",
    Boolean(
      setEqRes?.did &&
      eqRowSnap?.hitCount === 2 &&
      eqRowSnap?.hitCountMode === "eq" &&
      pausedOnlyAtTwo &&
      finishedPastThree,
    ),
    JSON.stringify({ setEqRes, eqRowSnap, pausedOnlyAtTwo }),
  );

  await api.command("clearAllBreakpoints").catch(() => {});
} finally {
  if (
    (await api.state().catch(() => ({ debugMode: "design" }))).debugMode !==
    "design"
  ) {
    await api.command("reset").catch(() => {});
    await wait(250);
  }
  await scratch.dispose();
}

process.exit(done() ? 1 : 0);
