/*
 * The run-and-stop cycle, with parity against the native editor at every stage.
 *
 * This is where parity matters most. Run, Step and ToggleBreakpoint act on the host's own ACTIVE
 * CODE PANE and the caret inside it - not on the page - so a surface that has drifted means a
 * breakpoint on the wrong line and a step into somewhere the developer is not looking. Checking
 * only the page here would pass while the debugger walked another module entirely.
 *
 * Run against the debug fixture, which is the only one that COMPILES:
 *   tools\New-DebugFixture.ps1
 *   node tools\harness\debugger-features.mjs
 *
 * Every run leaves break mode with a Reset, whatever happened, because a session left stopped
 * blocks everything a later test does and the next reader has no idea why.
 */

import { open, reporter, wait } from "./xlide-api.mjs";

const api = await open({});
const project = await api.project();

const { check, done } = reporter();
const CRLF = "\r\n";

async function until(what, predicate, budgetMs = 20000) {
  const deadline = Date.now() + budgetMs;
  while (Date.now() < deadline) {
    const answer = await predicate();
    if (answer) { return answer; }
    await wait(250);
  }
  throw new Error(`timed out waiting for ${what}`);
}

/** Native, surface and page naming the same module: the definition of tested here. */
async function parity(after) {
  const sync = await api.inSync();
  check(`native parity ${after.padEnd(26)}`, sync.agreed,
    `native=${sync.nativeModule} surface=${sync.surfaceModule} page=${sync.pageModule}`);
  return sync;
}

/**
 * Stopped, as the product spells it.
 *
 * The mode is a STRING - "design", "run" or "break" - not a number. Comparing it to 2 is a
 * predicate that is false in every state including the one it is looking for, so the run
 * reported as never stopping while it was stopped the whole time (2026-08-08).
 */
const stopped = async () => {
  const mode = (await api.breakpoints()).mode ?? (await api.state()).debugMode;
  return mode === "break";
};

console.log("the debugger, with the native panes checked at every stage\n");

try {
  await api.guard(true);

  await api.pane("open", { module: "Runner", project: project.projectId });
  await until("Runner to be shown", async () => {
    const ui = await api.ui();
    return ui.focus.model?.toLowerCase().endsWith("/runner") ? ui : null;
  });
  await parity("with Runner shown");

  // It has to compile, or every command below is really a test of the dialog guard.
  //
  // `started` is checked first and separately. "No dialog appeared" was the whole of this
  // precondition until 2026-08-11, and a Compile item that was greyed raised no dialog either -
  // so the one check protecting the suite passed hardest in the case it exists to catch.
  const compiled = await api.compile();
  check("the compile command actually ran", compiled.started !== false,
    JSON.stringify(compiled).slice(0, 200));
  check("the fixture compiles", compiled.compiled !== false,
    JSON.stringify(compiled).slice(0, 200));

  const text = (await api.readModule("Runner", project.projectId)).text ?? "";
  const lines = text.split(/\r?\n/);
  const stopLine = lines.findIndex((l) => l.includes("counter = counter + 1")) + 1;
  console.log(`\n  stopping on line ${stopLine}: ${JSON.stringify(lines[stopLine - 1])}`);

  const set = await api.breakpoint("Runner", stopLine, { project: project.projectId, state: "on" });
  console.log(`  breakpoint: ${JSON.stringify(set)}`);
  await wait(1200);

  const recorded = (await api.breakpoints()).breakpoints ?? [];
  check("the breakpoint was recorded against Runner",
    recorded.some((r) => r.module.toLowerCase() === "runner" && r.lines.includes(stopLine)),
    JSON.stringify(recorded));

  await parity("after setting a breakpoint");

  console.log("\n  running Walk:");
  await api.caret(lines.findIndex((l) => l.includes("Public Sub Walk")) + 1,
    { module: "Runner", project: project.projectId });
  await wait(800);
  await api.command("run");

  const reached = await until("break mode", stopped, 25000).catch(() => false);
  check("the run stopped at the breakpoint", Boolean(reached));

  if (reached) {
    const below = await api.native();
    console.log(`  native pane: ${below.activeModule} at ${below.caretLine}:${below.caretColumn}`);
    check("the NATIVE pane is on the stopped module",
      (below.activeModule ?? "").toLowerCase() === "runner", below.activeModule ?? "none");
    check("the NATIVE caret is on the stopped line",
      below.caretLine === stopLine, `${below.caretLine}, wanted ${stopLine}`);

    // The STATUS BAR's claim against the native truth. The bar's caret readout is the one
    // place the developer sees where a Run would land, so a bar that drifts from the caret
    // the host acts on is misdirection - and until the snapshot carried these two fields the
    // bar could be driven all day and never asked (2026-08-12).
    const bar = await api.ui();
    check("the status bar reads the stopped line the native caret is on",
      (bar.statusPosition ?? "").startsWith(`Ln ${stopLine},`),
      `the bar says "${bar.statusPosition}", the native caret is on line ${below.caretLine}`);
    check("and names the module the stop is in",
      (bar.statusModule ?? "").toLowerCase().includes("runner"), bar.statusModule);

    await parity("while stopped");

    const locals = await api.locals();
    const rows = locals.rows ?? [];
    console.log(`  locals: ${JSON.stringify(rows.map((r) => `${r.expression}=${r.value}`)).slice(0, 220)}`);
    check("the Locals panel holds the procedure's variables",
      ["counter", "label", "ratio"].every((name) =>
        rows.some((r) => (r.expression ?? "").toLowerCase() === name)),
      rows.map((r) => r.expression).join(","));

    check("counter holds the value it was assigned before the stop",
      rows.some((r) => (r.expression ?? "").toLowerCase() === "counter" && String(r.value).trim() === "1"),
      rows.find((r) => (r.expression ?? "").toLowerCase() === "counter")?.value);

    console.log("\n  stepping:");
    await api.command("stepOver");
    await wait(1500);

    const afterStep = await api.native();
    check("Step Over advanced the native caret",
      afterStep.caretLine > stopLine, `${stopLine} -> ${afterStep.caretLine}`);
    await parity("after a step");

    // SET NEXT STATEMENT, the command Ctrl+F9 and a drag of the yellow arrow both run (#82).
    // The caret is not the witness: placing it is half of the command. The witness is the
    // line running twice - counter reaches 3, which only a second pass over the increment can do.
    console.log("\n  set next statement back onto the increment:");
    await api.caret(stopLine, { module: "Runner", project: project.projectId });
    await wait(500);
    const moved = await api.command("setNextStatement");
    check("Set Next Statement ran", moved.ran === true, JSON.stringify(moved));
    await api.command("stepOver");
    await wait(1500);
    const again = (await api.locals()).rows ?? [];
    const counterNow = again.find((r) => (r.expression ?? "").toLowerCase() === "counter")?.value;
    check("and the increment ran a second time", String(counterNow).trim() === "3", counterNow);
    await parity("after set next statement");

    // The commands that only exist while stopped are rows under one face, greyed with them
    // outside a break (menu-bar.mjs reads that half). Here the face is live and a row presses.
    const face = await api.ask(`(() => { const b = document.querySelector('#toolbar [data-group="stopped"]');
      return { disabled: b.disabled, needsBreak: b.dataset.needsBreak === "1" }; })()`);
    check("at a break the stopped face is live", face.needsBreak && face.disabled === false, JSON.stringify(face));
    const shown = await api.act("toolbar", { command: "showNextStatement" });
    await wait(500);
    check("and its Show next statement row presses", shown.did === true, shown.detail);
    check("leaving no flyout behind", await api.ask(`document.querySelector('.toolbar-flyout') === null`));
    await parity("after show next statement from its row");
  }

  /*
   * THE TITLE BAR SURVIVES A RESET IT DID NOT NEED.
   *
   * Pressing Reset a second time changes no execution state and rewrites the caption: the editor
   * puts "Microsoft Visual Basic for Applications" back on its own window. The refresh used to
   * skip on a mode that had not changed, so the product's name stayed off its own window until
   * something else happened to move (2026-08-09, reported from the toolbar button).
   *
   * Read from the frame rather than from what the session thinks it wrote. Our record of the
   * caption is what was wrong.
   */
  console.log("\n  the title bar:");
  const captionNow = async () => (await api.state()).frameCaption ?? "";

  check("the caption is ours while stopped or just after",
    (await captionNow()).startsWith("XLIDE"), await captionNow());

  // The stopped set's rows, opened at the break, go when the break does. They used to stay under
  // a greyed face, where each was a press into silence.
  const openedAtBreak = await api.ask(`(() => { const b = document.querySelector('#toolbar [data-group="stopped"]');
    b.click(); return { live: b.disabled === false, open: document.querySelector('.toolbar-flyout[data-group="stopped"]') !== null }; })()`);

  for (let press = 1; press <= 3; press += 1) {
    await api.command("reset");
    await wait(900);
    const caption = await captionNow();
    check(`reset #${press} leaves our name on the window`, caption.startsWith("XLIDE"), caption);
  }

  check("and it says design once the run is over",
    (await captionNow()).includes("[design]"), await captionNow());
  if (openedAtBreak.live) {
    check("the stopped rows opened at the break", openedAtBreak.open, JSON.stringify(openedAtBreak));
    check("and they closed when the run ended", await api.ask(`document.querySelector('.toolbar-flyout') === null`));
  }
  /* ---- Run runs the procedure the cursor is in ------------------------------------------- */

  /*
   * "ran: true" IS THE CLAIM UNDER TEST, so it cannot also be the evidence.
   *
   * Run acts on the host's active pane and the caret inside it, so a caret that is not inside a
   * procedure has nothing to run - and the editor did that silently, with no dialog, while the
   * command answered "executed". The witness is a module-level String only the procedure can
   * write.
   */
  // Named off this process, so two runs against one Excel do not collide.
  // Named off this process, so two runs against one Excel do not collide.
  const witnessName = `RunWitness${process.pid % 10000}`;
  await api.component("remove", { name: witnessName, project: project.projectId }).catch(() => {});
  await api.component("add", { kind: "module", name: witnessName, project: project.projectId });
  await api.writeModule(witnessName, [
    "Option Explicit", "",
    "Public Sub LeavesATrace()",
    '    ThisWorkbook.Worksheets(1).Range("Z99").Value = "YES"',
    "End Sub",
  ].join(CRLF), project.projectId);
  await until("the witness module to be there",
    async () => (await api.readModule(witnessName, project.projectId).catch(() => null)) !== null,
    15000);

  /*
   * A CELL, NOT A MODULE-LEVEL VARIABLE. The first version of this used a Public String the
   * procedure assigns, and the control failed while the procedure had plainly run: reading that
   * variable back goes through the Immediate window, the evaluator adds its scratch procedure to
   * do it, and ADDING A PROCEDURE RESETS THE PROJECT - which clears every module-level variable,
   * including the witness. A cell outlives a reset.
   */
  const witnessCell = async () =>
    String((await api.immediate('?ThisWorkbook.Worksheets(1).Range("Z99").Value')
      .catch(() => ({ text: "" }))).text ?? "");

  const ranIt = async (line) => {
    await api.command("reset").catch(() => {});
    await api.immediate('ThisWorkbook.Worksheets(1).Range("Z99").ClearContents').catch(() => {});
    await api.caret(line, { module: witnessName, column: 1, project: project.projectId }).catch(() => {});
    await wait(500);
    const said = await api.command("run").catch(() => ({ ran: null, detail: "threw" }));
    await wait(2000);
    return { said, actually: (await witnessCell()).includes("YES") };
  };

  const inside = await ranIt(4);
  check("Run runs the procedure the cursor is in",
    inside.said.ran === true && inside.actually,
    `ran=${inside.said.ran}, the cell it writes says ${JSON.stringify(await witnessCell())}`);

  const outside = await ranIt(1);
  check("and says so rather than reporting success when the cursor is not in one",
    outside.said.ran === false && !outside.actually
      && /not inside a procedure/.test(String(outside.said.detail)),
    `ran=${outside.said.ran}, ran anything=${outside.actually}, ${outside.said.detail}`);

  await api.immediate('ThisWorkbook.Worksheets(1).Range("Z99").ClearContents').catch(() => {});
  await api.component("remove", { name: witnessName, project: project.projectId }).catch(() => {});

  /* ---- breakpoints follow the write, not the text (#84) ------------------------------- */

  /*
   * THE EDITOR KEEPS THE REAL BREAKPOINTS AND WILL NOT SAY WHERE THEY ARE, so the margin draws
   * from a record of what went through this product, and that record has to move the way the
   * editor's do: a line replaced in place keeps its breakpoint, a deleted line loses it. The
   * record used to follow the TEXT instead. A deleted statement left its dot on the next line,
   * a run did not stop, and F9 on the dot asked the editor to toggle a breakpoint it did not
   * have - which SET one that nothing drew (#84). Each shape below is judged by the one witness
   * that cannot be argued with: a run that stops, or does not, and where.
   */
  console.log("\n  breakpoints across edits:");
  const bpName = `BpWitness${process.pid % 10000}`;
  await api.component("remove", { name: bpName, project: project.projectId }).catch(() => {});
  await api.component("add", { kind: "module", name: bpName, project: project.projectId });
  await api.writeModule(bpName, [
    "Option Explicit", "",
    "Public Sub Walk()",
    '    ThisWorkbook.Worksheets(1).Range("Z97").Value = 1',
    '    ThisWorkbook.Worksheets(1).Range("Z97").Value = 2',
    "End Sub",
  ].join(CRLF), project.projectId);
  await until("the breakpoint witness to be there",
    async () => (await api.readModule(bpName, project.projectId).catch(() => null)) !== null, 15000);
  await api.pane("open", { module: bpName, project: project.projectId });
  await until(`${bpName} to be shown`, async () => (await api.state()).shownModule === bpName);

  const dotsDrawn = async () => (await api.ask(`(() => {
    const model = window.xlideBridge.workspace.activeEditor()?.getModel();
    return model ? model.getAllDecorations()
      .filter((d) => (d.options.glyphMarginClassName ?? "").includes("xlide-breakpoint-glyph"))
      .map((d) => d.range.startLineNumber) : [];
  })()`)) ?? [];
  const recordedIn = async () => ((await api.breakpoints()).breakpoints ?? [])
    .find((r) => r.module.toLowerCase() === bpName.toLowerCase())?.lines ?? [];
  const editPage = (script) => api.ask(`(() => {
    const ed = window.xlideBridge.workspace.activeEditor();
    const m = ed.getModel();
    ed.focus();
    ${script};
    return m.getLineCount();
  })()`);

  // Where a run of Walk stops, or null when it runs through. Reset either way.
  const stopsAt = async () => {
    await api.caret(3, { module: bpName, project: project.projectId });
    await wait(400);
    await api.command("run");
    let at = null;
    for (let tick = 0; tick < 16 && at === null; tick += 1) {
      await wait(250);
      if (await stopped()) { at = (await api.native()).caretLine; }
    }
    await api.command("reset").catch(() => {});
    await wait(900);
    return at;
  };

  await api.breakpoint(bpName, 4, { project: project.projectId, state: "on" });
  await wait(600);
  check("a breakpoint set on line 4 is drawn there",
    JSON.stringify(await dotsDrawn()) === "[4]", JSON.stringify(await dotsDrawn()));

  await editPage("ed.setSelection({ startLineNumber: 4, startColumn: m.getLineMaxColumn(4) - 1, endLineNumber: 4, endColumn: m.getLineMaxColumn(4) })");
  await api.type("7");
  await wait(1500);
  const afterTyping = await stopsAt();
  check("typing on the line keeps the editor's breakpoint on it", afterTyping === 4, `stopped at ${afterTyping}`);
  check("and the record still holds it",
    JSON.stringify(await recordedIn()) === "[4]", JSON.stringify(await recordedIn()));

  await editPage("ed.setSelection({ startLineNumber: 4, startColumn: 1, endLineNumber: 5, endColumn: 1 })");
  await api.act("press", { key: "Delete" });
  await wait(1500);
  check("deleting the statement drops its breakpoint from the record",
    (await recordedIn()).length === 0, JSON.stringify(await recordedIn()));
  check("and from the margin", (await dotsDrawn()).length === 0, JSON.stringify(await dotsDrawn()));
  const afterDelete = await stopsAt();
  check("and the editor holds none either: the run runs through", afterDelete === null, `stopped at ${afterDelete}`);

  // F9 on the statement now on line 4 sets one the editor and the margin agree on.
  await api.caret(4, { module: bpName, project: project.projectId });
  await wait(300);
  await api.command("toggleBreakpoint");
  await wait(600);
  check("F9 there sets a breakpoint that is drawn",
    JSON.stringify(await dotsDrawn()) === "[4]", JSON.stringify(await dotsDrawn()));
  const afterToggle = await stopsAt();
  check("and that the run stops at", afterToggle === 4, `stopped at ${afterToggle}`);

  await api.breakpoint(bpName, 4, { project: project.projectId, state: "off" }).catch(() => {});
  await api.immediate('ThisWorkbook.Worksheets(1).Range("Z97").ClearContents').catch(() => {});
  await api.component("remove", { name: bpName, project: project.projectId }).catch(() => {});

  /* ---- a compile error is followed to its line (#86) ----------------------------------- */

  /*
   * THE NATIVE EDITOR TAKES YOU TO THE ERROR: once its "Compile error" box closes, its caret
   * is on the token it complained about, in whichever module holds it. The surface followed
   * the module and not the caret, so the developer saw the right module open at wherever its
   * caret last was and found the line by hand (#86). The witness is the page's own selection.
   */
  console.log("\n  a compile error, followed:");
  const errName = `CompileWitness${process.pid % 10000}`;
  await api.component("remove", { name: errName, project: project.projectId }).catch(() => {});
  await api.component("add", { kind: "module", name: errName, project: project.projectId });
  await api.writeModule(errName, [
    "Option Explicit", "",
    "Public Sub DoWork()",
    "    Dim n As Long",
    "    n = Undefined86 + 1",
    "End Sub",
  ].join(CRLF), project.projectId);
  await until("the compile witness to be there",
    async () => (await api.readModule(errName, project.projectId).catch(() => null)) !== null, 15000);

  // From ANOTHER module, as the reporter compiled.
  await api.pane("open", { module: "Runner", project: project.projectId });
  await until("Runner to be shown again", async () => (await api.state()).shownModule === "Runner");
  const failed = await api.compile();
  check("a compile error is reported as data",
    failed.started !== false && failed.compiled === false
      && (failed.errors ?? []).some((e) => /Variable not defined/i.test(e)),
    JSON.stringify(failed).slice(0, 200));

  await until("the surface to follow the error", async () => {
    const focus = (await api.ui()).focus;
    return focus.model?.toLowerCase().endsWith(`/${errName.toLowerCase()}`) && focus.line === 5 ? focus : null;
  }, 5000).catch(() => null);
  const errorNative = await api.native();
  const errorFocus = (await api.ui()).focus;
  check("the editor's caret is on the bad token",
    errorNative.activeModule === errName && errorNative.caretLine === 5 && errorNative.caretColumn === 9,
    `${errorNative.activeModule} ${errorNative.caretLine}:${errorNative.caretColumn}`);
  check("and the surface followed it to the module",
    errorFocus.model?.toLowerCase().endsWith(`/${errName.toLowerCase()}`) === true, errorFocus.model);
  const selected = await api.ask(`(() => {
    const s = window.xlideBridge.workspace.activeEditor()?.getSelection();
    return s ? [s.startLineNumber, s.startColumn, s.endLineNumber, s.endColumn] : null;
  })()`);
  check("with the token selected as the native editor selects it",
    JSON.stringify(selected) === "[5,9,5,20]", JSON.stringify(selected));
  await api.component("remove", { name: errName, project: project.projectId }).catch(() => {});

  /* ---- scrolling while stopped stays where the developer put it (#88) ----------------- */

  /*
   * The stopped line was revealed again on every poll tick while stopped - a safety net for a
   * caret sent before the page had switched modules - and it fought the developer: scroll a
   * few lines up to read the code around the stop, and the view jumped back on the next tick.
   * The witness is the viewport, read a few ticks after a scroll to the top of a module long
   * enough to scroll.
   */
  console.log("\n  scrolling while stopped:");
  const scrollName = `ScrollWitness${process.pid % 10000}`;
  const filler = [];
  for (let n = 0; n < 150; n += 1) { filler.push(`' filler ${n}`); }
  await api.component("remove", { name: scrollName, project: project.projectId }).catch(() => {});
  await api.component("add", { kind: "module", name: scrollName, project: project.projectId });
  await api.writeModule(scrollName, [
    "Option Explicit", "", ...filler,
    "Public Sub Deep()", "    Dim n As Long", "    n = 1", "    n = n + 1", "    n = n + 2", "End Sub",
  ].join(CRLF), project.projectId);
  await until("the scroll witness to be there",
    async () => (await api.readModule(scrollName, project.projectId).catch(() => null)) !== null, 15000);
  await api.pane("open", { module: scrollName, project: project.projectId });
  await until(`${scrollName} to be shown`, async () => (await api.state()).shownModule === scrollName);
  const deepStop = filler.length + 2 + 4;
  await api.breakpoint(scrollName, deepStop, { project: project.projectId, state: "on" });
  await wait(500);
  await api.caret(filler.length + 3, { module: scrollName, project: project.projectId });
  await wait(400);
  await api.command("run");
  const deepReached = await until("the deep stop", stopped, 15000).catch(() => false);
  check("the run stopped deep in the long module", Boolean(deepReached));
  if (deepReached) {
    const viewport = async () => await api.ask(`(() => {
      const ed = window.xlideBridge.workspace.activeEditor();
      const ranges = ed.getVisibleRanges();
      return ranges.length ? ranges[0].startLineNumber : null;
    })()`);
    await wait(1200);
    const atStop = await viewport();
    check("the stop was revealed", atStop !== null && atStop > 50, `first visible line ${atStop}`);
    await api.ask(`window.xlideBridge.workspace.activeEditor().setScrollTop(0)`);
    await wait(2000);
    const afterScroll = await viewport();
    check("scrolling to the top while stopped stays at the top two seconds later",
      afterScroll !== null && afterScroll <= 3, `first visible line ${afterScroll}`);
  }
  await api.command("reset").catch(() => {});
  await wait(900);
  await api.breakpoint(scrollName, deepStop, { project: project.projectId, state: "off" }).catch(() => {});
  await api.component("remove", { name: scrollName, project: project.projectId }).catch(() => {});

  /* ---- where the commands live, and the state that greys them --------------------------- */

  /*
   * A COMMAND IS OFFERED IN SEVERAL PLACES AT ONCE, and this surface hides most of them.
   *
   * Reset is on six controls here, five on bars that report Visible False - the product replaces
   * the editor's chrome. `VbeCommands.Execute` used to take whichever copy it met first and
   * report that copy's Enabled as the editor's answer, so a greyed reply could be a toolbar
   * nobody can see. `bars` is the reading that tells one from the other.
   */
  const places = await api.bars("reset");
  check("reset is offered in more than one place",
    places.places.length > 1, `${places.places.length} control(s)`);
  check("and most of them are on bars nobody can see",
    places.places.some((one) => !one.barVisible), JSON.stringify(places.places.map((o) => o.bar)));
  check("with the editor idle, every copy of reset can run",
    places.enabledCount === places.places.length,
    `${places.enabledCount} of ${places.places.length}: `
      + places.places.map((o) => `${o.bar}=${o.enabled}`).join(" "));
  check("and the live project mode comes with it",
    places.mode === 2 && places.modeError === null,
    `mode ${places.mode}, publishedMode ${places.publishedMode}, modeError ${places.modeError}`);

  /*
   * EXCEL'S DESIGN MODE IS THE ONE STATE THAT GREYS RESET.
   *
   * It is the HOST's toggle, not the editor's: while it is on nothing runs at all, Reset, Break
   * and Step Out are greyed on every bar carrying them, and the project still reports design - so
   * `debugMode` alone cannot tell it from an idle editor. Pressing it while stopped also throws
   * the developer's run away. A developer who pressed it by accident used to see every debug
   * command refuse with nothing saying why, and the way out is the same button (issue #9).
   */
  const toggleBefore = await api.bars("designMode");
  check("design mode is off to begin with",
    toggleBefore.places.every((one) => one.state === 0),
    JSON.stringify(toggleBefore.places.map((o) => o.state)));

  await api.command("designMode");
  await wait(1200);

  const inDesignMode = await api.bars("designMode");
  const resetThere = await api.bars("reset");
  check("pressing Design Mode presses the toggle",
    inDesignMode.places.every((one) => one.state === -1),
    JSON.stringify(inDesignMode.places.map((o) => o.state)));
  check("and it greys EVERY copy of reset",
    resetThere.enabledCount === 0,
    `${resetThere.enabledCount} of ${resetThere.places.length} still enabled`);

  const refused = await api.command("reset");
  check("a reset refused there names design mode and the way out",
    refused.ran === false && refused.detail.includes("DESIGN MODE")
      && refused.detail.includes("press Design Mode"),
    refused.detail);

  await api.command("designMode");
  await wait(1200);
  const after = await api.bars("reset");
  check("pressing it again gives every copy back",
    after.enabledCount === after.places.length,
    `${after.enabledCount} of ${after.places.length}`);
  check("and the toggle is up again",
    (await api.bars("designMode")).places.every((one) => one.state === 0), "state");
} finally {
  for (const witness of ["RunWitness", "BpWitness", "CompileWitness", "ScrollWitness"]) {
    await api.component("remove", { name: `${witness}${process.pid % 10000}`, project: project.projectId })
      .catch(() => {});
  }

  // Design mode is a HOST state and it outlives this process. A suite that leaves it on leaves
  // every suite after it unable to run anything at all, with nothing saying why.
  if ((await api.bars("designMode").catch(() => ({ places: [] })))
    .places.some((one) => one.state === -1)) {
    console.log("  leaving Excel's design mode");
    await api.command("designMode").catch(() => {});
    await wait(1000);
  }

  // Whatever happened, leave break mode and take the breakpoint out: a session left stopped
  // blocks everything afterwards, and the next reader cannot tell why.
  await api.command("reset").catch(() => {});
  await wait(1200);
  const text = (await api.readModule("Runner", project.projectId)).text ?? "";
  const stopLine = text.split(/\r?\n/).findIndex((l) => l.includes("counter = counter + 1")) + 1;
  await api.breakpoint("Runner", stopLine, { project: project.projectId, state: "off" }).catch(() => {});
  await api.guard(false, { forget: true }).catch(() => {});
  await wait(800);
  console.log(`\n  left break mode: ${!(await stopped())}`);
}

process.exit(done());
