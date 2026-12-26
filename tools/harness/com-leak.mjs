/*
 * Does the shim give back every wrapper it takes over the editor's objects?
 *
 * WHY THIS IS WORTH A SUITE OF ITS OWN. Every automation object this product touches is wrapped,
 * and the wrapper takes its own reference on top of the one the shim holds. A wrapper that is
 * never disposed is given back by the FINALIZER THREAD instead, and the editor's objects are
 * apartment-threaded: releasing one from the finalizer thread is not untidy, it is an access
 * violation, which ahead-of-time compilation cannot throw and so turns into a FailFast that ends
 * Excel.
 *
 * It also surfaces late and in the wrong place. On 2026-08-07 one missing dispose was reported
 * four times over as three different faults: an access violation blamed on this library, another
 * blamed on VBE7.DLL, and two heap corruptions blamed on ntdll, because a release on the wrong
 * thread corrupts COM's own bookkeeping and the damage is noticed by whoever touches it next.
 * Nothing connected them until the stack from the fourth one named ComObject.Finalize.
 *
 * So the leak is measured while it is still only a leak. Each operation runs many times over and
 * the live count has to come back to where it started, give or take the objects an operation is
 * entitled to keep. A count that grows with the iteration count is the crash, seen early.
 *
 * WHAT THIS CANNOT SEE, and it cost a second crash to learn: the count is of wrappers taken
 * through ComRuntime, so a wrapper the RUNTIME builds on its own is invisible here. One was, at
 * the bottom of a variant-to-text conversion, where `As<object>()` on a variant holding an
 * interface asked for a wrapper nobody owned. This suite read a perfectly balanced 13 across it,
 * every time, while Excel died on the finalizer thread. See lessons.md entry 40; the thing that
 * found it was the crash reporter, not this.
 *
 *   node tools\harness\com-leak.mjs
 *   node tools\harness\com-leak.mjs 40      # more rounds, for a slower leak
 */

import { tmpdir } from "node:os";
import { join } from "node:path";
import { hostBusy, open, wait, reporter, waitFor } from "./xlide-api.mjs";
import { buildForm } from "./form-plan.mjs";

const api = await open({});
const rounds = Math.max(4, Number(process.argv[2] ?? 12) || 12);
const project = await api.project();

/*
 * A module that is actually in the ACTIVE workbook, rather than one this file was written beside.
 *
 * It named `Helpers` outright, which exists in the rename fixture and not in the language one, so
 * opening a second workbook made the sweep die on "no module named Helpers" -- the same mistake
 * the language suite made on the same afternoon, from the same cause: assuming the workbook.
 * A leak sweep should run against whatever is loaded, since a leak is not a property of a fixture.
 */
const sample = (project.components ?? [])
  .filter((one) => (one.kind ?? one.type) !== "document")
  .map((one) => one.name)
  .find(Boolean)
  ?? (project.components ?? [])[0]?.name;

if (!sample) {
  throw new Error(`the active workbook ${project.project} has no components to read`);
}

console.log(`sweeping against ${project.project}, sampling module ${sample}
`);

let totalRounds = 0;

/** Each row's handle delta, kept so one jump can be told apart from a leak spread over the sweep. */
const handleRows = [];
const { check, done } = reporter();

/**
 * What an operation is holding afterwards, in all three currencies that can run out.
 *
 * COM wrappers are the one that killed Excel, but a leak is not obliged to be made of them.
 * Windows handles are finite per process and their exhaustion is as fatal and as badly
 * attributed: the failure lands on whoever next asks for one, which is rarely the leaker.
 * Managed bytes are the mildest of the three and by far the noisiest, so they are printed for
 * the reader rather than asserted on.
 */
const held = async () => {
  // THE HANDLE COUNT IS NOISY, and the noise is bigger than the signal at these round counts.
  // Measured across one sweep: swings of -19, -7, -4 and +2 over eight rounds, from Excel's own
  // transient handles rather than from anything here. A single reading either side of an
  // operation would fail on a positive swing and pass on a negative one, which is a coin toss
  // wearing an assertion's clothes.
  //
  // The floor is the stable part. A transient handle is open at some sample and closed at
  // another, so the minimum of several readings is close to what is actually being held, and a
  // real leak raises the floor because a leaked handle is open at every sample.
  //
  // THREE SAMPLES, NOT FOUR, AND CLOSER TOGETHER. The original spacing cost 600ms per reading and
  // this is called twice a row across 35 rows: 42 seconds of the sweep's 123 were spent here, for
  // a floor that three readings establish as well as four. What the floor needs is more than one
  // look, not a long one.
  //
  // AND THE WRAPPERS ARE READ ONCE THEY HOLD STILL (#212). The session's own background work
  // takes wrappers and gives them back, and on a slow machine it holds them across all three
  // readings: in 32-bit Excel on a hosted runner the BASELINE of a row read 30 to 35 against a
  // resting 29 in nine rows of three sweeps (`state`, `layout`, `problems`, `immediate`), each of
  // which then "fell" by up to six. A baseline read high hides a leak of that size in its row,
  // and the same hold landing on the reading after the rounds is the row failing for nothing.
  // So the reading goes on, a few more looks, until three in a row agree, and the count is the
  // lowest of those: a leaked wrapper is there at every look. On a quiet machine three looks
  // agree at once and this costs what it did.
  const samples = [];
  const same = () => samples.length >= 3
    && samples.slice(-3).every((one) => one.comWrappersLive === samples[samples.length - 1].comWrappersLive);
  for (let i = 0; i < 30 && !same(); i += 1) {
    if (i > 0) { await wait(i < 3 ? 60 : 100); }
    samples.push(await api.stats());
  }

  const last = samples[samples.length - 1];
  return {
    wrappers: Math.min(...samples.slice(-3).map((one) => one.comWrappersLive)),
    handles: Math.min(...samples.map((s) => s.handleCount)),
    bytes: last.managedMemoryBytes,
  };
};

const live = async () => (await held()).wrappers;

/**
 * The caret ASKED FOR and the page ACTUALLY SHOWING it are two different moments.
 *
 * Every refactoring row below acts on the module the surface is displaying, not on one it names,
 * so a row that sets the caret and acts immediately can act on whatever was on screen before. It
 * did: in the 2026-09-03 deep gate the encapsulate row reached `Runner` and threw "declares no
 * module-level variable", which reads as a product failure and is a race in this file. The rows
 * are written to throw rather than measure nothing, so it surfaced - but it surfaced as the leak
 * step having no verdict, three suites away from the cause.
 */
async function onScreen(module) {
  await api.caret(1, { module, project: project.projectId });
  await waitFor(`the page to show ${module}`, async () =>
    ((await api.ui()).focus.model ?? "").toLowerCase().endsWith(`/${module.toLowerCase()}`),
    { budgetMs: 15000 });
}

/**
 * Whether growth is a leak: above the allowance, and above it again when the rounds were run a
 * second time. `second` is null when they were not, and then the first batch is the verdict.
 */
function scales(first, second, allowance) {
  if (first <= allowance) { return { leaks: false }; }
  return { leaks: second === null || second > allowance };
}

/**
 * A row's first round, asked again while the door says the host thread is busy.
 *
 * The first round is where a route does its one-off work, and on a slow machine that work can
 * outlast the three seconds a request waits for the thread: the door answers "busy, ask again",
 * the work carries on behind it, and the row threw, which left the whole suite with no verdict
 * (#212, the markup vocabulary creating fourteen controls in a 32-bit Excel on a runner). Busy
 * is not a leak and not a failure, so the first round waits it out. Only the first: a busy
 * answer inside the counted rounds is still thrown, because a round that did not run would be
 * counted as one that leaked nothing.
 */
async function patiently(ask) {
  for (let attempt = 1; ; attempt += 1) {
    try {
      return await ask();
    } catch (error) {
      if (!hostBusy(error) || attempt >= 10) { throw error; }
      console.log(`    the host thread was busy, asking again (${attempt})`);
      await wait(2000);
    }
  }
}

/**
 * An operation run many times over, with the live count before and after.
 *
 * `allowance` is what the operation may legitimately still be holding once it is done: opening a
 * pane keeps the pane. Anything above that is per-iteration, which is the shape of a leak.
 */
async function repeat(what, allowance, body, howMany = rounds) {
  // A round first, so anything the operation sets up once is set up before the baseline.
  await patiently(() => body(0));
  await wait(250);

  const before = await held();
  for (let round = 1; round <= howMany; round += 1) {
    await body(round);
  }
  // Long enough for a write-back or a didChange to land, short enough that 35 rows do not cost a
  // minute in settling alone. Every operation above is awaited, so this covers what continues
  // AFTER the answer rather than the answer itself.
  await wait(500);
  let after = await held();
  let settled = "";

  // GROWTH IS RECOUNTED BEFORE IT IS CALLED A LEAK. The count is sampled at an instant, and the
  // session has background work of its own - an analysis pass, the placement poll - that takes a
  // wrapper and gives it back within its tick. A sample landing inside such a tick reads +1, and
  // on a session seconds old that is exactly when this sweep runs: the documents row failed a
  // gate on it while the sweep's own end-of-run reconciliation showed every wrapper released
  // (2026-08-12). One settle and one recount separates the two shapes, because a real leak is
  // still there a second later and a mid-tick hold is not. The allowance itself does not move.
  if (after.wrappers - before.wrappers > allowance) {
    await wait(1000);
    const recount = await held();
    if (recount.wrappers < after.wrappers) {
      after = recount;
      settled = ", settled after a recount";
    }
  }

  // AND GROWTH THAT STAYS IS ASKED WHETHER IT SCALES, which is the question the check below has
  // always claimed to answer and never asked (#212). The session takes wrappers of its own that
  // it keeps: a pane tracked for the first time, a reader coming up late. One of those arriving
  // during a row reads exactly like the row leaking once, and no recount tells them apart,
  // because neither is given back. In 32-bit Excel on a hosted runner it landed on `watches`, a
  // route that touches no COM object at all.
  //
  // What tells them apart is the same rounds run again from where the count now stands. A leak
  // is per round, so it grows again; something the session took once does not. The verdict is
  // the SECOND batch's, and the allowance does not move: a row that leaks one wrapper in twelve
  // rounds fails here as it did before, and one that leaks more fails by more.
  let again = null;
  if (after.wrappers - before.wrappers > allowance) {
    for (let round = 1; round <= howMany; round += 1) {
      await body(round);
    }
    await wait(1500);
    again = await held();
  }

  // Against howMany, not the file's default. The state-changing rows run fewer rounds, and
  // dividing by the default understated their per-round figure fourfold while the line above
  // announced a round count that had not happened. An instrument that misreports its own
  // denominator is the same failure as the two this suite was built to replace.
  const grew = after.wrappers - before.wrappers;
  const perRound = (grew / howMany).toFixed(2);

  const handles = after.handles - before.handles;
  const kb = Math.round((after.bytes - before.bytes) / 1024);

  console.log(`\n  ${what}: ${howMany} rounds, wrappers ${before.wrappers} -> ${after.wrappers} `
    + `(${perRound} per round), handles ${handles >= 0 ? "+" : ""}${handles}, `
    + `managed ${kb >= 0 ? "+" : ""}${kb}KB${settled}`);

  const verdict = scales(grew, again === null ? null : again.wrappers - after.wrappers, allowance);
  if (again !== null) {
    console.log(`    and over ${howMany} more rounds, wrappers ${after.wrappers} -> ${again.wrappers}: `
      + (verdict.leaks ? "it grew again, which is per round" : "it did not grow again, so it arrived once"));
  }

  check(`${what} gives back the wrappers it takes`,
    !verdict.leaks,
    `live grew by ${grew} over ${howMany} rounds, ${perRound} per round, allowance ${allowance}`
    + (again === null ? ". " : `, and by ${again.wrappers - after.wrappers} over ${howMany} more. `)
    + "A count that scales with the rounds is a wrapper reaching the finalizer thread.");

  // Handles are REPORTED per row and judged once at the end, over the whole sweep.
  //
  // They are worth watching: they are finite per process, and their exhaustion is as fatal as the
  // COM crash and as badly attributed, since the failure lands on whoever next asks for one. But
  // per row they are unjudgeable here. Excel opens and closes handles constantly and this product
  // is a guest in its process, so a single row's delta is mostly Excel. Taking the floor of four
  // samples cut the swing from ±19 to mostly zero, and what was left still tripped a per-round
  // threshold on rows that cannot leak, picking DIFFERENT rows on consecutive runs.
  //
  // A threshold that fires on noise is a coin toss wearing an assertion's clothes, so the
  // judgement moved to where the signal beats the noise: across the whole sweep, some 280
  // operations, where a leak of even one handle per operation is hundreds and Excel's churn is
  // still tens. The per-row numbers stay on screen, because that is where a reader looks to see
  // WHICH operation did it once the total says somebody did.
  totalRounds += howMany;
  handleRows.push({ what, handles, rounds: howMany });
}

/*
 * THE RULE ABOVE, ASKED OF NUMBERS IT CANNOT ARGUE WITH. A verdict that forgives growth is the
 * kind of change that quietly stops an instrument from ever failing, so the rule is a function
 * of three numbers and is shown both of its answers before any row is trusted to it.
 */
check("the rule passes growth within the allowance", !scales(0, null, 0).leaks && !scales(1, null, 1).leaks);
check("the rule passes growth that arrived once and did not come again", !scales(1, 0, 0).leaks);
check("the rule fails growth that comes again with the rounds", scales(1, 1, 0).leaks && scales(3, 2, 0).leaks);
check("and fails growth nobody ran again", scales(1, null, 0).leaks);

const atStart = await held();
console.log(`resting live count: ${atStart.wrappers}, handles ${atStart.handles}\n`);

// Reading the project tree: the heaviest walk there is, one wrapper per component and several
// per project. If anything leaks, this is where it shows first.
await repeat("reading the project", 0, async () => {
  await api.project();
});

// The panes underneath, every one of them, with their code modules and their text.
await repeat("reading the native panes", 0, async () => {
  await api.native({ text: true });
});

// A module's text through the session's own reader.
await repeat("reading a module", 0, async () => {
  await api.readModule(sample, project.projectId);
});

// The windows collection, which is a COM collection walked by index.
await repeat("walking the editor's windows", 0, async () => {
  await api.windows();
});

// Moving the caret in the native pane, which resolves a pane and its code module each time.
await repeat("moving the caret", 0, async (round) => {
  await api.caret(1 + (round % 3), { module: sample, project: project.projectId, column: 1 });
});

// Breakpoint state, which reaches into the debugger's own objects.
await repeat("reading the breakpoints", 0, async () => {
  await api.breakpoints();
});

// The source control status: every component's name, kind and text through ReadSource on the
// host thread before git runs, and the workbook's saved flag - a walk the size of the project
// tree, taken on every refresh of the pane. THE WALK ONLY HAPPENS FOR A PROJECT WITH A FOLDER,
// so one is remembered for the row's duration and forgotten after: a folder that does not exist
// answers "no repository" with nothing on disk, which is the answer that lets this row run on
// whatever fixture is standing. The rest of the sweep never sees the folder.
const scmFolder = join(tmpdir(), `xlide-leak-scm-${process.pid}`);
const scmProject = (
  (await api.projects()).projects.find((one) => !/^personal\.xlsb$/i.test(one.project ?? "")) ??
  (await api.projects()).projects[0]
)?.projectId;
if (scmProject) {
  await api.scm({ action: "settings", folder: scmFolder, project: scmProject }).catch(() => {});
}
try {
  await repeat("reading the source control status", 0, async () => {
    await api.scm({ project: scmProject });
  });
} finally {
  if (scmProject) {
    await api.scm({ action: "forget", project: scmProject }).catch(() => {});
  }
}

// And the whole doctor pass, which touches nearly everything at once.
await repeat("a doctor pass", 0, async () => {
  await api.doctor();
});

/*
 * EVERY OTHER READ ROUTE, because the seven above were chosen by hand and a leak does not care
 * which routes somebody thought to check.
 *
 * The defect that started this had been present since the type was written and reached the door
 * through whatever happened to call it. Picking likely-looking routes is how it survived: the
 * ones a developer reaches for are the ones already believed. So the sweep is exhaustive over
 * everything safe to call repeatedly, and anything left out is left out on purpose and named.
 *
 * Excluded, with reasons: `capture` returns a bitmap and is slow; `eval`, `await`, `assert`,
 * `bench`, `trip` and `pagecall` run scripts in the page rather than touching COM; `reload`
 * restarts the surface.
 *
 * The STATE-CHANGING routes are not excluded, and were only briefly: they do the most COM work
 * of anything here, so a guarantee that skips them is not a guarantee. They are swept below,
 * each paired with its own undo so the fixture comes back.
 */
const READ_ROUTES = [
  ["state", () => api.state()],
  ["documents", () => api.documents()],
  ["ui", () => api.ui()],
  ["layout", () => api.layout()],
  ["problems", () => api.problems()],
  ["outline", () => api.outline(sample)],
  ["locals", () => api.locals()],
  ["watches", () => api.watches()],
  ["immediate", () => api.immediate()],
  ["dialogs", () => api.dialogs()],
  ["journal", () => api.journal()],
  ["history", () => api.history()],
  ["messages", () => api.messages(5)],
  ["console", () => api.console(5)],
  ["perf", () => api.perf()],
  ["placement", () => api.placement()],
  ["engine", () => api.engineSource(sample)],
  ["breakpoints", () => api.breakpoints()],
  ["windows", () => api.windows()],
  ["inspect", () => api.inspect(".xlide-tab")],
  // `assert` reaches the debugger's own state through its claim predicates, which is COM the
  // read routes above never touch.
  ["assert stopped", () => api.assert("stopped", { timeoutMs: 200 })],
  ["assert shownModule", () => api.assert("shownModule", { timeoutMs: 200 })],
  ["assert localsHas", () => api.assert("localsHas", { value: "n", timeoutMs: 200 })],
];

for (const [name, call] of READ_ROUTES) {
  // eslint-disable-next-line no-await-in-loop
  await repeat(name, 0, async () => {
    await call().catch(() => null);
  });
}

/*
 * A LENS'S COUNT, which no route carries: the page asks it over its own bridge, for every
 * procedure on screen and again whenever the analysis moves, so with the lenses on it is the
 * question a session asks most. It names its module instead of using the shown one, which is a
 * road of its own through the session, and the page is the only thing that can send it down it.
 * The answer is checked to be a number, so a round that asked nothing cannot read as a clean one.
 */
await onScreen(sample);
await repeat("counting a procedure's uses, as a lens does", 0, async () => {
  const counted = await api.ask(`(async () => {
    const bridge = window.xlideBridge;
    const model = bridge.workspace.activeEditor().getModel();
    const first = bridge.proceduresIn(model)[0];
    if (!first) { return "no procedure"; }
    const column = model.getLineContent(first.header).indexOf(first.name) + 1;
    return bridge.requestReferenceCount(model, model.getOffsetAt({ lineNumber: first.header, column }));
  })()`);
  if (typeof counted !== "number") {
    throw new Error(`the lens count for ${sample} answered ${JSON.stringify(counted)}, not a number`);
  }
});

/*
 * THE ROUTES THAT CHANGE STATE, which do the most COM work of anything here.
 *
 * Each is paired with its own undo, so a round leaves the fixture where it found it and the suite
 * can be run twice. That pairing is also what makes the count meaningful: a round that opens a
 * pane and does not close it is entitled to keep a wrapper, and an allowance big enough to cover
 * that is an allowance big enough to hide a leak.
 *
 * Fewer rounds than the read routes, because each round is a real editor operation with a real
 * settling time, and a leak that needs more than a few rounds to show is a leak the read sweep
 * would have found already.
 */
const changing = Math.max(2, Math.min(4, Math.floor(rounds / 3)));

await repeat("opening and closing a pane", 0, async () => {
  await api.pane("open", { module: sample, project: project.projectId });
  await wait(400);
  await api.pane("close", { module: sample, project: project.projectId, answer: "discard" });
  await wait(400);
}, changing);

// The host-originated direction: closeNative walks the editor's pane list per call, which is
// COM per pane, and the wrappers must all come home (route new 2026-08-12).
await repeat("closing a pane's native window", 0, async () => {
  await api.pane("open", { module: sample, project: project.projectId });
  await wait(400);
  await api.pane("closeNative", { module: sample, project: project.projectId });
  await wait(400);
}, changing);

// frame show reads MainWindow off the editor per call; frame close is a posted window message
// and takes nothing, but the close path it triggers runs the placement retreat and the palette
// follow, so the whole cycle is what has to come back to its resting count (route new
// 2026-08-12).
await repeat("closing the editor and reopening it", 0, async () => {
  await api.frame("close");
  await wait(600);
  await api.frame("show");
  await wait(600);
}, changing);

await repeat("setting and clearing a breakpoint", 0, async () => {
  await api.breakpoint(sample, 1, { project: project.projectId, state: "on" });
  await wait(250);
  await api.breakpoint(sample, 1, { project: project.projectId, state: "off" });
  await wait(250);
}, changing);

await repeat("reading and writing a module", 0, async () => {
  const held = (await api.readModule(sample, project.projectId)).text ?? "";
  await api.writeModule(sample, held, project.projectId);
  await wait(500);
}, changing);

// The code bar's object pick (#101): the host finds the component, reads it, asks the engine for
// the object's events, writes the default handler and shows it - a find, a read and a write
// through the component every round. A sheet's module, because a sheet's object is the one every
// workbook has; undone by writing the module back.
const sheet = (project.components ?? [])
  .filter((one) => (one.kind ?? one.type) === "document" && !/workbook/i.test(one.name))
  .map((one) => one.name)
  .find(Boolean);
if (sheet) {
  await repeat("writing an event handler from the code bar and undoing it", 0, async () => {
    const before = (await api.readModule(sheet, project.projectId)).text ?? "";
    await onScreen(sheet);
    await waitFor(`${sheet}'s code bar to list Worksheet`, async () =>
      ((await api.act("codeBar")).data?.objects ?? []).includes("Worksheet"),
      { budgetMs: 15000 });
    const picked = await api.act("codeBar", { object: "Worksheet" });
    if (!picked.did) {
      throw new Error(`codeBar refused Worksheet on ${sheet}: ${picked.detail}`);
    }
    await waitFor("the handler to be written", async () =>
      ((await api.readModule(sheet, project.projectId)).text ?? "").includes("Worksheet_SelectionChange("),
      { budgetMs: 15000 });
    await api.writeModule(sheet, before, project.projectId);
    await wait(500);
  }, changing);
}

// Extract Method reads the module for the undo slot, writes it, and syncs it into the open tab -
// three trips through the component every round, on a path that is one of only two that write a
// module the developer did not type in. Undone at the end of each round, so the module the sweep
// borrows comes back as it was and the round after this one measures the same thing.
await repeat("extracting a method and undoing it", 0, async () => {
  const held = (await api.readModule(sample, project.projectId)).text ?? "";
  const lines = held.split(/\r\n|\r|\n/);
  // Pick a body statement that is safe to extract: prefer a Sub (no return value), or in a
  // Function pick a statement line that does not assign the function's own return value.
  let startLine = -1;
  let endLine = -1;
  for (let i = 0; i < lines.length; i += 1) {
    const head = /^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(Sub|Function)\s+([A-Za-z_]\w*)\b/i.exec(lines[i]);
    if (!head) { continue; }
    const kind = head[1].toLowerCase();
    const procName = head[2];
    const closeAt = lines.findIndex((one, at) => at > i && /^\s*End\s+(?:Sub|Function)\b/i.test(one));
    if (closeAt <= i + 1) { continue; }
    if (kind === "sub") {
      startLine = i + 2;
      endLine = closeAt;
      break;
    }
    if (startLine < 0) {
      const returnAssign = new RegExp(`^\\s*(?:(?:Set|Let)\\s+)?${procName}\\s*=`, "i");
      for (let body = i + 1; body < closeAt; body += 1) {
        const trimmed = lines[body].trim();
        if (trimmed.length === 0 || trimmed.startsWith("'") || returnAssign.test(lines[body])) { continue; }
        startLine = body + 1;
        endLine = body + 1;
        break;
      }
    }
  }
  if (startLine < 0) {
    throw new Error(`${sample} holds no extractable procedure statement, so this row would measure nothing`);
  }

  await onScreen(sample);
  await api.caret(startLine, { module: sample, project: project.projectId });
  const lifted = await api.act("extractMethod", {
    startLine, endLine, name: `LeakLift${Date.now() % 100000}`,
  });

  // A REFUSED round takes no wrappers, so a row that quietly stopped extracting would report a
  // perfect score for measuring nothing at all.
  if (!lifted.did) {
    throw new Error(`the extraction was refused, so this row measured nothing: ${lifted.detail}`);
  }

  await wait(400);
  await api.act("undo");
  await wait(400);
}, changing);

// Implement Interface takes the same three trips through the component as an extraction, on a
// pair of classes of its own so the sweep's borrowed module is left alone.
//
// THE PAIR IS BUILT ONCE, NOT PER ROUND. A round that added and removed two components spent two
// component names per iteration, and the form row below - which needs a name the session has not
// refused - died on `'LeakForm1' was refused as a name` a dozen rounds later. The identifier table
// is a shared, finite resource in a VBA session, and a leak sweep has no business consuming it:
// what this row measures is the wrappers one implementation takes, which the undo puts back.
const leakIface = "ILeakSweep";
const leakImpl = "LeakSweep";
const CRLF = "\r\n";

for (const [name, text] of [
  [leakIface, ["Option Explicit", "", "Public Sub Go()", "End Sub"]],
  [leakImpl, ["Option Explicit", "", `Implements ${leakIface}`]],
]) {
  await api.component("remove", { name, project: project.projectId }).catch(() => {});
  await api.component("add", { kind: "class", name, project: project.projectId });
  await api.writeModule(name, text.join(CRLF), project.projectId);
}

await repeat("implementing an interface and undoing it", 0, async () => {
  await onScreen(leakImpl);
  await api.caret(3, { module: leakImpl, project: project.projectId });

  const written = await api.act("implementInterface", { interfaceName: leakIface });
  // A REFUSED round takes almost no wrappers, so a row that quietly stopped writing would report
  // a perfect score for measuring nothing.
  if (!written.did) {
    throw new Error(`the members were not written, so this row measured nothing: ${written.detail}`);
  }

  await wait(400);
  await api.act("undo");
  await wait(400);
}, changing);

for (const name of [leakImpl, leakIface]) {
  await api.pane("close", { module: name, project: project.projectId, answer: "discard" }).catch(() => {});
  await api.component("remove", { name, project: project.projectId }).catch(() => {});
}

// Encapsulate Field on a class of its own, built once for the same reason the pair above is.
const leakField = "LeakField";
await api.component("remove", { name: leakField, project: project.projectId }).catch(() => {});
await api.component("add", { kind: "class", name: leakField, project: project.projectId });

let leakFieldRound = 0;
await repeat("encapsulating a field and undoing it", 0, async () => {
  // A fresh name each round: the undo puts the module back, but the round after this one has to
  // ask about something that is still a public variable either way.
  const field = `Held${++leakFieldRound}`;
  await api.writeModule(leakField, ["Option Explicit", "", `Public ${field} As String`].join(CRLF), project.projectId);
  await onScreen(leakField);
  await api.caret(3, { module: leakField, project: project.projectId });

  const made = await api.act("encapsulateField", { fieldName: field });
  if (!made.did) {
    throw new Error(`the field was not encapsulated, so this row measured nothing: ${made.detail}`);
  }

  await wait(400);
  await api.act("undo");
  await wait(400);
}, changing);

// Extract Variable on the module the encapsulation row leaves behind: one more write path, and
// the only one whose answer comes back through the analyzer's expression resolver.
let leakVariableRound = 0;
await repeat("extracting a variable and undoing it", 0, async () => {
  const held = `held${++leakVariableRound}`;
  await api.writeModule(leakField, [
    "Option Explicit", "", "Public Sub Go()", "    Dim n As Long", "    n = 2",
    `    Debug.Print n * ${leakVariableRound}`, "End Sub",
  ].join(CRLF), project.projectId);
  await onScreen(leakField);
  await api.caret(6, { module: leakField, project: project.projectId });

  const named = await api.act("extractVariable", {
    startLine: 6, startColumn: 17, endLine: 6, endColumn: 17 + `n * ${leakVariableRound}`.length,
    name: held,
  });
  if (!named.did) {
    throw new Error(`the expression was not named, so this row measured nothing: ${named.detail}`);
  }

  await wait(400);
  await api.act("undo");
  await wait(400);
}, changing);

await api.pane("close", { module: leakField, project: project.projectId, answer: "discard" }).catch(() => {});
await api.component("remove", { name: leakField, project: project.projectId }).catch(() => {});

// Move to Module writes TWO components per round where every other row writes one, which is the
// shape most likely to strand a wrapper: two FindComponent walks, two writes, two syncs.
const leakMoveFrom = "LeakMoveFrom";
const leakMoveTo = "LeakMoveTo";
for (const name of [leakMoveFrom, leakMoveTo]) {
  await api.component("remove", { name, project: project.projectId }).catch(() => {});
  await api.component("add", { kind: "module", name, project: project.projectId });
}

let leakMoveRound = 0;
await repeat("moving a procedure and undoing it", 0, async () => {
  const proc = `Travel${++leakMoveRound}`;
  await api.writeModule(leakMoveFrom, [
    "Option Explicit", "", `Public Sub ${proc}()`, "    Debug.Print 1", "End Sub",
  ].join(CRLF), project.projectId);
  await api.writeModule(leakMoveTo, ["Option Explicit"].join(CRLF), project.projectId);
  await onScreen(leakMoveFrom);
  await api.caret(3, { module: leakMoveFrom, project: project.projectId });

  const moved = await api.act("moveToModule", { line: 3, column: 5, targetModule: leakMoveTo });
  if (!moved.did) {
    throw new Error(`the procedure did not move, so this row measured nothing: ${moved.detail}`);
  }

  await wait(400);
  await api.act("undo");
  await wait(400);
}, changing);

for (const name of [leakMoveTo, leakMoveFrom]) {
  await api.pane("close", { module: name, project: project.projectId, answer: "discard" }).catch(() => {});
  await api.component("remove", { name, project: project.projectId }).catch(() => {});
}

// Introduce Parameter writes the procedure's module and its caller's, so this round keeps two.
const leakOwner = "LeakOwner";
const leakCaller = "LeakCaller";
for (const name of [leakOwner, leakCaller]) {
  await api.component("remove", { name, project: project.projectId }).catch(() => {});
  await api.component("add", { kind: "module", name, project: project.projectId });
}

let leakParamRound = 0;
await repeat("introducing a parameter and undoing it", 0, async () => {
  const local = `rate${++leakParamRound}`;
  await api.writeModule(leakOwner, [
    "Option Explicit", "", "Public Sub Post()", `    Dim ${local} As Double`,
    `    ${local} = 1.2`, `    Debug.Print ${local}`, "End Sub",
  ].join(CRLF), project.projectId);
  await api.writeModule(leakCaller, [
    "Option Explicit", "", "Public Sub Far()", "    Post", "End Sub",
  ].join(CRLF), project.projectId);
  await onScreen(leakOwner);
  await api.caret(4, { module: leakOwner, project: project.projectId, column: 9 });

  const named = await api.act("introduceParameter", { word: local });
  if (!named.did) {
    throw new Error(`the parameter was not introduced, so this row measured nothing: ${named.detail}`);
  }

  await wait(400);
  await api.act("undo");
  await wait(400);
}, changing);

for (const name of [leakCaller, leakOwner]) {
  await api.pane("close", { module: name, project: project.projectId, answer: "discard" }).catch(() => {});
  await api.component("remove", { name, project: project.projectId }).catch(() => {});
}

await repeat("renaming a component and back", 0, async () => {
  await api.component("rename", { name: sample, newName: `${sample}Tmp`, project: project.projectId });
  await wait(600);
  await api.component("rename", { name: `${sample}Tmp`, newName: sample, project: project.projectId });
  await wait(600);
}, changing);

// The designer routes walk a form's whole control graph - every control, its font, its
// parent, its container's pages - which is more wrappers per round than anything else on this
// door, and every one must come home. The round builds the plan's form, reads it whole, and
// removes it, so the fixture comes back formless (routes new 2026-08-13).
//
// A FRESH NAME EVERY ROUND, not the plan's. A form name can be refused for the rest of the
// session - observed the day this row was written, cause unestablished, recorded in
// form-plan.mjs - and this sweep runs late in a session other suites have already worked
// over. The name is not what this row measures; the wrappers are.
let leakFormRound = 0;
await repeat("building, reading and removing a form", 0, async () => {
  const name = `LeakForm${process.pid % 10000}x${++leakFormRound}`;
  await buildForm(api, project.projectId, name);
  await api.designer(name, project.projectId);
  await api.component("remove", { name, project: project.projectId });
  await wait(400);
}, changing);

// The test runner's whole COM road in one round: discovery walks every module's CodeModule,
// install writes the support module, a run injects the runner and dispatcher, calls
// Application.Run per test, and removes what it injected - each of them a wrapper this door
// takes and must give back.
let leakTestRound = 0;
await repeat("discovering and running a test", 0, async () => {
  const name = `LeakTest${++leakTestRound}`;
  await api.tests({ action: "install" });
  await api.component("add", { kind: "module", name, project: project.projectId });
  await api.writeModule(name, [
    "' @xlide-test",
    "Public Sub Green()",
    "    XlideAssert.IsTrue True",
    "End Sub",
  ].join("\r\n"), project.projectId);
  await api.tests({ action: "run", module: name, timeoutMs: 60000 });
  await api.component("remove", { name, project: project.projectId });
  await api.component("remove", { name: "XlideAssert", project: project.projectId });
  await wait(400);
}, changing);

// The markup language's vocabulary creates a BARE INSTANCE of every control coclass and walks
// each one's type library - fourteen objects this door MAKES rather than borrows, which is a
// shape nothing else here covers. Named without a module on purpose: the Form entry's designer
// walk is the row above's business, and this one is about the instances. They are cached per
// kind, so the rounds after the first create nothing at all, and the row asks both halves of the
// question - did the first round give its instances back, and does asking again cost anything
// (route new 2026-08-16).
await repeat("reading the markup vocabulary", 0, async () => {
  await api.markupVocabulary();
}, changing);

await repeat("changing a setting", 0, async () => {
  const was = (await api.settings()).formatIndentSize;
  await api.settings({ formatIndentSize: was === 4 ? 2 : 4 });
  await api.settings({ formatIndentSize: was });
}, changing);

/*
 * WHAT THIS SUITE DELIBERATELY DOES NOT DO: force a collection and see whether Excel survives.
 *
 * That was tried, on 2026-08-07, and it is a false-negative machine. A route was added to collect
 * and drain the finalizers on demand, on the theory that it would turn the crash from something
 * that arrives hours later into something that arrives now. Measured against a build carrying the
 * real defect and 8,734 leaked wrappers pending, the drain reported completely clean and the host
 * lived. Releasing an apartment-threaded object from the finalizer thread is only SOMETIMES
 * fatal, which is exactly why the crash took a day to attribute in the first place.
 *
 * So no suite here forces one. An instrument that agrees with the code and disagrees with the
 * product is worse than no instrument, because it is believed; and forcing a collection is a smell
 * in any case. The counter above is deterministic, costs two interlocked increments, and reported
 * 441 leaked wrappers from a single call to `project()` on the same broken build. That is the
 * instrument.
 *
 * The `drainfinalizers` ROUTE does still exist, and this said it had been removed until 2026-08-09.
 * It came back under a narrower contract: not a check but a BISECTOR. Run one operation, call it,
 * and if the host dies then that operation made the wrapper - which collapses the delay that made
 * five crashes across two days look unrelated. It answers about the outcome, the host being alive
 * or not, and about nothing else. Nothing in the gate calls it, on purpose, and audit-routes.mjs
 * holds that on the record rather than in a comment.
 */
const atEnd = await held();
console.log(`\nresting live count afterwards: ${atEnd.wrappers}, handles ${atEnd.handles}`);

/*
 * THE HANDLE VERDICT, over the whole sweep rather than per row.
 *
 * Several hundred operations by this point. A leak of one handle per operation is hundreds;
 * Excel's own churn across the same stretch is tens. That is the separation a per-row check never
 * had, and it is the whole reason this assertion is here and not up there.
 */
const handlesGrew = atEnd.handles - atStart.handles;
const perOperation = handlesGrew / Math.max(1, totalRounds);

console.log(`handles across ${totalRounds} operations: ${handlesGrew >= 0 ? "+" : ""}${handlesGrew}`
  + ` (${perOperation.toFixed(3)} per operation)`);

/*
 * PROVEN BOTH WAYS, on 2026-08-07, because a check that has only ever passed is not a check.
 *
 *   clean build:   -4, -26 and +1 across three runs
 *   leaking build: +538 over 190 operations, 2.832 each, and it failed
 *
 * The sabotage was a kernel handle taken per request and never given back, which is the shape of
 * a real leak: something the process owns and does not return.
 *
 * AND THE FIRST ATTEMPT AT SABOTAGE IS THE MORE USEFUL RESULT. It leaked on ONE route, and the
 * suite passed: eight handles across 190 operations is 0.04 each, far under this threshold. So
 * the honest limit of this check is that it catches a leak on a path the sweep exercises OFTEN,
 * and is blind to one confined to a rarely-called route. That is a fair trade for an assertion
 * that never fires on Excel's own churn, but it should be known rather than discovered later by
 * somebody trusting it further than it goes.
 */
/*
 * ONE JUMP IS NOT A LEAK PER OPERATION.
 *
 * The aggregate above went on to fail twice on a clean build, and both times for the same reason:
 * a SINGLE row jumped by about 350 while every other row sat at zero. It was `renaming a component`
 * once and `dialogs` the next time - both rows that legitimately make windows, and a window is
 * handles. Divided over the whole sweep that one jump reads as 0.9 per operation, which is most of
 * the way to the threshold on its own (2026-08-09).
 *
 * A real leak of one handle per request cannot hide in one row: every row calls the door, so every
 * row grows in proportion to its rounds. That is the difference this measures. The largest single
 * row is set aside and the REST is judged - the sabotage that proved this check (+538 over 190
 * operations, 2.832 each) fails just as loudly with its biggest row removed, because the growth
 * was everywhere.
 *
 * The outlier is still named, because a row that opens 350 handles and does not give them back
 * within the run is worth a developer's attention even when it is not this defect.
 */
/*
 * AND THE JUMP DOES NOT ALWAYS LAND INSIDE A ROW.
 *
 * The same ~350-handle jump turned up a third way on 2026-10-09: BETWEEN rows, in none of them,
 * while every row's own delta summed to -30. Judged on the aggregate it read as 0.794 per
 * operation and failed a release gate on a build that three other sweeps passed. Every operation
 * this product performs happens inside a row, so a handle this product opened and never closed
 * shows up in a row's delta, and growth that no row saw is Excel's own. The rows' sum is what is
 * judged; the aggregate is still printed, because a jump is still worth a look.
 */
const worstRow = handleRows.reduce(
  (worst, row) => (row.handles > worst.handles ? row : worst),
  { what: "none", handles: 0, rounds: 0 });
const rowsGrowth = handleRows.reduce((sum, row) => sum + row.handles, 0);
const spreadGrowth = rowsGrowth - Math.max(0, worstRow.handles);
const spreadRounds = Math.max(1, totalRounds - worstRow.rounds);
const spreadPerOperation = spreadGrowth / spreadRounds;

if (worstRow.handles > 50 || handlesGrew - rowsGrowth > 50) {
  console.log(`     the largest single row is ${worstRow.what} at +${worstRow.handles};`
    + ` the rows together grew ${rowsGrowth >= 0 ? "+" : ""}${rowsGrowth}, and`
    + ` ${handlesGrew - rowsGrowth >= 0 ? "+" : ""}${handlesGrew - rowsGrowth} arrived between rows;`
    + ` the rest of the rows grew ${spreadGrowth >= 0 ? "+" : ""}${spreadGrowth}`
    + ` over ${spreadRounds} operations (${spreadPerOperation.toFixed(3)} each)`);
}

check(`the sweep gives back the handles it takes, over all ${totalRounds} operations`,
  spreadPerOperation < 0.5,
  `the rows grew by ${spreadGrowth} across ${spreadRounds} operations, ${spreadPerOperation.toFixed(3)} `
  + `each, with the largest single row (${worstRow.what}, +${worstRow.handles}) already set aside`
  + ` and ${handlesGrew - rowsGrowth} that arrived between rows left to Excel. `
  + "Excel's own churn over this stretch is tens, so a figure that scales with the operation count "
  + "is a handle this product opened and never closed. The per-row numbers above name which one.");

/*
 * GIVEN BACK AND ACTUALLY RELEASED MUST BE THE SAME NUMBER.
 *
 * This is the check that would have caught the defect every other check in this file missed for
 * the whole life of the product. `GiveBackWrapper` released with `(wrapper as IDisposable)?.
 * Dispose()`, and the wrapper StrategyBasedComWrappers hands back is a `ComObject`, which DOES
 * NOT IMPLEMENT IDisposable. The cast failed, `?.` swallowed it, and the counter incremented
 * anyway - so every wrapper this product ever took read as returned while its reference went to
 * the finalizer thread, where releasing an editor object FailFasts the host.
 *
 * Every row above passed throughout. Taken and given back were equal to the digit, the live count
 * sat at its resting 13, handles were flat. All true, and all measuring the INTENTION to release
 * rather than the release. Read `disposed: 0` against `givenBack: 1882` and there is nothing left
 * to argue about (2026-08-08, docs/com-wrapper-release.md).
 *
 * So the two are counted separately at the source and compared here. They can only diverge if a
 * wrapper is counted home without being released, which is the bug, exactly.
 */
const counters = await api.stats();
const notReleased = counters.comWrappersGivenBack - counters.comWrappersDisposed;
check("every wrapper given back was actually released",
  notReleased === 0,
  `${counters.comWrappersGivenBack} given back but only ${counters.comWrappersDisposed} released: `
  + `${notReleased} wrappers are counted home with their reference still held, and the finalizer `
  + "thread has them. This is the shape of the defect that killed Excel five times.");

process.exitCode = done();
