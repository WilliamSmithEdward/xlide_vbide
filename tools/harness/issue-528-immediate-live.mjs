// Live Excel verification for issue #528:
//   1. Design-mode `? Func()` prints Debug.Print output BEFORE the return value.
//   2. 200-line rollover in Immediate pane appends only 1 new line (no ~199-line replay).
//   3. Break-mode silent statement (`n = 20`) succeeds without read-warning, and `? 1 / 0`
//      dismisses the VBE error dialog and reports the error inline.

import { open, reporter, wait } from "./xlide-api.mjs";

const { check, done } = reporter();
const api = await open({});
const home = await api.projectHolding("Runner", { prefer: /DebugFixture/i });
const project = home ? await api.project(home.project) : await api.project();

const MODULE = "Helper";
const original = (await api.readModule(MODULE, project.projectId)).text ?? "";

const testCode = [
  "Option Explicit",
  "",
  "Public Sub SbTest1()",
  "    Dim i As Long",
  "    For i = 1 To 100",
  '        Debug.Print "RowNum" & i',
  "    Next i",
  "End Sub",
  "",
  "Public Sub SbTest2()",
  '    Debug.Print "RowNumEnd"',
  "End Sub",
  "",
  "Public Function Test1(ByVal n As Long) As Long",
  '    Debug.Print "working"',
  "    Test1 = n * 2",
  "End Function",
  "",
  "Public Sub BreakTarget()",
  "    Dim n As Long",
  "    n = 5",
  "    Debug.Print n",
  "End Sub",
].join("\r\n");

async function panelLines() {
  const lines = await api.ask(`[...document.querySelectorAll("#immediate-log > *")]
    .map((one) => ({ cls: one.className || "", text: (one.textContent || "").trim() }))`);
  return Array.isArray(lines) ? lines : [];
}

async function enterInPanel(expr) {
  await api.ask(`(() => {
    window.xlideBridge.shell.showImmediate();
    const input = window.xlideBridge.shell.immediateInput;
    input.setValue(${JSON.stringify(expr)});
    input.submit();
    return true;
  })()`);
}

try {
  await api.writeModule(MODULE, testCode, project.projectId);
  await wait(350);

  // 1. Design-mode `? Test1(4)`: `working` must appear BEFORE `8`.
  const fromOrder = (await panelLines()).length;
  await enterInPanel("? Test1(4)");
  await wait(1200);
  const orderLines = (await panelLines())
    .slice(fromOrder)
    .filter((l) => l.cls.includes("result"))
    .map((l) => l.text);
  const idxWorking = orderLines.findIndex((t) => t === "working");
  const idxEight = orderLines.findIndex((t) => t === "8");
  check(
    "Design-mode ? Test1(4) prints Debug.Print 'working' before return value '8'",
    idxWorking >= 0 && idxEight > idxWorking,
    JSON.stringify(orderLines),
  );

  // 2. 200-line rollover: run SbTest1 twice, then SbTest2 once -> only 1 new line appended.
  await api.immediate("SbTest1");
  await wait(700);
  await api.immediate("SbTest1");
  await wait(800);
  const beforeCount = (await panelLines()).length;
  await api.immediate("SbTest2");
  await wait(700);
  const afterLines = await panelLines();
  const added = afterLines.slice(beforeCount).filter((l) => l.cls.includes("result"));
  const lastText = added[added.length - 1]?.text ?? "";
  check(
    "200-line rollover appends only 1 new line ('RowNumEnd'), not ~199 replayed lines",
    added.length === 1 && lastText === "RowNumEnd",
    JSON.stringify({ beforeCount, afterCount: afterLines.length, addedCount: added.length, lastText }),
  );

  // 3. Break-mode silent statement (`n = 20`) + `? n` + `? 1 / 0`.
  await api.act("activate", { module: MODULE, project: project.projectId });
  await wait(250);
  await api.ask(`(() => { window.xlideBridge.toggleBreakpoint(22); return true; })()`);
  await wait(250);
  const runPromise = api.immediate("BreakTarget").catch(() => null);
  const deadline = Date.now() + 5000;
  while (Date.now() < deadline) {
    const mode = await api.ask(`document.getElementById('status-debug')?.dataset?.mode || ''`);
    if (mode === "break") break;
    await wait(100);
  }

  const silentAns = await api.immediate("n = 20");
  const readN = await api.immediate("? n");
  const divZero = await api.immediate("? 1 / 0");

  check(
    "Break-mode silent statement `n = 20` completes without read warning and updates `n` to 20",
    !silentAns.failed && (readN.text ?? "").trim() === "20",
    JSON.stringify({ silentAns, readN }),
  );
  check(
    "Break-mode `? 1 / 0` captures VBE error and dismisses dialog cleanly",
    Boolean(divZero.failed && /11|zero|division/i.test(divZero.text ?? "")),
    JSON.stringify(divZero),
  );
  await api.command("reset").catch(() => {});
  await runPromise;
} finally {
  await api.command("reset").catch(() => {});
  await wait(200);
  await api.command("clearAllBreakpoints").catch(() => {});
  await api.writeModule(MODULE, original, project.projectId).catch(() => {});
  await wait(250);
}

done();
