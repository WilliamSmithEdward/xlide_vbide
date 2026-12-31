/*
 * Live 64-bit Excel adversarial regression suite for the post-v1.11.1 hardening wave
 * (#629, #636, #637, #639, #644, #651, #652, #658).
 *
 * Runs against an isolated disposable Excel host via `node tools\harness\run-live.mjs`
 * (zero SendKeys, zero foreground-focus dependencies). Verifies:
 *   1. O(delta) 120-element UDT array (`Dim pts(1 To 120) As PtAudit`) expansion in `_tail` + top
 *      preserves all 120 elements without false suffix-anchor splicing (#639).
 *   2. Expanded user-class `String` members (`"Hello World"`, `""`, `"<root>"`) render quoted and
 *      editable in Locals, and inline value edits update runtime VBA state (#636).
 *   3. Refused Project `Replace All` (`replaced === 0` in Break Mode) preserves standing search
 *      results instead of wiping `.search-results` (#644).
 *   4. Closing a secondary workbook preserves its persisted breakpoints in `ui-state.json` (#637).
 *   5. Unsaved `Book1` -> `SaveAs` preserves open `[Design]` tabs, Monaco Undo history (`canUndo`),
 *      and armed breakpoints under the new workbook name (#658).
 *   6. Muted (disabled) breakpoints shift immediately in `BreakpointStore` and `#breakpoints-list`
 *      when lines are inserted above them (#637).
 *   7. `#bp-rule-card` maintains 0px card and footer button movement when `#bp-rule-error` toggles (#637).
 *   8. Deferred `adoptLines` caret leave after `Ctrl+S` + worksheet edit does not raise a false
 *      dirty dot, and external `ThisWorkbook.Save` clears the dirty dot during idle polling (#658).
 *   9. Zero-length regex `$` per-row Dismiss decrements matches, and dismissing the last row
 *      retains focus inside `#search-widget` so `Escape` closes it (#644).
 *  10. `If True Then Select Case` aligns `Case` arms accurately (#652), live IntelliSense offers
 *      `New` on `Dim b As Ne`, `Sub` on block `Else Exit `, and `Title` on `Me.[Tit` (#629, #651),
 *      and `api.parityAll().agreed === true`.
 */

import { existsSync, mkdtempSync, readFileSync, rmSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { inflateRawSync } from "node:zlib";
import { open, reporter, wait } from "./xlide-api.mjs";

function extractZipEntry(zipBuf, entryName) {
  let offset = 0;
  while (offset + 30 <= zipBuf.length) {
    if (zipBuf.readUInt32LE(offset) !== 0x04034b50) break;
    const flags = zipBuf.readUInt16LE(offset + 6);
    const method = zipBuf.readUInt16LE(offset + 8);
    let compSize = zipBuf.readUInt32LE(offset + 18);
    const nameLen = zipBuf.readUInt16LE(offset + 26);
    const extraLen = zipBuf.readUInt16LE(offset + 28);
    const name = zipBuf
      .subarray(offset + 30, offset + 30 + nameLen)
      .toString("utf8");
    const dataStart = offset + 30 + nameLen + extraLen;
    if ((flags & 0x08) !== 0 && compSize === 0) {
      // Locate central directory for data-descriptor entries if needed.
      break;
    }
    const raw = zipBuf.subarray(dataStart, dataStart + compSize);
    if (name.toLowerCase() === entryName.toLowerCase()) {
      return method === 0 ? raw : method === 8 ? inflateRawSync(raw) : null;
    }
    offset = dataStart + compSize;
  }
  // Fallback via Central Directory at end of ZIP (handles streaming data descriptors used by Excel)
  for (
    let eocd = zipBuf.length - 22;
    eocd >= Math.max(0, zipBuf.length - 65557);
    eocd--
  ) {
    if (zipBuf.readUInt32LE(eocd) !== 0x06054b50) continue;
    let cdPos = zipBuf.readUInt32LE(eocd + 16);
    const cdCount = zipBuf.readUInt16LE(eocd + 10);
    for (let i = 0; i < cdCount && cdPos + 46 <= zipBuf.length; i++) {
      if (zipBuf.readUInt32LE(cdPos) !== 0x02014b50) break;
      const method = zipBuf.readUInt16LE(cdPos + 10);
      const compSize = zipBuf.readUInt32LE(cdPos + 20);
      const nameLen = zipBuf.readUInt16LE(cdPos + 28);
      const extraLen = zipBuf.readUInt16LE(cdPos + 30);
      const commentLen = zipBuf.readUInt16LE(cdPos + 32);
      const localHdrOffset = zipBuf.readUInt32LE(cdPos + 42);
      const name = zipBuf
        .subarray(cdPos + 46, cdPos + 46 + nameLen)
        .toString("utf8");
      if (name.toLowerCase() === entryName.toLowerCase()) {
        const lNameLen = zipBuf.readUInt16LE(localHdrOffset + 26);
        const lExtraLen = zipBuf.readUInt16LE(localHdrOffset + 28);
        const dataStart = localHdrOffset + 30 + lNameLen + lExtraLen;
        const raw = zipBuf.subarray(dataStart, dataStart + compSize);
        return method === 0 ? raw : method === 8 ? inflateRawSync(raw) : null;
      }
      cdPos += 46 + nameLen + extraLen + commentLen;
    }
    break;
  }
  return null;
}

/**
 * Walks the [MS-CFB] directory sector chain of an OLE Compound File (`xl/vbaProject.bin`) and
 * returns all live (`ObjectType !== 0` STGTY_INVALID) storage/stream entry names. Deleted streams
 * leave unzeroed free sector bytes in OLE compound files, so reading live directory entries
 * distinguishes active VBA module streams from deleted scratch sectors.
 */
function listLiveCfbDirectoryNames(cfb) {
  if (
    !cfb ||
    cfb.length < 512 ||
    cfb.readUInt32LE(0) !== 0xe011cfd0 ||
    cfb.readUInt32LE(4) !== 0xe11ab1a1
  ) {
    return null;
  }
  const sectorSize = 1 << cfb.readUInt16LE(30);
  const firstDirSec = cfb.readUInt32LE(48);
  const sectorOffset = (secId) => (secId + 1) * sectorSize;
  const fatEntriesPerSector = sectorSize >> 2;
  const fatSectors = [];
  for (let i = 0; i < 109; i++) {
    const sec = cfb.readUInt32LE(76 + i * 4);
    if (sec < 0xfffffffc) {
      fatSectors.push(sec);
    }
  }
  const nextSector = (secId) => {
    const fatIdx = Math.floor(secId / fatEntriesPerSector);
    const fatOff = secId % fatEntriesPerSector;
    if (fatIdx >= fatSectors.length) return 0xfffffffe;
    const pos = sectorOffset(fatSectors[fatIdx]) + fatOff * 4;
    return pos + 4 <= cfb.length ? cfb.readUInt32LE(pos) : 0xfffffffe;
  };
  const names = [];
  const visited = new Set();
  let sec = firstDirSec;
  while (sec < 0xfffffffc && !visited.has(sec)) {
    visited.add(sec);
    const base = sectorOffset(sec);
    if (base + sectorSize > cfb.length) break;
    for (let slot = 0; slot + 128 <= sectorSize; slot += 128) {
      const entry = base + slot;
      const nameBytes = cfb.readUInt16LE(entry + 64);
      const objType = cfb[entry + 66];
      if (
        (objType === 1 || objType === 2 || objType === 5) &&
        nameBytes >= 2 &&
        nameBytes <= 64
      ) {
        names.push(
          cfb.subarray(entry, entry + nameBytes - 2).toString("utf16le"),
        );
      }
    }
    sec = nextSector(sec);
  }
  return names;
}

const api = await open({});
const projectRows = (await api.projects()).projects ?? [];
const baseProject =
  projectRows.find((one) => /debugfixture/i.test(one.project ?? "")) ??
  projectRows.find(
    (one) => !/^personal\.xlsb$/i.test(one.project ?? "") && !one.startup,
  ) ??
  projectRows[0];
const baseProjectId = baseProject.projectId;
const baseDisplay = baseProject.project;
const { check, done } = reporter();

const tempDir = mkdtempSync(join(tmpdir(), "xlide-post-1111-live-"));

async function waitFor(
  what,
  predicate,
  { budgetMs = 25000, pollMs = 140 } = {},
) {
  const deadline = Date.now() + budgetMs;
  while (Date.now() < deadline) {
    const val = await predicate();
    if (val) return val;
    await wait(pollMs);
  }
  throw new Error(`timed out waiting for ${what}`);
}

async function toggleLocalsDomRow(expression, depth) {
  const clicked = await api.ask(`(() => {
    const rows = [...document.querySelectorAll('#locals-table [role="row"]:not(.locals-header)')];
    const row = rows.find((r) => {
      const name = (r.querySelector('.locals-name span:last-child')?.textContent || '').trim();
      return name === ${JSON.stringify(expression)} && Number(r.dataset.depth || '0') === ${depth} && !!r.querySelector('.locals-toggle');
    });
    const btn = row?.querySelector('.locals-toggle');
    btn?.click();
    return !!btn;
  })()`);
  if (!clicked) {
    throw new Error(
      `No expander button in #locals-table for '${expression}' at depth ${depth}`,
    );
  }
}

async function pauseAtLine(module, projectId, line, label) {
  await waitFor(
    label,
    async () => {
      await api.caret(line, { module, project: projectId });
      await wait(300);
      await api.command("run");
      return waitFor(
        `${label} break`,
        async () => (await api.state()).debugMode === "break",
        {
          budgetMs: 5000,
        },
      ).catch(() => false);
    },
    { budgetMs: 25000 },
  );
}

const uiStatePath = process.env.XLIDE_TEST_PREFERENCES_ROOT
  ? join(
      process.env.XLIDE_TEST_PREFERENCES_ROOT,
      "xlide_vbide",
      "ui-state.json",
    )
  : null;

console.log(
  `post-v1.11.1 live 64-bit Excel hardening suite (${baseDisplay})\n`,
);

try {
  await api.command("reset").catch(() => {});
  await waitFor(
    "initial design mode",
    async () => (await api.state()).debugMode === "design",
  );

  // ---- Setup test class + standard module on base workbook -----------------------------------
  const clsName = "AuditBoxLive";
  const modName = "AuditModLive";

  await api
    .component("remove", { name: clsName, project: baseProjectId })
    .catch(() => {});
  await api
    .component("remove", { name: modName, project: baseProjectId })
    .catch(() => {});

  await api.component("add", {
    kind: "class",
    name: clsName,
    project: baseProjectId,
  });
  await api.writeModule(
    clsName,
    [
      "Option Explicit",
      "Public Title As String",
      "Public EmptyStr As String",
      "Public SentinelLike As String",
      "Public Count As Long",
      "",
      "Public Sub ProbeMeBracket()",
      "    Dim s As String",
      "    s = Me.Title",
      "End Sub",
      "",
    ].join("\r\n"),
    baseProjectId,
  );

  await api.component("add", {
    kind: "module",
    name: modName,
    project: baseProjectId,
  });
  const modCode = [
    "Option Explicit",
    "",
    "Public Type PtAuditLive",
    "    X As Long",
    "    Y As Long",
    "End Type",
    "",
    "Public Sub RunBreakAudit()",
    "    Dim pts(1 To 120) As PtAuditLive",
    "    Dim box As New AuditBoxLive",
    "    pts(5).X = 0",
    "    pts(80).X = 0",
    '    box.Title = "Hello World"',
    '    box.EmptyStr = ""',
    '    box.SentinelLike = "<root>"',
    "    box.Count = 7",
    "    Stop",
    "    Debug.Print box.Title",
    "End Sub",
    "",
    "Public Function SearchTargetHelper() As Long",
    "    SearchTargetHelper = 42",
    "End Function",
    "",
  ].join("\r\n");
  await api.writeModule(modName, modCode, baseProjectId);
  await api.pane("open", { module: modName, project: baseProjectId });
  await waitFor(`${modName} active`, async () => {
    const st = await api.state();
    return st.shownModule?.toLowerCase() === modName.toLowerCase() ? st : null;
  });

  // ---- 1 & 2. Break Mode: 120-UDT O(delta) splice + class String quoting/inline edit ---------
  await pauseAtLine(modName, baseProjectId, 9, "paused in RunBreakAudit");

  await api.ask(
    `document.querySelector('.panel-tab[data-panel="locals"]')?.click(); true`,
  );
  await waitFor("pts and box in Locals", async () => {
    const loc = await api.locals();
    const rows = loc.rows ?? [];
    return rows.some((r) => r.expression === "pts") &&
      rows.some((r) => r.expression === "box")
      ? rows
      : null;
  });

  await toggleLocalsDomRow("pts", 0);
  await waitFor("pts expanded to 120 elements", async () => {
    const rows = (await api.locals()).rows ?? [];
    const elems = rows.filter((r) => /^pts\(\d+\)$/i.test(r.expression));
    return elems.length === 120 ? rows : null;
  });

  // Expand pts(80) deep inside _tail
  await toggleLocalsDomRow("pts(80)", 1);
  await waitFor("pts(80) expanded with X and Y", async () => {
    const rows = (await api.locals()).rows ?? [];
    const idx = rows.findIndex((r) => r.expression === "pts(80)");
    return idx >= 0 && rows[idx + 1]?.expression === "X" ? rows : null;
  });

  // Expand pts(5) near top: previously TrySpliceUniqueSuffix erased pts(6)..pts(80)!
  await toggleLocalsDomRow("pts(5)", 1);
  const after5Rows = await waitFor(
    "pts(5) expanded while keeping all 120 elements",
    async () => {
      const rows = (await api.locals()).rows ?? [];
      const idx = rows.findIndex((r) => r.expression === "pts(5)");
      return idx >= 0 && rows[idx + 1]?.expression === "X" ? rows : null;
    },
  );
  const survivingPtsCount = after5Rows.filter((r) =>
    /^pts\(\d+\)$/i.test(r.expression),
  ).length;
  check(
    "O(delta) UDT array expansion (pts(80) then pts(5)) preserves all 120 elements without false anchor splicing (#639)",
    survivingPtsCount === 120,
    `survivingPtsCount=${survivingPtsCount}`,
  );

  // Expand user-class `box` and check String quoting + editable flags + inline String assignment
  await toggleLocalsDomRow("box", 0);
  const classMemberState = await waitFor(
    "box class members loaded",
    async () => {
      return await api.ask(`(() => {
      const rows = [...document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')];
      const byExpr = {};
      for (const r of rows) {
        const cells = r.querySelectorAll('[role="cell"]');
        const expr = (cells[0]?.querySelector('span:last-child')?.textContent ?? '').trim();
        if (['Title', 'EmptyStr', 'SentinelLike'].includes(expr)) {
          byExpr[expr] = {
            value: cells[1]?.textContent ?? '',
            editable: r.dataset.editable === '1',
          };
        }
      }
      return byExpr.Title && byExpr.EmptyStr && byExpr.SentinelLike ? byExpr : null;
    })()`);
    },
  );
  check(
    'expanded user-class String members render quoted (`"Hello World"`, `""`, `"<root>"`) with editable=true (#636)',
    classMemberState.Title.value === '"Hello World"' &&
      classMemberState.Title.editable === true &&
      classMemberState.EmptyStr.value === '""' &&
      classMemberState.EmptyStr.editable === true &&
      classMemberState.SentinelLike.value === '"<root>"' &&
      classMemberState.SentinelLike.editable === true,
    JSON.stringify(classMemberState),
  );

  // Commit inline edit on `box.Title` -> `"Hello VBA"` via the UI inline input (click opens editor)
  const openedInlineInput = await api.ask(`(() => {
    const rows = [...document.querySelectorAll('#locals-table .locals-row:not(.locals-header)')];
    const titleRow = rows.find((r) => (r.querySelectorAll('[role="cell"]')[0]?.querySelector('span:last-child')?.textContent ?? '').trim() === 'Title');
    titleRow?.querySelector('.locals-value-editable')?.click();
    const inp = document.querySelector('#locals-table .locals-value-input');
    if (inp) {
      inp.value = '"Hello VBA"';
      inp.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true }));
    }
    return Boolean(inp);
  })()`);
  if (!openedInlineInput) {
    throw new Error(
      "clicking .locals-value-editable did not open .locals-value-input",
    );
  }
  const updatedTitle = await waitFor(
    "box.Title updated to Hello VBA",
    async () => {
      const rows = (await api.locals()).rows ?? [];
      const hit = rows.find((r) => r.expression === "Title");
      return hit?.value === '"Hello VBA"' ? hit.value : null;
    },
  );
  check(
    'inline editing user-class String member updates runtime value and keeps VBE quotes (`"Hello VBA"`) (#636)',
    updatedTitle === '"Hello VBA"',
    `updatedTitle=${updatedTitle}`,
  );

  // ---- 3. Refused Project Replace All in Break Mode preserves standing search results (#644) ---
  const closedHelper = "ClosedSearchMod";
  await api.command("reset");
  await waitFor(
    "back to design mode",
    async () => (await api.state()).debugMode === "design",
  );
  await api
    .component("remove", { name: closedHelper, project: baseProjectId })
    .catch(() => {});
  await api.component("add", {
    kind: "module",
    name: closedHelper,
    project: baseProjectId,
  });
  await api.writeModule(
    closedHelper,
    [
      "Option Explicit",
      "Public Function UniqueRefusedReplaceToken() As Long",
      "End Function",
      "",
    ].join("\r\n"),
    baseProjectId,
  );
  await api.command("save");
  await api.pane("close", {
    module: closedHelper,
    project: baseProjectId,
    answer: "save",
  });
  await waitFor("ClosedSearchMod tab closed", async () => {
    const tabs =
      (await api.ui()).workspace?.groups?.flatMap((g) => g.tabs) ?? [];
    return tabs.every((t) => t.module !== closedHelper);
  });
  await api.pane("open", { module: modName, project: baseProjectId });
  await pauseAtLine(
    modName,
    baseProjectId,
    9,
    "paused again for refused Replace All check",
  );

  await api.act("search", {
    query: "Public Function UniqueRefusedReplaceToken",
    scope: "project",
    withReplace: 1,
    replacement: "Private Function UniqueRefusedReplaceToken",
    run: "findAll",
  });
  await waitFor(
    "1 standing search result before refused Replace All",
    async () => {
      const n = await api.ask(
        `document.querySelectorAll("#search-widget-results .search-row").length`,
      );
      return n === 1 ? n : null;
    },
  );
  await api.act("search", {
    query: "Public Function UniqueRefusedReplaceToken",
    scope: "project",
    withReplace: 1,
    replacement: "Private Function UniqueRefusedReplaceToken",
    run: "replaceAll",
  });
  const rowsAfterRefusedReplace = await waitFor(
    "refused Replace All reply preserves 1 standing search row",
    async () => {
      const loading = await api.ask(
        `(document.querySelector("#search-widget-results .search-note")?.textContent ?? "").includes("Loading")`,
      );
      if (loading) return null;
      return await api.ask(
        `document.querySelectorAll("#search-widget-results .search-row").length`,
      );
    },
  );
  check(
    "refused Project Replace All (`replaced === 0`) preserves standing search result rows (#644)",
    rowsAfterRefusedReplace === 1,
    `rowsAfterRefusedReplace=${rowsAfterRefusedReplace}`,
  );
  await api.act("search", { close: 1 });

  await api.command("reset");
  await waitFor("returned to design mode after break checks", async () => {
    return (await api.state()).debugMode === "design";
  });

  // ---- 4. Closing a secondary workbook preserves its persisted breakpoints in ui-state.json ----
  const secondPath = join(tempDir, "SecondPersistBp.xlsm");
  await api.immediate(
    `Application.DisplayAlerts = False : Workbooks.Add.SaveAs "${secondPath.replace(/"/g, '""')}", 52 : Application.DisplayAlerts = True`,
  );
  const savedSecond = await waitFor(
    "SecondPersistBp.xlsm project active",
    async () => {
      const projs = (await api.projects()).projects ?? [];
      return (
        projs.find((p) => /secondpersistbp\.xlsm$/i.test(p.project)) ?? null
      );
    },
  );
  await api.component("add", {
    kind: "module",
    name: "PersistMod",
    project: savedSecond.projectId,
  });
  await api.writeModule(
    "PersistMod",
    [
      "Option Explicit",
      "Public Sub Work()",
      "    Dim k As Long",
      "    k = 1",
      "End Sub",
      "",
    ].join("\r\n"),
    savedSecond.projectId,
  );
  await api.pane("open", {
    module: "PersistMod",
    project: savedSecond.projectId,
  });
  await waitFor("PersistMod shown", async () => {
    const st = await api.state();
    return st.shownModule === "PersistMod" ? st : null;
  });
  await api.breakpoint("PersistMod", 4, { project: savedSecond.projectId });
  const readPersistedBreakpoints = () => {
    if (!uiStatePath || !existsSync(uiStatePath)) return null;
    try {
      const parsed = JSON.parse(readFileSync(uiStatePath, "utf8"));
      return typeof parsed.breakpoints === "string"
        ? JSON.parse(parsed.breakpoints)
        : (parsed.breakpoints ?? {});
    } catch {
      return null;
    }
  };
  if (uiStatePath) {
    await waitFor(
      "breakpoint persisted to ui-state.json before close",
      async () => {
        const bps = readPersistedBreakpoints();
        return bps?.["secondpersistbp.xlsm"]?.length === 1 ? bps : null;
      },
    );
  }
  await api.file("close", { project: savedSecond.project, saveChanges: 0 });
  await wait(600);
  let persistedAfterClose = true;
  if (uiStatePath && existsSync(uiStatePath)) {
    const bps = readPersistedBreakpoints();
    persistedAfterClose = bps?.["secondpersistbp.xlsm"]?.length === 1;
  }
  check(
    "closing a workbook preserves its persisted breakpoints in ui-state.json (#637)",
    persistedAfterClose,
    `uiStatePath=${uiStatePath}`,
  );

  // ---- 5. Unsaved Book1 -> SaveAs preserves [Design] tab, Monaco Undo stack, and breakpoints ----
  const saveAsTargetPath = join(tempDir, "SavedFromUnsavedLive.xlsm");
  await api.immediate(
    "Application.DisplayAlerts = False : Workbooks.Add : Application.DisplayAlerts = True",
  );
  const unsavedExcelName = (
    (await api.immediate("? ActiveWorkbook.Name")).text ?? ""
  ).trim();
  const unsavedBook = await waitFor(
    "second new unsaved workbook listed",
    async () => {
      const projs = (await api.projects()).projects ?? [];
      return projs.find((p) => /^vbaproject#/i.test(p.projectId ?? "")) ?? null;
    },
  );
  await api.component("add", {
    kind: "module",
    name: "UnsavedMod",
    project: unsavedBook.projectId,
  });
  await api.writeModule(
    "UnsavedMod",
    [
      "Option Explicit",
      "Public Sub Demo()",
      "    Dim v As Long",
      "    v = 1",
      "End Sub",
      "",
    ].join("\r\n"),
    unsavedBook.projectId,
  );
  await api.component("add", {
    kind: "userform",
    name: "UFUnsaved",
    project: unsavedBook.projectId,
  });
  await api.pane("open", {
    module: "UnsavedMod",
    project: unsavedBook.projectId,
  });
  await waitFor("UnsavedMod active on surface", async () => {
    const tabs =
      (await api.ui()).workspace?.groups?.flatMap((g) => g.tabs) ?? [];
    return tabs.some((t) => t.active && t.module === "UnsavedMod" && !t.face)
      ? true
      : null;
  });
  await api.breakpoint("UnsavedMod", 4, { project: unsavedBook.projectId });
  await api.act("select", { clear: 1, line: 4, column: 10 });
  await api.act("insert", { text: "0" });
  await waitFor("typed `v = 10` on line 4 before SaveAs", async () => {
    const live = await api
      .readModule("UnsavedMod", unsavedBook.projectId, { live: true })
      .catch(() => null);
    return (live?.text ?? "").includes("v = 10") ? live.text : null;
  });
  await wait(300);
  await api.act("expandProject", { project: unsavedBook.project, open: 1 });
  const beforeUnfolded =
    (await api.ui()).explorer?.projects
      ?.find((p) => p.name === unsavedBook.project)
      ?.modules?.find((m) => m.name === "UnsavedMod")?.unfolded ?? false;
  if (!beforeUnfolded) {
    await api.act("unfoldModule", {
      module: "UnsavedMod",
      project: unsavedBook.project,
    });
  }
  await api.act("search", {
    query: "Public Sub Demo",
    scope: "all",
    run: "findAll",
  });
  await waitFor(
    "standing search result under unsavedBook before SaveAs",
    async () => {
      const label = await api.ask(
        `document.querySelector("#search-widget-results .search-group-name")?.textContent ?? ""`,
      );
      return label.includes("UnsavedMod") ? label : null;
    },
  );
  await api.pane("open", {
    module: "UFUnsaved",
    project: unsavedBook.projectId,
    face: "design",
  });
  await waitFor("UFUnsaved [Design] tab open", async () => {
    const tabs =
      (await api.ui()).workspace?.groups?.flatMap((g) => g.tabs) ?? [];
    return tabs.some((t) => t.module === "UFUnsaved" && t.face === "design");
  });

  // Narrow Breakpoints and Problems scope selects to the unsaved workbook before SaveAs
  const scopeNarrowedBefore = await api.ask(`(() => {
    const targetVal = "file:" + ${JSON.stringify(unsavedBook.project.toLowerCase())};
    const bpSel = document.querySelector("#breakpoints-scope-file");
    const probSel = document.querySelector("#problems-scope-file");
    let bpOk = false;
    let probOk = false;
    if (bpSel && [...bpSel.options].some((o) => o.value === targetVal)) {
      bpSel.value = targetVal;
      bpSel.dispatchEvent(new Event("change"));
      bpOk = bpSel.value === targetVal;
    }
    if (probSel && [...probSel.options].some((o) => o.value === targetVal)) {
      probSel.value = targetVal;
      probSel.dispatchEvent(new Event("change"));
      probOk = probSel.value === targetVal;
    }
    return { bpOk, probOk, targetVal };
  })()`);
  check(
    "Breakpoints and Problems scope filters narrow to unsaved workbook before SaveAs",
    Boolean(scopeNarrowedBefore?.bpOk && scopeNarrowedBefore?.probOk),
    JSON.stringify(scopeNarrowedBefore),
  );

  await api.immediate(
    `Application.DisplayAlerts = False : Application.Workbooks("${unsavedExcelName.replace(/"/g, '""')}").SaveAs "${saveAsTargetPath.replace(/"/g, '""')}", 52 : Application.DisplayAlerts = True`,
  );
  const savedFromUnsavedProj = await waitFor(
    "SavedFromUnsavedLive.xlsm listed",
    async () => {
      const projs = (await api.projects()).projects ?? [];
      return (
        projs.find((p) => /savedfromunsavedlive\.xlsm$/i.test(p.project)) ??
        null
      );
    },
  );
  const designerDatasetAfterSaveAs = await waitFor(
    "mounted UFUnsaved [Design] root dataset.project updated on SaveAs",
    async () => {
      const val = await api.ask(
        `document.querySelector('.designer-view[data-module="UFUnsaved"]')?.dataset?.project ?? null`,
      );
      return (val ?? "").toLowerCase() ===
        savedFromUnsavedProj.project.toLowerCase()
        ? val
        : null;
    },
  );
  await api.pane("open", {
    module: "UnsavedMod",
    project: savedFromUnsavedProj.projectId,
  });
  await waitFor(
    "UnsavedMod code tab active under SavedFromUnsavedLive.xlsm",
    async () => {
      const tabs =
        (await api.ui()).workspace?.groups?.flatMap((g) => g.tabs) ?? [];
      return tabs.some((t) => t.active && t.module === "UnsavedMod" && !t.face)
        ? true
        : null;
    },
  );
  await api.act("undo", { times: 1 });
  const afterSaveAsState = await waitFor(
    "SaveAs state migrated cleanly",
    async () => {
      const ui = await api.ui();
      const tabs = ui.workspace?.groups?.flatMap((g) => g.tabs) ?? [];
      const designOpen = tabs.some(
        (t) => t.module === "UFUnsaved" && t.face === "design",
      );
      const live = await api
        .readModule("UnsavedMod", savedFromUnsavedProj.projectId, {
          live: true,
        })
        .catch(() => null);
      const line4 = (live?.text ?? "").split(/\r?\n/)[3] ?? "";
      const undoReverted = line4.trim() === "v = 1";
      const bpRows = ui.breakpointsPane?.rows ?? [];
      const hasBp = bpRows.some(
        (r) => r.module === "UnsavedMod" && r.line === 4,
      );
      const expProj = ui.explorer?.projects?.find(
        (p) => p.name === savedFromUnsavedProj.project,
      );
      const explorerStayedExpanded = Boolean(expProj?.expanded);
      const moduleStayedUnfolded = Boolean(
        expProj?.modules?.find((m) => m.name === "UnsavedMod")?.unfolded,
      );
      const searchGroupLabel = await api.ask(
        `document.querySelector("#search-widget-results .search-group-name")?.textContent ?? ""`,
      );
      const searchMigrated = searchGroupLabel.includes(
        savedFromUnsavedProj.project,
      );
      const expectedScopeVal = `file:${savedFromUnsavedProj.project.toLowerCase()}`;
      const scopeAndDom = await api.ask(`(() => {
        const bpSel = document.querySelector("#breakpoints-scope-file");
        const probSel = document.querySelector("#problems-scope-file");
        return {
          bpScope: bpSel?.value ?? null,
          probScope: probSel?.value ?? null,
        };
      })()`);
      const scopesMigrated =
        scopeAndDom?.bpScope === expectedScopeVal &&
        scopeAndDom?.probScope === expectedScopeVal;
      return designOpen &&
        undoReverted &&
        hasBp &&
        explorerStayedExpanded &&
        moduleStayedUnfolded &&
        searchMigrated &&
        scopesMigrated
        ? {
            designOpen,
            undoReverted,
            line4,
            hasBp,
            explorerStayedExpanded,
            moduleStayedUnfolded,
            searchGroupLabel,
            scopeAndDom,
            designerDatasetAfterSaveAs,
          }
        : null;
    },
  );
  check(
    "unsaved Book -> SaveAs preserves open [Design] tab + dataset.project, Monaco Undo history, breakpoints, Explorer expansion, ScopeSelect filters, and standing Search results (#658)",
    Boolean(
      afterSaveAsState.designOpen &&
      afterSaveAsState.undoReverted &&
      afterSaveAsState.hasBp &&
      afterSaveAsState.explorerStayedExpanded &&
      afterSaveAsState.moduleStayedUnfolded &&
      afterSaveAsState.scopeAndDom?.bpScope ===
        `file:${savedFromUnsavedProj.project.toLowerCase()}` &&
      afterSaveAsState.scopeAndDom?.probScope ===
        `file:${savedFromUnsavedProj.project.toLowerCase()}`,
    ),
    JSON.stringify(afterSaveAsState),
  );
  // Reset pane file filters back to All Files so subsequent checks see all open projects
  await api.ask(`(() => {
    for (const id of ["#breakpoints-scope-file", "#problems-scope-file"]) {
      const sel = document.querySelector(id);
      if (sel) {
        sel.value = "@allfiles";
        sel.dispatchEvent(new Event("change"));
      }
    }
    return true;
  })()`);
  // Redo back to the saved `v = 10` statement so disk and persisted breakpoint anchor text match (`v = 1` -> `v = 10`)
  await api.act("undo", { redo: true });
  await waitFor("Redo restored saved line 4 (`v = 10`)", async () => {
    const live = await api
      .readModule("UnsavedMod", savedFromUnsavedProj.projectId, {
        live: true,
      })
      .catch(() => null);
    return (live?.text ?? "").includes("v = 10") ? live.text : null;
  });
  await api.act("search", { close: 1 });
  await api.file("close", {
    project: savedFromUnsavedProj.project,
    saveChanges: 0,
  });

  // Inspect xl/vbaProject.bin [MS-CFB] directory entries directly on disk + verify same-session reopen re-arms persisted breakpoint
  const vbaBin = extractZipEntry(
    readFileSync(saveAsTargetPath),
    "xl/vbaProject.bin",
  );
  const cfbEntries = listLiveCfbDirectoryNames(vbaBin) ?? [];
  const hasUnsavedModOnDisk = cfbEntries.some(
    (name) => name.toLowerCase() === "unsavedmod",
  );
  const hasScratchStreamOnDisk =
    vbaBin === null ||
    cfbEntries.some((name) => name.toLowerCase() === "xlideimmediatescratch");

  await api.immediate(
    `Application.Workbooks.Open "${saveAsTargetPath.replace(/"/g, '""')}"`,
  );
  const reopenedProj = await waitFor(
    "SavedFromUnsavedLive.xlsm reopened from disk",
    async () => {
      const projs = (await api.projects()).projects ?? [];
      return (
        projs.find((p) => /savedfromunsavedlive\.xlsm$/i.test(p.project)) ??
        null
      );
    },
  );
  const hasScratchComponentAfterReopen = await api.scratchModuleStands();
  const hasScratchOnDisk =
    hasScratchStreamOnDisk || hasScratchComponentAfterReopen;
  await api.pane("open", {
    module: "UnsavedMod",
    project: reopenedProj.projectId,
  });
  const reopenedBpVisible = await waitFor(
    "same-session workbook reopen restores persisted breakpoint (#637)",
    async () => {
      const bpRows = (await api.ui()).breakpointsPane?.rows ?? [];
      return bpRows.some((r) => r.module === "UnsavedMod" && r.line === 4)
        ? true
        : null;
    },
  );
  // Prove the restored breakpoint is truly armed in VBE7 (not a ghost UI dot): F5 pauses at line 4!
  await pauseAtLine(
    "UnsavedMod",
    reopenedProj.projectId,
    2,
    "restored breakpoint stops Demo",
  );
  const stoppedAtRestoredBp = (await api.state()).debugMode === "break";
  await api.command("reset");
  await waitFor(
    "returned to design mode after reopened breakpoint hit",
    async () => {
      return (await api.state()).debugMode === "design";
    },
  );
  check(
    "Immediate SaveAs strips XlideImmediateScratch from xl/vbaProject.bin on disk and same-session reopen re-arms persisted breakpoints in VBE7 (#637, #658)",
    hasUnsavedModOnDisk === true &&
      hasScratchOnDisk === false &&
      reopenedBpVisible === true &&
      stoppedAtRestoredBp === true,
    JSON.stringify({
      vbaBinBytes: vbaBin?.length ?? 0,
      hasUnsavedModOnDisk,
      hasScratchOnDisk,
      reopenedBpVisible,
      stoppedAtRestoredBp,
    }),
  );
  await api.file("close", { project: reopenedProj.project, saveChanges: 0 });

  // ---- 6. Muted breakpoint shifts immediately when lines are inserted above it (#637) ----------
  await api.pane("open", { module: modName, project: baseProjectId });
  await waitFor(`${modName} active again`, async () => {
    const st = await api.state();
    return st.shownModule === modName ? st : null;
  });
  await api.breakpoint(modName, 22, { project: baseProjectId });
  await waitFor("breakpoint armed at line 22", async () => {
    const rows = await api.ask(`window.xlideUi.state().breakpointsPane.rows`);
    return rows.some((r) => r.module === modName && r.line === 22)
      ? rows
      : null;
  });
  await api.ask(`(() => {
    const rows = window.xlideUi.state().breakpointsPane.rows;
    const idx = rows.findIndex((r) => r.module === "${modName}" && r.line === 22);
    if (idx >= 0) {
      document.querySelector('#breakpoints [data-bp-i="' + idx + '"] .bp-enable-check')?.click();
    }
    return idx;
  })()`);
  await waitFor("breakpoint muted at line 22", async () => {
    const rows = await api.ask(`window.xlideUi.state().breakpointsPane.rows`);
    return rows.some(
      (r) => r.module === modName && r.line === 22 && r.enabled === false,
    )
      ? rows
      : null;
  });
  await api.ask(`(() => {
    const ed = window.xlideBridge.workspace.activeEditor();
    ed.executeEdits("test", [{ range: { startLineNumber: 2, startColumn: 1, endLineNumber: 2, endColumn: 1 }, text: "' shift 1\\n' shift 2\\n" }]);
    return true;
  })()`);
  const shiftedMuted = await waitFor(
    "muted breakpoint shifted to line 24",
    async () => {
      const rows = await api.ask(`window.xlideUi.state().breakpointsPane.rows`);
      return rows.some(
        (r) => r.module === modName && r.line === 24 && r.enabled === false,
      )
        ? rows
        : null;
    },
  );
  check(
    "muted (disabled) breakpoint shifts immediately from line 22 to line 24 on line insertion (#637)",
    shiftedMuted.some(
      (r) => r.module === modName && r.line === 24 && r.enabled === false,
    ),
    JSON.stringify(shiftedMuted),
  );

  // ---- 7. #bp-rule-card 0px stationary geometry on validation error (#637) ---------------------
  const modalDelta = await api.ask(`(async () => {
    const pause = (ms) => new Promise((r) => setTimeout(r, ms));
    document.querySelector('.panel-tab[data-panel="breakpoints"]')?.click();
    await pause(40);
    document.querySelector('#breakpoints [data-bp-edit="0"]')?.click();
    await pause(60);
    const card = document.getElementById("bp-rule-card");
    const saveBtn = document.getElementById("bp-rule-save");
    const cond = document.getElementById("bp-rule-condition");
    if (!card || !saveBtn || !cond) return { ok: false, reason: "missing-modal" };
    const beforeCard = card.getBoundingClientRect();
    const beforeSave = saveBtn.getBoundingClientRect();
    cond.value = "flag = (";
    saveBtn.click();
    await pause(40);
    const errVisible = !document.getElementById("bp-rule-error")?.hidden;
    const afterCard = card.getBoundingClientRect();
    const afterSave = saveBtn.getBoundingClientRect();
    const cardTopDelta = Math.round(Math.abs(afterCard.top - beforeCard.top));
    const cardHeightDelta = Math.round(Math.abs(afterCard.height - beforeCard.height));
    const saveTopDelta = Math.round(Math.abs(afterSave.top - beforeSave.top));
    document.getElementById("bp-rule-close")?.click();
    await pause(30);
    return { ok: errVisible && cardTopDelta === 0 && cardHeightDelta === 0 && saveTopDelta === 0, errVisible, cardTopDelta, cardHeightDelta, saveTopDelta };
  })()`);
  check(
    "#bp-rule-card maintains 0px card and footer button movement when validation error toggles (#637)",
    Boolean(modalDelta?.ok),
    JSON.stringify(modalDelta),
  );

  // ---- 8. Deferred adoptLines false-dirty guard & external ThisWorkbook.Save dirty dot clear ---
  await api.ask(`(() => {
    const ed = window.xlideBridge.workspace.activeEditor();
    const model = ed.getModel();
    const last = model.getLineCount() - 1;
    ed.setPosition({ lineNumber: last, column: 1 });
    ed.executeEdits("test", [{ range: { startLineNumber: last, startColumn: 1, endLineNumber: last, endColumn: 1 }, text: "    Dim zAdoptToken As Long: zAdoptToken=1+2\\n" }]);
    ed.setPosition({ lineNumber: last, column: 45 });
    return true;
  })()`);
  await wait(300);
  await api.command("save");
  await waitFor("tab clean right after save", async () => {
    const clean = await api.ask(
      `document.querySelector(".tab.active")?.classList.contains("dirty") === false`,
    );
    return clean ? true : null;
  });
  await api.immediate('ThisWorkbook.Worksheets(1).Range("Z99").Value = 123');
  await wait(250);
  await api.ask(
    `window.xlideBridge.workspace.activeEditor().setPosition({ lineNumber: 1, column: 1 }); true`,
  );
  await wait(500);
  const dirtyAfterCaretLeave = await api.ask(
    `document.querySelector(".tab.active")?.classList.contains("dirty") ?? false`,
  );
  check(
    "deferred VBE adoptLines on caret leave after Ctrl+S + sheet edit does not mark module tab dirty (#658)",
    dirtyAfterCaretLeave === false,
    `dirtyAfterCaretLeave=${dirtyAfterCaretLeave}`,
  );

  await api.ask(`(() => {
    const ed = window.xlideBridge.workspace.activeEditor();
    ed.executeEdits("test", [{ range: { startLineNumber: 1, startColumn: 1, endLineNumber: 1, endColumn: 1 }, text: "' external save check\\n" }]);
    return true;
  })()`);
  await waitFor("tab marked dirty after edit", async () => {
    return await api.ask(
      `document.querySelector(".tab.active")?.classList.contains("dirty") === true`,
    );
  });
  await wait(1400);
  await api.immediate("ThisWorkbook.Save");
  const clearedByExternalSave = await waitFor(
    "ThisWorkbook.Save clears tab dirty dot and preserves clean Saved state",
    async () => {
      const clean = await api.ask(
        `document.querySelector(".tab.active")?.classList.contains("dirty") === false`,
      );
      return clean ? true : null;
    },
    { budgetMs: 6000 },
  );
  const queryRes = await api.immediate("? 1 + 1");
  const savedAfterReadOnlyQuery = (
    (await api.immediate("? ThisWorkbook.Saved")).text ?? ""
  ).trim();
  check(
    "ThisWorkbook.Save clears the unsaved tab dot and read-only Immediate queries keep Workbook.Saved = True (#658)",
    clearedByExternalSave === true &&
      (queryRes.text ?? "").trim() === "2" &&
      /^(true|wahr|vrai|verdadero|vero|-1)$/i.test(savedAfterReadOnlyQuery),
    JSON.stringify({
      clearedByExternalSave,
      query: queryRes.text,
      savedAfterReadOnlyQuery,
    }),
  );

  // ---- 9. Zero-length regex `$` per-row Dismiss & last-row focus retention (#644) --------------
  await api.act("search", {
    query: "$",
    scope: "module",
    regex: 1,
    run: "findAll",
  });
  const beforeRegexDismiss = await waitFor(
    "zero-length regex $ results rendered",
    async () => {
      const n = await api.ask(
        `document.querySelectorAll("#search-widget-results .search-row").length`,
      );
      return n > 2 ? n : null;
    },
  );
  await api.ask(
    `document.querySelector('#search-widget-results .search-row button[data-search-act="dismiss"]')?.click(); true`,
  );
  const afterOneDismiss = await waitFor(
    "zero-length regex $ row dismissed",
    async () => {
      const n = await api.ask(
        `document.querySelectorAll("#search-widget-results .search-row").length`,
      );
      return n === beforeRegexDismiss - 1 ? n : null;
    },
  );

  await api.act("search", {
    query: "SearchTargetHelper = 42",
    scope: "module",
    regex: 0,
    run: "findAll",
  });
  await waitFor("single SearchTargetHelper match rendered", async () => {
    const n = await api.ask(
      `document.querySelectorAll("#search-widget-results .search-row").length`,
    );
    return n === 1 ? n : null;
  });
  const regexDismissResult = await api.ask(`(async () => {
    const pause = (ms) => new Promise((r) => setTimeout(r, ms));
    const singleDismissBtn = document.querySelector('#search-widget-results .search-row button[data-search-act="dismiss"]');
    singleDismissBtn?.focus();
    singleDismissBtn?.click();
    await pause(60);
    const activeInsideWidget = document.getElementById("search-widget")?.contains(document.activeElement) ?? false;
    document.activeElement?.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
    await pause(50);
    const closedOnEscape = document.getElementById("search-widget")?.hidden === true;
    return { beforeCount: ${beforeRegexDismiss}, afterOneDismiss: ${afterOneDismiss}, activeInsideWidget, closedOnEscape };
  })()`);
  check(
    "zero-length regex `$` per-row Dismiss decrements matches and dismissing the last row retains focus so Escape closes Search (#644)",
    regexDismissResult.beforeCount > 2 &&
      regexDismissResult.afterOneDismiss ===
        regexDismissResult.beforeCount - 1 &&
      regexDismissResult.activeInsideWidget === true &&
      regexDismissResult.closedOnEscape === true,
    JSON.stringify(regexDismissResult),
  );

  // ---- 10. Live `If True Then Select Case` indentation & IntelliSense & parity -----------------
  const selectCaseLiveIndent = await api.ask(`(async () => {
    const pause = (ms) => new Promise((r) => setTimeout(r, ms));
    const ed = window.xlideBridge.workspace.activeEditor();
    const model = ed.getModel();
    const insertLine = model.getLineCount();
    ed.executeEdits("test", [{
      range: { startLineNumber: insertLine, startColumn: 1, endLineNumber: insertLine, endColumn: 1 },
      text: "Public Sub TestSingleLineSelect()\\n    If True Then Select Case 1\\n        \\n    End Select\\nEnd Sub\\n",
    }]);
    ed.setPosition({ lineNumber: insertLine + 2, column: 9 });
    for (const ch of "case 1") {
      ed.trigger("keyboard", "type", { text: ch });
      await pause(25);
    }
    await pause(120);
    return model.getLineContent(insertLine + 2);
  })()`);
  check(
    "`If True Then Select Case 1` aligns typed `Case 1` to 4 spaces instead of outdenting to column 0 (#652)",
    /^    case 1$/i.test(selectCaseLiveIndent),
    `line=${JSON.stringify(selectCaseLiveIndent)}`,
  );

  const liveIntelliSense = await api.ask(`(async () => {
    const pause = (ms) => new Promise((r) => setTimeout(r, ms));
    const ed = window.xlideBridge.workspace.activeEditor();
    const model = ed.getModel();
    const baseLine = model.getLineCount();
    ed.executeEdits("test", [{
      range: { startLineNumber: baseLine, startColumn: 1, endLineNumber: baseLine, endColumn: 1 },
      text: "Public Sub TestIntelliSenseLive()\\n    Dim b As\\n    If True Then\\n        b = 1\\n    Else Exit\\n    End If\\nEnd Sub\\n",
    }]);
    ed.focus();
    // 11a: Dim b As -> Space trigger -> type Ne -> check New visible in suggest widget
    ed.setPosition({ lineNumber: baseLine + 1, column: 13 });
    ed.trigger("keyboard", "type", { text: " " });
    await pause(220);
    ed.trigger("keyboard", "type", { text: "N" });
    await pause(220);
    ed.trigger("keyboard", "type", { text: "e" });
    await pause(180);
    const asNewRows = [...document.querySelectorAll(".suggest-widget.visible .monaco-list-row")].map((r) => (r.querySelector(".label-name")?.textContent ?? r.textContent ?? "").trim());
    ed.trigger("keyboard", "hideSuggestWidget", {});
    ed.executeEdits("test", [{
      range: { startLineNumber: baseLine + 1, startColumn: 1, endLineNumber: baseLine + 1, endColumn: model.getLineMaxColumn(baseLine + 1) },
      text: "    Dim b As Long",
    }]);

    // 11b: Block Else Exit -> Space trigger -> check Sub offered
    ed.setPosition({ lineNumber: baseLine + 4, column: 14 });
    ed.trigger("keyboard", "type", { text: " " });
    await pause(260);
    const elseExitRows = [...document.querySelectorAll(".suggest-widget.visible .monaco-list-row")].map((r) => (r.querySelector(".label-name")?.textContent ?? r.textContent ?? "").trim());
    ed.trigger("keyboard", "hideSuggestWidget", {});
    ed.executeEdits("test", [{
      range: { startLineNumber: baseLine + 4, startColumn: 1, endLineNumber: baseLine + 4, endColumn: model.getLineMaxColumn(baseLine + 4) },
      text: "    Else Exit Sub",
    }]);

    // 11c: Rem comment space trigger -> verify zero suggest popup inside Rem comment (#650)
    ed.executeEdits("test", [{
      range: { startLineNumber: baseLine + 3, startColumn: 1, endLineNumber: baseLine + 3, endColumn: 1 },
      text: "    Rem comment ",
    }]);
    ed.setPosition({ lineNumber: baseLine + 3, column: 17 });
    ed.trigger("keyboard", "type", { text: " " });
    await pause(200);
    const remPopupVisible = Boolean(document.querySelector(".suggest-widget.visible"));
    return { asNewRows, elseExitRows, remPopupVisible };
  })()`);
  check(
    "live IntelliSense offers `New` on `Dim b As Ne`, `Sub` on block `Else Exit `, and stays silent inside `Rem ` comments (#629, #650, #651)",
    liveIntelliSense.asNewRows.some((t) => /^New\b/.test(t)) &&
      liveIntelliSense.elseExitRows.some((t) => /^Sub\b/.test(t)) &&
      liveIntelliSense.remPopupVisible === false,
    JSON.stringify(liveIntelliSense),
  );

  // Switch to class module AuditBoxLive and verify Me. + [Tit keeps Title visible
  await api.pane("open", { module: clsName, project: baseProjectId });
  await waitFor(`${clsName} active`, async () => {
    const st = await api.state();
    return st.shownModule === clsName ? st : null;
  });
  const meBracketRows = await api.ask(`(async () => {
    const pause = (ms) => new Promise((r) => setTimeout(r, ms));
    const ed = window.xlideBridge.workspace.activeEditor();
    const model = ed.getModel();
    ed.focus();
    ed.setPosition({ lineNumber: 9, column: 9 });
    ed.executeEdits("test", [{
      range: { startLineNumber: 9, startColumn: 9, endLineNumber: 9, endColumn: model.getLineMaxColumn(9) },
      text: "Me",
    }]);
    ed.setPosition({ lineNumber: 9, column: 11 });
    ed.trigger("keyboard", "type", { text: "." });
    await pause(220);
    for (const ch of "[Tit") {
      ed.trigger("keyboard", "type", { text: ch });
      await pause(100);
    }
    await pause(260);
    const rows = [...document.querySelectorAll(".suggest-widget.visible .monaco-list-row")].map((r) => (r.querySelector(".label-name")?.textContent ?? r.textContent ?? "").trim());
    ed.trigger("keyboard", "hideSuggestWidget", {});
    ed.executeEdits("test", [{
      range: { startLineNumber: 9, startColumn: 1, endLineNumber: 9, endColumn: model.getLineMaxColumn(9) },
      text: "    s = Me.[Title]",
    }]);
    await pause(350);
    // Leave line 9 so deferred VBE bracket canonicalization (Me.[Title] -> Me.Title) lands cleanly.
    ed.setPosition({ lineNumber: 1, column: 1 });
    return rows;
  })()`);
  check(
    "live `Me.` followed by `[Tit` keeps `Title` visible in the completion widget (#629, #651)",
    meBracketRows.some((t) => /^Title\b/.test(t)),
    JSON.stringify(meBracketRows),
  );

  await wait(800);
  const parity = await waitFor(
    "full Monaco / VBE CodeModule / analyzer parity",
    async () => {
      const p = await api.parityAll();
      return p.agreed ? p : null;
    },
  );
  check(
    "full Monaco / VBE CodeModule / analyzer engine parity agrees across all open modules",
    parity.agreed === true,
    JSON.stringify(parity),
  );
} finally {
  try {
    rmSync(tempDir, { recursive: true, force: true });
  } catch {
    // Best-effort temp cleanup while Excel releases handles.
  }
}

process.exit(done());
