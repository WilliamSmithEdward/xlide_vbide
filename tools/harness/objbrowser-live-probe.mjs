// Drives the LIVE editor and Object Browser pages semantically, through the dev build's
// two doors: the browser's DevTools protocol for real events on real elements, and the
// shim's debug API for the native truth (what module is shown, whether the palette is
// open). No pixel coordinates, no posted mouse messages - which is what finally lets this
// probe double-click a member and pin the navigate leg that synthetic input never could.
//
// Usage: node objbrowser-live-probe.mjs [--api http://127.0.0.1:PORT/TOKEN] [--cdp PORT]
// With neither flag it resolves both doors from the discovery file of the session XLIDE_PID
// names, or the newest live one when it names none. The gate aims it that way - ports are
// per-process, so a hardcoded default is a stale one by the second session. Prints
// "RESULT: PASS/FAIL" and then a JSON verdict {pass, checks} as the LAST line for a scripted
// reader; the gate greps for the RESULT. Exits nonzero when any check fails.

import { readdirSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { loopbackUrl, localHttpUrl, localRoute } from './loopback-url.mjs';
import { isEditorTarget, isPaletteTarget } from './cdp-targets.mjs';

/**
 * The session to probe: the one XLIDE_PID names when it is set, which is how the gate aims every
 * live step, and otherwise the newest discovery file whose process is still alive.
 */
function discoverDoors() {
  const home = join(process.env.LOCALAPPDATA ?? "", "xlide_vbide");
  const aimed = Number(process.env.XLIDE_PID) || undefined;
  if (aimed !== undefined) {
    // AIMED, like the api client's own open(). With a second session live - a Word fixture
    // beside the gate's Excel, or the developer's own - "the newest" is a guess, and this probe
    // went on making it after every other live step was aimed (found 2026-09-10).
    try {
      return JSON.parse(readFileSync(join(home, `xlide-api-${aimed}.json`), "utf8"));
    } catch {
      throw new Error(`XLIDE_PID is ${aimed}, and no discovery file answers for it`);
    }
  }

  const sessions = [];
  for (const name of readdirSync(home)) {
    if (!/^xlide-api-\d+\.json$/.test(name)) { continue; }
    try {
      const found = JSON.parse(readFileSync(join(home, name), "utf8"));
      process.kill(found.pid, 0);
      sessions.push(found);
    } catch { /* dead pid or unreadable file: not a session */ }
  }
  sessions.sort((a, b) => String(b.startedAt).localeCompare(String(a.startedAt)));
  if (sessions.length === 0) { throw new Error("no live session's discovery file to resolve the doors from"); }
  return sessions[0];
}

const args = process.argv.slice(2);
const doors = args.includes("--api") && args.includes("--cdp") ? null : discoverDoors();
const apiBase = args.includes("--api")
  ? localHttpUrl(args[args.indexOf("--api") + 1]).replace(/\/?$/, '/')
  : loopbackUrl(doors.port, `/${encodeURIComponent(doors.token)}/`);
const cdpPort = args.includes("--cdp") ? Number(args[args.indexOf("--cdp") + 1]) : doors.devtoolsPort;

const checks = [];
const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail: detail ?? null });
const sleep = (ms) => new Promise((settle) => setTimeout(settle, ms));

async function api(route) {
  const posts = route.startsWith("command") || route.startsWith("palette");
  const reply = await fetch(localRoute(apiBase, route), { method: posts ? "POST" : "GET", redirect: 'error' });
  return reply.json();
}

function connect(wsUrl) {
  const socket = new WebSocket(wsUrl);
  let nextId = 0;
  const waiting = new Map();

  socket.onmessage = (event) => {
    const message = JSON.parse(event.data);
    if (message.id && waiting.has(message.id)) {
      const { settle, reject } = waiting.get(message.id);
      waiting.delete(message.id);
      if (message.error) {
        reject(new Error(message.error.message));
      } else {
        settle(message.result);
      }
    }
  };

  const send = (method, params = {}, sessionId) =>
    new Promise((settle, reject) => {
      const id = ++nextId;
      waiting.set(id, { settle, reject });
      socket.send(JSON.stringify({ id, method, params, ...(sessionId ? { sessionId } : {}) }));
    });

  return new Promise((settle, reject) => {
    socket.onopen = () => settle({ socket, send });
    socket.onerror = () => reject(new Error(`could not connect to ${wsUrl}`));
  });
}

async function attachToPage(send, match, label) {
  const targets = await (await fetch(loopbackUrl(cdpPort, '/json'), { redirect: 'error' })).json();
  const target = targets.find(match);
  if (!target) {
    throw new Error(`no page target for ${label}; saw ${targets.map((one) => one.title).join("|")}`);
  }

  const { sessionId } = await send("Target.attachToTarget", { targetId: target.id, flatten: true });
  return sessionId;
}

async function evaluate(send, sessionId, expression) {
  const reply = await send(
    "Runtime.evaluate",
    { expression, awaitPromise: true, returnByValue: true },
    sessionId,
  );
  if (reply.exceptionDetails) {
    throw new Error(reply.exceptionDetails.exception?.description ?? "evaluate failed");
  }
  return reply.result?.value;
}

const overall = setTimeout(() => {
  console.error("probe timed out after 90s");
  process.exit(2);
}, 90000);
overall.unref();

try {
  if (!apiBase) {
    throw new Error("--api http://127.0.0.1:PORT/TOKEN is required");
  }

  // The native truth before anything is driven: surface up, and no palette SHOWING. In a
  // virgin session the stronger claim holds too - none exists, because it is created by the
  // summons rather than at boot - but this probe shares the gate's session with Test-DebugApi,
  // whose eval check summons a palette and toggles it hidden again. A pre-existing hidden
  // palette is that probe leaving state as found, not a defect; one left VISIBLE would be.
  let state = await api("state");
  check("the xlide api answers with a ready surface", state.surfaceReady === true);
  check("no palette is showing before the summons",
    state.paletteOpen === false || state.paletteVisible === false,
    state.paletteOpen === false
      ? "none exists"
      : state.paletteVisible === false
        ? "one exists from an earlier probe, hidden as found"
        : "one is STANDING VISIBLE: whatever summoned it did not put it away");

  // One socket serves every target in the shared browser cluster.
  const versionReply = await (await fetch(loopbackUrl(cdpPort, '/json/version'), { redirect: 'error' })).json();
  const { socket, send } = await connect(versionReply.webSocketDebuggerUrl);

  // Summon the Browser the way a person does: the toolbar button, clicked as an element.
  // Waited for, not assumed: the shim's surface-ready flag precedes the page finishing
  // its own boot, and a query fired into that gap found no toolbar at all.
  const editor = await attachToPage(send, isEditorTarget, "xlide editor");
  const clicked = await evaluate(send, editor, `(async () => {
    const sleep = (ms) => new Promise((settle) => setTimeout(settle, ms));
    for (let waited = 0; waited < 15000; waited += 250) {
      const button = document.querySelector('[data-command="objectBrowser"]');
      if (button) { button.click(); return 'clicked'; }
      await sleep(250);
    }
    return 'no button';
  })()`);
  check("the toolbar button exists and takes a semantic click", clicked === "clicked", clicked);

  for (let waited = 0; waited < 10000; waited += 250) {
    state = await api("state");
    if (state.paletteOpen && state.paletteVisible) { break; }
    await sleep(250);
  }
  check("the click summons the palette", state.paletteOpen === true && state.paletteVisible === true);

  // The icon belongs to the window, not the page: the taskbar and Alt+Tab draw it. The palette
  // stamps the editor's own onto itself as it opens and its window class carries none, so a
  // palette reading no icon is one that was never given the editor's. The shim reads it back
  // off the window (state.paletteIcon), so this is the icon the window HAS, not the one the
  // code meant to give it. Ported from Test-ObjectBrowser.ps1's retired live leg (2026-09-10).
  check("the palette wears an icon, the editor's own", state.paletteIcon === true,
    `paletteIcon=${state.paletteIcon}`);

  // Drive the palette itself: real libraries, real modules, real members from real code.
  await sleep(1000);
  const palette = await attachToPage(send, isPaletteTarget, "Object Browser");
  const driven = await evaluate(send, palette, `(async () => {
    const sleep = (ms) => new Promise((settle) => setTimeout(settle, ms));
    const rows = (pane) => [...document.querySelectorAll('#objbrowser-' + pane + ' .objbrowser-row')];
    const names = (pane) => rows(pane).map((row) => row.querySelector('.objbrowser-name').textContent);
    const picker = document.getElementById('objbrowser-library');

    for (let waited = 0; picker.options.length < 2 && waited < 10000; waited += 200) await sleep(200);
    const libraries = [...picker.options].map((option) => option.textContent);

    const projectIndex = libraries.findIndex((name) => /DebugFixture/i.test(name) && name.includes('(project)'));
    const fallbackProject = libraries.findIndex((name) => name.includes('(project)') && !/^PERSONAL\.XLSB/i.test(name));
    picker.selectedIndex = projectIndex >= 0 ? projectIndex : (fallbackProject >= 0 ? fallbackProject : 0);
    picker.dispatchEvent(new Event('change', { bubbles: true }));
    for (let waited = 0; rows('modules').length < 2 && waited < 10000; waited += 200) await sleep(200);
    const modules = names('modules');

    const target = rows('modules').find((row) => row.querySelector('.objbrowser-name').textContent === 'Runner');
    if (!target) { return { libraries, modules, failed: 'no Runner row' }; }
    target.click();
    for (let waited = 0; rows('members').length < 1 && waited < 10000; waited += 200) await sleep(200);
    const members = names('members');

    const member = rows('members')[0];
    const picked = member.querySelector('.objbrowser-name').textContent;
    member.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true }));
    return { libraries, modules, members, picked };
  })()`);

  check("the picker lists the project first and real libraries after",
    Array.isArray(driven.libraries) && driven.libraries.length >= 2
      && driven.libraries[0].includes("(project)"),
    (driven.libraries ?? []).join("|"));
  // Runner, not CleanModule: Runner is what New-DebugFixture.ps1 actually writes, where
  // CleanModule only existed as another probe's leftovers saved into the fixture - a
  // dependency on residue that the fixture-pristinity fix removed (2026-08-12).
  check("the project scope lists the workbook's real modules",
    Array.isArray(driven.modules) && driven.modules.includes("Runner"),
    (driven.modules ?? []).join(","));
  check("a module's members come from its own code",
    Array.isArray(driven.members) && driven.members.length >= 1 && !driven.failed,
    driven.failed ?? (driven.members ?? []).join(","));

  // The pinned leg: the double-click reaches the editor and the shown module follows.
  let navigated = false;
  for (let waited = 0; waited < 10000; waited += 250) {
    state = await api("state");
    if (state.shownModule === "Runner") { navigated = true; break; }
    await sleep(250);
  }
  check("double-clicking a member navigates the editor to its module",
    navigated, `shownModule ${state.shownModule}`);

  // The native Browser stays retired: no type-2 window is visible.
  const windows = await api("windows");
  check("the native Object Browser window stays hidden",
    windows.windows.every((row) => row.type !== 2 || row.visible === false));

  socket.close();

  // LEFT AS FOUND: hidden, the way the palette's own close box leaves it. This probe used to
  // walk away with the palette standing in front and the editor navigated - survivable only
  // because it ran last among the probes; putting it away is also this file driving the
  // palette route it is the reference client for (2026-08-12).
  await api("palette?action=hide");

  const pass = checks.every((one) => one.ok);
  // RESULT first, JSON last: the gate greps the RESULT line, and a scripted reader parses the
  // LAST line as JSON. Both readers get theirs.
  console.log(`RESULT: ${pass ? "PASS" : "FAIL"} - ${checks.filter((one) => one.ok).length} of ${checks.length} checks`);
  console.log(JSON.stringify({ pass, checks }));
  process.exit(pass ? 0 : 1);
} catch (failure) {
  checks.push({ name: "probe ran", ok: false, detail: String(failure.message ?? failure) });
  console.log(`RESULT: FAIL - ${String(failure.message ?? failure)}`);
  console.log(JSON.stringify({ pass: false, checks }));
  process.exit(1);
}
