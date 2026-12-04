/*
 * Two workbooks: a project picked in Source Control while a read is in flight is the one whose
 * status is drawn, and the Bookmarks row menu's clear keeps to the file the list is narrowed to.
 *
 * Needs two workbooks named TwinA.xlsm and TwinB.xlsm, each a copy of the debug fixture:
 *   node tools\harness\twin-panes.mjs
 */
import { open, wait } from "./xlide-api.mjs";
const api = await open();
let passed = 0, failed = 0;
const check = (name, ok, detail = "") => { ok ? passed++ : failed++; console.log(`  ${ok ? "ok  " : "FAIL"}  ${name}${detail ? `  -- ${String(detail).slice(0, 400)}` : ""}`); };
const ask = async (script) => { let v = await api.ask(script); while (typeof v === "string") { try { v = JSON.parse(v); } catch { break; } } return v; };
const show = (panel) => ask(`(document.querySelector('.panel-tab[data-panel="${panel}"]')?.click(), "shown")`);
const [a, b] = ["TwinA.xlsm", "TwinB.xlsm"];

/* ---- Source Control ---- */
await api.pane("open", { module: "Runner", project: a });
await show("scm");
await wait(4000);
const scm = `JSON.stringify({ picked: document.querySelector("#scm-file")?.value ?? null,
  options: [...(document.querySelector("#scm-file")?.options ?? [])].map((o) => o.value),
  drawn: window.xlideUi.state().scm?.project ?? null, title: document.querySelector("#scm-title")?.textContent ?? null })`;
const start = await ask(scm);
console.log("scm at start:", JSON.stringify(start));
const other = start.options.find((one) => one !== start.picked);
// A read goes out (Refresh), and the other project is picked before it can have answered.
const raced = await ask(`(() => {
  const refresh = document.querySelector("#scm-refresh") ?? [...document.querySelectorAll("#scm button")].find((one) => /refresh/i.test(one.title + one.textContent));
  refresh?.click();
  const file = document.querySelector("#scm-file");
  // The other option, read here: a value the page gave is not written back into its script.
  file.value = [...file.options].map((one) => one.value).find((one) => one !== file.value);
  file.dispatchEvent(new Event("change", { bubbles: true }));
  return JSON.stringify({ refresh: !!refresh, picked: file.value });
})()`);
await wait(6000);
const settled = await ask(scm);
check("Source Control: a project picked mid-read is the one whose status is drawn",
  raced.refresh && settled.picked === other && (settled.drawn ?? "").toLowerCase() === String(other).toLowerCase(),
  JSON.stringify({ raced, settled }));

/* ---- Bookmarks ---- */
await show("bookmarks");
for (const [project, line] of [[a, 14], [b, 15]]) {
  await api.pane("open", { module: "Runner", project });
  await wait(900);
  await api.caret(line, { module: "Runner", project });
  await wait(300);
  await api.act("bookmark", { which: "toggle" });
  await wait(400);
}
const rows = async () => ((await api.ui()).bookmarksPane?.rows ?? []).map((row) => `${row.project}:${row.line}`);
await api.act("bookmarksPane", { file: "all" });
await wait(500);
const both = await rows();
await api.act("bookmarksPane", { file: a });
await wait(500);
const narrowed = await rows();
const menu = await ask(`(() => {
  const row = document.querySelector("#bookmarks-list [data-i]");
  if (!row) { return JSON.stringify({ none: true }); }
  const box = row.getBoundingClientRect();
  row.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: box.left + 8, clientY: box.top + 4 }));
  const items = [...document.querySelectorAll(".menu-item, .context-menu button")];
  const clear = items.find((one) => /^Clear/.test(one.textContent.trim()));
  const label = clear?.textContent.trim() ?? null;
  clear?.dispatchEvent(new PointerEvent("pointerup", { bubbles: true }));
  return JSON.stringify({ label, items: items.map((one) => one.textContent.trim()) });
})()`);
await wait(600);
await api.act("bookmarksPane", { file: "all" });
await wait(500);
const left = await rows();
check("Bookmarks: both files' marks are listed", both.length === 2 && narrowed.length === 1, JSON.stringify({ both, narrowed }));
check("Bookmarks: narrowed to a file, the row menu's clear leaves the other file's mark",
  left.length === 1 && left[0].toLowerCase().startsWith(b.toLowerCase()), JSON.stringify({ menu, left }));
await api.act("bookmarksPane", { press: "clear" }).catch(() => {});
console.log(`\n${passed} passed, ${failed} failed`);
await api.dispose?.();
process.exit(failed === 0 ? 0 : 1);
