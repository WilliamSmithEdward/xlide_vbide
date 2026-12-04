/*
 * Four panes, one defect each, all found by reading and all red on the page before the fix:
 * the Tests pane's outcome chips from the keyboard, a module's Find All table outliving its
 * scope, the Immediate prompt taking the focus for output nobody asked it for, and a value
 * typed into a Properties row that has a list.
 *
 * Run against the debug fixture:
 *   node tools\harness\pane-keys.mjs
 */
import { open, wait } from "./xlide-api.mjs";
const api = await open();
const project = await api.project();
const id = project.projectId;
let passed = 0, failed = 0;
const check = (name, ok, detail = "") => { ok ? passed++ : failed++; console.log(`  ${ok ? "ok  " : "FAIL"}  ${name}${detail ? `  -- ${String(detail).slice(0, 300)}` : ""}`); };
const ask = async (script) => { let v = await api.ask(script); while (typeof v === "string") { try { v = JSON.parse(v); } catch { break; } } return v; };
const show = (panel) => ask(`(document.querySelector('.panel-tab[data-panel="${panel}"]')?.click(), "shown")`);

/* ---- Tests: a chip pressed from the keyboard ---- */
await show("tests");
await wait(600);
const chip = await ask(`(() => {
  const chip = document.querySelector("#tests-filters .tests-filter");
  if (!chip) { return JSON.stringify({ none: true }); }
  const before = chip.getAttribute("aria-pressed");
  chip.focus();
  chip.click();                       // what Enter and Space make: a click with no pointer
  const after = chip.getAttribute("aria-pressed");
  if (after !== before) { chip.click(); }
  return JSON.stringify({ before, after, back: chip.getAttribute("aria-pressed") });
})()`);
check("Tests: Space on an outcome chip toggles it", chip.before !== chip.after && chip.back === chip.before, JSON.stringify(chip));

/* ---- Find: a module's Find All table does not outlive its scope ---- */
await api.pane("open", { module: "Runner", project: id });
await wait(800);
await api.act("search", { query: "counter", scope: "module", run: "findAll" });
await wait(800);
const rowsOf = `JSON.stringify({ rows: document.querySelectorAll("#search-widget-results > *").length,
  hidden: (document.querySelector("#search-widget-results")?.hidden ?? null),
  scope: document.querySelector("#search-widget select")?.value ?? null })`;
const inModule = await ask(rowsOf);
const moved = await ask(`(() => {
  const select = document.querySelector("#search-widget select");
  if (!select) { return JSON.stringify({ none: true }); }
  const other = [...select.options].map((o) => o.value).find((v) => v !== "module");
  select.value = other;
  select.dispatchEvent(new Event("change", { bubbles: true }));
  return ${rowsOf};
})()`);
check("Find: the module's match table is listed first", inModule.rows > 0 && inModule.hidden === false, JSON.stringify(inModule));
check("Find: and is gone once the scope is no longer the module", moved.scope !== "module" && (moved.rows === 0 || moved.hidden === true), JSON.stringify(moved));
await ask(`(() => { const select = document.querySelector("#search-widget select"); select.value = "module"; select.dispatchEvent(new Event("change", { bubbles: true })); document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true })); return "back"; })()`);
await api.act("search", { close: true }).catch(() => {});

/* ---- Immediate: output that arrives on its own leaves the focus alone ---- */
await show("immediate");
await wait(400);
await ask(`(() => { const input = window.xlideBridge.shell.immediateInput; input.setValue("x = 5"); input.submit(); return "sent"; })()`);
await wait(2500);
await api.act("focusEditor", {});
await wait(400);
const focus = await ask(`(() => {
  const where = () => { const at = document.activeElement; return at?.closest?.("#immediate") ? "immediate" : at?.closest?.(".editor-group") ? "editor" : (at?.tagName ?? "none"); };
  const before = where();
  window.xlideBridge.shell.appendImmediate("printed by something else", "result");
  return JSON.stringify({ before, after: where() });
})()`);
check("Immediate: a later line of output does not take the focus out of the editor", focus.before === "editor" && focus.after === "editor", JSON.stringify(focus));

/* ---- Properties: a value typed into a row that has a list ---- */
const sheet = (project.components ?? []).find((one) => /^Sheet/.test(one.name)) ?? { name: "Sheet1" };
await api.pane("open", { module: sheet.name, project: id });
await show("properties");
await wait(1500);
const field = `[...document.querySelectorAll("#properties-list .prop-cell input.prop-value")].find((one) => /^(True|False)$/.test(one.value))`;
const typed = await ask(`(() => {
  const input = ${field};
  if (!input) { return JSON.stringify({ none: true, rows: document.querySelectorAll("#properties-list input.prop-value").length }); }
  const label = input.getAttribute("aria-label");
  // Kept by the page: the later reads find the row by it without the name being written back into a script.
  window.__paneKeysRow = label;
  const before = input.value;
  input.focus();
  input.value = before === "True" ? "False" : "True";
  input.dispatchEvent(new Event("input", { bubbles: true }));
  input.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true }));
  return JSON.stringify({ label, before, typed: input.value });
})()`);
await wait(2500);
const landed = await ask(`(() => { const input = [...document.querySelectorAll("#properties-list input.prop-value")].find((one) => one.getAttribute("aria-label") === window.__paneKeysRow); return JSON.stringify({ value: input?.value ?? null }); })()`);
// A republish is what tells a committed value from one still sitting in the field: ask for one.
await api.pane("open", { module: "Runner", project: id });
await wait(800);
await api.pane("open", { module: sheet.name, project: id });
await wait(1800);
const held = await ask(`(() => { const input = [...document.querySelectorAll("#properties-list input.prop-value")].find((one) => one.getAttribute("aria-label") === window.__paneKeysRow); return JSON.stringify({ value: input?.value ?? null }); })()`);
check("Properties: True or False typed into a boolean row and entered is kept", !typed.none && held.value === typed.typed, JSON.stringify({ typed, landed, held }));
if (!typed.none && held.value === typed.typed) {
  await api.act("editProperty", { name: String(typed.label).replace(/ of .*$/, ""), value: typed.before });
  await wait(1200);
}

console.log(`\n${passed} passed, ${failed} failed`);
await api.dispose?.();
process.exit(failed === 0 ? 0 : 1);
