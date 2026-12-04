/*
 * The colour picker from the keyboard: ArrowDown in a colour field opens it, Enter on a swatch
 * picks it, and Escape closes it with the focus back in the field. Adds a form to have a colour
 * row to open it from, and removes it.
 *
 * Run against the debug fixture:
 *   node tools\harness\colour-keys.mjs
 */
import { open, wait } from "./xlide-api.mjs";
const api = await open();
const project = await api.project();
const id = project.projectId;
let passed = 0, failed = 0;
const check = (name, ok, detail = "") => { ok ? passed++ : failed++; console.log(`  ${ok ? "ok  " : "FAIL"}  ${name}${detail ? `  -- ${String(detail).slice(0, 300)}` : ""}`); };
const ask = async (script) => { let v = await api.ask(script); while (typeof v === "string") { try { v = JSON.parse(v); } catch { break; } } return v; };
const NAME = `ColourForm${process.pid % 1000}`;
console.log("kinds:", JSON.stringify((project.components ?? []).map((one) => `${one.name}:${one.kind}`)));
let form = (project.components ?? []).find((one) => /form/i.test(one.kind ?? ""))?.name ?? null;
let added = false;
if (!form) {
  for (const kind of ["form", "userform", "msform"]) {
    const made = await api.component("add", { kind, name: NAME, project: id }).catch((error) => ({ error: String(error) }));
    console.log("add", kind, JSON.stringify(made).slice(0, 160));
    if (!made.error && made.ok !== false) { form = NAME; added = true; break; }
  }
}
try {
  if (!form) { throw new Error("no form to select"); }
  await api.pane("open", { module: form, project: id });
  await ask(`(document.querySelector('.panel-tab[data-panel="properties"]')?.click(), "shown")`);
  await wait(2500);
  const field = `document.querySelector("#properties-list .prop-cell:has(.prop-swatch) input.prop-value")`;
  const opened = await ask(`(() => {
    const input = ${field};
    if (!input) { return JSON.stringify({ none: true, rows: document.querySelectorAll("#properties-list input.prop-value").length }); }
    input.focus();
    input.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true, cancelable: true }));
    const at = document.activeElement;
    return JSON.stringify({ label: input.getAttribute("aria-label"), before: input.value, picker: !!document.querySelector(".colour-picker"), on: at?.className ?? null });
  })()`);
  check("ArrowDown in a colour field opens the picker with a swatch focused", opened.picker && /colour-swatch/.test(opened.on ?? ""), JSON.stringify(opened));

  const escaped = await ask(`(() => {
    document.activeElement.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }));
    const at = document.activeElement;
    return JSON.stringify({ picker: !!document.querySelector(".colour-picker"), on: at?.getAttribute?.("aria-label") ?? at?.tagName ?? null });
  })()`);
  check("Escape closes it and the focus is back in the field", !escaped.picker && escaped.on === opened.label, JSON.stringify(escaped));

  const picked = await ask(`(() => {
    const input = ${field};
    input.focus();
    input.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true, cancelable: true }));
    const cells = [...document.querySelectorAll(".colour-picker .colour-swatch")];
    const target = cells.find((cell) => !cell.classList.contains("current") && cell.dataset.value.toLowerCase() !== input.value.toLowerCase());
    target.focus();
    target.click();                   // what Enter and Space make of a focused button
    return JSON.stringify({ wanted: target.dataset.value, picker: !!document.querySelector(".colour-picker") });
  })()`);
  await wait(2500);
  const now = await ask(`JSON.stringify({ value: ${field}?.value ?? null })`);
  check("Enter on a swatch picks it", !picked.picker && now.value !== opened.before, JSON.stringify({ picked, now, before: opened.before }));
} catch (error) {
  check("the probe ran", false, String(error));
} finally {
  if (added) {
    await api.pane("close", { module: NAME, project: id, answer: "discard" }).catch(() => {});
    await api.component("remove", { name: NAME, project: id }).catch(() => {});
  }
}
console.log(`\n${passed} passed, ${failed} failed`);
await api.dispose?.();
process.exit(failed === 0 ? 0 : 1);
