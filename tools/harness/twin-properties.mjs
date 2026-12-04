/*
 * The Properties pane with two workbooks open, each holding a Sheet1.
 *
 * The pane's target was a component NAME, looked up in whichever project answered first, so a
 * click on the second workbook's Sheet1 showed the first one's and an edit landed there.
 *
 * Needs two workbooks named TwinA.xlsm and TwinB.xlsm, each a copy of the debug fixture:
 *   node tools\harness\twin-properties.mjs
 */
import { open, wait } from "./xlide-api.mjs";
const api = await open();
let passed = 0, failed = 0;
const check = (name, ok, detail = "") => { ok ? passed++ : failed++; console.log(`  ${ok ? "ok  " : "FAIL"}  ${name}${detail ? `  -- ${String(detail).slice(0, 400)}` : ""}`); };
const ask = async (script) => { let v = await api.ask(script); while (typeof v === "string") { try { v = JSON.parse(v); } catch { break; } } return v; };
const [a, b] = ["TwinA.xlsm", "TwinB.xlsm"];
const PROPERTY = "DisplayPageBreaks";

await ask(`(document.querySelector('.panel-tab[data-panel="properties"]')?.click(), "shown")`);
await api.act("expandProject", { project: a, open: true });
await api.act("expandProject", { project: b, open: true });
await wait(600);

/** A click on a workbook's Sheet1 row, as the hand makes it. */
const clickSheet = async (project) => {
  const said = await ask(`(() => {
    const find = () => [...document.querySelectorAll('#sidebar-tree [data-component="Sheet1"]')]
      .find((one) => (one.dataset.inProject ?? "").toLowerCase() === ${JSON.stringify(project.toLowerCase())});
    // The tree unfolds one workbook at a time: its heading first when its rows are folded away.
    if (!find()) {
      [...document.querySelectorAll("#sidebar-tree .tree-project-name")]
        .find((one) => (one.textContent ?? "").toLowerCase().includes(${JSON.stringify(project.toLowerCase())}))?.click();
    }
    const row = find();
    if (!row) { return "no row"; }
    row.click();
    return "clicked";
  })()`);
  await wait(2200);
  return said;
};
const shown = async () => ask(`(() => {
  const input = [...document.querySelectorAll("#properties-list input.prop-value")]
    .find((one) => (one.getAttribute("aria-label") ?? "").startsWith(${JSON.stringify(PROPERTY + " of ")}));
  return JSON.stringify({ value: input?.value ?? null, object: document.querySelector("#properties-object")?.textContent ?? null });
})()`);

try {
  // Both start alike; the first workbook's sheet is given the other value.
  const clickedA = await clickSheet(a);
  const before = await shown();
  const other = before.value === "True" ? "False" : "True";
  await api.act("editProperty", { name: PROPERTY, value: other });
  await wait(1800);
  const inA = await shown();
  check(`${a}'s Sheet1 takes the edit made while it is selected`, clickedA === "clicked" && inA.value === other, JSON.stringify({ before, inA }));

  const clickedB = await clickSheet(b);
  const inB = await shown();
  check(`${b}'s Sheet1 shows its own value, not ${a}'s`, clickedB === "clicked" && inB.value === before.value, JSON.stringify(inB));

  // And an edit made with the second selected lands on the second.
  await api.act("editProperty", { name: PROPERTY, value: other });
  await wait(1800);
  await api.act("editProperty", { name: PROPERTY, value: before.value });
  await wait(1800);
  await clickSheet(a);
  const stillA = await shown();
  check(`an edit and its undoing on ${b}'s sheet leave ${a}'s as it was set`, stillA.value === other, JSON.stringify(stillA));

  await api.act("editProperty", { name: PROPERTY, value: before.value });
  await wait(1500);
} catch (error) {
  check("the probe ran", false, String(error));
}
console.log(`\n${passed} passed, ${failed} failed`);
await api.dispose?.();
process.exit(failed === 0 ? 0 : 1);
