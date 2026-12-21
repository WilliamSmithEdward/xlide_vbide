// The custom UI (ribbon XML) editor's pure parts, tested by calling them: the parser that keeps
// offsets, the checks behind the squiggles, completion's context, and Generate Callbacks. Every
// sample the editor offers must come out clean, which also keeps the schema table honest.

import assert from "node:assert/strict";
import path from "node:path";
import { fileURLToPath } from "node:url";
import esbuild from "esbuild";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");

async function loadModule(relPath) {
  const built = await esbuild.build({
    entryPoints: [path.join(root, relPath)],
    bundle: true,
    write: false,
    format: "esm",
    platform: "node",
    target: "node22",
  });
  return import(`data:text/javascript;base64,${Buffer.from(built.outputFiles[0].text, "utf8").toString("base64")}`);
}

const xml = await loadModule("src/ribbon/ribbonXml.ts");
const check = await loadModule("src/ribbon/ribbonCheck.ts");
const callbacks = await loadModule("src/ribbon/ribbonCallbacks.ts");
const samples = await loadModule("src/ribbon/ribbonSamples.ts");

let passed = 0;
function test(name, fn) {
  fn();
  passed++;
  console.log(`ok   ${name}`);
}

const NS14 = "http://schemas.microsoft.com/office/2009/07/customui";
const NS12 = "http://schemas.microsoft.com/office/2006/01/customui";
const part = (body, ns = NS14) => `<customUI xmlns="${ns}">${body}</customUI>`;
const problemsOf = (text, kind = "2010", images = null) => check.checkRibbon(text, { kind, images }).problems;
const messages = (text, kind, images) => problemsOf(text, kind, images).map((one) => one.message);

test("a well-formed part parses with every offset", () => {
  const text = `<?xml version="1.0"?>\n<customUI xmlns="${NS14}"><ribbon><tabs><tab id="t" label="A &amp; B"/></tabs></ribbon></customUI>`;
  const doc = xml.parseXml(text);
  assert.deepEqual(doc.problems, []);
  assert.equal(doc.root.name, "customUI");
  const tab = doc.elements.find((one) => one.name === "tab");
  const label = tab.attrs.find((one) => one.name === "label");
  assert.equal(label.value, "A & B");
  assert.equal(text.slice(label.valueStart, label.valueEnd), "A &amp; B");
  assert.equal(text.slice(tab.nameStart, tab.nameEnd), "tab");
  assert.ok(tab.selfClosing && tab.closed);
});

test("mistakes are found where they are, and parsing goes on after them", () => {
  const text = part(`<ribbon><tabs><tab id="t" label="x><group id="g"/></tab></tabs></ribbon>`);
  const doc = xml.parseXml(text);
  assert.ok(doc.problems.some((one) => /never closed with "/.test(one.message)));
  const unclosed = xml.parseXml(part("<ribbon><tabs>"));
  assert.ok(unclosed.problems.some((one) => one.message.startsWith("<tabs> is never closed")));
  assert.ok(unclosed.problems.some((one) => one.message.startsWith("<ribbon> is never closed")));
  const stray = xml.parseXml(part("<ribbon></tabs></ribbon>"));
  assert.ok(stray.problems.some((one) => one.message.startsWith("</tabs> closes nothing")));
  const twice = xml.parseXml(part(`<ribbon startFromScratch="true" startFromScratch="false"/>`));
  assert.ok(twice.problems.some((one) => /given twice/.test(one.message)));
  const entity = xml.parseXml(part(`<ribbon><tabs><tab id="t" label="A & B"/></tabs></ribbon>`));
  assert.ok(entity.problems.some((one) => /&amp;/.test(one.message)));
});

test("a document type is refused, not read", () => {
  const doc = xml.parseXml(`<!DOCTYPE customUI [<!ENTITY x "y">]>${part("")}`);
  assert.ok(doc.problems.some((one) => /DOCTYPE/.test(one.message)));
});

test("every sample checks clean in each part it is for", () => {
  for (const sample of samples.SAMPLES) {
    for (const kind of ["2010", "2007"]) {
      if (sample.only && sample.only !== kind) continue;
      const found = problemsOf(samples.sampleText(sample, kind), kind);
      assert.deepEqual(found, [], `${sample.label} (${kind}): ${found.map((one) => one.message).join("; ")}`);
    }
  }
});

test("a missing or wrong namespace is an error", () => {
  assert.ok(messages("<customUI><ribbon/></customUI>").some((one) => /needs its namespace/.test(one)));
  assert.ok(messages(`<customUI xmlns="urn:x"/>`).some((one) => /not a custom UI namespace/.test(one)));
  const wrongPart = problemsOf(part("<ribbon/>"), "2007");
  assert.ok(wrongPart.some((one) => one.severity === "error" && /2006\/01 namespace/.test(one.message)));
});

test("elements in the wrong place, and 2010 elements in the 2007 part, are pointed out", () => {
  assert.ok(messages(part("<ribbon><group id=\"g\"/></ribbon>")).some((one) => /<group> does not go inside <ribbon>/.test(one)));
  assert.ok(messages(part("<backstage/>", NS12), "2007").some((one) => /Office 2010 and later/.test(one)));
  assert.ok(messages(part("<ribon/>")).some((one) => /<ribon> is not a custom UI element/.test(one)));
});

test("attributes an element does not take, and values Office does not know, are pointed out", () => {
  const text = part(`<ribbon><tabs><tab id="t"><group id="g"><button id="b" size="huge" onAction="Go" getPressed="P" colour="red"/></group></tab></tabs></ribbon>`);
  const found = messages(text);
  assert.ok(found.some((one) => /size takes "normal" or "large", not "huge"/.test(one)));
  assert.ok(found.some((one) => /<button> does not take getPressed/.test(one)));
  assert.ok(found.some((one) => /colour is not a custom UI attribute/.test(one)));
});

test("ids: one is needed, one only, and each once", () => {
  const found = problemsOf(part(`<ribbon><tabs><tab id="t"><group id="g"><button label="x"/><button id="b" idMso="Copy"/><button id="t"/></group></tab></tabs></ribbon>`));
  assert.ok(found.some((one) => one.severity === "error" && /<button> needs an id/.test(one.message)));
  assert.ok(found.some((one) => one.severity === "error" && /takes one of id, idQ and idMso/.test(one.message)));
  assert.ok(found.some((one) => one.severity === "error" && /"t" is used twice/.test(one.message)));
});

test("a label and its callback together are pointed out", () => {
  assert.ok(messages(part(`<ribbon><tabs><tab id="t" label="A" getLabel="L"/></tabs></ribbon>`))
    .some((one) => /label and getLabel cannot both be given/.test(one)));
});

test("a picture the part does not have is pointed out, unless loadImage supplies them", () => {
  const body = `<ribbon><tabs><tab id="t"><group id="g"><button id="b" image="logo" onAction="Go"/></group></tab></tabs></ribbon>`;
  assert.ok(messages(part(body), "2010", ["other"]).some((one) => /no picture called "logo"/.test(one)));
  assert.deepEqual(messages(part(body), "2010", ["logo"]), []);
  assert.deepEqual(messages(`<customUI xmlns="${NS14}" loadImage="Load">${body}</customUI>`, "2010", []), []);
  assert.deepEqual(messages(part(body), "2010", null), []);
});

test("a prefixed custom UI namespace is the custom UI namespace", () => {
  const text = `<mso:customUI xmlns:mso="${NS14}"><mso:ribbon><mso:tabs><mso:tab idMso="TabHome"/></mso:tabs></mso:ribbon></mso:customUI>`;
  assert.deepEqual(messages(text), []);
});

test("Backstage takes its own elements", () => {
  const text = part(`<backstage><tab id="bt" label="T"><firstColumn><group id="bg" label="G"><topItems><hyperlink id="h" label="Site" target="https://example.com"/></topItems></group></firstColumn></tab></backstage>`);
  assert.deepEqual(messages(text), []);
});

test("completion's context: element names, attribute names and values", () => {
  const text = `<customUI xmlns="${NS14}"><ribbon><tabs><tab id="t"><gr`;
  const atName = xml.contextAt(text, text.length);
  assert.equal(atName.kind, "elementName");
  assert.equal(atName.parent, "tab");
  assert.equal(atName.prefix, "gr");

  const attrs = `<customUI xmlns="${NS14}"><ribbon><tabs><tab id="t" lab`;
  const atAttr = xml.contextAt(attrs, attrs.length);
  assert.equal(atAttr.kind, "attrName");
  assert.equal(atAttr.element, "tab");
  assert.deepEqual(atAttr.present, ["id"]);
  assert.equal(atAttr.prefix, "lab");

  const value = `<customUI xmlns="${NS14}"><ribbon><tabs><tab id="t"><group id="g"><button id="b" size="la"`;
  const atValue = xml.contextAt(value, value.length - 1);
  assert.equal(atValue.kind, "attrValue");
  assert.equal(atValue.element, "button");
  assert.equal(atValue.attr, "size");
  assert.equal(atValue.prefix, "la");

  const content = `<customUI xmlns="${NS14}"><ribbon><tabs>\n  `;
  const inside = xml.contextAt(content, content.length);
  assert.equal(inside.kind, "content");
  assert.equal(inside.parent, "tabs");
  assert.deepEqual(inside.ancestors, ["customUI", "ribbon", "tabs"]);
});

test("callbacks: one stub per procedure, with the signature Office calls", () => {
  const text = `<customUI xmlns="${NS14}" onLoad="Ribbon_Load"><ribbon><tabs><tab id="t"><group id="g">`
    + `<button id="b1" onAction="Btn_Click" getLabel="Get_Label"/>`
    + `<button id="b2" onAction="Btn_Click" getLabel="Module1.Get_Label"/>`
    + `<toggleButton id="tg" onAction="Toggle" getPressed="Pressed"/>`
    + `<dropDown id="dd" onAction="Pick" getItemCount="Count" getItemLabel="ItemLabel"/>`
    + `<editBox id="eb" onChange="Typed"/>`
    + `</group></tab></tabs></ribbon></customUI>`;
  const stubs = callbacks.callbacksOf(text);
  const byName = Object.fromEntries(stubs.map((one) => [one.name, one]));
  assert.deepEqual(stubs.map((one) => one.name), ["Ribbon_Load", "Btn_Click", "Get_Label", "Toggle", "Pressed", "Pick", "Count", "ItemLabel", "Typed"]);
  assert.match(byName.Ribbon_Load.code, /^'Callback for customUI onLoad\nSub Ribbon_Load\(ribbon As IRibbonUI\)\nEnd Sub$/);
  assert.match(byName.Btn_Click.code, /'Callback for b1 onAction \(and 1 more\)\nSub Btn_Click\(control As IRibbonControl\)/);
  assert.match(byName.Get_Label.code, /Sub Get_Label\(control As IRibbonControl, ByRef returnedVal\)/);
  assert.match(byName.Toggle.code, /Sub Toggle\(control As IRibbonControl, pressed As Boolean\)/);
  assert.match(byName.Pick.code, /Sub Pick\(control As IRibbonControl, id As String, index As Integer\)/);
  assert.match(byName.Count.code, /Sub Count\(control As IRibbonControl, ByRef count\)/);
  assert.match(byName.ItemLabel.code, /Sub ItemLabel\(control As IRibbonControl, index As Integer, ByRef returnedVal\)/);
  assert.match(byName.Typed.code, /Sub Typed\(control As IRibbonControl, text As String\)/);
  assert.equal(callbacks.procedureOf("'My Book.xlsm'!Module1.Go"), "Go");
  assert.equal(callbacks.procedureOf("not a name"), null);
});

console.log(`ribbon: ${passed} passed`);
