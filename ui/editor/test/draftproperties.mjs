import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const { buildDraftControlProperties, isValidDraftControlName, resolveDraftColour } =
  await importTsModule("src/designer/draftProperties.ts");

let passed = 0;
let failed = 0;
function check(name, fn) {
  try {
    fn();
    console.log(`ok   ${name}`);
    passed += 1;
  } catch (error) {
    console.error(`FAIL ${name}: ${error instanceof Error ? error.message : String(error)}`);
    failed += 1;
  }
}

const SYSTEM_COLOURS = [
  { name: "Window Background", value: "Window Background", css: "#ffffff" },
  { name: "Button Face", value: "Button Face", css: "#f0f0f0" },
  { name: "Button Text", value: "Button Text", css: "#000000" },
  { name: "Highlight", value: "Highlight", css: "#0078d7" },
];

const VOCABULARY = [
  {
    kind: "Label",
    progId: "Forms.Label.1",
    container: false,
    description: "Static text on the form.",
    properties: [
      {
        name: "BackColor",
        type: "OLE_COLOR",
        default: "-2147483633",
        doc: null,
        members: null,
        colour: true,
        values: null,
      },
      {
        name: "ForeColor",
        type: "OLE_COLOR",
        default: "-2147483630",
        doc: null,
        members: null,
        colour: true,
        values: null,
      },
      {
        name: "TextAlign",
        type: "fmTextAlign",
        default: "1",
        doc: null,
        members: [
          { name: "fmTextAlignLeft", value: 1 },
          { name: "fmTextAlignCenter", value: 2 },
          { name: "fmTextAlignRight", value: 3 },
        ],
        colour: false,
        values: null,
      },
      {
        name: "Enabled",
        type: "Boolean",
        default: "True",
        doc: null,
        members: null,
        colour: false,
        values: null,
      },
      {
        name: "FontName",
        type: "String",
        default: "Tahoma",
        doc: null,
        members: null,
        colour: false,
        values: ["Arial", "Segoe UI", "Tahoma"],
      },
      {
        name: "FontSize",
        type: "Currency",
        default: "8",
        doc: null,
        members: null,
        colour: false,
        values: null,
      },
    ],
  },
  {
    kind: "TextBox",
    progId: "Forms.TextBox.1",
    container: false,
    description: "A text box.",
    properties: [
      {
        name: "MultiLine",
        type: "Boolean",
        default: "False",
        doc: null,
        members: null,
        colour: false,
        values: null,
      },
    ],
  },
  {
    kind: "Page",
    progId: null,
    container: true,
    description: "A page.",
    properties: [],
  },
];

check(
  "newly placed draft Label exposes Name, geometry, Caption, and spelled vocabulary rows",
  () => {
    const rows = buildDraftControlProperties({
      name: "Label1",
      kind: "Label",
      attributes: [
        { name: "Name", value: "Label1" },
        { name: "Caption", value: "Label1" },
        { name: "Left", value: "42" },
        { name: "Top", value: "30" },
        { name: "Width", value: "66" },
        { name: "Height", value: "16" },
      ],
      row: null,
      vocabulary: VOCABULARY,
      systemColours: SYSTEM_COLOURS,
    });

    assert.equal(rows[0].name, "(Name)");
    assert.equal(rows[0].value, "Label1");
    assert.equal(rows.find((r) => r.name === "Caption")?.value, "Label1");
    assert.equal(rows.find((r) => r.name === "Left")?.value, "42");
    assert.equal(rows.find((r) => r.name === "Top")?.value, "30");
    assert.equal(rows.find((r) => r.name === "Width")?.value, "66");
    assert.equal(rows.find((r) => r.name === "Height")?.value, "16");

    const back = rows.find((r) => r.name === "BackColor");
    assert.equal(back?.value, "Button Face");
    assert.equal(back?.swatch, "#f0f0f0");

    const align = rows.find((r) => r.name === "TextAlign");
    assert.equal(align?.value, "fmTextAlignLeft");
    assert.deepEqual(align?.options, ["fmTextAlignLeft", "fmTextAlignCenter", "fmTextAlignRight"]);

    const enabled = rows.find((r) => r.name === "Enabled");
    assert.equal(enabled?.value, "True");
    assert.equal(enabled?.boolean, true);

    const fontName = rows.find((r) => r.name === "FontName");
    assert.deepEqual(fontName?.options, ["Arial", "Segoe UI", "Tahoma"]);

    const fontSize = rows.find((r) => r.name === "FontSize");
    assert.equal(fontSize?.options?.includes("12"), true);
  },
);

check("explicit tag attributes override vocabulary defaults and canonicalize values", () => {
  const rows = buildDraftControlProperties({
    name: "Label1",
    kind: "Label",
    attributes: [
      { name: "Name", value: "Label1" },
      { name: "BackColor", value: "&H00C0FFC0&" },
      { name: "ForeColor", value: "Highlight" },
      { name: "TextAlign", value: "2" },
      { name: "Enabled", value: "false" },
      { name: "CustomAttr", value: "42" },
    ],
    row: null,
    vocabulary: VOCABULARY,
    systemColours: SYSTEM_COLOURS,
  });

  const back = rows.find((r) => r.name === "BackColor");
  assert.equal(back?.value, "#c0ffc0");
  assert.equal(back?.swatch, "#c0ffc0");

  const fore = rows.find((r) => r.name === "ForeColor");
  assert.equal(fore?.value, "Highlight");
  assert.equal(fore?.swatch, "#0078d7");

  assert.equal(rows.find((r) => r.name === "TextAlign")?.value, "fmTextAlignCenter");
  assert.equal(rows.find((r) => r.name === "Enabled")?.value, "False");
  assert.equal(rows.find((r) => r.name === "CustomAttr")?.value, "42");
});

check("TextBox omits Caption unless explicitly present; Page omits geometry", () => {
  const textBoxRows = buildDraftControlProperties({
    name: "TextBox1",
    kind: "TextBox",
    attributes: [
      { name: "Name", value: "TextBox1" },
      { name: "Left", value: "10" },
      { name: "Top", value: "10" },
    ],
    row: null,
    vocabulary: VOCABULARY,
    systemColours: SYSTEM_COLOURS,
  });
  assert.equal(
    textBoxRows.some((r) => r.name === "Caption"),
    false,
  );
  assert.equal(textBoxRows.find((r) => r.name === "MultiLine")?.boolean, true);

  const pageRows = buildDraftControlProperties({
    name: "Page1",
    kind: "Page",
    attributes: [
      { name: "Name", value: "Page1" },
      { name: "Caption", value: "General" },
    ],
    row: null,
    vocabulary: VOCABULARY,
    systemColours: SYSTEM_COLOURS,
  });
  assert.equal(
    pageRows.some((r) => r.name === "Left"),
    false,
  );
  assert.equal(pageRows.find((r) => r.name === "Caption")?.value, "General");
});

check("resolveDraftColour handles hex, VBE hex, OLE decimal, and compact system names", () => {
  assert.deepEqual(resolveDraftColour("#abc", SYSTEM_COLOURS), {
    value: "#aabbcc",
    swatch: "#aabbcc",
  });
  assert.deepEqual(resolveDraftColour("&H000080FF&", SYSTEM_COLOURS), {
    value: "#ff8000",
    swatch: "#ff8000",
  });
  assert.deepEqual(resolveDraftColour("33023", SYSTEM_COLOURS), {
    value: "#ff8000",
    swatch: "#ff8000",
  });
  assert.deepEqual(resolveDraftColour("&H8000000F&", SYSTEM_COLOURS), {
    value: "Button Face",
    swatch: "#f0f0f0",
  });
  assert.deepEqual(resolveDraftColour("ButtonFace", SYSTEM_COLOURS), {
    value: "Button Face",
    swatch: "#f0f0f0",
  });
});

check("isValidDraftControlName enforces VBA identifier rules", () => {
  assert.equal(isValidDraftControlName("Label1"), true);
  assert.equal(isValidDraftControlName("_lbl_Title"), true);
  assert.equal(isValidDraftControlName("1Label"), false);
  assert.equal(isValidDraftControlName("Label 1"), false);
  assert.equal(isValidDraftControlName(""), false);
  assert.equal(isValidDraftControlName("A".repeat(41)), false);
});

if (failed > 0) {
  process.exit(1);
}
console.log(`passed ${passed} draft-properties check(s)`);
