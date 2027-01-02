import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { importTsModule } from "./_bundle.mjs";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");

// Minimal DOM shim so canvasRender.ts can be exercised directly in Node without a browser.
class FakeClassList {
  #set = new Set();
  add(...names) {
    for (const n of names) this.#set.add(n);
  }
  remove(...names) {
    for (const n of names) this.#set.delete(n);
  }
  contains(name) {
    return this.#set.has(name);
  }
  toArray() {
    return [...this.#set];
  }
}

class FakeStyle {
  #vars = new Map();
  setProperty(name, value) {
    this.#vars.set(name, String(value));
  }
  getPropertyValue(name) {
    return this.#vars.get(name) ?? "";
  }
}

class FakeElement {
  constructor(tag) {
    this.tagName = tag.toUpperCase();
    this.classList = new FakeClassList();
    this.style = new FakeStyle();
    this.dataset = {};
    this.children = [];
    this.textContent = "";
    this.title = "";
  }
  get className() {
    return this.classList.toArray().join(" ");
  }
  set className(val) {
    this.classList = new FakeClassList();
    for (const part of String(val).split(/\s+/).filter(Boolean)) {
      this.classList.add(part);
    }
  }
  appendChild(child) {
    this.children.push(child);
    return child;
  }
  append(...nodes) {
    for (const n of nodes) this.children.push(n);
  }
  replaceChildren(...nodes) {
    this.children = [...nodes];
  }
  find(predicate) {
    for (const child of this.children) {
      if (child instanceof FakeElement) {
        if (predicate(child)) return child;
        const deep = child.find(predicate);
        if (deep) return deep;
      }
    }
    return null;
  }
}

globalThis.document = {
  createElement: (tag) => new FakeElement(tag),
  createTextNode: (text) => ({ nodeType: 3, textContent: String(text) }),
};

const { dressDraftPayload, renderFormCanvas } = await importTsModule(
  "src/designer/canvasRender.ts",
);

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

check(
  "dressDraftPayload merges visual parity attributes with draft values winning over applied",
  () => {
    const applied = {
      markup: null,
      reason: null,
      form: {
        caption: "F",
        width: 300,
        height: 200,
        backColor: "#2d333b",
        buttonFace: "#f0f0f0",
        insideWidth: 289,
        insideHeight: 172,
      },
      controls: [
        {
          type: "Label",
          name: "Lbl1",
          caption: "Tag",
          left: 10,
          top: 10,
          width: 80,
          height: 20,
          backColor: "#e11d48",
          backStyle: 1,
          borderStyle: 1,
          borderColor: "#ffff00",
          textAlign: 2,
        },
      ],
    };
    const draft = {
      form: { caption: "F", width: 300, height: 200 },
      controls: [
        {
          type: "Label",
          name: "Lbl1",
          caption: "Tag",
          left: 10,
          top: 10,
          width: 80,
          height: 20,
          backStyle: 0,
          borderColor: "#00ff00",
          textAlign: 3,
        },
      ],
    };
    const merged = dressDraftPayload(draft, applied);
    assert.equal(merged.form.buttonFace, "#f0f0f0");
    assert.equal(merged.controls[0].backStyle, 0);
    assert.equal(merged.controls[0].borderStyle, 1);
    assert.equal(merged.controls[0].borderColor, "#00ff00");
    assert.equal(merged.controls[0].textAlign, 3);
  },
);

check(
  "renderFormCanvas renders opaque vs transparent Labels, Borders, TextAlign, and SpecialEffects",
  () => {
    const host = new FakeElement("div");
    renderFormCanvas({
      canvasScroll: host,
      moduleName: "TestForm",
      payload: {
        markup: null,
        reason: null,
        form: {
          caption: "Test",
          width: 400,
          height: 300,
          backColor: "#2d333b",
          buttonFace: "#f0f0f0",
        },
        controls: [
          {
            type: "Label",
            name: "OpqLbl",
            caption: "Solid",
            left: 10,
            top: 10,
            width: 80,
            height: 20,
            backColor: "#e11d48",
            backStyle: 1,
            borderStyle: 1,
            borderColor: "#ffff00",
            textAlign: 2,
          },
          {
            type: "Label",
            name: "TrnLbl",
            caption: "Clear",
            left: 100,
            top: 10,
            width: 80,
            height: 20,
            backColor: "#e11d48",
            backStyle: 0,
            borderStyle: 1,
            textAlign: 3,
          },
          {
            type: "TextBox",
            name: "FlatBox",
            left: 190,
            top: 10,
            width: 80,
            height: 20,
            specialEffect: 0,
            borderStyle: 0,
          },
          {
            type: "Label",
            name: "RaisedLbl",
            left: 280,
            top: 10,
            width: 80,
            height: 20,
            specialEffect: 1,
          },
        ],
      },
      openTabOf: () => 0,
    });

    const formEl = host.find((el) => el.classList.contains("dc-form"));
    assert.equal(formEl.style.getPropertyValue("--dc-btnface"), "#f0f0f0");
    assert.equal(formEl.style.getPropertyValue("--dc-form-bg"), "#2d333b");

    const opq = host.find((el) => el.dataset.control === "OpqLbl");
    assert.equal(opq.style.backgroundColor, "#e11d48");
    assert.equal(opq.style.background, undefined);
    assert.equal(opq.classList.contains("dc-transparent"), false);
    assert.equal(opq.classList.contains("dc-border-single"), true);
    assert.equal(opq.style.borderColor, "#ffff00");
    assert.equal(opq.classList.contains("dc-text-center"), true);

    const trn = host.find((el) => el.dataset.control === "TrnLbl");
    assert.equal(trn.style.backgroundColor, undefined);
    assert.equal(trn.style.background, undefined);
    assert.equal(trn.classList.contains("dc-transparent"), true);
    assert.equal(trn.classList.contains("dc-border-single"), true);
    assert.equal(trn.classList.contains("dc-text-right"), true);

    const flat = host.find((el) => el.dataset.control === "FlatBox");
    assert.equal(flat.classList.contains("dc-fx-none"), true);

    const raised = host.find((el) => el.dataset.control === "RaisedLbl");
    assert.equal(raised.classList.contains("dc-fx-raised"), true);
  },
);

check("renderFormCanvas handles empty-caption, 8pt, and 14pt Frames without phantom bands", () => {
  const host = new FakeElement("div");
  renderFormCanvas({
    canvasScroll: host,
    moduleName: "FrameForm",
    payload: {
      markup: null,
      reason: null,
      form: { caption: "Frames", width: 500, height: 200, backColor: "#f0f0f0" },
      controls: [
        { type: "Frame", name: "EmptyF", caption: "", left: 10, top: 10, width: 120, height: 70 },
        {
          type: "Frame",
          name: "NormF",
          caption: "Group",
          left: 140,
          top: 10,
          width: 120,
          height: 70,
          fontSize: 8,
        },
        {
          type: "Frame",
          name: "TallF",
          caption: "Big",
          left: 270,
          top: 10,
          width: 120,
          height: 70,
          fontSize: 14,
        },
      ],
    },
    openTabOf: () => 0,
  });

  const emptyF = host.find((el) => el.dataset.control === "EmptyF");
  assert.equal(emptyF.classList.contains("dc-frame-notitle"), true);
  assert.equal(
    emptyF.find((el) => el.classList.contains("dc-frame-caption")),
    null,
  );
  assert.equal(emptyF.find((el) => el.classList.contains("dc-frame-rule")).style.top, undefined);

  const normF = host.find((el) => el.dataset.control === "NormF");
  assert.equal(normF.classList.contains("dc-frame-notitle"), false);
  assert.equal(normF.find((el) => el.classList.contains("dc-frame-rule")).style.top, "6.25px");
  assert.equal(normF.find((el) => el.classList.contains("dc-frame-client")).style.top, "8px");

  const tallF = host.find((el) => el.dataset.control === "TallF");
  assert.equal(tallF.find((el) => el.classList.contains("dc-frame-rule")).style.top, "10.94px");
  assert.equal(tallF.find((el) => el.classList.contains("dc-frame-client")).style.top, "14px");
});

check(
  "renderFormCanvas applies CheckBox/OptionButton/ToggleButton alignment and checked states",
  () => {
    const host = new FakeElement("div");
    renderFormCanvas({
      canvasScroll: host,
      moduleName: "CheckForm",
      payload: {
        markup: null,
        reason: null,
        form: { caption: "Checks", width: 320, height: 140 },
        controls: [
          {
            type: "CheckBox",
            name: "Chk1",
            caption: "Left",
            left: 10,
            top: 10,
            width: 90,
            height: 20,
            alignment: 0,
            checked: true,
          },
          {
            type: "OptionButton",
            name: "Opt1",
            caption: "Selected",
            left: 10,
            top: 40,
            width: 90,
            height: 20,
            alignment: 1,
            checked: true,
          },
          {
            type: "ToggleButton",
            name: "Tog1",
            caption: "Down",
            left: 120,
            top: 10,
            width: 80,
            height: 24,
            checked: true,
          },
        ],
      },
      openTabOf: () => 0,
    });

    const chk = host.find((el) => el.dataset.control === "Chk1");
    assert.equal(chk.classList.contains("dc-align-left"), true);
    assert.equal(chk.classList.contains("dc-checked"), true);

    const opt = host.find((el) => el.dataset.control === "Opt1");
    assert.equal(opt.classList.contains("dc-align-left"), false);
    assert.equal(opt.classList.contains("dc-checked"), true);

    const tog = host.find((el) => el.dataset.control === "Tog1");
    assert.equal(tog.classList.contains("dc-checked"), true);
  },
);

check(
  "renderFormCanvas scopes sibling MultiPages, renders TextBox/ComboBox Text, WordWrap, Enabled=False, and Tab Style/Orientation",
  () => {
    const host = new FakeElement("div");
    renderFormCanvas({
      canvasScroll: host,
      moduleName: "R2Form",
      payload: {
        markup: null,
        reason: null,
        form: { caption: "R2", width: 500, height: 320, backColor: "#f0f0f0" },
        controls: [
          {
            type: "TextBox",
            name: "Txt1",
            left: 10,
            top: 10,
            width: 90,
            height: 22,
            text: "secret",
            passwordChar: "*",
          },
          {
            type: "TextBox",
            name: "TxtMulti",
            left: 110,
            top: 10,
            width: 90,
            height: 40,
            text: "Line1 Line2",
            multiLine: true,
          },
          {
            type: "ComboBox",
            name: "Cbo1",
            left: 210,
            top: 10,
            width: 90,
            height: 22,
            text: "Q1 Sales",
          },
          {
            type: "CommandButton",
            name: "BtnDis",
            caption: "Disabled",
            left: 310,
            top: 10,
            width: 80,
            height: 24,
            enabled: false,
            foreColor: "#ff0000",
          },
          {
            type: "Label",
            name: "LblWrap",
            caption: "Long wrapping text",
            left: 10,
            top: 60,
            width: 80,
            height: 30,
            wordWrap: true,
          },
          {
            type: "Label",
            name: "LblClip",
            caption: "Single line clip",
            left: 100,
            top: 60,
            width: 80,
            height: 20,
            wordWrap: false,
          },
          {
            type: "MultiPage",
            name: "MP1",
            left: 10,
            top: 110,
            width: 120,
            height: 80,
            tabStyle: 2,
          },
          { type: "Page", name: "Page1", caption: "Page1", parent: "MP1" },
          {
            type: "CommandButton",
            name: "OnlyInMP1",
            caption: "Wiz",
            left: 8,
            top: 8,
            width: 60,
            height: 20,
            parent: "Page1",
          },
          {
            type: "MultiPage",
            name: "MP2",
            left: 140,
            top: 110,
            width: 120,
            height: 80,
            tabStyle: 1,
            tabOrientation: 1,
          },
          { type: "Page", name: "Page1", caption: "Page1", parent: "MP2" },
          {
            type: "MultiPage",
            name: "MP3",
            left: 270,
            top: 110,
            width: 120,
            height: 80,
            tabOrientation: 2,
          },
          { type: "Page", name: "Page1", caption: "Page1", parent: "MP3" },
        ],
      },
      openTabOf: () => 0,
    });

    const txt1 = host.find((el) => el.dataset.control === "Txt1");
    assert.equal(txt1.children[0].textContent, "******");
    const txtMulti = host.find((el) => el.dataset.control === "TxtMulti");
    assert.equal(txtMulti.classList.contains("dc-wrap"), true);
    assert.equal(txtMulti.children[0].textContent, "Line1 Line2");
    const cbo1 = host.find((el) => el.dataset.control === "Cbo1");
    assert.equal(cbo1.children[0].textContent, "Q1 Sales");
    const btnDis = host.find((el) => el.dataset.control === "BtnDis");
    assert.equal(btnDis.classList.contains("dc-disabled"), true);
    assert.equal(btnDis.style.color, undefined);
    assert.equal(
      host.find((el) => el.dataset.control === "LblWrap").classList.contains("dc-wrap"),
      true,
    );
    assert.equal(
      host.find((el) => el.dataset.control === "LblClip").classList.contains("dc-clip"),
      true,
    );

    const mp1 = host.find((el) => el.dataset.control === "MP1");
    const mp2 = host.find((el) => el.dataset.control === "MP2");
    const mp3 = host.find((el) => el.dataset.control === "MP3");
    assert.equal(mp1.classList.contains("dc-tabs-none"), true);
    assert.ok(mp1.find((el) => el.dataset.control === "OnlyInMP1"));
    assert.equal(mp2.classList.contains("dc-tabs-buttons"), true);
    assert.equal(mp2.classList.contains("dc-tabs-bottom"), true);
    assert.equal(
      mp2.find((el) => el.dataset.control === "OnlyInMP1"),
      null,
    );
    assert.equal(mp3.classList.contains("dc-tabs-left"), true);
    assert.equal(
      mp3.find((el) => el.dataset.control === "OnlyInMP1"),
      null,
    );
  },
);

const controlsCss = await readFile(
  path.join(root, "src/starfall/designer-controls.sf.css"),
  "utf8",
);
const bridgeTs = await readFile(path.join(root, "src/bridge.ts"), "utf8");

check(
  "designer-controls.sf.css keeps opaque ButtonFace on MultiPage/TabStrip and .dc-transparent after control backgrounds",
  () => {
    assert.match(
      controlsCss,
      /\.dc-page-rule\s*\{[^}]*background:\s*var\(--dc-btnface,\s*#f0f0f0\);/,
    );
    assert.match(
      controlsCss,
      /\.dc-page-tab\s*\{[^}]*background-color:\s*var\(--dc-btnface,\s*#f0f0f0\);/,
    );
    assert.match(controlsCss, /\.dc-frame-notitle\s*>\s*\.dc-frame-rule\s*\{\s*top:\s*0;\s*\}/);
    assert.match(controlsCss, /\.dc-frame-notitle\s*>\s*\.dc-frame-client\s*\{\s*top:\s*2px;\s*\}/);
    const idxImage = controlsCss.indexOf(".dc-Image");
    const idxTransparent = controlsCss.indexOf(".dc-transparent");
    assert.ok(
      idxImage > 0 && idxTransparent > idxImage,
      ".dc-transparent must follow .dc-Image in cascade",
    );
    const idxRight = controlsCss.indexOf(".dc-tabs-right .dc-page-tab");
    const idxButtons = controlsCss.indexOf(".dc-tabs-buttons .dc-page-tab");
    assert.ok(
      idxRight > 0 && idxButtons > idxRight,
      ".dc-tabs-buttons .dc-page-tab must follow orientation tab rules in cascade",
    );
  },
);

check(
  "renderFormCanvas renders Font.Underline/Strikethrough, explicit Orientation, ShowDropButtonWhen=0, MultiRow/Page.Enabled, and Accelerator",
  () => {
    const host = new FakeElement("div");
    renderFormCanvas({
      canvasScroll: host,
      moduleName: "NovelR2Form",
      payload: {
        markup: null,
        reason: null,
        form: { caption: "R2", width: 500, height: 300, backColor: "#e6eef8" },
        controls: [
          {
            type: "Label",
            name: "LblUnder",
            caption: "Under",
            left: 10,
            top: 10,
            width: 80,
            height: 20,
            fontUnderline: true,
          },
          {
            type: "Label",
            name: "LblStrike",
            caption: "Strike",
            left: 100,
            top: 10,
            width: 80,
            height: 20,
            fontStrikethrough: true,
          },
          {
            type: "SpinButton",
            name: "SpinWV",
            left: 10,
            top: 40,
            width: 64,
            height: 24,
            orientation: 0,
          },
          {
            type: "SpinButton",
            name: "SpinTH",
            left: 80,
            top: 40,
            width: 24,
            height: 64,
            orientation: 1,
          },
          {
            type: "ScrollBar",
            name: "ScrWV",
            left: 110,
            top: 40,
            width: 64,
            height: 24,
            orientation: 0,
          },
          {
            type: "ScrollBar",
            name: "ScrTH",
            left: 180,
            top: 40,
            width: 24,
            height: 64,
            orientation: 1,
          },
          {
            type: "ComboBox",
            name: "CboNone",
            left: 220,
            top: 40,
            width: 90,
            height: 20,
            showDropButtonWhen: 0,
          },
          {
            type: "ComboBox",
            name: "CboAlways",
            left: 320,
            top: 40,
            width: 90,
            height: 20,
            showDropButtonWhen: 2,
          },
          {
            type: "CommandButton",
            name: "BtnAcc",
            caption: "Apply",
            left: 10,
            top: 120,
            width: 80,
            height: 24,
            accelerator: "A",
          },
          {
            type: "CheckBox",
            name: "ChkAcc",
            caption: "Enable Sync",
            left: 100,
            top: 120,
            width: 100,
            height: 20,
            accelerator: "E",
          },
          {
            type: "MultiPage",
            name: "MPMR",
            left: 220,
            top: 100,
            width: 140,
            height: 80,
            multiRow: true,
          },
          { type: "Page", name: "Page1", caption: "First", parent: "MPMR" },
          { type: "Page", name: "Page2", caption: "Disabled", parent: "MPMR", enabled: false },
        ],
      },
      openTabOf: () => 0,
    });

    assert.equal(
      host.find((el) => el.dataset.control === "LblUnder").classList.contains("dc-font-underline"),
      true,
    );
    assert.equal(
      host.find((el) => el.dataset.control === "LblStrike").classList.contains("dc-font-strike"),
      true,
    );
    assert.equal(
      host.find((el) => el.dataset.control === "SpinWV").classList.contains("dc-axis-v"),
      true,
    );
    assert.equal(
      host.find((el) => el.dataset.control === "SpinTH").classList.contains("dc-axis-h"),
      true,
    );
    assert.equal(
      host.find((el) => el.dataset.control === "ScrWV").classList.contains("dc-axis-v"),
      true,
    );
    assert.equal(
      host.find((el) => el.dataset.control === "ScrTH").classList.contains("dc-axis-h"),
      true,
    );

    const cboNone = host.find((el) => el.dataset.control === "CboNone");
    assert.equal(cboNone.classList.contains("dc-combo-nodrop"), true);
    assert.equal(
      cboNone.find((el) => el.classList.contains("dc-drop-arrow")),
      null,
    );
    const cboAlways = host.find((el) => el.dataset.control === "CboAlways");
    assert.equal(cboAlways.classList.contains("dc-combo-nodrop"), false);
    assert.ok(cboAlways.find((el) => el.classList.contains("dc-drop-arrow")));

    const btnAcc = host.find((el) => el.dataset.control === "BtnAcc");
    const btnU = btnAcc.find((el) => el.tagName === "U");
    assert.equal(btnU?.textContent, "A");
    const chkAcc = host.find((el) => el.dataset.control === "ChkAcc");
    const chkU = chkAcc.find((el) => el.tagName === "U");
    assert.equal(chkU?.textContent, "E");

    const mpmr = host.find((el) => el.dataset.control === "MPMR");
    assert.equal(mpmr.classList.contains("dc-tabs-multirow"), true);
    const disTab = mpmr.find((el) => el.dataset.page === "Page2");
    assert.equal(disTab?.classList.contains("dc-disabled"), true);
  },
);

check(
  "bridge.ts clears pending stubReveal unconditionally when activating a non-code face (#686)",
  () => {
    assert.match(
      bridgeTs,
      /this\.docSync\.clearStubReveal\(face\s*\?\s*undefined\s*:\s*moduleName\);/,
    );
  },
);

console.log(`${passed}/${passed + failed} passed`);
if (failed > 0) {
  process.exit(1);
}
