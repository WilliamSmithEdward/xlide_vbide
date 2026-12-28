import assert from "node:assert/strict";
import { importTsModule, importTsSource } from "./_bundle.mjs";
import path from "node:path";
import { editorRoot } from "./_bundle.mjs";

const { CallStackStore, parseCallStackFrame } = await importTsModule("src/callstack.ts");

assert.deepEqual(parseCallStackFrame("VBAProject.Module1.Compute", 42), {
  project: "VBAProject",
  module: "Module1",
  procedure: "Compute",
  line: 42,
  raw: "VBAProject.Module1.Compute",
  navigable: true,
});
assert.deepEqual(parseCallStackFrame("Helper.Demo", 5), {
  project: null,
  module: "Helper",
  procedure: "Demo",
  line: 5,
  raw: "Helper.Demo",
  navigable: true,
});
assert.deepEqual(parseCallStackFrame("[<Non-Basic Code>]"), {
  project: null,
  module: "",
  procedure: "[<Non-Basic Code>]",
  line: null,
  raw: "[<Non-Basic Code>]",
  navigable: false,
});
// Bidi controls, fullwidth CJK brackets, angle brackets, 1-part, and dot-only edge cases
assert.deepEqual(parseCallStackFrame("\u200FVBAProject.Mod1.RunIt\u200E", 7), {
  project: "VBAProject",
  module: "Mod1",
  procedure: "RunIt",
  line: 7,
  raw: "VBAProject.Mod1.RunIt",
  navigable: true,
});
assert.deepEqual(parseCallStackFrame("DebugFixture.xlsm.Mod1.RunIt", 11), {
  project: "DebugFixture.xlsm",
  module: "Mod1",
  procedure: "RunIt",
  line: 11,
  raw: "DebugFixture.xlsm.Mod1.RunIt",
  navigable: true,
});
for (const nonNav of [
  "<Non-Basic Code>",
  "［＜非 Basic コード＞］",
  "【Non-Basic】",
  "OnlyOne",
  ".",
  "...",
]) {
  const parsed = parseCallStackFrame(nonNav);
  assert.ok(parsed, `Expected parsed object for ${nonNav}`);
  assert.equal(parsed.navigable, false, `Expected non-navigable for ${nonNav}`);
  assert.equal(parsed.module, "", `Expected empty module for ${nonNav}`);
  assert.equal(parsed.procedure, nonNav, `Expected preserved procedure for ${nonNav}`);
}
assert.equal(parseCallStackFrame("   "), null);

const store = new CallStackStore();
let updates = 0;
store.onDidChange(() => {
  updates++;
});
store.setFromBreakContext(true, "Helper.Demo", 5);
assert.equal(store.isStopped(), true);
assert.equal(store.isFullChain(), false);
assert.equal(store.all().length, 1);
assert.equal(store.all()[0].procedure, "Demo");
assert.equal(updates, 1);

// Idempotent update does not re-emit
store.setFromBreakContext(true, "Helper.Demo", 5);
assert.equal(updates, 1);

// Host-pushed full native call chain (#560) survives routine Locals break-context updates
store.setHostFrames(
  true,
  [
    {
      index: 0,
      project: "VBAProject",
      module: "Module1",
      procedure: "ProcC",
      line: 12,
      raw: "VBAProject.Module1.ProcC",
      navigable: true,
    },
    {
      index: 1,
      project: "VBAProject",
      module: "Module1",
      procedure: "ProcB",
      line: 7,
      raw: "VBAProject.Module1.ProcB",
      navigable: true,
    },
    {
      index: 2,
      project: "VBAProject",
      module: "Module1",
      procedure: "ProcA",
      line: null,
      raw: "VBAProject.Module1.ProcA",
      navigable: true,
    },
  ],
  1,
  true,
);
assert.equal(store.isFullChain(), true);
assert.equal(store.activeFrameIndex(), 1);
assert.equal(store.all().length, 3);
const updatesBeforeContext = updates;
store.setFromBreakContext(true, "Module1.ProcC", 12);
assert.equal(store.all().length, 3);
assert.equal(updates, updatesBeforeContext);

// Switching back to current-procedure mode falls back cleanly to latest break context
store.setHostFrames(true, [], 0, false);
assert.equal(store.isFullChain(), false);
assert.equal(store.all().length, 1);
assert.equal(store.all()[0].procedure, "ProcC");

// Host-supplied current-procedure frame preserves exact workbook display name across Locals refreshes
store.setHostFrames(
  true,
  [
    {
      index: 0,
      project: "DebugFixture.xlsm",
      module: "Module1",
      procedure: "Leaf",
      line: 11,
      raw: "DebugFixture.xlsm.Module1.Leaf",
      navigable: true,
    },
  ],
  0,
  false,
);
assert.equal(store.isFullChain(), false);
assert.equal(store.all().length, 1);
assert.equal(store.all()[0].procedure, "Leaf");
store.setFromBreakContext(true, null, 11);
assert.equal(store.all().length, 1);
assert.equal(store.all()[0].project, "DebugFixture.xlsm");
store.setFromBreakContext(true, "VBAProject.Module1.Leaf", 11);
assert.equal(store.all().length, 1);
assert.equal(store.all()[0].project, "DebugFixture.xlsm");

// Resume clears stack immediately
store.setFromBreakContext(false, null, null);
assert.equal(store.isStopped(), false);
assert.equal(store.isFullChain(), false);
assert.equal(store.all().length, 0);

// CallStackPane DOM-stub verification: non-navigable rows get tabIndex=-1 & aria-disabled,
// fullChain click dispatches selectFrame, current mode dispatches navigate, mode select fires changeMode.
{
  class FakeEl {
    constructor(tag) {
      this.tagName = tag.toUpperCase();
      this.children = [];
      this.dataset = {};
      this.attrs = new Map();
      this.listeners = new Map();
      this.className = "";
      this.textContent = "";
      this.title = "";
      this.value = "";
      this.disabled = false;
      this.tabIndex = 0;
      this.parent = null;
    }
    append(...nodes) {
      for (const node of nodes) {
        if (node && node.tagName === "#FRAGMENT") {
          for (const child of node.children) {
            child.parent = this;
            this.children.push(child);
          }
        } else if (node) {
          node.parent = this;
          this.children.push(node);
        }
      }
    }
    appendChild(node) {
      this.append(node);
      return node;
    }
    replaceChildren(...nodes) {
      this.children = [];
      this.append(...nodes);
    }
    setAttribute(name, val) {
      this.attrs.set(name, String(val));
      if (name.startsWith("data-")) {
        const camel = name.slice(5).replace(/-([a-z])/g, (_, c) => c.toUpperCase());
        this.dataset[camel] = String(val);
      }
    }
    getAttribute(name) {
      if (name === "data-cs-i" && this.dataset.csI !== undefined) return this.dataset.csI;
      return this.attrs.get(name) ?? null;
    }
    addEventListener(type, fn) {
      const list = this.listeners.get(type) ?? [];
      list.push(fn);
      this.listeners.set(type, list);
    }
    dispatch(type, event) {
      for (const fn of this.listeners.get(type) ?? []) {
        fn(event);
      }
    }
    closest(selector) {
      let cur = this;
      while (cur) {
        if (selector === "[data-cs-i]" && cur.dataset.csI !== undefined) return cur;
        if (selector === "button" && cur.tagName === "BUTTON") return cur;
        cur = cur.parent;
      }
      return null;
    }
    querySelector(selector) {
      if (selector.startsWith("#")) {
        const id = selector.slice(1);
        return this.find((n) => n.id === id);
      }
      const m = /^\[data-cs-i="(\d+)"\]$/.exec(selector);
      if (m) return this.find((n) => n.dataset.csI === m[1]);
      return null;
    }
    find(pred) {
      if (pred(this)) return this;
      for (const child of this.children) {
        const hit = child.find(pred);
        if (hit) return hit;
      }
      return null;
    }
    focus() {
      this.wasFocused = true;
    }
  }

  const prevDoc = globalThis.document;
  const prevWin = globalThis.window;
  const prevHtmlEl = globalThis.HTMLElement;
  globalThis.HTMLElement = FakeEl;
  globalThis.window = {
    addEventListener() {},
    removeEventListener() {},
  };
  globalThis.document = {
    documentElement: new FakeEl("html"),
    createElement: (tag) => new FakeEl(tag),
    createDocumentFragment: () => new FakeEl("#fragment"),
  };

  try {
    const paneMod = await importTsSource(
      `export * from "./callstack.ts";\nexport * from "./callstackpane.ts";\n`,
      { resolveDir: path.join(editorRoot, "src") },
    );
    const root = new FakeEl("div");
    const list = Object.assign(new FakeEl("div"), { id: "callstack-list" });
    const modeSelect = Object.assign(new FakeEl("select"), { id: "callstack-mode" });
    const nativeBtn = Object.assign(new FakeEl("button"), { id: "callstack-native" });
    const summary = Object.assign(new FakeEl("span"), { id: "callstack-summary" });
    root.append(list, modeSelect, nativeBtn, summary);

    const paneStore = new paneMod.CallStackStore();
    const navigated = [];
    const selectedFrames = [];
    const modesChanged = [];
    let badges = [];
    let nativeOpened = 0;

    new paneMod.CallStackPane(root, paneStore, {
      navigate: (mod, line, proj) => navigated.push({ mod, line, proj }),
      selectFrame: (idx) => selectedFrames.push(idx),
      changeMode: (mode) => modesChanged.push(mode),
      openNativeCallStack: () => nativeOpened++,
      badge: (c) => badges.push(c),
    });

    assert.equal(nativeBtn.disabled, true);
    assert.equal(badges.at(-1), 0);

    // Push full chain with a non-basic middle frame
    paneStore.setHostFrames(
      true,
      [
        {
          index: 0,
          project: "Book1",
          module: "Mod1",
          procedure: "Leaf",
          line: 10,
          raw: "Book1.Mod1.Leaf",
          navigable: true,
        },
        {
          index: 1,
          project: null,
          module: "",
          procedure: "[<Non-Basic Code>]",
          line: null,
          raw: "[<Non-Basic Code>]",
          navigable: false,
        },
        {
          index: 2,
          project: "Book1",
          module: "Mod1",
          procedure: "Root",
          line: null,
          raw: "Book1.Mod1.Root",
          navigable: true,
        },
      ],
      0,
      true,
    );
    assert.equal(nativeBtn.disabled, false);
    assert.equal(list.children.length, 3);
    assert.equal(list.children[0].tabIndex, 0);
    assert.equal(list.children[1].tabIndex, -1);
    assert.equal(list.children[1].getAttribute("aria-disabled"), "true");
    assert.equal(list.children[2].tabIndex, 0);

    // Clicking non-basic frame does nothing; clicking frame 2 selects frame 2 in fullChain mode
    list.dispatch("click", { target: list.children[1] });
    assert.deepEqual(selectedFrames, []);
    list.dispatch("click", { target: list.children[2] });
    assert.deepEqual(selectedFrames, [2]);

    // Switching to current mode navigates directly instead of calling selectFrame
    paneStore.setHostFrames(
      true,
      [
        {
          index: 0,
          project: "Book1",
          module: "Mod1",
          procedure: "Leaf",
          line: 10,
          raw: "Book1.Mod1.Leaf",
          navigable: true,
        },
      ],
      0,
      false,
    );
    list.dispatch("click", { target: list.children[0] });
    assert.deepEqual(navigated, [{ mod: "Mod1", line: 10, proj: "Book1" }]);

    // Mode select emits changeMode
    modeSelect.value = "fullChain";
    modeSelect.dispatch("change", {});
    assert.deepEqual(modesChanged, ["fullChain"]);

    // Native button click
    nativeBtn.dispatch("click", {});
    assert.equal(nativeOpened, 1);
  } finally {
    globalThis.document = prevDoc;
    globalThis.window = prevWin;
    globalThis.HTMLElement = prevHtmlEl;
  }
}

console.log(
  "ok   CallStackStore and CallStackPane parse frames, manage full native call chains (#560), and guard non-basic rows",
);
