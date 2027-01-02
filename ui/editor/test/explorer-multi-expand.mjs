import assert from "node:assert/strict";
import { performance } from "node:perf_hooks";
import { importTsSource } from "./_bundle.mjs";

// Minimal DOM harness supporting DocumentFragment, dataset, attributes, classList, and
// targeted querySelector / querySelectorAll for Explorer rendering and moveProcedureMarkInDom.
class FakeClassList {
  constructor() {
    this._set = new Set();
  }
  add(...names) {
    for (const n of names) if (n) this._set.add(n);
  }
  remove(...names) {
    for (const n of names) this._set.delete(n);
  }
  contains(name) {
    return this._set.has(name);
  }
  toString() {
    return [...this._set].join(" ");
  }
}

function parseClassList(str) {
  const cl = new FakeClassList();
  for (const part of String(str ?? "").split(/\s+/)) {
    if (part) cl.add(part);
  }
  return cl;
}

class FakeNode {
  constructor(tag) {
    this.tagName = tag.toUpperCase();
    this.children = [];
    this.parentNode = null;
    this.attrs = new Map();
    this.classList = new FakeClassList();
    this.style = {
      _props: new Map(),
      setProperty(k, v) {
        this._props.set(k, String(v));
      },
      getPropertyValue(k) {
        return this._props.get(k) ?? "";
      },
    };
    this.scrollTop = 0;
    this.clientWidth = 240;
    this.clientHeight = 600;
    this.textContent = "";
    this.title = "";
    this.type = "";
    this.id = "";
    this.tabIndex = 0;
    this._listeners = new Map();
    this.dataset = new Proxy(
      {},
      {
        get: (_, prop) => {
          const attr = "data-" + String(prop).replace(/[A-Z]/g, (m) => `-${m.toLowerCase()}`);
          return this.attrs.get(attr);
        },
        set: (_, prop, value) => {
          const attr = "data-" + String(prop).replace(/[A-Z]/g, (m) => `-${m.toLowerCase()}`);
          this.attrs.set(attr, String(value));
          return true;
        },
      },
    );
  }
  get className() {
    return this.classList.toString();
  }
  set className(val) {
    this.classList = parseClassList(val);
  }
  set innerHTML(val) {
    this._innerHTML = String(val);
    this.children = [];
  }
  get innerHTML() {
    return this._innerHTML ?? "";
  }
  setAttribute(name, value) {
    if (name === "class") {
      this.classList = parseClassList(value);
      return;
    }
    this.attrs.set(name, String(value));
  }
  getAttribute(name) {
    if (name === "class") return this.className;
    return this.attrs.has(name) ? this.attrs.get(name) : null;
  }
  removeAttribute(name) {
    this.attrs.delete(name);
  }
  appendChild(node) {
    if (node.tagName === "#FRAGMENT") {
      for (const child of node.children) {
        child.parentNode = this;
        this.children.push(child);
      }
      node.children = [];
      return node;
    }
    node.parentNode = this;
    this.children.push(node);
    return node;
  }
  append(...nodes) {
    for (const node of nodes) {
      if (typeof node === "string") {
        this.textContent += node;
      } else {
        this.appendChild(node);
      }
    }
  }
  replaceChildren(...nodes) {
    this.children = [];
    for (const node of nodes) {
      this.appendChild(node);
    }
  }
  addEventListener(type, fn) {
    if (!this._listeners.has(type)) this._listeners.set(type, []);
    this._listeners.get(type).push(fn);
  }
  removeEventListener(type, fn) {
    const arr = this._listeners.get(type);
    if (!arr) return;
    const idx = arr.indexOf(fn);
    if (idx >= 0) arr.splice(idx, 1);
  }
  contains(target) {
    let cur = target;
    while (cur) {
      if (cur === this) return true;
      cur = cur.parentNode;
    }
    return false;
  }
  matches(selector) {
    if (selector === ":hover") return false;
    return matchesSimpleSelector(this, selector);
  }
  closest(selector) {
    let cur = this;
    while (cur) {
      if (matchesSimpleSelector(cur, selector)) return cur;
      cur = cur.parentNode;
    }
    return null;
  }
  querySelectorAll(selector) {
    const out = [];
    const walk = (node) => {
      for (const child of node.children) {
        if (matchesSimpleSelector(child, selector)) out.push(child);
        walk(child);
      }
    };
    walk(this);
    return out;
  }
  querySelector(selector) {
    return this.querySelectorAll(selector)[0] ?? null;
  }
  getBoundingClientRect() {
    return { top: 0, bottom: 20, left: 0, right: 200, width: 200, height: 20 };
  }
  cloneNode(deep = false) {
    const copy = new FakeNode(this.tagName);
    for (const [k, v] of this.attrs) copy.attrs.set(k, v);
    copy.classList = parseClassList(this.className);
    copy.textContent = this.textContent;
    if (deep) {
      for (const child of this.children) copy.appendChild(child.cloneNode(true));
    }
    return copy;
  }
  focus() {}
}

function matchesSimpleSelector(el, selector) {
  for (const part of selector.split(",")) {
    const trimmed = part.trim();
    if (!trimmed) continue;
    let ok = true;
    const classes = [...trimmed.matchAll(/\.([A-Za-z0-9_-]+)/g)].map((m) => m[1]);
    for (const cls of classes) {
      if (!el.classList.contains(cls)) {
        ok = false;
        break;
      }
    }
    if (!ok) continue;
    const attrs = [...trimmed.matchAll(/\[([^\]=]+)(?:="([^"]*)")?\]/g)];
    for (const [, name, val] of attrs) {
      const actual = el.getAttribute(name);
      if (val === undefined) {
        if (actual === null) {
          ok = false;
          break;
        }
      } else if (actual !== val.replace(/\\(.)/g, "$1")) {
        ok = false;
        break;
      }
    }
    if (ok && (classes.length > 0 || attrs.length > 0)) return true;
  }
  return false;
}

globalThis.HTMLElement = FakeNode;
globalThis.CSS = { escape: (s) => String(s).replace(/(["\\])/g, "\\$1") };
globalThis.window = {
  addEventListener() {},
  removeEventListener() {},
  setTimeout,
  clearTimeout,
};
globalThis.document = {
  activeElement: null,
  createElement: (tag) => new FakeNode(tag),
  createElementNS: (_ns, tag) => new FakeNode(tag),
  createTextNode: (text) => {
    const n = new FakeNode("#TEXT");
    n.textContent = String(text ?? "");
    return n;
  },
  createDocumentFragment: () => new FakeNode("#FRAGMENT"),
};

const mod = await importTsSource(`
  export { Explorer, ComponentKind } from "./src/explorer.ts";
  export { applySettings, DEFAULT_SETTINGS, currentSettings } from "./src/settings.ts";
  export { countsDelta, formatProblemCountKeyForLog, problemCountKey } from "./src/explorer/model.ts";
`);

const {
  Explorer,
  ComponentKind,
  applySettings,
  DEFAULT_SETTINGS,
  countsDelta,
  formatProblemCountKeyForLog,
  problemCountKey,
} = mod;

async function flushMicrotasks(rounds = 4) {
  for (let i = 0; i < rounds; i += 1) {
    await Promise.resolve();
  }
}

function makeProcedures(moduleName, count) {
  const list = [];
  for (let i = 1; i <= count; i += 1) {
    list.push({
      name: i === 1 ? "Init" : `Step${i}`,
      kind: i % 2 === 0 ? "function" : "sub",
      line: i * 10,
      visibility: "Public",
      detail: `${moduleName}.Step${i}`,
    });
  }
  return list;
}

// =========================================================================
// 1. Functional behavior across always / onEditorFollow / keepOpen + multi-project
// =========================================================================
{
  applySettings({
    ...DEFAULT_SETTINGS,
    treeFollowsEditor: true,
    explorerModuleAutoCollapse: "always",
  });
  const root = new FakeNode("div");
  const outlineCalls = [];
  const explorer = new Explorer(root, {
    select() {},
    open() {},
    openDesigner() {},
    openProcedure() {},
    context() {},
    projectAdd() {},
    changeView() {},
    changeSort() {},
    dragRow() {},
    outline: async (module, project) => {
      outlineCalls.push(`${project ?? ""}:${module}`);
      return makeProcedures(module, 3);
    },
  });

  explorer.setProjects([
    {
      name: "Book1.xlsm",
      components: [
        { name: "Module1", kind: ComponentKind.Standard },
        { name: "Module2", kind: ComponentKind.Standard },
        { name: "Module3", kind: ComponentKind.Standard },
      ],
    },
    {
      name: "Book2.xlsm",
      components: [{ name: "Module1", kind: ComponentKind.Standard }],
    },
  ]);

  // Default "always": accordion folds previous module on both setActive and manual unfold.
  explorer.setActive("Module1", "Book1.xlsm");
  await flushMicrotasks();
  assert.deepEqual(
    explorer.treeState().unfoldedModules.map((m) => `${m.project}:${m.module}`),
    ["Book1.xlsm:Module1"],
  );
  explorer.unfold("Module2", "Book1.xlsm");
  await flushMicrotasks();
  assert.deepEqual(
    explorer.treeState().unfoldedModules.map((m) => `${m.project}:${m.module}`),
    ["Book1.xlsm:Module2"],
  );

  // "onEditorFollow": manual unfold keeps previous modules open, editor follow collapses others.
  applySettings({ explorerModuleAutoCollapse: "onEditorFollow" });
  explorer.unfold("Module1", "Book1.xlsm");
  explorer.unfold("Module3", "Book1.xlsm");
  await flushMicrotasks();
  assert.deepEqual(
    explorer.treeState().unfoldedModules.map((m) => m.module),
    ["Module2", "Module1", "Module3"],
  );
  // Editor tab switch collapses others and opens only the followed module.
  explorer.setActive("Module3", "Book1.xlsm");
  await flushMicrotasks();
  assert.deepEqual(
    explorer.treeState().unfoldedModules.map((m) => m.module),
    ["Module3"],
  );

  // "keepOpen": editor follow AND manual unfold accumulate expanded modules across projects.
  applySettings({ explorerModuleAutoCollapse: "keepOpen" });
  explorer.setActive("Module1", "Book1.xlsm");
  explorer.setActive("Module1", "Book2.xlsm");
  explorer.unfold("Module2", "Book1.xlsm");
  await flushMicrotasks();
  assert.deepEqual(
    explorer.treeState().unfoldedModules.map((m) => `${m.project}:${m.module}`),
    ["Book1.xlsm:Module3", "Book1.xlsm:Module1", "Book2.xlsm:Module1", "Book1.xlsm:Module2"],
  );

  // Duplicate module+procedure names across two projects highlight ONLY the active project's row.
  explorer.setCaret("Module1", "Book2.xlsm", 10, "Init");
  const markedRows = root.querySelectorAll(".tree-proc.current");
  assert.equal(markedRows.length, 1);
  assert.equal(markedRows[0].dataset.procProject, "Book2.xlsm");
  assert.equal(markedRows[0].dataset.procModule, "Module1");

  // collapseAll(false) (closing last tab) keeps modules expanded under keepOpen; collapseAll(true) folds all.
  explorer.collapseAll(false);
  assert.equal(explorer.treeState().unfoldedModules.length, 4);
  explorer.collapseAll(true);
  assert.equal(explorer.treeState().unfoldedModules.length, 0);
  assert.equal(explorer.treeState().unfolded, null);

  // Removing one expanded module via setProjects prunes only that module, leaving others open.
  explorer.unfold("Module1", "Book1.xlsm");
  explorer.unfold("Module2", "Book1.xlsm");
  await flushMicrotasks();
  explorer.setProjects([
    {
      name: "Book1.xlsm",
      components: [
        { name: "Module1", kind: ComponentKind.Standard },
        { name: "Module3", kind: ComponentKind.Standard },
      ],
    },
  ]);
  await flushMicrotasks();
  assert.deepEqual(
    explorer.treeState().unfoldedModules.map((m) => m.module),
    ["Module1"],
  );

  // Switching back to "always" trims multiple expanded modules to one immediately.
  explorer.unfold("Module3", "Book1.xlsm");
  await flushMicrotasks();
  assert.equal(explorer.treeState().unfoldedModules.length, 2);
  applySettings({ explorerModuleAutoCollapse: "always" });
  assert.equal(explorer.treeState().unfoldedModules.length, 1);

  console.log(
    "ok   Explorer multi-module auto-collapse modes, cross-project caret mark, and Collapse All (#579)",
  );
}

// =========================================================================
// 2. Performance validation: 30 expanded modules x 25 procedures (750 rows)
// =========================================================================
{
  applySettings({
    ...DEFAULT_SETTINGS,
    treeFollowsEditor: true,
    explorerModuleAutoCollapse: "keepOpen",
  });
  const root = new FakeNode("div");
  let replaceChildrenCalls = 0;
  const origReplaceChildren = root.replaceChildren.bind(root);
  root.replaceChildren = (...args) => {
    replaceChildrenCalls += 1;
    return origReplaceChildren(...args);
  };

  let outlineFetches = 0;
  const pendingResolvers = [];
  const MODULE_COUNT = 30;
  const PROCS_PER_MODULE = 25;

  const explorer = new Explorer(root, {
    select() {},
    open() {},
    openDesigner() {},
    openProcedure() {},
    context() {},
    projectAdd() {},
    changeView() {},
    changeSort() {},
    dragRow() {},
    outline: (module) => {
      outlineFetches += 1;
      return new Promise((resolve) => {
        pendingResolvers.push(() => resolve(makeProcedures(module, PROCS_PER_MODULE)));
      });
    },
  });

  const components = Array.from({ length: MODULE_COUNT + 5 }, (_, i) => ({
    name: `Mod${String(i + 1).padStart(2, "0")}`,
    kind: ComponentKind.Standard,
  }));
  explorer.setProjects([{ name: "BigBook.xlsm", components }]);

  // Expand 30 modules simultaneously under keepOpen.
  const tExpandStart = performance.now();
  for (let i = 1; i <= MODULE_COUNT; i += 1) {
    explorer.setActive(`Mod${String(i).padStart(2, "0")}`, "BigBook.xlsm");
  }
  assert.equal(explorer.treeState().unfoldedModules.length, MODULE_COUNT);
  assert.equal(outlineFetches, MODULE_COUNT, "each expanded module fetches its outline once");

  // Resolve all 30 outlines in one burst: microtask coalescing must produce exactly 1 full DOM rebuild!
  replaceChildrenCalls = 0;
  for (const resolve of pendingResolvers.splice(0)) {
    resolve();
  }
  await flushMicrotasks();
  const expandAndRenderMs = performance.now() - tExpandStart;
  assert.equal(
    replaceChildrenCalls,
    1,
    `expected 1 coalesced DOM rebuild for 30 concurrent outlines, got ${replaceChildrenCalls}`,
  );
  const procRowsDrawn = root.querySelectorAll(".tree-proc").length;
  assert.equal(procRowsDrawn, MODULE_COUNT * PROCS_PER_MODULE, "all 750 procedure rows drawn");

  // Problem count update affecting 1 module must fetch ONLY that 1 module's outline (not 30!).
  outlineFetches = 0;
  const counts = new Map();
  counts.set(problemCountKey("BigBook.xlsm", "Mod05"), { count: 2, badgeType: "error" });
  explorer.setProblemCounts(counts);
  assert.equal(
    outlineFetches,
    1,
    `setProblemCounts for 1 changed module must fetch 1 outline (not ${MODULE_COUNT}), got ${outlineFetches}`,
  );
  for (const resolve of pendingResolvers.splice(0)) resolve();
  await flushMicrotasks();

  // refreshExpandedOutline for 1 edited module must fetch ONLY that 1 module (not 30!).
  outlineFetches = 0;
  explorer.refreshExpandedOutline("Mod12", "BigBook.xlsm", true);
  assert.equal(
    outlineFetches,
    1,
    `expected 1 outline fetch for edited module, got ${outlineFetches}`,
  );
  for (const resolve of pendingResolvers.splice(0)) resolve();
  await flushMicrotasks();

  // refreshExpandedOutline for an UNEXPANDED module must fetch 0 outlines!
  outlineFetches = 0;
  explorer.refreshExpandedOutline("Mod35", "BigBook.xlsm", true);
  assert.equal(outlineFetches, 0, `expected 0 fetches for collapsed module, got ${outlineFetches}`);

  // 100 caret moves across 30 expanded modules (750 rows) must perform 0 full DOM rebuilds!
  replaceChildrenCalls = 0;
  const tCaretStart = performance.now();
  for (let i = 0; i < 100; i += 1) {
    const modNum = (i % MODULE_COUNT) + 1;
    const procIdx = (i % PROCS_PER_MODULE) + 1;
    const modName = `Mod${String(modNum).padStart(2, "0")}`;
    const procName = procIdx === 1 ? "Init" : `Step${procIdx}`;
    explorer.setCaret(modName, "BigBook.xlsm", procIdx * 10, procName);
  }
  const caret100Ms = performance.now() - tCaretStart;
  assert.equal(
    replaceChildrenCalls,
    0,
    `100 caret moves across 750 procedure rows triggered ${replaceChildrenCalls} DOM rebuild(s)`,
  );
  assert.ok(caret100Ms < 50, `100 caret moves across 750 rows took ${caret100Ms.toFixed(1)}ms`);

  // Single full render with 750 procedure rows stays fast.
  const tRenderStart = performance.now();
  explorer.setProjectExpanded("BigBook.xlsm", true);
  const fullRenderMs = performance.now() - tRenderStart;
  assert.ok(
    fullRenderMs < 250,
    `full render of 750 procedure rows took ${fullRenderMs.toFixed(1)}ms`,
  );

  console.log(
    `ok   Explorer multi-expand perf (30 modules / 750 procs): burstRender=1, expand=${expandAndRenderMs.toFixed(1)}ms, 100xCaret=${caret100Ms.toFixed(1)}ms (0 rebuilds), fullRender=${fullRenderMs.toFixed(1)}ms (#579)`,
  );
}

// ---------------------------------------------------------------------------
// 7. countsDelta formats composite problemCountKey without raw NUL bytes (#687)
// ---------------------------------------------------------------------------
{
  const beforeCounts = new Map();
  const afterCounts = new Map([
    [problemCountKey("DebugFixture.xlsm", "CsConcA"), { count: 2, badgeType: "info" }],
    [problemCountKey("", "Module1"), { count: 1, badgeType: "error" }],
  ]);
  const delta = countsDelta(beforeCounts, afterCounts);
  assert.ok(
    !delta.includes("\0"),
    `countsDelta must not emit raw NUL bytes: ${JSON.stringify(delta)}`,
  );
  assert.ok(delta.includes("debugfixture.xlsm:csconca - -> 2(info)"), `unexpected delta: ${delta}`);
  assert.ok(delta.includes("module1 - -> 1(error)"), `unexpected projectless delta: ${delta}`);
  assert.equal(formatProblemCountKeyForLog("plainkey"), "plainkey");
  console.log("ok   countsDelta and formatProblemCountKeyForLog avoid raw NUL bytes (#687)");
}
