import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

class FakeClassList {
  constructor(owner) {
    this.owner = owner;
    this.set = new Set();
  }
  syncFromClassName(value) {
    this.set = new Set(
      String(value || "")
        .split(/\s+/)
        .filter(Boolean),
    );
  }
  add(...tokens) {
    for (const token of tokens) {
      if (token) this.set.add(token);
    }
    this.owner._className = [...this.set].join(" ");
  }
  remove(...tokens) {
    for (const token of tokens) this.set.delete(token);
    this.owner._className = [...this.set].join(" ");
  }
  toggle(token, force) {
    if (force === undefined) {
      if (this.set.has(token)) this.set.delete(token);
      else this.set.add(token);
    } else if (force) {
      this.set.add(token);
    } else {
      this.set.delete(token);
    }
    this.owner._className = [...this.set].join(" ");
  }
  contains(token) {
    return this.set.has(token);
  }
}

class FakeElement {
  constructor(tagName) {
    this.tagName = String(tagName || "div").toUpperCase();
    this.id = "";
    this._className = "";
    this.classList = new FakeClassList(this);
    this.dataset = {};
    this.attributes = new Map();
    this.children = [];
    this.parentNode = null;
    this.listeners = new Map();
    this.hidden = false;
    this.disabled = false;
    this.value = "";
    this.text = "";
    this.title = "";
    this.placeholder = "";
    this.type = "";
    this.tabIndex = -1;
    this.scrollTop = 0;
    this._textContent = "";
    this.innerHTML = "";
  }
  get className() {
    return this._className;
  }
  set className(v) {
    this._className = String(v || "");
    this.classList.syncFromClassName(this._className);
  }
  get textContent() {
    if (this.children.length === 0) return this._textContent;
    return this._textContent + this.children.map((c) => c.textContent).join("");
  }
  set textContent(v) {
    this.children = [];
    this._textContent = String(v ?? "");
  }
  get options() {
    return this.children.filter((c) => c.tagName === "OPTION");
  }
  setAttribute(name, value) {
    this.attributes.set(name, String(value));
  }
  getAttribute(name) {
    return this.attributes.has(name) ? this.attributes.get(name) : null;
  }
  removeAttribute(name) {
    this.attributes.delete(name);
  }
  addEventListener(type, fn) {
    const list = this.listeners.get(type) ?? [];
    list.push(fn);
    this.listeners.set(type, list);
  }
  dispatchEvent(event) {
    for (const fn of this.listeners.get(event.type) ?? []) {
      fn(event);
    }
    return true;
  }
  click() {
    this.dispatchEvent({ type: "click", target: this, preventDefault() {} });
  }
  appendChild(child) {
    if (child.tagName === "#FRAGMENT") {
      for (const nested of [...child.children]) {
        this.appendChild(nested);
      }
      child.children = [];
      return child;
    }
    child.parentNode = this;
    this.children.push(child);
    return child;
  }
  append(...nodes) {
    for (const node of nodes) {
      if (node) this.appendChild(node);
    }
  }
  replaceChildren(...nodes) {
    this.children = [];
    this._textContent = "";
    this.append(...nodes);
  }
  remove() {
    if (this.parentNode) {
      const idx = this.parentNode.children.indexOf(this);
      if (idx >= 0) this.parentNode.children.splice(idx, 1);
      this.parentNode = null;
    }
  }
  contains(node) {
    if (node === this) return true;
    return this.children.some((c) => c.contains(node));
  }
  matches(selector) {
    if (selector.startsWith("#")) return this.id === selector.slice(1);
    if (selector === ".row[data-line]") {
      return this.classList.contains("row") && this.dataset.line !== undefined;
    }
    if (selector === ".panel-empty") return this.classList.contains("panel-empty");
    if (selector === ".panel-status-banner") return this.classList.contains("panel-status-banner");
    if (selector === "button") return this.tagName === "BUTTON";
    if (selector === "select") return this.tagName === "SELECT";
    if (selector === ".filter-count") return this.classList.contains("filter-count");
    const attrMatch = /^\[([a-z0-9-]+)="([^"]+)"\]$/i.exec(selector);
    if (attrMatch) {
      const key = attrMatch[1];
      const expected = attrMatch[2];
      if (key.startsWith("data-")) {
        const camel = key.slice(5).replace(/-([a-z])/g, (_, ch) => ch.toUpperCase());
        return this.dataset[camel] === expected || this.getAttribute(key) === expected;
      }
      return this.getAttribute(key) === expected;
    }
    if (selector === "[data-severity-filter]") {
      return (
        this.dataset.severityFilter !== undefined || this.attributes.has("data-severity-filter")
      );
    }
    return false;
  }
  querySelectorAll(selector) {
    const hits = [];
    const walk = (node) => {
      for (const child of node.children) {
        if (child.matches(selector)) hits.push(child);
        walk(child);
      }
    };
    walk(this);
    return hits;
  }
  querySelector(selector) {
    return this.querySelectorAll(selector)[0] ?? null;
  }
  closest(selector) {
    let cur = this;
    while (cur) {
      if (cur.matches(selector)) return cur;
      cur = cur.parentNode;
    }
    return null;
  }
}

globalThis.HTMLElement = FakeElement;
globalThis.document = {
  activeElement: null,
  createElement(tag) {
    return new FakeElement(tag);
  },
  createDocumentFragment() {
    return new FakeElement("#FRAGMENT");
  },
  addEventListener() {},
  removeEventListener() {},
};

const { ProblemsPanel } = await importTsModule("src/shell/problemsPanel.ts");

function makeRoot() {
  const root = new FakeElement("div");
  const filters = new FakeElement("div");
  filters.id = "problems-filters";
  for (const group of ["errors", "warnings", "messages"]) {
    const btn = new FakeElement("button");
    btn.className = "problems-filter";
    btn.dataset.severityFilter = group;
    btn.setAttribute("aria-pressed", "true");
    const count = new FakeElement("span");
    count.className = "filter-count";
    btn.appendChild(count);
    filters.appendChild(btn);
  }
  const list = new FakeElement("div");
  list.id = "panel-list";
  root.append(filters, list);
  const statusProblems = new FakeElement("button");
  return { root, list, filters, statusProblems };
}

let reanalyseClicks = 0;
let mockProjects = [{ name: "Book1.xlsm", components: [], locked: false, ignored: false }];
const { root, list, filters, statusProblems } = makeRoot();
const panel = new ProblemsPanel(root, statusProblems, {
  navigate() {},
  quickFixesFor: async () => [],
  quickFixAt() {},
  canSuppressRule: () => false,
  suppressFinding() {},
  canTurnOffRule: () => false,
  turnOffRule() {},
  openAnalysisRules() {},
  getProjects: () => mockProjects,
  unignoreProject() {},
  reanalyse() {
    reanalyseClicks++;
  },
  setTabBadge() {},
  setExplorerProblemCounts() {},
});

const staleFindings = [
  {
    module: "ModTarget",
    project: "Book1.xlsm",
    line: 4,
    column: 9,
    code: "unused-variable",
    severity: "info",
    message: "Local variable 'unusedWarning' is declared but never used.",
  },
  {
    module: "BrokenModule",
    project: "Book1.xlsm",
    line: 6,
    column: 9,
    code: "assignment-type-mismatch",
    severity: "error",
    message: "Type mismatch",
  },
];

// 1. Healthy findings render with no status banner.
panel.setFindings(staleFindings);
assert.equal(list.querySelectorAll(".row[data-line]").length, 2);
assert.equal(list.querySelectorAll(".panel-status-banner").length, 0);

// 2. Engine becomes unavailable AFTER findings exist: banner + Retry Analysis render above stale rows (#576).
const detail = "xlide-engine.exe exited unexpectedly (code 134)";
panel.setAnalysisStatus("unavailable", detail);
assert.equal(list.querySelectorAll(".row[data-line]").length, 2);
const staleBanner = list.children[0];
assert.ok(
  staleBanner?.classList.contains("panel-status-banner"),
  "expected top status banner above stale rows",
);
assert.equal(staleBanner.dataset.sf, "xl-panel-empty banner");
assert.ok(staleBanner.textContent.includes(detail), "expected failure detail in banner");
const retryBtn = staleBanner.querySelector("button");
assert.ok(retryBtn, "expected Retry Analysis button in banner");
retryBtn.click();
assert.equal(reanalyseClicks, 1);

// 3. Switching scope to an empty module while unavailable STILL shows unavailable + Retry Analysis.
panel.onActiveModuleChanged("ModClean", "Book1.xlsm", null);
const modSelect = filters.querySelectorAll("select").at(-1);
assert.ok(modSelect, "expected module scope select");
modSelect.value = "@current";
modSelect.dispatchEvent({ type: "change" });
assert.equal(list.querySelectorAll(".row[data-line]").length, 0);
assert.equal(list.querySelectorAll(".panel-empty").length, 1);
assert.ok(list.textContent.includes(detail), "expected failure detail when scoped to clean module");
assert.ok(
  list.querySelector("button"),
  "expected Retry Analysis button when scoped to clean module",
);

// 4. Filtering out all stale findings by text shows BOTH the unavailable banner AND the clear-filters prompt.
modSelect.value = "@all";
modSelect.dispatchEvent({ type: "change" });
const textInput = filters.querySelector("#problems-text-filter");
assert.ok(textInput, "expected text filter input");
textInput.value = "no-such-finding-xyz";
textInput.dispatchEvent({ type: "input" });
assert.equal(list.querySelectorAll(".row[data-line]").length, 0);
assert.equal(list.querySelectorAll(".panel-status-banner").length, 1);
assert.equal(list.querySelectorAll(".panel-empty").length, 2);
assert.ok(list.children[0].textContent.includes(detail));

// Clear text filter back to showing rows.
textInput.value = "";
textInput.dispatchEvent({ type: "input" });

// 5. Restarting state shows restarting banner above stale rows (without a Retry button).
panel.setAnalysisStatus("restarting");
assert.equal(list.querySelectorAll(".row[data-line]").length, 2);
assert.equal(list.querySelectorAll(".panel-status-banner").length, 1);
assert.equal(list.children[0].querySelector("button"), null);

// 6. Ready state removes the banner cleanly and leaves only the rows.
panel.setAnalysisStatus("ready");
assert.equal(list.querySelectorAll(".row[data-line]").length, 2);
assert.equal(list.querySelectorAll(".panel-status-banner").length, 0);

// 7. Save As project rename preserves narrowed file and module filters in ProblemsPanel + ScopeSelect (#658).
mockProjects = [
  {
    name: "Book1.xlsm",
    components: [{ name: "ModTarget", kind: "standard" }],
    locked: false,
    ignored: false,
  },
  {
    name: "Book2",
    components: [{ name: "UnsavedMod", kind: "standard" }],
    locked: false,
    ignored: false,
  },
];
panel.setFindings([
  ...staleFindings,
  {
    module: "UnsavedMod",
    project: "Book2",
    line: 3,
    column: 5,
    code: "unused-variable",
    severity: "warning",
    message: "Unused in unsaved workbook",
  },
]);
panel.onProjectsChanged();
const fileSelect = filters.querySelectorAll("select")[0];
assert.ok(fileSelect, "expected file scope select");
fileSelect.value = "file:book2";
fileSelect.dispatchEvent({ type: "change" });
modSelect.value = "book2\0unsavedmod";
modSelect.dispatchEvent({ type: "change" });
assert.equal(list.querySelectorAll(".row[data-line]").length, 1);

mockProjects = [
  {
    name: "Book1.xlsm",
    components: [{ name: "ModTarget", kind: "standard" }],
    locked: false,
    ignored: false,
  },
  {
    name: "Saved.xlsm",
    components: [{ name: "UnsavedMod", kind: "standard" }],
    locked: false,
    ignored: false,
  },
];
panel.renameProject("Book2", "Saved.xlsm");
panel.onProjectsChanged();
assert.equal(fileSelect.value, "file:saved.xlsm", "file filter must stay narrowed after Save As");
assert.equal(
  modSelect.value,
  "saved.xlsm\0unsavedmod",
  "module filter must stay narrowed after Save As",
);
const migratedRows = list.querySelectorAll(".row[data-line]");
assert.equal(migratedRows.length, 1);
assert.equal(migratedRows[0].dataset.project, "Saved.xlsm");

console.log(
  "ok   ProblemsPanel keeps engine status banner, Retry Analysis, and Save As scope filters intact",
);
