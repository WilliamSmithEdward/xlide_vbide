import assert from "node:assert/strict";
import { importTsModule } from "./_bundle.mjs";

const { focusIndexedRow, wireListKeyboardNav } = await importTsModule("src/listnav.ts");

class FakeHTMLElement {
  constructor(attrs = {}, attrName = "data-i") {
    this.attrs = attrs;
    this.attrName = attrName;
    this.focused = false;
  }
  getAttribute(name) {
    return Object.prototype.hasOwnProperty.call(this.attrs, name) ? this.attrs[name] : null;
  }
  closest(selector) {
    if (selector === `[${this.attrName}]`) return this;
    return null;
  }
  focus() {
    this.focused = true;
  }
  resetFocus() {
    this.focused = false;
  }
}
const prevHtmlElement = globalThis.HTMLElement;
globalThis.HTMLElement = FakeHTMLElement;

function createFakeRow(index, attr = "data-i") {
  return new FakeHTMLElement({ [attr]: String(index) }, attr);
}

function createFakeList(rows, attr = "data-i") {
  const listeners = new Map();
  return {
    addEventListener(type, fn) {
      listeners.set(type, fn);
    },
    querySelector(selector) {
      const m = new RegExp(`^\\[${attr}="(\\d+)"\\]$`).exec(selector);
      if (!m) return null;
      return rows[Number(m[1])] ?? null;
    },
    dispatchKey(target, key) {
      let prevented = false;
      const ev = {
        key,
        target,
        preventDefault() {
          prevented = true;
        },
      };
      listeners.get("keydown")?.(ev);
      return prevented;
    },
  };
}

// focusIndexedRow clamps to bounds and ignores empty lists
{
  const rows = [createFakeRow(0), createFakeRow(1), createFakeRow(2)];
  const list = createFakeList(rows);
  focusIndexedRow(list, "data-i", 0, 0);
  assert.equal(rows[0].focused, false);
  focusIndexedRow(list, "data-i", 3, -5);
  assert.equal(rows[0].focused, true);
  focusIndexedRow(list, "data-i", 3, 99);
  assert.equal(rows[2].focused, true);
}

// wireListKeyboardNav: skips non-focusable rows, handles Home/End/Enter/Space/Delete/Escape/onKey
{
  const rows = [createFakeRow(0), createFakeRow(1), createFakeRow(2), createFakeRow(3)];
  const list = createFakeList(rows);
  const activated = [];
  const deleted = [];
  const customKeys = [];
  let escaped = 0;

  // Row 1 and Row 3 are non-focusable (e.g. non-basic frames)
  wireListKeyboardNav(list, {
    indexAttr: "data-i",
    getCount: () => rows.length,
    isFocusable: (i) => i === 0 || i === 2,
    onActivate: (i) => activated.push(i),
    onDelete: (i) => deleted.push(i),
    onEscape: () => escaped++,
    onKey: (ev, i) => {
      if (ev.key === "ArrowRight") {
        customKeys.push(i);
        return true;
      }
      return false;
    },
  });

  // ArrowDown from 0 skips 1 and lands on 2
  assert.equal(list.dispatchKey(rows[0], "ArrowDown"), true);
  assert.equal(rows[1].focused, false);
  assert.equal(rows[2].focused, true);

  // ArrowUp from 2 skips 1 and lands on 0
  rows.forEach((r) => r.resetFocus());
  assert.equal(list.dispatchKey(rows[2], "ArrowUp"), true);
  assert.equal(rows[0].focused, true);

  // End skips non-focusable 3 and lands on 2
  rows.forEach((r) => r.resetFocus());
  assert.equal(list.dispatchKey(rows[0], "End"), true);
  assert.equal(rows[2].focused, true);

  // Home lands on first focusable (0)
  rows.forEach((r) => r.resetFocus());
  assert.equal(list.dispatchKey(rows[2], "Home"), true);
  assert.equal(rows[0].focused, true);

  // Enter and Space activate, Delete invokes onDelete, Escape invokes onEscape, ArrowRight hits onKey
  assert.equal(list.dispatchKey(rows[2], "Enter"), true);
  assert.equal(list.dispatchKey(rows[0], " "), true);
  assert.equal(list.dispatchKey(rows[2], "Delete"), true);
  assert.equal(list.dispatchKey(rows[0], "Escape"), true);
  assert.equal(list.dispatchKey(rows[2], "ArrowRight"), true);
  assert.equal(list.dispatchKey(rows[2], "Tab"), false);

  assert.deepEqual(activated, [2, 0]);
  assert.deepEqual(deleted, [2]);
  assert.equal(escaped, 1);
  assert.deepEqual(customKeys, [2]);
}

// ignoreButtons: keystrokes from nested <button> elements are ignored by default
{
  try {
    const rows = [createFakeRow(0)];
    const list = createFakeList(rows);
    let activated = 0;
    wireListKeyboardNav(list, {
      indexAttr: "data-i",
      getCount: () => 1,
      onActivate: () => activated++,
    });
    const nestedBtn = Object.assign(new FakeHTMLElement(), {
      closest(sel) {
        if (sel === "button") return this;
        if (sel === "[data-i]") return rows[0];
        return null;
      },
    });
    assert.equal(list.dispatchKey(nestedBtn, "Enter"), false);
    assert.equal(activated, 0);

    // onSpace dispatches Space separately from Enter while ignoring <input> checkboxes
    const spaced = [];
    const spaceList = createFakeList(rows);
    wireListKeyboardNav(spaceList, {
      indexAttr: "data-i",
      getCount: () => 1,
      onActivate: () => activated++,
      onSpace: (i) => spaced.push(i),
    });
    assert.equal(spaceList.dispatchKey(rows[0], " "), true);
    assert.deepEqual(spaced, [0]);
    assert.equal(activated, 0);
    const checkboxInput = Object.assign(new FakeHTMLElement(), {
      tagName: "INPUT",
      closest(sel) {
        if (sel === "[data-i]") return rows[0];
        return null;
      },
    });
    assert.equal(spaceList.dispatchKey(checkboxInput, " "), false);
    assert.deepEqual(spaced, [0]);
  } finally {
    globalThis.HTMLElement = prevHtmlElement;
  }
}

console.log(
  "ok   wireListKeyboardNav and focusIndexedRow cover roving focus, isFocusable, and button guards",
);
