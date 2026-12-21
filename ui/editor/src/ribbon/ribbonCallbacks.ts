/*
 * GENERATE CALLBACKS: the VBA procedure each callback in a part names, with the signature Office
 * calls it with. A procedure with the wrong parameters is a ribbon that silently does nothing
 * (or an error Office words as "wrong number of arguments"), so this writes them out the way
 * Microsoft documents them, one per procedure name however many controls share it.
 */

import { parseXml, localName } from "./ribbonXml.js";
import { attrSpec, callbackParams } from "./ribbonSchema.js";

export interface CallbackStub {
  /** The procedure's name. */
  readonly name: string;
  /** The callback attribute that first named it (onAction, getLabel...). */
  readonly attribute: string;
  /** The element it is on. */
  readonly element: string;
  /** The first control that names it: its id, idMso or idQ, or its element. */
  readonly owner: string;
  /** How many callback attributes name it. */
  readonly uses: number;
  /** The VBA: a comment saying what calls it, then an empty Sub. */
  readonly code: string;
}

const PROCEDURE = /^[A-Za-z][A-Za-z0-9_]*$/;

/** The procedure a callback value names: Proc, from Module.Proc or 'Book.xlsm'!Module.Proc too. */
export function procedureOf(value: string): string | null {
  const bare = value.trim().replace(/^.*!/, "");
  const name = bare.slice(bare.lastIndexOf(".") + 1);
  return PROCEDURE.test(name) ? name : null;
}

/** Every callback the part names, in the order they first appear. */
export function callbacksOf(text: string): CallbackStub[] {
  const doc = parseXml(text);
  const found = new Map<string, { name: string; attribute: string; element: string; owner: string; uses: number }>();
  for (const element of doc.elements) {
    const local = localName(element.name);
    const owner = element.attrs.find((one) => one.name === "id")?.value
      ?? element.attrs.find((one) => one.name === "idMso")?.value
      ?? element.attrs.find((one) => one.name === "idQ")?.value
      ?? local;
    for (const attr of element.attrs) {
      if (!attrSpec(attr.name)?.callback) continue;
      const name = procedureOf(attr.value);
      if (!name) continue;
      const key = name.toLowerCase();
      const known = found.get(key);
      if (known) {
        known.uses++;
      } else {
        found.set(key, { name, attribute: attr.name, element: local, owner, uses: 1 });
      }
    }
  }

  return [...found.values()].map((one) => {
    const more = one.uses > 1 ? ` (and ${one.uses - 1} more)` : "";
    const caller = one.element === "customUI" ? `customUI ${one.attribute}` : `${one.owner} ${one.attribute}`;
    return {
      ...one,
      code: `'Callback for ${caller}${more}\nSub ${one.name}(${callbackParams(one.attribute, one.element)})\nEnd Sub`,
    };
  });
}

/** The stubs as one block of VBA, for the clipboard. */
export function callbacksText(stubs: readonly CallbackStub[]): string {
  return stubs.map((one) => one.code).join("\n\n") + (stubs.length > 0 ? "\n" : "");
}
