/*
 * The custom UI part's problems, for the squiggles and Validate: XML that is not well formed,
 * then what Office would refuse or ignore - an element in the wrong place, an attribute an
 * element does not take, two controls with one id, a picture the part does not have.
 *
 * Office says none of this on its own. A part it cannot load just shows no ribbon, unless
 * "Show add-in user interface errors" is ticked in Excel's options - so this is where an
 * author finds out.
 */

import { parseXml, localName, type XmlAttr, type XmlDocument, type XmlElement } from "./ribbonXml.js";
import { NS_2007, NS_2010, attrSpec, elementSpec, isInBackstage, type PartKind } from "./ribbonSchema.js";

export type RibbonSeverity = "error" | "warning";

export interface RibbonProblem {
  readonly message: string;
  readonly start: number;
  readonly end: number;
  readonly severity: RibbonSeverity;
}

export interface RibbonCheckOptions {
  /** Which part this is: customUI14.xml ("2010") or customUI.xml ("2007"). */
  readonly kind: PartKind;
  /** The picture names the part has; null when they are not known, so image="..." is not checked. */
  readonly images?: readonly string[] | null;
}

/** Each attribute and its callback twin: only one of a pair may be given. */
const PAIRS: readonly (readonly [string, string])[] = [
  ["label", "getLabel"], ["visible", "getVisible"], ["enabled", "getEnabled"], ["image", "getImage"],
  ["imageMso", "getImage"], ["image", "imageMso"], ["showLabel", "getShowLabel"], ["showImage", "getShowImage"],
  ["screentip", "getScreentip"], ["supertip", "getSupertip"], ["keytip", "getKeytip"], ["size", "getSize"],
  ["description", "getDescription"], ["title", "getTitle"], ["helperText", "getHelperText"], ["style", "getStyle"],
  ["target", "getTarget"], ["altText", "getAltText"], ["itemHeight", "getItemHeight"], ["itemWidth", "getItemWidth"],
];

const ID_PATTERN = /^[A-Za-z_][A-Za-z0-9_.-]*$/;
/** A macro name Office can call: Proc, Module.Proc, or 'Book.xlsm'!Module.Proc. */
const CALLBACK_PATTERN = /^(?:'[^']+'!|[A-Za-z0-9_.\- ]+!)?[A-Za-z_][A-Za-z0-9_]*(?:\.[A-Za-z_][A-Za-z0-9_]*)?$/;

export function checkRibbon(text: string, options: RibbonCheckOptions): { doc: XmlDocument; problems: RibbonProblem[] } {
  const doc = parseXml(text);
  const problems: RibbonProblem[] = doc.problems.map((one) => ({ ...one, severity: "error" as const }));
  const add = (message: string, start: number, end: number, severity: RibbonSeverity = "warning"): void => {
    problems.push({ message, start, end: Math.max(end, start + 1), severity });
  };

  const root = doc.root;
  if (!root) {
    return { doc, problems };
  }

  // The namespaces each element sees: its parent's, and the ones it declares.
  const scopes = new Map<XmlElement, Map<string, string>>();
  const scopeOf = (element: XmlElement): Map<string, string> => {
    const known = scopes.get(element);
    if (known) return known;
    const scope = new Map(element.parent ? scopeOf(element.parent) : []);
    for (const attr of element.attrs) {
      if (attr.name === "xmlns") scope.set("", attr.value);
      else if (attr.name.startsWith("xmlns:")) scope.set(attr.name.slice(6), attr.value);
    }
    scopes.set(element, scope);
    return scope;
  };
  const namespaceOf = (element: XmlElement): string | undefined => {
    const colon = element.name.indexOf(":");
    return scopeOf(element).get(colon < 0 ? "" : element.name.slice(0, colon));
  };

  if (localName(root.name) !== "customUI") {
    add(`A custom UI part starts with <customUI>, not <${root.name}>.`, root.nameStart, root.nameEnd, "error");
    return { doc, problems: sorted(problems) };
  }

  const rootNs = namespaceOf(root);
  const expected = options.kind === "2010" ? NS_2010 : NS_2007;
  let kind: PartKind = options.kind;
  if (rootNs === undefined || rootNs.length === 0) {
    add(`<customUI> needs its namespace: xmlns="${expected}". Without it Office reads nothing.`, root.nameStart, root.nameEnd, "error");
  } else if (rootNs !== NS_2010 && rootNs !== NS_2007) {
    const where = root.attrs.find((one) => one.name === "xmlns" || one.name.startsWith("xmlns:"));
    add(`"${rootNs}" is not a custom UI namespace; use ${expected}.`, where?.valueStart ?? root.nameStart, where?.valueEnd ?? root.nameEnd, "error");
  } else if (rootNs !== expected) {
    const where = root.attrs.find((one) => (one.name === "xmlns" || one.name.startsWith("xmlns:")) && one.value === rootNs);
    if (options.kind === "2007") {
      add(`customUI.xml is the Office 2007 part and takes the 2006/01 namespace (${NS_2007}). The 2009/07 one belongs in customUI14.xml.`,
        where?.valueStart ?? root.nameStart, where?.valueEnd ?? root.nameEnd, "error");
    } else {
      add(`customUI14.xml normally takes the 2009/07 namespace (${NS_2010}); with the 2006/01 one, Backstage and context menus are not available.`,
        where?.valueStart ?? root.nameStart, where?.valueEnd ?? root.nameEnd);
      kind = "2007";
    }
  }
  if (rootNs === NS_2010) kind = "2010";

  const hasLoadImage = root.attrs.some((one) => one.name === "loadImage");
  const ids = new Map<string, XmlAttr>();

  for (const element of doc.elements) {
    const ns = namespaceOf(element);
    const local = localName(element.name);
    if (ns !== NS_2010 && ns !== NS_2007) {
      if (element !== root) {
        add(`<${element.name}> is not in the custom UI namespace, so Office ignores it.`, element.nameStart, element.nameEnd);
      }
      continue;
    }

    const ancestors: string[] = [];
    for (let up = element.parent; up; up = up.parent) ancestors.unshift(localName(up.name));
    const inBackstage = isInBackstage(ancestors);
    const spec = elementSpec(local, kind, inBackstage);
    if (!spec) {
      const only2010 = kind === "2007" && elementSpec(local, "2010", inBackstage) !== undefined;
      add(only2010
        ? `<${local}> is Office 2010 and later: it goes in customUI14.xml, not the 2007 part.`
        : `<${local}> is not a custom UI element.`, element.nameStart, element.nameEnd);
      continue;
    }

    const parent = element.parent;
    if (parent) {
      const parentLocal = localName(parent.name);
      const parentAncestors = ancestors.slice(0, -1);
      const parentSpec = elementSpec(parentLocal, kind, isInBackstage(parentAncestors));
      if (parentSpec && !parentSpec.children.includes(local)) {
        add(parentSpec.children.length === 0
          ? `<${parentLocal}> holds nothing; <${local}> cannot go inside it.`
          : `<${local}> does not go inside <${parentLocal}>. It can hold: ${parentSpec.children.join(", ")}.`,
        element.nameStart, element.nameEnd);
      }
    }

    // Its attributes: known, allowed here, and of a value Office takes.
    const names = new Set(element.attrs.map((one) => one.name));
    for (const attr of element.attrs) {
      if (attr.name === "xmlns" || attr.name.startsWith("xmlns:")) continue;
      const known = attrSpec(attr.name);
      if (!known) {
        add(`${attr.name} is not a custom UI attribute.`, attr.nameStart, attr.nameEnd);
        continue;
      }
      if (!inBackstage && !spec.attrs.includes(attr.name)) {
        add(`<${local}> does not take ${attr.name}.`, attr.nameStart, attr.nameEnd);
        continue;
      }
      const valueAt = attr.valueStart >= 0 ? attr.valueStart : attr.nameStart;
      const valueEnd = attr.valueStart >= 0 ? attr.valueEnd : attr.nameEnd;
      if (known.values && attr.name !== "xmlns") {
        const ok = known.values.includes(attr.value)
          || (known.values === BOOL_VALUES && (attr.value === "1" || attr.value === "0"));
        if (!ok) {
          add(`${attr.name} takes ${known.values.map((one) => `"${one}"`).join(" or ")}, not "${attr.value}".`, valueAt, valueEnd);
        }
      }
      if (known.callback) {
        const value = attr.value.trim();
        if (value.length === 0) {
          add(`${attr.name} names no macro.`, valueAt, valueEnd);
        } else if (!CALLBACK_PATTERN.test(value)) {
          add(`"${value}" is not a macro name Office can call (Proc, or Module.Proc).`, valueAt, valueEnd);
        }
      }
      if (attr.name === "image" && options.images && !hasLoadImage && attr.value.length > 0
        && !options.images.some((one) => one === attr.value)) {
        add(`This part has no picture called "${attr.value}". Insert it under the part's images, or use imageMso for a built-in icon.`, valueAt, valueEnd);
      }
    }

    for (const [plain, callback] of PAIRS) {
      if (names.has(plain) && names.has(callback)) {
        const second = element.attrs.find((one) => one.name === callback)!;
        add(`${plain} and ${callback} cannot both be given; Office refuses the control. Keep one.`, second.nameStart, second.nameEnd);
      }
    }

    // Its identity: one of id, idQ and idMso where one is needed, and every id once.
    const given = element.attrs.filter((one) => one.name === "id" || one.name === "idQ" || one.name === "idMso");
    if (spec.needsId && given.length === 0) {
      add(spec.customOnly
        ? `<${local}> needs an id.`
        : `<${local}> needs an id (your own) or an idMso (a built-in one).`, element.nameStart, element.nameEnd, "error");
    }
    if (given.length > 1) {
      add(`<${local}> takes one of id, idQ and idMso, not ${given.map((one) => one.name).join(" and ")}.`, given[1]!.nameStart, given[1]!.nameEnd, "error");
    }
    for (const attr of given) {
      if (attr.name === "idMso" && spec.customOnly) {
        add(`<${local}> cannot be a built-in one: give it an id, not an idMso.`, attr.nameStart, attr.nameEnd, "error");
      }
      if (attr.name !== "id") continue;
      const at = attr.valueStart >= 0 ? attr.valueStart : attr.nameStart;
      const end = attr.valueStart >= 0 ? attr.valueEnd : attr.nameEnd;
      if (!ID_PATTERN.test(attr.value)) {
        add(`"${attr.value}" cannot be an id: start with a letter or _, then letters, digits, _, - or .`, at, end, "error");
        continue;
      }
      const first = ids.get(attr.value);
      if (first) {
        add(`The id "${attr.value}" is used twice; every id in the part must differ.`, at, end, "error");
      } else {
        ids.set(attr.value, attr);
      }
    }
  }

  for (const chunk of doc.texts) {
    if (chunk.parent) {
      add("Text between the tags means nothing to Office; labels go in label=\"...\".", chunk.start, chunk.end);
    }
  }

  return { doc, problems: sorted(problems) };
}

const BOOL_VALUES = attrSpec("visible")!.values;

function sorted(problems: RibbonProblem[]): RibbonProblem[] {
  return problems.sort((a, b) => a.start - b.start || a.end - b.end);
}
