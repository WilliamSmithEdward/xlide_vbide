/*
 * RIBBON XML: the parser behind the custom UI editor's squiggles, completion and callbacks.
 *
 * A browser's DOMParser says whether XML is well formed, but not WHERE anything is: its nodes
 * carry no offsets, so a problem could not be put under the attribute it is about. This reads
 * the small XML a custom UI part is (elements, attributes, comments, processing instructions,
 * CDATA) and keeps every offset, and it goes on after a mistake, so one missing quote does not
 * hide every other problem in the part.
 *
 * It is not a validating parser and makes no attempt at a DTD: Office never reads one in a
 * custom UI part, so one is reported as a problem rather than understood.
 */

export interface XmlAttr {
  readonly name: string;
  /** The value with entities decoded. */
  readonly value: string;
  readonly nameStart: number;
  readonly nameEnd: number;
  /** Where the value's text starts and ends, quotes excluded; -1 when there is no value. */
  readonly valueStart: number;
  readonly valueEnd: number;
}

export interface XmlElement {
  readonly name: string;
  /** The offset of its "<". */
  readonly start: number;
  readonly nameStart: number;
  readonly nameEnd: number;
  /** The offset just after its start tag's ">" (or where the tag was cut off). */
  openEnd: number;
  /** The offset just after its end tag (or its "/>"), or the end of the text when it was never closed. */
  end: number;
  readonly attrs: XmlAttr[];
  readonly children: XmlElement[];
  readonly parent: XmlElement | null;
  selfClosing: boolean;
  closed: boolean;
}

export interface XmlProblem {
  readonly message: string;
  readonly start: number;
  readonly end: number;
}

/** Text that is not whitespace, outside any tag: custom UI has none, so it is worth pointing at. */
export interface XmlText {
  readonly start: number;
  readonly end: number;
  readonly parent: XmlElement | null;
}

export interface XmlDocument {
  readonly root: XmlElement | null;
  /** Every element, in document order. */
  readonly elements: readonly XmlElement[];
  readonly problems: readonly XmlProblem[];
  readonly texts: readonly XmlText[];
}

const isNameStart = (c: string): boolean => /[A-Za-z_:\u00C0-\uFFFF]/.test(c);
const isNameChar = (c: string): boolean => /[A-Za-z0-9_:.\-\u00B7\u00C0-\uFFFF]/.test(c);
const isSpace = (c: string): boolean => c === " " || c === "\t" || c === "\r" || c === "\n";

const NAMED_ENTITIES: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: "\"", apos: "'" };

/** Decodes the five XML entities and character references; an unknown one is reported and kept as written. */
function decode(raw: string, at: number, problems: XmlProblem[]): string {
  if (!raw.includes("&")) return raw;
  return raw.replace(/&([^;\s&<]*);?/g, (whole, body: string, offset: number) => {
    if (!whole.endsWith(";")) {
      problems.push({ message: "An & starts an entity (&amp; &lt; &gt; &quot; &apos;); write a lone & as &amp;.", start: at + offset, end: at + offset + whole.length });
      return whole;
    }
    if (body.startsWith("#x") || body.startsWith("#X")) {
      const code = Number.parseInt(body.slice(2), 16);
      if (Number.isFinite(code)) return String.fromCodePoint(code);
    } else if (body.startsWith("#")) {
      const code = Number.parseInt(body.slice(1), 10);
      if (Number.isFinite(code)) return String.fromCodePoint(code);
    } else if (body in NAMED_ENTITIES) {
      return NAMED_ENTITIES[body]!;
    }
    problems.push({ message: `&${body}; is not an XML entity. XML knows only &amp; &lt; &gt; &quot; &apos; and character references.`, start: at + offset, end: at + offset + whole.length });
    return whole;
  });
}

/** Reads a name at i; returns its end, or i when there is none. */
function readName(text: string, i: number): number {
  if (i >= text.length || !isNameStart(text[i]!)) return i;
  let j = i + 1;
  while (j < text.length && isNameChar(text[j]!)) j++;
  return j;
}

export function parseXml(text: string): XmlDocument {
  const problems: XmlProblem[] = [];
  const elements: XmlElement[] = [];
  const texts: XmlText[] = [];
  const stack: XmlElement[] = [];
  let root: XmlElement | null = null;
  let rootClosed = false;
  let i = 0;
  let textStart = -1;

  const flushText = (end: number): void => {
    if (textStart < 0) return;
    const chunk = text.slice(textStart, end);
    if (chunk.trim().length > 0) {
      const lead = chunk.length - chunk.trimStart().length;
      const trail = chunk.length - chunk.trimEnd().length;
      texts.push({ start: textStart + lead, end: end - trail, parent: stack[stack.length - 1] ?? null });
      if (stack.length === 0) {
        problems.push({ message: "Text outside the root element is not XML.", start: textStart + lead, end: end - trail });
      } else if (chunk.includes("&")) {
        decode(chunk, textStart, problems);
      }
    }
    textStart = -1;
  };

  while (i < text.length) {
    const c = text[i]!;
    if (c !== "<") {
      // Entities in text are checked with the rest of the text when it ends.
      if (textStart < 0) textStart = i;
      i++;
      continue;
    }
    flushText(i);

    if (text.startsWith("<!--", i)) {
      const close = text.indexOf("-->", i + 4);
      if (close < 0) {
        problems.push({ message: "This comment is never closed with -->.", start: i, end: Math.min(text.length, i + 4) });
        i = text.length;
        break;
      }
      if (text.slice(i + 4, close).includes("--")) {
        problems.push({ message: "A comment cannot contain --.", start: i, end: close + 3 });
      }
      i = close + 3;
      continue;
    }

    if (text.startsWith("<![CDATA[", i)) {
      const close = text.indexOf("]]>", i + 9);
      if (close < 0) {
        problems.push({ message: "This CDATA section is never closed with ]]>.", start: i, end: i + 9 });
        i = text.length;
        break;
      }
      texts.push({ start: i, end: close + 3, parent: stack[stack.length - 1] ?? null });
      i = close + 3;
      continue;
    }

    if (text.startsWith("<!", i)) {
      const close = text.indexOf(">", i + 2);
      const end = close < 0 ? text.length : close + 1;
      problems.push({ message: "Office does not read a document type (<!DOCTYPE ...>) in a custom UI part; remove it.", start: i, end });
      i = end;
      continue;
    }

    if (text.startsWith("<?", i)) {
      const close = text.indexOf("?>", i + 2);
      if (close < 0) {
        problems.push({ message: "This processing instruction is never closed with ?>.", start: i, end: i + 2 });
        i = text.length;
        break;
      }
      const target = text.slice(i + 2, readName(text, i + 2));
      if (target.toLowerCase() === "xml" && (i !== text.search(/\S/) || elements.length > 0)) {
        problems.push({ message: "The XML declaration (<?xml ...?>) must be the very first thing in the part.", start: i, end: close + 2 });
      }
      i = close + 2;
      continue;
    }

    if (text.startsWith("</", i)) {
      const nameStart = i + 2;
      const nameEnd = readName(text, nameStart);
      const name = text.slice(nameStart, nameEnd);
      const close = text.indexOf(">", nameEnd);
      const lt = text.indexOf("<", nameEnd);
      const cut = close < 0 || (lt >= 0 && lt < close);
      const end = cut ? nameEnd : close + 1;
      if (cut) {
        problems.push({ message: `The end tag </${name}> is not closed with >.`, start: i, end: nameEnd });
      } else if (text.slice(nameEnd, close).trim().length > 0) {
        problems.push({ message: "An end tag holds only the element's name.", start: nameEnd, end: close });
      }
      if (name.length === 0) {
        problems.push({ message: "An end tag needs the name of the element it closes.", start: i, end });
        i = end;
        continue;
      }

      const at = stack.map((one) => one.name).lastIndexOf(name);
      if (at < 0) {
        problems.push({ message: `</${name}> closes nothing: no <${name}> is open here.`, start: i, end });
      } else {
        // Anything opened inside it and never closed is closed here, and said so.
        while (stack.length - 1 > at) {
          const open = stack.pop()!;
          open.end = i;
          problems.push({ message: `<${open.name}> is never closed; it needs </${open.name}> before </${name}>, or to end with />.`, start: open.nameStart, end: open.nameEnd });
        }
        const element = stack.pop()!;
        element.end = end;
        element.closed = true;
        if (element === root) rootClosed = true;
      }
      i = end;
      continue;
    }

    // A start tag.
    const nameStart = i + 1;
    const nameEnd = readName(text, nameStart);
    if (nameEnd === nameStart) {
      problems.push({ message: "A < must start a tag; write a lone < as &lt;.", start: i, end: i + 1 });
      i++;
      continue;
    }

    const parent = stack[stack.length - 1] ?? null;
    const element: XmlElement = {
      name: text.slice(nameStart, nameEnd),
      start: i,
      nameStart,
      nameEnd,
      openEnd: nameEnd,
      end: text.length,
      attrs: [],
      children: [],
      parent,
      selfClosing: false,
      closed: false,
    };
    if (parent) {
      parent.children.push(element);
    } else if (root === null) {
      root = element;
    } else {
      problems.push({
        message: rootClosed ? "A part has one root element; this one comes after it ended." : "A part has one root element.",
        start: element.nameStart,
        end: element.nameEnd,
      });
    }
    elements.push(element);

    let j = nameEnd;
    let finished = false;
    while (j < text.length) {
      const spaceStart = j;
      while (j < text.length && isSpace(text[j]!)) j++;
      const ch = text[j];
      if (ch === undefined) break;
      if (ch === ">") {
        element.openEnd = j + 1;
        j++;
        finished = true;
        stack.push(element);
        break;
      }
      if (ch === "/" && text[j + 1] === ">") {
        element.openEnd = j + 2;
        element.end = j + 2;
        element.selfClosing = true;
        element.closed = true;
        if (element === root) rootClosed = true;
        j += 2;
        finished = true;
        break;
      }
      if (ch === "<") {
        break;
      }

      const attrNameEnd = readName(text, j);
      if (attrNameEnd === j) {
        problems.push({ message: `'${ch}' cannot be part of a tag here.`, start: j, end: j + 1 });
        j++;
        continue;
      }
      if (j === spaceStart && element.attrs.length > 0) {
        problems.push({ message: "Attributes need a space between them.", start: j, end: attrNameEnd });
      }

      const attrName = text.slice(j, attrNameEnd);
      let k = attrNameEnd;
      while (k < text.length && isSpace(text[k]!)) k++;
      if (text[k] !== "=") {
        problems.push({ message: `The attribute ${attrName} needs a value: ${attrName}="...".`, start: j, end: attrNameEnd });
        element.attrs.push({ name: attrName, value: "", nameStart: j, nameEnd: attrNameEnd, valueStart: -1, valueEnd: -1 });
        j = attrNameEnd;
        continue;
      }
      k++;
      while (k < text.length && isSpace(text[k]!)) k++;
      const quote = text[k];
      if (quote !== "\"" && quote !== "'") {
        problems.push({ message: `The value of ${attrName} must be in quotes.`, start: j, end: Math.min(text.length, k + 1) });
        let m = k;
        while (m < text.length && !isSpace(text[m]!) && text[m] !== ">" && text[m] !== "/") m++;
        element.attrs.push({ name: attrName, value: text.slice(k, m), nameStart: j, nameEnd: attrNameEnd, valueStart: k, valueEnd: m });
        j = m;
        continue;
      }
      const valueStart = k + 1;
      let valueEnd = text.indexOf(quote, valueStart);
      const lt = text.indexOf("<", valueStart);
      if (valueEnd < 0 || (lt >= 0 && lt < valueEnd)) {
        // The quote never closes before the next tag: say so at the attribute, and stop the tag there.
        problems.push({ message: `The value of ${attrName} is never closed with ${quote}.`, start: j, end: valueStart });
        valueEnd = lt >= 0 ? lt : text.length;
        element.attrs.push({ name: attrName, value: text.slice(valueStart, valueEnd), nameStart: j, nameEnd: attrNameEnd, valueStart, valueEnd });
        j = valueEnd;
        break;
      }
      const raw = text.slice(valueStart, valueEnd);
      if (element.attrs.some((one) => one.name === attrName)) {
        problems.push({ message: `${attrName} is given twice on <${element.name}>.`, start: j, end: attrNameEnd });
      }
      element.attrs.push({ name: attrName, value: decode(raw, valueStart, problems), nameStart: j, nameEnd: attrNameEnd, valueStart, valueEnd });
      j = valueEnd + 1;
    }

    if (!finished) {
      problems.push({ message: `The tag <${element.name}> is not closed with > or />.`, start: element.start, end: element.nameEnd });
      element.openEnd = j;
      // Treated as opened, so what follows still nests sensibly.
      stack.push(element);
    }
    i = j;
  }
  flushText(text.length);

  for (const open of stack) {
    if (!open.closed) {
      problems.push({ message: `<${open.name}> is never closed; it needs </${open.name}>, or to end with />.`, start: open.nameStart, end: open.nameEnd });
    }
  }
  if (root === null && problems.length === 0) {
    problems.push({ message: "The part is empty: it needs a <customUI> element.", start: 0, end: Math.min(text.length, 1) });
  }

  return { root, elements, problems, texts };
}

/** Where a position is, for completion: what may be typed there. */
export type XmlContext =
  | { readonly kind: "elementName"; readonly parent: string | null; readonly ancestors: readonly string[]; readonly prefix: string; readonly start: number }
  | { readonly kind: "attrName"; readonly element: string; readonly ancestors: readonly string[]; readonly present: readonly string[]; readonly prefix: string; readonly start: number }
  | { readonly kind: "attrValue"; readonly element: string; readonly ancestors: readonly string[]; readonly attr: string; readonly prefix: string; readonly start: number; readonly end: number }
  | { readonly kind: "content"; readonly parent: string | null; readonly ancestors: readonly string[] }
  | { readonly kind: "closeTag"; readonly parent: string | null; readonly prefix: string; readonly start: number }
  | { readonly kind: "none" };

/**
 * What is being typed at an offset. Reads from the start, as the parser does, but stops at the
 * offset and answers the state there - which a half-typed tag (the usual case while typing)
 * never reaches as a finished element.
 */
export function contextAt(text: string, offset: number): XmlContext {
  const stack: string[] = [];
  let i = 0;
  while (i < offset) {
    if (text[i] !== "<") {
      i++;
      continue;
    }
    if (text.startsWith("<!--", i)) {
      const close = text.indexOf("-->", i + 4);
      if (close < 0 || close + 3 > offset) return { kind: "none" };
      i = close + 3;
      continue;
    }
    if (text.startsWith("<![CDATA[", i) || text.startsWith("<?", i) || text.startsWith("<!", i)) {
      const marker = text.startsWith("<![CDATA[", i) ? "]]>" : text.startsWith("<?", i) ? "?>" : ">";
      const close = text.indexOf(marker, i + 2);
      if (close < 0 || close + marker.length > offset) return { kind: "none" };
      i = close + marker.length;
      continue;
    }
    if (text[i + 1] === "/") {
      const nameEnd = readName(text, i + 2);
      if (offset <= nameEnd || text.indexOf(">", i) < 0 || text.indexOf(">", i) >= offset) {
        return { kind: "closeTag", parent: stack[stack.length - 1] ?? null, prefix: text.slice(i + 2, Math.min(offset, nameEnd)), start: i + 2 };
      }
      const name = text.slice(i + 2, nameEnd);
      const at = stack.lastIndexOf(name);
      if (at >= 0) stack.length = at;
      i = text.indexOf(">", i) + 1;
      continue;
    }

    // A start tag.
    const nameStart = i + 1;
    const nameEnd = readName(text, nameStart);
    if (offset <= nameEnd) {
      return { kind: "elementName", parent: stack[stack.length - 1] ?? null, ancestors: [...stack], prefix: text.slice(nameStart, offset), start: nameStart };
    }
    const element = text.slice(nameStart, nameEnd);
    const present: string[] = [];
    let j = nameEnd;
    let closedAt = -1;
    let selfClosing = false;
    while (j < text.length) {
      while (j < text.length && isSpace(text[j]!)) j++;
      if (j >= offset) {
        return { kind: "attrName", element, ancestors: [...stack], present, prefix: "", start: offset };
      }
      const ch = text[j];
      if (ch === ">") { closedAt = j + 1; break; }
      if (ch === "/" && text[j + 1] === ">") { closedAt = j + 2; selfClosing = true; break; }
      if (ch === "<") break;
      const attrEnd = readName(text, j);
      if (attrEnd === j) { j++; continue; }
      if (offset <= attrEnd) {
        return { kind: "attrName", element, ancestors: [...stack], present, prefix: text.slice(j, offset), start: j };
      }
      const attr = text.slice(j, attrEnd);
      present.push(attr);
      let k = attrEnd;
      while (k < text.length && isSpace(text[k]!)) k++;
      if (text[k] !== "=") { j = attrEnd; continue; }
      k++;
      while (k < text.length && isSpace(text[k]!)) k++;
      const quote = text[k];
      if (quote !== "\"" && quote !== "'") { j = k; continue; }
      const valueStart = k + 1;
      let valueEnd = text.indexOf(quote, valueStart);
      if (valueEnd < 0) valueEnd = text.length;
      if (offset >= valueStart && offset <= valueEnd) {
        return { kind: "attrValue", element, ancestors: [...stack], attr, prefix: text.slice(valueStart, offset), start: valueStart, end: valueEnd };
      }
      j = valueEnd + 1;
    }
    if (closedAt < 0 || closedAt > offset) {
      return { kind: "attrName", element, ancestors: [...stack], present, prefix: "", start: offset };
    }
    if (!selfClosing) stack.push(element);
    i = closedAt;
  }
  return { kind: "content", parent: stack[stack.length - 1] ?? null, ancestors: [...stack] };
}

/** The local part of a possibly prefixed name: mso:tab is tab. */
export function localName(name: string): string {
  const colon = name.indexOf(":");
  return colon < 0 ? name : name.slice(colon + 1);
}

/** The line and column (both from 1) of an offset. */
export function positionOf(text: string, offset: number): { line: number; column: number } {
  let line = 1;
  let lineStart = 0;
  for (let i = 0; i < offset && i < text.length; i++) {
    if (text[i] === "\n") {
      line++;
      lineStart = i + 1;
    }
  }
  return { line, column: offset - lineStart + 1 };
}
