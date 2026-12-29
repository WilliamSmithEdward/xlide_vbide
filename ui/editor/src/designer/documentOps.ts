/*
 * Markup document indexing, tag parsing, property/geometry edits, block slicing,
 * paste rewriting, lint markers, and language-service queries for the form designer.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import type { FormMarkupLintFinding } from "../bridge.js";
import type { Box, HeaderLine } from "../designerTypes.js";
import { completionsAt, headerHintAt, hoverAt, markupVocabulary } from "../formmarkuplang.js";
import {
  escapeMarkupQuoted,
  findElementEndLine,
  indexControlHeaderSpans,
  readOpeningTagSpan,
  scanTagAttributes,
  type ControlHeaderLocation,
} from "../markupblock.js";

/** Header attributes the printer writes itself rather than taking from the vocabulary list. */
export const PLACEMENT_PROPERTIES = new Set(["left", "top", "width", "height", "caption"]);

/** How far a pasted copy lands from its original, in points. */
export const PASTE_OFFSET = 6;

/**
 * Version-keyed cache of control header locations in a markup text model.
 * Keeps multi-select DesignerView operations O(L + M) instead of O(M * L).
 */
export class HeaderLineIndex {
  private cache: { version: number; map: Map<string, ControlHeaderLocation> } | null = null;

  constructor(private readonly model: monaco.editor.ITextModel) {}

  ensure(): Map<string, ControlHeaderLocation> {
    const version = this.model.getVersionId();
    if (!this.cache || this.cache.version !== version) {
      this.cache = {
        version,
        map: indexControlHeaderSpans(this.model.getLinesContent()),
      };
    }
    return this.cache.map;
  }

  locationOf(name: string): ControlHeaderLocation | null {
    return this.ensure().get(name.toLowerCase()) ?? null;
  }

  lineOf(name: string): number {
    return this.locationOf(name)?.line ?? 0;
  }

  takenNames(): Set<string> {
    return new Set(this.ensure().keys());
  }

  freeName(kind: string, taken: Set<string> = this.takenNames()): string {
    for (let at = 1; ; at++) {
      const name = `${kind}${at}`;
      if (!taken.has(name.toLowerCase())) {
        taken.add(name.toLowerCase());
        return name;
      }
    }
  }
}

/**
 * The document line that declares a thing (a control by name, or the form for "")
 * with its geometry attributes lifted out.
 */
export function headerOf(
  model: monaco.editor.ITextModel,
  index: HeaderLineIndex,
  name: string,
): HeaderLine | null {
  const form = name === "";
  const loc = form ? { line: 1, openCol: 0 } : index.locationOf(name);
  if (!loc || loc.line === 0 || loc.line > model.getLineCount()) {
    return null;
  }

  const span = readOpeningTagSpan(model.getLinesContent(), loc.line - 1, loc.openCol);
  if (!span || span.closeOffset < 0) {
    return null;
  }

  const text = span.text;
  const open = span.openOffset;
  if (open < 0 || !/^<[A-Za-z_]\w*[\s/>]/.test(text.slice(open))) {
    return null;
  }

  if (form && !/^<Form[\s/>]/.test(text.slice(open))) {
    return null;
  }

  const end = span.closeOffset;
  const startCol = open + 1;
  const endLine = span.endLineIndex + 1;
  const lastNl = text.lastIndexOf("\n", end);
  const endCol = end - lastNl + 1;

  const body = text.slice(open, end);
  const close = body.trimEnd().endsWith("/") ? "/>" : ">";
  const inner = close === "/>" ? body.slice(0, body.lastIndexOf("/")) : body;

  const attrs = scanTagAttributes(inner);
  const read = (attribute: string): number | null => {
    const lower = attribute.toLowerCase();
    const found = attrs.find((attr) => attr.name.toLowerCase() === lower);
    if (!found || !/^-?\d+(?:\.\d+)?$/.test(found.value)) {
      return null;
    }
    return Number.parseFloat(found.value);
  };

  const left = read("Left");
  const top = read("Top");
  const width = read("Width");
  const height = read("Height");

  const geometryNames = new Set(["left", "top", "width", "height"]);
  let stripped = "";
  let cursor = 0;
  for (const attr of attrs) {
    if (!geometryNames.has(attr.name.toLowerCase())) {
      continue;
    }
    stripped += inner.slice(cursor, attr.fullStart);
    cursor = attr.end;
  }
  stripped += inner.slice(cursor);
  const head = stripped.trimEnd();

  return {
    line: loc.line,
    startCol,
    endLine,
    endCol,
    head,
    close,
    at: left === null || top === null ? null : { left, top },
    size: width === null || height === null ? null : { width, height },
    form,
  };
}

/**
 * Reads a control's opening tag name and attributes directly from the markup model,
 * even before the host's lint draft returns (#591).
 */
export function readTagMeta(
  model: monaco.editor.ITextModel,
  index: HeaderLineIndex,
  name: string,
): { tagName: string; attributes: { name: string; value: string }[] } | null {
  const loc = index.locationOf(name);
  if (!loc || loc.line === 0 || loc.line > model.getLineCount()) {
    return null;
  }

  const span = readOpeningTagSpan(model.getLinesContent(), loc.line - 1, loc.openCol);
  if (!span || span.closeOffset < 0) {
    return null;
  }

  const body = span.text.slice(span.openOffset, span.closeOffset);
  const inner = body.trimEnd().endsWith("/") ? body.slice(0, body.lastIndexOf("/")) : body;
  const tagName = /^<([A-Za-z_][\w.]*)/.exec(inner)?.[1] ?? loc.tagName;
  const attributes = scanTagAttributes(inner).map((attr) => ({
    name: attr.name,
    value: attr.value,
  }));
  return { tagName, attributes };
}

/**
 * Renames a draft control's `Name="..."` attribute in the markup model as one undoable edit.
 */
export function renameControlInModel(
  model: monaco.editor.ITextModel,
  index: HeaderLineIndex,
  oldName: string,
  newName: string,
): boolean {
  const loc = index.locationOf(oldName);
  if (!loc || loc.line === 0 || loc.line > model.getLineCount()) {
    return false;
  }

  const span = readOpeningTagSpan(model.getLinesContent(), loc.line - 1, loc.openCol);
  if (!span || span.closeOffset < 0) {
    return false;
  }

  const text = span.text;
  const open = span.openOffset;
  const end = span.closeOffset;
  const body = text.slice(open, end);
  const selfClosing = body.trimEnd().endsWith("/");
  const inner = selfClosing ? body.slice(0, body.lastIndexOf("/")) : body;
  const nameAttr = scanTagAttributes(inner).find((attr) => attr.name.toLowerCase() === "name");
  if (!nameAttr) {
    return false;
  }

  const startCol = open + 1;
  const endLine = span.endLineIndex + 1;
  const lastNl = text.lastIndexOf("\n", end);
  const endCol = end - lastNl + 1;
  const rebuilt =
    inner.slice(0, nameAttr.start) +
    `${nameAttr.name}="${escapeMarkupQuoted(newName)}"` +
    inner.slice(nameAttr.end);
  const writtenTag = rebuilt.trimEnd() + (selfClosing ? " />" : ">");

  model.pushStackElement();
  model.pushEditOperations(
    [],
    [
      {
        range: new monaco.Range(loc.line, startCol, endLine, endCol),
        text: writtenTag,
      },
    ],
    () => null,
  );
  return true;
}

/**
 * The selection's block in the document: its header line through its closing tag.
 * The form's block is the whole document.
 */
export function blockOf(
  model: monaco.editor.ITextModel,
  index: HeaderLineIndex,
  name: string,
): { from: number; to: number } | null {
  const lines = model.getLinesContent();
  if (name === "") {
    return { from: 1, to: Math.max(1, lines.length) };
  }

  const loc = index.locationOf(name);
  if (!loc || loc.line === 0) {
    return null;
  }

  const endIndex = findElementEndLine(lines, loc.line - 1, loc.openCol);
  return { from: loc.line, to: endIndex >= 0 ? endIndex + 1 : Math.max(loc.line, lines.length) };
}

/** Whether a value matches what an untouched control of that kind holds, by name or enum value. */
export function isDefaultFor(kind: string, property: string, value: string): boolean {
  const known = markupVocabulary().find((row) => row.kind.toLowerCase() === kind.toLowerCase());
  const shape = known?.properties.find((row) => row.name.toLowerCase() === property.toLowerCase());
  if (!shape || shape.default === null || shape.default === undefined) {
    return false;
  }
  if (shape.default.toLowerCase() === value.toLowerCase()) {
    return true;
  }
  const member = shape.members?.find(
    (m) => m.name.toLowerCase() === value.toLowerCase() || String(m.value) === value.trim(),
  );
  return (
    member !== undefined &&
    (member.name.toLowerCase() === shape.default.toLowerCase() ||
      String(member.value) === shape.default.trim())
  );
}

/** Whether the last canonical projection explicitly spells `property` on `target`. */
export function canonicalSpells(
  canonical: string | null,
  moduleName: string,
  target: string,
  property: string,
): boolean {
  if (!canonical) {
    return false;
  }
  const isForm = target.toLowerCase() === moduleName.toLowerCase();
  const canonicalLines = canonical.split(/\r?\n/);
  const loc = isForm
    ? { line: 1, openCol: 0 }
    : indexControlHeaderSpans(canonicalLines).get(target.toLowerCase());
  if (!loc) {
    return false;
  }
  const span = readOpeningTagSpan(canonicalLines, loc.line - 1, loc.openCol);
  if (!span || span.closeOffset < 0 || span.text[span.openOffset + 1] === "/") {
    return false;
  }
  if (isForm && !/^<Form\b/i.test(span.text.slice(span.openOffset))) {
    return false;
  }
  const body = span.text.slice(span.openOffset, span.closeOffset);
  const inner = body.trimEnd().endsWith("/") ? body.slice(0, body.lastIndexOf("/")) : body;
  return scanTagAttributes(inner).some((a) => a.name.toLowerCase() === property.toLowerCase());
}

/**
 * Whether a Properties row about `target` is one this document can carry.
 */
export function spellsProperty(
  moduleName: string,
  ownsTarget: boolean,
  kindOf: (name: string) => string,
  target: string,
  property: string,
): boolean {
  if (!ownsTarget || !/^[A-Za-z_]\w*$/.test(property)) {
    return false;
  }

  if (PLACEMENT_PROPERTIES.has(property.toLowerCase())) {
    return true;
  }

  const kind = target.toLowerCase() === moduleName.toLowerCase() ? "Form" : kindOf(target);
  const known = markupVocabulary().find((row) => row.kind.toLowerCase() === kind.toLowerCase());
  return (
    known?.properties.some((row) => row.name.toLowerCase() === property.toLowerCase()) === true
  );
}

/**
 * Writes a Properties panel edit directly to the markup document as a single undoable edit.
 * Returns true if the document handled it (including when unchanged), or false if the caller
 * should fall back to the host.
 */
export function writePropertyToModel(opts: {
  model: monaco.editor.ITextModel;
  index: HeaderLineIndex;
  moduleName: string;
  canonical: string | null;
  kindOf: (name: string) => string;
  spells: (target: string, property: string) => boolean;
  target: string;
  property: string;
  value: string;
  onEdited: () => void;
}): boolean {
  const { model, index, moduleName, canonical, kindOf, spells, target, property, value, onEdited } =
    opts;
  const isForm = target.toLowerCase() === moduleName.toLowerCase();
  const loc = isForm ? { line: 1, openCol: 0 } : index.locationOf(target);
  if (!loc || loc.line === 0 || loc.line > model.getLineCount()) {
    return false;
  }

  if (!spells(target, property)) {
    return false;
  }

  const lines = model.getLinesContent();
  const span = readOpeningTagSpan(lines, loc.line - 1, loc.openCol);
  if (!span || span.closeOffset < 0) {
    return false;
  }

  const text = span.text;
  const open = span.openOffset;
  const end = span.closeOffset;
  const startCol = open + 1;
  const endLine = span.endLineIndex + 1;
  const lastNl = text.lastIndexOf("\n", end);
  const endCol = end - lastNl + 1;

  const body = text.slice(open, end);
  const selfClosing = body.trimEnd().endsWith("/");
  const inner = selfClosing ? body.slice(0, body.lastIndexOf("/")) : body;

  const kind = isForm ? "Form" : kindOf(target);
  const escaped = escapeMarkupQuoted(value);
  const spelled =
    !canonicalSpells(canonical, moduleName, target, property) && isDefaultFor(kind, property, value)
      ? ""
      : ` ${property}="${escaped}"`;
  const match = scanTagAttributes(inner).find(
    (attr) => attr.name.toLowerCase() === property.toLowerCase(),
  );
  const rebuilt = match
    ? inner.slice(0, match.fullStart) + spelled + inner.slice(match.end)
    : inner.trimEnd() + spelled;

  const currentTag = text.slice(open, end + 1);
  const writtenTag = rebuilt.trimEnd() + (selfClosing ? " />" : ">");
  if (writtenTag === currentTag) {
    return true;
  }

  model.pushStackElement();
  model.pushEditOperations(
    [],
    [
      {
        range: new monaco.Range(loc.line, startCol, endLine, endCol),
        text: writtenTag,
      },
    ],
    () => null,
  );

  onEdited();
  return true;
}

/**
 * Builds a single Monaco edit appending child lines (formatted at `childIndent`) into `container`
 * (`""` for the root `<Form>`, or a container control's name), automatically expanding an empty
 * self-closing container (`/>`) into an open/close tag pair.
 */
export function buildContainerAppendEdit(
  model: monaco.editor.ITextModel,
  index: HeaderLineIndex,
  kindOf: (name: string) => string,
  lines: readonly string[],
  container: string,
  buildChildren: (childIndent: number) => readonly string[],
): { range: monaco.Range; text: string } | null {
  if (lines.length === 0) {
    return null;
  }
  const indentOf = (text: string): number => text.length - text.trimStart().length;

  if (container === "") {
    const span = readOpeningTagSpan(lines, 0, 0);
    if (!span || span.closeOffset < 0 || !/^<Form[\s/>]/i.test(span.text.slice(span.openOffset))) {
      return null;
    }
    const childBody = buildChildren(4).join("\n");
    const rawTag = span.text.slice(span.openOffset, span.closeOffset + 1);
    const selfClosing = span.text.slice(span.openOffset, span.closeOffset).trimEnd().endsWith("/");
    if (selfClosing) {
      const opened = rawTag.replace(/\s*\/>$/, ">");
      const startCol = span.openOffset + 1;
      const endLine = span.endLineIndex + 1;
      const lastNl = span.text.lastIndexOf("\n", span.closeOffset);
      const endCol = span.closeOffset - lastNl + 1;
      return {
        range: new monaco.Range(1, startCol, endLine, endCol),
        text: `${opened}\n${childBody}\n</Form>`,
      };
    }
    const closingIdx = findElementEndLine(lines, 0, span.openOffset);
    if (closingIdx === 0) {
      const closeTagCol = (lines[0] ?? "").toLowerCase().lastIndexOf("</form");
      if (closeTagCol < 0) {
        return null;
      }
      return {
        range: new monaco.Range(1, closeTagCol + 1, 1, closeTagCol + 1),
        text: `\n${childBody}\n`,
      };
    }
    const after = closingIdx > 0 ? closingIdx : lines.length;
    const col = (lines[after - 1] ?? "").length + 1;
    return {
      range: new monaco.Range(after, col, after, col),
      text: `\n${childBody}`,
    };
  }

  const loc =
    lines === model.getLinesContent()
      ? index.locationOf(container)
      : (indexControlHeaderSpans(lines).get(container.toLowerCase()) ?? null);
  if (!loc) {
    return null;
  }
  const span = readOpeningTagSpan(lines, loc.line - 1, loc.openCol);
  if (!span || span.closeOffset < 0) {
    return null;
  }
  const hostLineText = lines[loc.line - 1] ?? "";
  const level = indentOf(hostLineText);
  const childBody = buildChildren(level + 4).join("\n");
  const rawTag = span.text.slice(span.openOffset, span.closeOffset + 1);
  const selfClosing = span.text.slice(span.openOffset, span.closeOffset).trimEnd().endsWith("/");
  const tagName = /^<([A-Za-z_][\w.]*)/.exec(rawTag)?.[1] ?? (kindOf(container) || "Page");

  if (selfClosing) {
    const opened = rawTag.replace(/\s*\/>$/, ">");
    const startCol = span.openOffset + 1;
    const endLine = span.endLineIndex + 1;
    const lastNl = span.text.lastIndexOf("\n", span.closeOffset);
    const endCol = span.closeOffset - lastNl + 1;
    return {
      range: new monaco.Range(loc.line, startCol, endLine, endCol),
      text: `${opened}\n${childBody}\n${" ".repeat(level)}</${tagName}>`,
    };
  }

  const closingIdx = findElementEndLine(lines, loc.line - 1, span.openOffset);
  if (closingIdx >= 0) {
    const closingLine = lines[closingIdx] ?? "";
    if (closingIdx > span.endLineIndex && /^\s*<\//.test(closingLine)) {
      const after = closingIdx;
      const col = (lines[after - 1] ?? "").length + 1;
      return {
        range: new monaco.Range(after, col, after, col),
        text: `\n${childBody}`,
      };
    }
    const closeTagCol = closingLine.toLowerCase().lastIndexOf(`</${tagName.toLowerCase()}`);
    if (closeTagCol >= 0) {
      const lineNum = closingIdx + 1;
      return {
        range: new monaco.Range(lineNum, closeTagCol + 1, lineNum, closeTagCol + 1),
        text: `\n${childBody}\n${" ".repeat(level)}`,
      };
    }
  }

  const fallbackAfter = span.endLineIndex + 1;
  const col = (lines[fallbackAfter - 1] ?? "").length + 1;
  return {
    range: new monaco.Range(fallbackAfter, col, fallbackAfter, col),
    text: `\n${childBody}`,
  };
}

/**
 * Moves a control's whole block under another container in the markup model as one undoable edit.
 */
export function reparentInModel(opts: {
  model: monaco.editor.ITextModel;
  index: HeaderLineIndex;
  kindOf: (name: string) => string;
  name: string;
  parent: string;
  box: Box;
  onEdited: () => void;
}): boolean {
  const { model, index, kindOf, name, parent, box, onEdited } = opts;
  const header = headerOf(model, index, name);
  const span = blockOf(model, index, name);
  const host = headerOf(model, index, parent);
  if (!header || !span || !host || parent.toLowerCase() === name.toLowerCase()) {
    return false;
  }

  const lines = model.getLinesContent();
  const indent = (text: string): number => text.length - text.trimStart().length;
  const own = indent(lines[header.line - 1] ?? "");
  const last = span.to;

  if (host.line >= header.line && host.line <= last) {
    return false;
  }

  const rest = [...lines.slice(0, header.line - 1), ...lines.slice(last)];
  const appendEdit = buildContainerAppendEdit(model, index, kindOf, rest, parent, (childIndent) => {
    const shift = childIndent - own;
    const rewrittenHeader =
      `${" ".repeat(childIndent)}${header.head.trimStart().replace(/\r?\n\s*/g, " ")}` +
      ` Left="${Math.round(box.left)}" Top="${Math.round(box.top)}"` +
      (header.size !== null
        ? ` Width="${Math.round(box.width)}" Height="${Math.round(box.height)}"`
        : "") +
      (header.close === "/>" ? " />" : ">");
    const trailingChildren = lines
      .slice(header.endLine, last)
      .map((line) =>
        line.trim().length === 0
          ? ""
          : shift >= 0
            ? " ".repeat(shift) + line
            : line.slice(Math.min(-shift, indent(line))),
      );
    return [rewrittenHeader, ...trailingChildren];
  });
  if (!appendEdit) {
    return false;
  }

  const { startLineNumber, startColumn, endLineNumber, endColumn } = appendEdit.range;
  const prefix = (rest[startLineNumber - 1] ?? "").slice(0, startColumn - 1);
  const suffix = (rest[endLineNumber - 1] ?? "").slice(endColumn - 1);
  const nextLines = [
    ...rest.slice(0, startLineNumber - 1),
    ...(prefix + appendEdit.text + suffix).split("\n"),
    ...rest.slice(endLineNumber),
  ];

  model.pushStackElement();
  model.pushEditOperations(
    [],
    [
      {
        range: model.getFullModelRange(),
        text: nextLines.join("\n"),
      },
    ],
    () => null,
  );

  onEdited();
  return true;
}

/**
 * Writes updated control/form boxes into the markup model as one undoable edit,
 * returning the list of painted targets (or null if any target header/element is missing).
 */
export function writeBoxesToModel(opts: {
  model: monaco.editor.ITextModel;
  index: HeaderLineIndex;
  elementOf: (name: string) => HTMLElement | null;
  moves: { name: string; box: Box; sized: boolean }[];
}): { name: string; element: HTMLElement; box: Box }[] | null {
  const { model, index, elementOf, moves } = opts;
  if (model.isDisposed()) {
    return null;
  }

  const edits: monaco.editor.IIdentifiedSingleEditOperation[] = [];
  const painted: { name: string; element: HTMLElement; box: Box }[] = [];

  for (const move of moves) {
    const element = elementOf(move.name);
    const header = headerOf(model, index, move.name);
    if (!element || !header) {
      return null;
    }

    const box = {
      left: Math.round(move.box.left),
      top: Math.round(move.box.top),
      width: Math.round(move.box.width),
      height: Math.round(move.box.height),
    };

    const spellSize = move.sized || header.size !== null;
    edits.push({
      range: new monaco.Range(header.line, header.startCol, header.endLine, header.endCol),
      text:
        header.head +
        (header.form ? "" : ` Left="${box.left}" Top="${box.top}"`) +
        (spellSize ? ` Width="${box.width}" Height="${box.height}"` : "") +
        (header.close === "/>" ? " />" : ">"),
    });
    painted.push({ name: move.name, element, box });
  }

  if (edits.length === 0) {
    return null;
  }

  edits.sort(
    (a, b) =>
      a.range.startLineNumber - b.range.startLineNumber ||
      a.range.startColumn - b.range.startColumn,
  );

  model.pushStackElement();
  model.pushEditOperations([], edits, () => null);
  return painted;
}

/** Reads the top-level control name from a copied markup block. */
export function readTopControlName(block: string): string {
  const rows = block.split("\n");
  const first = indexControlHeaderSpans(rows).values().next().value;
  return first ? first.name : "";
}

/**
 * Reindents a pasted markup block, allocates fresh names for every control inside it,
 * and offsets the top-level element's Left/Top by PASTE_OFFSET.
 */
export function rewritePastedBlock(
  index: HeaderLineIndex,
  block: string,
  childIndent: number,
  taken: Set<string>,
): { text: string; topName: string | null } {
  const indentOf = (text: string): number => text.length - text.trimStart().length;
  const rows = block.split("\n");
  const base = indentOf(rows[0] ?? "");
  const reindented = rows.map((row) =>
    row.trim().length === 0
      ? ""
      : " ".repeat(Math.max(0, indentOf(row) - base) + childIndent) + row.trimStart(),
  );

  const lineStarts: number[] = [0];
  for (let i = 0; i < reindented.length; i++) {
    lineStarts.push(lineStarts[i]! + (reindented[i]?.length ?? 0) + 1);
  }
  const full = reindented.join("\n");
  const edits: { start: number; end: number; replacement: string }[] = [];

  let inComment = false;
  let isFirstTag = true;
  let topName: string | null = null;

  for (let lineIdx = 0; lineIdx < reindented.length; lineIdx++) {
    let text = reindented[lineIdx] ?? "";
    let col = 0;

    while (col < text.length) {
      if (inComment) {
        const close = text.indexOf("-->", col);
        if (close < 0) {
          break;
        }
        inComment = false;
        col = close + 3;
        continue;
      }

      const open = text.indexOf("<", col);
      if (open < 0) {
        break;
      }
      if (text.startsWith("<!--", open)) {
        inComment = true;
        col = open + 4;
        continue;
      }
      if (text[open + 1] === "/" || !/[A-Za-z_]/.test(text[open + 1] ?? "")) {
        col = open + 1;
        continue;
      }

      const span = readOpeningTagSpan(reindented, lineIdx, open);
      if (!span || span.closeOffset < 0) {
        break;
      }

      const tagBaseOffset = lineStarts[lineIdx]! + span.openOffset;
      const rawBody = span.text.slice(span.openOffset, span.closeOffset);
      const inner = rawBody.trimEnd().endsWith("/")
        ? rawBody.slice(0, rawBody.lastIndexOf("/"))
        : rawBody;
      const kind = /^<([A-Za-z_][\w.]*)/.exec(inner)?.[1] ?? "Control";
      const attrs = scanTagAttributes(inner);

      const nameAttr = attrs.find((attr) => attr.name.toLowerCase() === "name");
      if (nameAttr) {
        const now = index.freeName(kind, taken);
        if (topName === null) {
          topName = now;
        }
        edits.push({
          start: tagBaseOffset + nameAttr.start,
          end: tagBaseOffset + nameAttr.end,
          replacement: `${nameAttr.name}="${escapeMarkupQuoted(now)}"`,
        });
      }

      if (isFirstTag) {
        isFirstTag = false;
        for (const axis of ["left", "top"] as const) {
          const axisAttr = attrs.find((attr) => attr.name.toLowerCase() === axis);
          if (axisAttr && /^-?\d+(?:\.\d+)?$/.test(axisAttr.value)) {
            const nextVal = Number(axisAttr.value) + PASTE_OFFSET;
            edits.push({
              start: tagBaseOffset + axisAttr.start,
              end: tagBaseOffset + axisAttr.end,
              replacement: `${axisAttr.name}="${nextVal}"`,
            });
          }
        }
      }

      if (span.endLineIndex > lineIdx) {
        const lastNewline = span.text.lastIndexOf("\n", span.closeOffset);
        lineIdx = span.endLineIndex;
        text = reindented[lineIdx] ?? "";
        col = lastNewline >= 0 ? span.closeOffset - lastNewline : text.length;
      } else {
        col = span.closeOffset + 1;
      }
    }
  }

  edits.sort((a, b) => a.start - b.start);
  let out = "";
  let cursor = 0;
  for (const edit of edits) {
    out += full.slice(cursor, edit.start) + edit.replacement;
    cursor = edit.end;
  }
  out += full.slice(cursor);
  return { text: out, topName };
}

/** Deletes a single control's block from the markup model. */
export function deleteFromModel(
  model: monaco.editor.ITextModel,
  index: HeaderLineIndex,
  name: string,
): boolean {
  if (!name) {
    return false;
  }

  const block = blockOf(model, index, name);
  if (!block) {
    return false;
  }

  const first = block.from;
  const last = block.to;

  const range =
    last < model.getLineCount()
      ? new monaco.Range(first, 1, last + 1, 1)
      : first > 1
        ? new monaco.Range(
            first - 1,
            model.getLineMaxColumn(first - 1),
            last,
            model.getLineMaxColumn(last),
          )
        : new monaco.Range(1, 1, last, model.getLineMaxColumn(last));

  model.pushStackElement();
  model.pushEditOperations([], [{ range, text: "" }], () => null);
  return true;
}

/** Deletes a group of controls from the markup model in one undoable edit. */
export function deleteGroupFromModel(
  model: monaco.editor.ITextModel,
  index: HeaderLineIndex,
  names: string[],
): boolean {
  const lines = model.getLinesContent();
  const doomed = new Set<number>();

  for (const name of names) {
    const block = blockOf(model, index, name);
    if (!block) {
      return false;
    }

    for (let line = block.from; line <= block.to; line++) {
      doomed.add(line);
    }
  }

  model.pushStackElement();
  model.pushEditOperations(
    [],
    [
      {
        range: model.getFullModelRange(),
        text: lines.filter((_, at) => !doomed.has(at + 1)).join("\n"),
      },
    ],
    () => null,
  );
  return true;
}

/**
 * Resolves which control encloses the given caret position in the markup model.
 * Returns "" for the form itself.
 */
export function resolveControlAtMarkupCaret(
  model: monaco.editor.ITextModel,
  kindOf: (name: string) => string,
  line: number,
  column?: number,
): string {
  const text = model.getValueInRange({
    startLineNumber: 1,
    startColumn: 1,
    endLineNumber: line,
    endColumn: column ?? model.getLineMaxColumn(line),
  });

  const lastNewline = text.lastIndexOf("\n");
  const stack: string[] = [];
  let last = "";
  let at = 0;
  while (at < text.length) {
    const open = text.indexOf("<", at);
    if (open < 0) {
      break;
    }

    if (text.startsWith("<!--", open)) {
      const done = text.indexOf("-->", open);
      if (done < 0) {
        break;
      }

      at = done + 3;
      continue;
    }

    let cursor = open + 1;
    let quoted = false;
    let end = -1;
    while (cursor < text.length) {
      const character = text[cursor];
      if (character === '"') {
        quoted = !quoted;
      } else if (character === ">" && !quoted) {
        end = cursor;
        break;
      }
      cursor++;
    }

    const body = text.slice(open + 1, end < 0 ? text.length : end);
    const named = /\bName\s*=\s*"([^"]*)"/.exec(body)?.[1] ?? "";

    const onCaretLine = open > lastNewline;
    if (!body.startsWith("/") && named !== "" && onCaretLine) {
      last = named;
    }

    if (end < 0) {
      break;
    }

    if (body.startsWith("/")) {
      stack.pop();
    } else if (!body.trimEnd().endsWith("/")) {
      stack.push(named);
    }

    at = end + 1;
  }

  let found = last !== "" ? last : (stack[stack.length - 1] ?? "");
  if (stack.length <= 1 && last === "") {
    found = "";
  }

  if (found !== "" && kindOf(found) === "") {
    found = "";
  }

  return found;
}

/** Clamps a line/column into the valid bounds of `model`. */
export function aimPosition(
  model: monaco.editor.ITextModel,
  line: number,
  column: number,
): monaco.IPosition {
  const lineNumber = Math.min(Math.max(1, Math.trunc(line) || 1), model.getLineCount());
  return {
    lineNumber,
    column: Math.min(Math.max(1, Math.trunc(column) || 1), model.getLineMaxColumn(lineNumber)),
  };
}

/** What the completion widget would offer at the given line/column. */
export function completionsFromModel(
  editor: monaco.editor.IStandaloneCodeEditor,
  model: monaco.editor.ITextModel,
  line: number,
  column: number,
): {
  label: string;
  detail: string | null;
  documentation: string | null;
  insert: string;
  replaces: { from: number; to: number };
}[] {
  const position = aimPosition(model, line, column);
  editor.setPosition(position);
  return completionsAt(model, position).suggestions.map((item) => {
    const range = "startColumn" in item.range ? item.range : item.range.insert;
    return {
      label: typeof item.label === "string" ? item.label : item.label.label,
      detail: item.detail ?? null,
      documentation:
        typeof item.documentation === "string"
          ? item.documentation
          : (item.documentation?.value ?? null),
      insert: item.insertText,
      replaces: { from: range.startColumn, to: range.endColumn },
    };
  });
}

/** What a hover at the given line/column would say. */
export function hoverFromModel(
  editor: monaco.editor.IStandaloneCodeEditor,
  model: monaco.editor.ITextModel,
  line: number,
  column: number,
): string[] {
  const position = aimPosition(model, line, column);
  editor.setPosition(position);
  const answer = hoverAt(model, position);
  return (answer?.contents ?? []).map((content) => content.value);
}

/** The header signature hint at the given line/column. */
export function headerHintFromModel(
  editor: monaco.editor.IStandaloneCodeEditor,
  model: monaco.editor.ITextModel,
  line: number,
  column: number,
): { label: string; active: number; parameter: string } | null {
  const position = aimPosition(model, line, column);
  editor.setPosition(position);
  const help = headerHintAt(model, position);
  const signature = help?.value.signatures[0];
  if (!help || !signature) {
    return null;
  }

  const active = help.value.activeParameter ?? 0;
  const parameter = signature.parameters[active]?.label;
  return {
    label: signature.label,
    active,
    parameter: typeof parameter === "string" ? parameter : "",
  };
}

/** Applies lint findings as Monaco markers on the markup model. */
export function showLintMarkers(
  model: monaco.editor.ITextModel,
  findings: FormMarkupLintFinding[],
): void {
  monaco.editor.setModelMarkers(
    model,
    "xlide-form",
    findings.map((finding) => {
      const line = Math.min(Math.max(1, finding.line), model.getLineCount());
      const content = model.getLineContent(line);
      const first = Math.max(1, content.length - content.trimStart().length + 1);
      return {
        startLineNumber: line,
        startColumn: first,
        endLineNumber: line,
        endColumn: Math.max(first + 1, content.length + 1),
        message: finding.message,
        severity:
          finding.severity === "warning"
            ? monaco.MarkerSeverity.Warning
            : monaco.MarkerSeverity.Error,
      };
    }),
  );
}

/** Reads current lint markers from the markup model for the debug surface. */
export function readLintMarkers(
  model: monaco.editor.ITextModel,
): { line: number; message: string; severity: string }[] {
  return monaco.editor.getModelMarkers({ resource: model.uri }).map((marker) => ({
    line: marker.startLineNumber,
    message: marker.message,
    severity: marker.severity === monaco.MarkerSeverity.Warning ? "warning" : "error",
  }));
}
