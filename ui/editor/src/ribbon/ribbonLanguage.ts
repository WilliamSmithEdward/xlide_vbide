/*
 * The ribbon XML tabs' language: Monaco's own XML grammar for the colours, and on top of it what
 * the custom UI schema knows - completion of elements by where they are, of attributes by element
 * and of values (sizes, built-in tab and icon names, the part's pictures), hovers that say what an
 * element or attribute does and the VBA signature of a callback, and squiggles from the checks.
 *
 * Only models of the ribbon scheme are served; any other XML a future tab holds is left alone.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import { conf, language } from "monaco-editor/languages/definitions/xml/xml.js";
import { checkRibbon, type RibbonProblem } from "./ribbonCheck.js";
import { contextAt, localName, parseXml } from "./ribbonXml.js";
import {
  ATTRS,
  COMMON_CONTEXT_MENUS,
  COMMON_GROUP_IDS,
  COMMON_IMAGE_MSO,
  COMMON_TAB_IDS,
  NS_2007,
  NS_2010,
  attrSpec,
  callbackParams,
  elementSpec,
  isInBackstage,
  type PartKind,
} from "./ribbonSchema.js";

export const RIBBON_LANGUAGE_ID = "xml";
export const RIBBON_URI_SCHEME = "xlide-rbx";
export const RIBBON_MARKER_OWNER = "xlide-ribbon";

/** What the language needs to know about a model that the text does not say. */
export interface RibbonModelContext {
  readonly kind: PartKind;
  /** The part's picture names; null when not known. */
  readonly images: readonly string[] | null;
}

let contextOf: (model: monaco.editor.ITextModel) => RibbonModelContext | null = () => null;
let registered = false;
const timers = new WeakMap<monaco.editor.ITextModel, ReturnType<typeof setTimeout>>();

/** Tells the language which part a model is and what pictures it has. */
export function setRibbonContextProvider(provider: (model: monaco.editor.ITextModel) => RibbonModelContext | null): void {
  contextOf = provider;
}

const isRibbonModel = (model: monaco.editor.ITextModel): boolean => model.uri.scheme === RIBBON_URI_SCHEME;

function modelContext(model: monaco.editor.ITextModel): RibbonModelContext {
  return contextOf(model) ?? { kind: model.uri.path.toLowerCase().endsWith("customui.xml") ? "2007" : "2010", images: null };
}

/** Checks a model now and puts its problems on it; answers them. */
export function validateRibbonModel(model: monaco.editor.ITextModel): RibbonProblem[] {
  if (model.isDisposed()) return [];
  const context = modelContext(model);
  const { problems } = checkRibbon(model.getValue(), { kind: context.kind, images: context.images });
  monaco.editor.setModelMarkers(model, RIBBON_MARKER_OWNER, problems.map((one) => {
    const start = model.getPositionAt(one.start);
    const end = model.getPositionAt(one.end);
    return {
      severity: one.severity === "error" ? monaco.MarkerSeverity.Error : monaco.MarkerSeverity.Warning,
      message: one.message,
      startLineNumber: start.lineNumber,
      startColumn: start.column,
      endLineNumber: end.lineNumber,
      endColumn: end.column,
      source: "Ribbon XML",
    };
  }));
  return problems;
}

/** Checks every open ribbon model again: their pictures changed. */
export function revalidateRibbonModels(): void {
  for (const model of monaco.editor.getModels()) {
    if (isRibbonModel(model)) validateRibbonModel(model);
  }
}

function watch(model: monaco.editor.ITextModel): void {
  if (!isRibbonModel(model)) return;
  const schedule = (): void => {
    const pending = timers.get(model);
    if (pending) clearTimeout(pending);
    timers.set(model, setTimeout(() => validateRibbonModel(model), 250));
  };
  model.onDidChangeContent(schedule);
  schedule();
}

/** The values an attribute's completion offers, by element. */
function valuesFor(attr: string, element: string, context: RibbonModelContext, text: string): string[] {
  const spec = attrSpec(attr);
  if (attr === "xmlns") return [context.kind === "2007" ? NS_2007 : NS_2010];
  if (spec?.values) return [...spec.values];
  if (attr === "imageMso") return [...COMMON_IMAGE_MSO];
  if (attr === "image") return [...(context.images ?? [])];
  if (attr === "idMso" || attr === "insertAfterMso" || attr === "insertBeforeMso") {
    if (element === "tab") return [...COMMON_TAB_IDS];
    if (element === "group") return [...COMMON_GROUP_IDS];
    if (element === "contextMenu") return [...COMMON_CONTEXT_MENUS];
    return [];
  }
  if (spec?.callback) {
    // The macro names already used in the part, so a shared callback is one keystroke.
    const used = new Set<string>();
    for (const one of parseXml(text).elements) {
      for (const a of one.attrs) if (attrSpec(a.name)?.callback && a.value.trim().length > 0) used.add(a.value.trim());
    }
    return [...used];
  }
  return [];
}

function elementSnippet(name: string, kind: PartKind, inBackstage: boolean): string {
  const spec = elementSpec(name, kind, inBackstage);
  const id = spec?.needsId ? ` id="$1"` : "";
  const label = spec?.attrs.includes("label") ? ` label="$2"` : "";
  return spec && spec.children.length > 0
    ? `${name}${id}${label}>\n\t$0\n</${name}>`
    : `${name}${id}${label}$0 />`;
}

export function registerRibbonLanguage(): void {
  if (registered) return;
  registered = true;

  if (!monaco.languages.getLanguages().some((one) => one.id === RIBBON_LANGUAGE_ID)) {
    monaco.languages.register({ id: RIBBON_LANGUAGE_ID, aliases: ["XML", "xml"], extensions: [".xml"] });
  }
  monaco.languages.setMonarchTokensProvider(RIBBON_LANGUAGE_ID, language);
  monaco.languages.setLanguageConfiguration(RIBBON_LANGUAGE_ID, conf);

  monaco.languages.registerCompletionItemProvider(RIBBON_LANGUAGE_ID, {
    triggerCharacters: ["<", " ", "\"", "/"],
    provideCompletionItems(model, position) {
      if (!isRibbonModel(model)) return { suggestions: [] };
      const text = model.getValue();
      const offset = model.getOffsetAt(position);
      const at = contextAt(text, offset);
      const context = modelContext(model);
      const rangeFrom = (start: number): monaco.IRange => {
        const from = model.getPositionAt(start);
        return new monaco.Range(from.lineNumber, from.column, position.lineNumber, position.column);
      };
      const K = monaco.languages.CompletionItemKind;
      const snippet = monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet;

      if (at.kind === "elementName" || at.kind === "content") {
        const ancestors = at.ancestors.map(localName);
        const parent = at.parent ? localName(at.parent) : null;
        const backstage = isInBackstage(ancestors);
        const children = parent
          ? elementSpec(parent, context.kind, isInBackstage(ancestors.slice(0, -1)))?.children ?? []
          : ["customUI"];
        const lead = at.kind === "content" ? "<" : "";
        const range = at.kind === "elementName" ? rangeFrom(at.start) : rangeFrom(offset);
        const suggestions: monaco.languages.CompletionItem[] = children.map((name, index) => ({
          label: name,
          kind: K.Property,
          detail: `<${name}>`,
          documentation: elementSpec(name, context.kind, backstage || name === "backstage")?.doc ?? "",
          insertText: lead + (name === "customUI"
            ? `customUI xmlns="${context.kind === "2007" ? NS_2007 : NS_2010}">\n\t$0\n</customUI>`
            : elementSnippet(name, context.kind, backstage)),
          insertTextRules: snippet,
          sortText: String(index).padStart(3, "0"),
          range,
        }));
        if (at.kind === "content" && parent) {
          suggestions.push({ label: `/${parent}`, kind: K.Keyword, detail: `Close <${parent}>`, insertText: `</${parent}>`, sortText: "999", range });
        }
        return { suggestions };
      }

      if (at.kind === "closeTag") {
        if (!at.parent) return { suggestions: [] };
        return { suggestions: [{ label: at.parent, kind: K.Keyword, insertText: `${at.parent}>`, range: rangeFrom(at.start) }] };
      }

      if (at.kind === "attrName") {
        const element = localName(at.element);
        const ancestors = at.ancestors.map(localName);
        const spec = elementSpec(element, context.kind, isInBackstage(ancestors));
        const names = element === "customUI" ? ["xmlns", "onLoad", "loadImage"] : spec?.attrs ?? [];
        return {
          suggestions: names.filter((name) => !at.present.includes(name)).map((name) => {
            const known = ATTRS[name];
            return {
              label: name,
              kind: known?.callback ? K.Event : K.Field,
              detail: known?.callback ? `Sub ...(${callbackParams(name, element)})` : (known?.values ? known.values.join(" | ") : undefined),
              documentation: known?.doc ?? "",
              insertText: `${name}="$1"`,
              insertTextRules: snippet,
              command: { id: "editor.action.triggerSuggest", title: "values" },
              range: rangeFrom(at.start),
            } as monaco.languages.CompletionItem;
          }),
        };
      }

      if (at.kind === "attrValue") {
        const element = localName(at.element);
        const values = valuesFor(at.attr, element, context, text);
        const range = rangeFrom(at.start);
        return {
          suggestions: values.map((value) => ({
            label: value,
            kind: at.attr === "imageMso" || at.attr === "image" ? K.Color : K.Value,
            insertText: value,
            range,
          })),
        };
      }

      return { suggestions: [] };
    },
  });

  monaco.languages.registerHoverProvider(RIBBON_LANGUAGE_ID, {
    provideHover(model, position) {
      if (!isRibbonModel(model)) return null;
      const offset = model.getOffsetAt(position);
      const doc = parseXml(model.getValue());
      const context = modelContext(model);
      const range = (start: number, end: number): monaco.IRange => {
        const a = model.getPositionAt(start);
        const b = model.getPositionAt(end);
        return new monaco.Range(a.lineNumber, a.column, b.lineNumber, b.column);
      };
      for (const element of doc.elements) {
        if (offset < element.start || offset > element.openEnd) continue;
        const local = localName(element.name);
        const ancestors: string[] = [];
        for (let up = element.parent; up; up = up.parent) ancestors.unshift(localName(up.name));
        if (offset >= element.nameStart && offset <= element.nameEnd) {
          const spec = elementSpec(local, context.kind, isInBackstage(ancestors));
          if (!spec) return null;
          const holds = spec.children.length > 0 ? `\n\nHolds: ${spec.children.join(", ")}` : "";
          return { range: range(element.nameStart, element.nameEnd), contents: [{ value: `**\`<${local}>\`**\n\n${spec.doc}${holds}` }] };
        }
        for (const attr of element.attrs) {
          const known = attrSpec(attr.name);
          if (!known) continue;
          const onName = offset >= attr.nameStart && offset <= attr.nameEnd;
          const onValue = attr.valueStart >= 0 && offset >= attr.valueStart && offset <= attr.valueEnd;
          if (!onName && !onValue) continue;
          const lines = [`**${attr.name}**`, known.doc];
          if (known.callback) {
            lines.push("```vb\nSub " + (attr.value.trim().replace(/^.*[!.]/, "") || "Name") + `(${callbackParams(attr.name, local)})\n\`\`\``);
          } else if (known.values) {
            lines.push(`Values: ${known.values.map((one) => `\`${one}\``).join(", ")}`);
          }
          return { range: onName ? range(attr.nameStart, attr.nameEnd) : range(attr.valueStart, attr.valueEnd), contents: lines.map((value) => ({ value })) };
        }
      }
      return null;
    },
  });

  for (const model of monaco.editor.getModels()) watch(model);
  monaco.editor.onDidCreateModel(watch);
}
