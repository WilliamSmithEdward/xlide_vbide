import * as monaco from "monaco-editor/editor/editor.api.js";
import type {
  HostMarker,
  HostMessage,
  HostRange,
  HostSeverity,
  HostTransport,
} from "./bridgeTypes.js";

interface WebView2Host {
  postMessage(message: unknown): void;
  addEventListener(type: "message", handler: (event: { data: unknown }) => void): void;
}

declare global {
  interface Window {
    chrome?: { webview?: WebView2Host };
  }
}

/** The owner the surface sets its squiggles under; anything else on a model is not ours. */
export const MARKER_OWNER = "xlide";

export const SEVERITY: Record<HostSeverity, monaco.MarkerSeverity> = {
  error: monaco.MarkerSeverity.Error,
  warning: monaco.MarkerSeverity.Warning,
  info: monaco.MarkerSeverity.Info,
  hint: monaco.MarkerSeverity.Hint,
};

/** Severity words this page has already said it does not know, so each is reported once. */
const unknownSeverities = new Set<string>();

/**
 * A host severity in this page's own vocabulary, translated ONCE where findings enter the page.
 *
 * The analyzer calls its third severity `information`; this page says `info` - the marker map
 * above, the Problems pane's rank and its three toggles. The word was never translated, so each
 * consumer guessed, and they guessed differently: the pane's grouping fell through to Messages,
 * which happened to be right; its sort rank came back undefined; and the marker map fell back to
 * ERROR. Every `information` finding was drawn in the editor as a red error squiggle - since
 * `event-handler-module-scope` arrived, and then the four dead-code rules in 8.3.0, which would
 * have put an error on every unused variable in a project (2026-09-19).
 *
 * And a word nobody here knows is NOT an error. Guessing the most alarming reading is what made
 * a vocabulary mismatch look like broken code on valid lines, so an unknown severity is drawn as
 * information and said once in the console, the way an unhandled host message is.
 */
export function pageSeverity(severity: string): HostSeverity {
  switch (severity) {
    case "error":
    case "warning":
    case "info":
    case "hint":
      return severity;
    case "information":
      return "info";
    default:
      if (!unknownSeverities.has(severity)) {
        unknownSeverities.add(severity);
        console.warn("[xlide] unknown finding severity, drawn as information", severity);
      }
      return "info";
  }
}

/** How many answers the colouring and outline caches hold: a tab strip a developer moves in. */
export const ANSWERS_HELD = 8;

/**
 * Keeps an answer under its key, holding the last few. Insertion order is the eviction order,
 * which for tab switching is the same as least recently answered.
 */
export function remember<T>(held: Map<string, T>, key: string, answer: T): void {
  held.set(key, answer);
  while (held.size > ANSWERS_HELD) {
    const oldest = held.keys().next();
    if (oldest.done) {
      return;
    }
    held.delete(oldest.value);
  }
}

export function markersEqual(a: readonly HostMarker[], b: readonly HostMarker[]): boolean {
  if (a.length !== b.length) {
    return false;
  }
  for (let i = 0; i < a.length; i++) {
    const left = a[i]!;
    const right = b[i]!;
    if (
      left.startLine !== right.startLine ||
      left.startColumn !== right.startColumn ||
      left.endLine !== right.endLine ||
      left.endColumn !== right.endColumn ||
      left.severity !== right.severity ||
      left.message !== right.message ||
      (left.code ?? "") !== (right.code ?? "") ||
      (left.tag ?? "") !== (right.tag ?? "")
    ) {
      return false;
    }
  }
  return true;
}

export function fromMonacoRange(range: monaco.IRange): HostRange {
  return {
    startLine: range.startLineNumber,
    startColumn: range.startColumn,
    endLine: range.endLineNumber,
    endColumn: range.endColumn,
  };
}

/**
 * One pending host round trip's bookkeeping: allocate an id, arm the timeout that resolves the
 * fallback, remember the resolver, and settle or expire exactly once.
 *
 * This table was hand-copied ten times across the bridge - ten maps, ten counters, twelve
 * request bodies and ten resolve blocks all carrying the same eight lines - and a missed
 * clearTimeout or a wrong map in one copy is a leaked timer or a promise that resolves empty
 * after the budget, both of which read as a slow host rather than a bug (the audit's B15).
 * The timeout and the fallback stay per-call on purpose: 2s for the keystroke-riding asks, 8s
 * where the host thread legitimately stalls while a large module is shown, 30s for renames,
 * 120s for a sync that can include a person choosing a folder. Those budgets are deliberate
 * and must not collapse into one constant.
 *
 * The fallback is a function so every expiry resolves a FRESH value - the rename fallback is
 * an object a caller could hold onto, and sharing one instance across timeouts would let one
 * caller's reading leak into another's.
 */
export class RequestTable<T> {
  private readonly waiting = new Map<
    number,
    {
      resolve: (value: T) => void;
      timer: ReturnType<typeof setTimeout>;
    }
  >();

  private nextId = 1;

  /** Sends one request via `post`, which receives the allocated id to put on the wire. */
  ask(fallback: () => T, timeoutMs: number, post: (id: number) => void): Promise<T> {
    const id = this.nextId++;

    return new Promise<T>((resolve) => {
      const timer = setTimeout(() => {
        this.waiting.delete(id);
        resolve(fallback());
      }, timeoutMs);

      this.waiting.set(id, { resolve, timer });
      post(id);
    });
  }

  /** Settles one id with its answer. An id already expired changes nothing, by design. */
  settle(id: number, value: T): void {
    const waiter = this.waiting.get(id);
    if (waiter) {
      this.waiting.delete(id);
      clearTimeout(waiter.timer);
      waiter.resolve(value);
    }
  }

  /** Settles every currently pending request with a fresh fallback (e.g. superseded hover). */
  settleAll(fallback: () => T): void {
    for (const [id, waiter] of this.waiting) {
      this.waiting.delete(id);
      clearTimeout(waiter.timer);
      waiter.resolve(fallback());
    }
  }
}

export function webView2Transport(): HostTransport | null {
  // window.chrome exists in any Chromium browser; only the webview member proves a host.
  const webview = window.chrome?.webview;
  if (!webview) {
    return null;
  }
  return {
    post(message) {
      webview.postMessage(message);
    },
    subscribe(handler) {
      webview.addEventListener("message", (event) => {
        const data = event.data;
        const parsed = typeof data === "string" ? safeParse(data) : data;
        if (isHostMessage(parsed)) {
          handler(parsed);
        } else {
          console.warn("[xlide] dropped malformed host message", data);
        }
      });
    },
  };
}

export function safeParse(text: string): unknown {
  try {
    return JSON.parse(text);
  } catch {
    return null;
  }
}

export interface GlyphHoverState {
  active: boolean;
  kind: "none" | "drag" | "breakpoint";
  line: number;
  model: monaco.editor.ITextModel | null;
  version: number;
  breakable: boolean;
}

const declBlockCache = new WeakMap<
  monaco.editor.ITextModel,
  { version: number; blocks: [number, number][] }
>();

/**
 * Whether a line in `model` can carry a breakpoint, without copying the whole document on every
 * mousemove pixel. `Type` and `Enum` block intervals are cached per `(model, versionId)` so each
 * hover query does an O(blocks) interval check plus a single-line inspection.
 */
export function modelCanCarryBreakpoint(model: monaco.editor.ITextModel, line: number): boolean {
  const count = model.getLineCount();
  if (line < 1 || line > count) {
    return false;
  }

  const version = model.getVersionId();
  let cached = declBlockCache.get(model);
  if (!cached || cached.version !== version) {
    const blocks: [number, number][] = [];
    let openAt = -1;
    for (let at = 1; at <= count; at++) {
      const code = model.getLineContent(at).trim();
      if (openAt >= 0) {
        if (/^end\s+(type|enum)\b/i.test(code)) {
          blocks.push([openAt, at]);
          openAt = -1;
        }
        continue;
      }

      if (opensDeclarationBlock(code)) {
        openAt = at;
      }
    }
    if (openAt >= 0) {
      blocks.push([openAt, count]);
    }
    cached = { version, blocks };
    declBlockCache.set(model, cached);
  }

  for (const [start, end] of cached.blocks) {
    if (line < start) {
      break;
    }
    if (line <= end) {
      return false;
    }
  }

  return lineCanCarryAlone(model.getLineContent(line).trim());
}

/** True for a line that opens a `Type` or `Enum` block, with or without modifiers. */
function opensDeclarationBlock(code: string): boolean {
  let rest = code;
  for (const modifier of ["Public", "Private", "Friend", "Global"]) {
    if (startsWithWord(rest, modifier)) {
      rest = rest.slice(modifier.length).trimStart();
      break;
    }
  }

  return startsWithWord(rest, "Type", "Enum");
}

/** What the line says about itself, ignoring where it sits. */
function lineCanCarryAlone(code: string): boolean {
  if (code.length === 0 || code.startsWith("'") || startsWithWord(code, "Rem")) {
    return false;
  }

  if (
    startsWithWord(code, "Option", "Attribute", "Declare", "Dim", "Const", "Type", "Enum") ||
    /^end\s+(type|enum)\b/i.test(code)
  ) {
    return false;
  }

  for (const modifier of ["Public", "Private", "Friend", "Static", "Global"]) {
    if (startsWithWord(code, modifier)) {
      let rest = code.slice(modifier.length).trimStart();
      if (
        (modifier === "Public" || modifier === "Private" || modifier === "Friend") &&
        startsWithWord(rest, "Static")
      ) {
        rest = rest.slice(6).trimStart();
      }
      return startsWithWord(rest, "Sub", "Function", "Property");
    }
  }

  return true;
}

function startsWithWord(text: string, ...words: string[]): boolean {
  for (const word of words) {
    if (!text.toLowerCase().startsWith(word.toLowerCase())) {
      continue;
    }
    const next = text[word.length];
    if (next === undefined || !/[A-Za-z0-9_]/.test(next)) {
      return true;
    }
  }
  return false;
}

export function isHostMessage(value: unknown): value is HostMessage {
  return (
    typeof value === "object" &&
    value !== null &&
    typeof (value as { type?: unknown }).type === "string"
  );
}
