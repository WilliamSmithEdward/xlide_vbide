import type * as monaco from "monaco-editor";
// The runtime object, not only its types: getModelMarkers is what draws the squiggles, and a
// type-only import cannot call it.
import * as monacoApi from "monaco-editor/editor/editor.api.js";

import { currentSettings } from "../settings.js";
import { changesPaneProbe } from "../changespane.js";
import { scmPaneProbe } from "../scmpane.js";
import { agentDialogProbe } from "../agentdialog.js";
import { extractDialogProbe } from "../extractdialog.js";
import { syncDialogProbe } from "../syncdialog.js";
import type { AtPosition, DevSurfaceParts, LongTask, UiSnapshot } from "../devsurfaceTypes.js";
import { dialogsUp } from "./shared.js";

/**
 * Long tasks, which is what jank IS.
 *
 * A frame is 16ms. Anything holding the main thread longer than 50ms is a stretch during which
 * the surface answered no key, painted nothing, and scrolled nowhere, and no counter on the host
 * side can see it: the host thread was fine the whole time.
 *
 * Two entry types, because they answer different halves. `longtask` says a stall happened and how
 * long it was. `long-animation-frame` names the SCRIPT, with its source and the function that
 * invoked it, which is the difference between "something is slow" and a file to open.
 *
 * A CAVEAT worth more than the instrument: **a stall provoked through the `eval` route is not a
 * page task and neither type sees it.** Testing this by holding the main thread from a debug-api
 * script reported nothing at all, which reads exactly like a broken observer, and would have read
 * exactly like "no jank" had it been believed (2026-08-07). Provoke from inside the page - a
 * setTimeout, a real interaction - or provoke nothing and read what the session collected.
 */
const longTasks: LongTask[] = [];

/*
 * Token sets the colouring turned away for describing some other text than the one on screen.
 *
 * Reported rather than merely fixed, because the fix is a REFUSAL: the surface quietly declines
 * to paint and waits for a better answer, which is invisible by design and therefore impossible
 * to tell apart from the bug never having happened. A number that goes up is the difference
 * between "the guard is working" and "the guard is dead code".
 */
let readSemanticMisfits: () => number = () => 0;

export const reportSemanticMisfits = (read: () => number): void => {
  readSemanticMisfits = read;
};

export function watchLongTasks(): void {
  // Not every engine ships either type, and a PerformanceObserver constructed with an
  // unsupported one THROWS rather than observing nothing. Nothing here may take the page down.
  const supported = (PerformanceObserver.supportedEntryTypes ?? []).filter(
    (type) => type === "longtask" || type === "long-animation-frame",
  );

  if (supported.length === 0) {
    return;
  }

  // ONE OBSERVER PER TYPE, deliberately. `buffered: true` replays what was recorded before the
  // observer existed, and it is only accepted with the single-`type` form: an `entryTypes` list
  // takes both types and silently gives up the history, which is exactly where the long ones are.
  // Page start-up is the worst stretch this product has, and it happens before any of this runs.
  const install = (type: string) => {
    new PerformanceObserver((list) => {
      for (const entry of list.getEntries()) {
        // A long-animation-frame and a longtask report the SAME stall, so the frame's richer
        // entry replaces the bare one rather than doubling it.
        const frame = entry as PerformanceEntry & {
          scripts?: { name?: string; invoker?: string; sourceURL?: string; duration?: number }[];
        };

        const worst = (frame.scripts ?? [])
          .slice()
          .sort((a, b) => (b.duration ?? 0) - (a.duration ?? 0))[0];

        const attribution = worst
          ? `${worst.invoker ?? worst.name ?? "?"} ${worst.sourceURL ?? ""}`.trim()
          : "";

        const startedAt = Math.round(entry.startTime);
        const already = longTasks.findIndex((one) => Math.abs(one.startedAt - startedAt) <= 2);
        const row = { startedAt, durationMs: Math.round(entry.duration), attribution };

        if (already >= 0) {
          // Keep whichever knows more. The bare longtask usually lands first.
          if (attribution !== "" || (longTasks[already]?.durationMs ?? 0) < row.durationMs) {
            longTasks[already] = row;
          }
        } else {
          longTasks.push(row);
        }
      }

      // Worst first, capped, so one bad minute cannot push out the record holder.
      longTasks.sort((a, b) => b.durationMs - a.durationMs);
      longTasks.length = Math.min(longTasks.length, 24);
    }).observe({ type, buffered: true });
  };

  for (const type of supported) {
    try {
      install(type);
    } catch {
      // One type failing must not cost the other. An empty list is honest: nothing observed.
    }
  }
}

function editorFocus(parts: DevSurfaceParts): UiSnapshot["focus"] {
  const { workspace, bridge } = parts;
  const editor = workspace.activeEditor();
  const position = editor.getPosition();
  const model = editor.getModel() as monaco.editor.ITextModel | null;

  const hostModel = bridge.hostActiveModel();
  const hostEditor = hostModel ? workspace.editorShowing(hostModel) : null;
  const hostPosition = hostEditor?.getPosition();

  return {
    model: model ? model.uri.toString() : null,
    hasFocus: editor.hasTextFocus(),
    line: position?.lineNumber ?? 0,
    column: position?.column ?? 0,
    host:
      hostModel && hostPosition
        ? {
            model: hostModel.uri.toString(),
            line: hostPosition.lineNumber,
            column: hostPosition.column,
          }
        : null,
  };
}

/**
 * Colour and squiggles at a position.
 *
 * The colour comes off the DOM: monaco renders each token as a span with a class the theme
 * colours, so the computed style of the span covering the column is what the developer is
 * looking at. Deriving it from the token type instead would agree with the theme and disagree
 * with the screen whenever the interesting bug is between them.
 *
 * The line has to be RENDERED to be read. Monaco only builds spans for visible lines, so a
 * position outside the viewport answers a null colour rather than a wrong one.
 */
function describeAt(
  parts: DevSurfaceParts,
  where: { lineNumber: number; column: number },
): AtPosition {
  const editor = parts.workspace.activeEditor();
  const model = editor.getModel();
  const word = model?.getWordAtPosition(where) ?? null;

  const markers = model
    ? monacoApi.editor
        .getModelMarkers({ resource: model.uri })
        .filter(
          (marker) =>
            marker.startLineNumber <= where.lineNumber &&
            marker.endLineNumber >= where.lineNumber &&
            marker.startColumn <= where.column &&
            marker.endColumn >= where.column,
        )
    : [];

  const severityName: Record<number, string> = { 1: "hint", 2: "info", 4: "warning", 8: "error" };

  // The rendered span under the column, found by walking the line's text nodes and counting
  // characters: monaco splits a line into spans per token, and the column tells which one.
  let tokenClass: string | null = null;
  let colour: string | null = null;
  let style: AtPosition["style"] = null;

  // FOUND BY WHERE IT SITS, NOT BY ITS PLACE IN THE LIST. This indexed the NodeList by
  // (line - firstVisibleLine), which assumes the rendered lines and the VISIBLE ones are the
  // same set. They are not: monaco renders a line beyond each edge, so revealing line 22 of a
  // 30-line module left `getVisibleRanges()` saying 18-25 while the DOM held 17 through 26
  // (measured). Every index was then one line light, and a wrong node answers as confidently
  // as a right one - in a plausible colour, on a line the caller never asked about, which is
  // the worst thing an instrument can do. A `top` needs no assumption about the set at all.
  //
  // CONTENT COORDINATES ON BOTH SIDES, so nothing is subtracted for the scroll. A line's
  // `style.top` is its offset in the whole document and monaco translates the container that
  // holds them, rather than renumbering the lines inside it: at that same scroll, line 22 read
  // `top: 386px` - 8px of padding plus 21 lines of 18 - which is what getTopForLineNumber
  // answers for it at any scroll position, and subtracting getScrollTop() matched nothing.
  const lineTop = editor.getTopForLineNumber(where.lineNumber);
  const lineNode = [...(editor.getDomNode()?.querySelectorAll(".view-line") ?? [])].find(
    (node) => Math.abs(parseInt((node as HTMLElement).style.top, 10) - lineTop) < 1,
  );

  if (lineNode) {
    let seen = 0;
    for (const span of [...lineNode.querySelectorAll("span span")] as HTMLElement[]) {
      const length = (span.textContent ?? "").length;
      if (where.column - 1 < seen + length) {
        const computed = getComputedStyle(span);
        tokenClass = span.className;
        colour = computed.color;
        style = {
          fontWeight: computed.fontWeight,
          fontStyle: computed.fontStyle,
          textDecoration: computed.textDecorationLine,
        };
        break;
      }
      seen += length;
    }
  }

  return {
    line: where.lineNumber,
    column: where.column,
    word: word?.word ?? null,
    rendered: lineNode !== undefined,
    tokenClass,
    colour,
    style,
    squiggles: markers.map((marker) => ({
      severity: severityName[marker.severity] ?? String(marker.severity),
      message: marker.message,
      code: typeof marker.code === "string" ? marker.code : (marker.code?.value ?? null),
      owner: marker.owner ?? "",
      startColumn: marker.startColumn,
      endColumn: marker.endColumn,
    })),
  };
}

/**
 * The Properties rows with any picture's BYTES taken out and its size left behind.
 *
 * A thumbnail's data URI is a whole bitmap in base64 - kilobytes for an icon, megabytes for a
 * photograph - and a snapshot is read on every wait in every suite. What a caller can actually
 * check is that a row HAS a picture and that it changed, which `previewBytes` answers in eight
 * characters. The pixels are proved where pixels belong: against the running form's photograph.
 */
function withoutPictureBytes(
  shown: ReturnType<DevSurfaceParts["properties"]>,
): ReturnType<DevSurfaceParts["properties"]> {
  return {
    ...shown,
    // `preview` arrives NULL rather than absent from the host's record, so the test is for
    // either: reading `.length` off the null took the whole snapshot down with it, which is a
    // failure every suite sees at once because every wait reads a snapshot.
    rows: shown.rows.map(({ preview, ...row }) =>
      preview ? { ...row, previewBytes: preview.length } : row,
    ),
  };
}

export function buildUiSnapshot(
  parts: DevSurfaceParts,
  at?: { lineNumber: number; column: number },
): UiSnapshot {
  const { workspace, explorer, bridge } = parts;
  return {
    workspace: workspace.snapshot(),
    explorer: explorer.treeState(),
    panes: parts.panes.list().map(({ name, title, open }) => ({ name, title, open })),
    dialogs: dialogsUp(),
    waiting: bridge.waitingOn(),
    focus: editorFocus(parts),
    settings: { ...currentSettings() } as unknown as Record<string, unknown>,
    emptyViewShown: workspace.emptyViewShown(),
    properties: withoutPictureBytes(parts.properties()),
    statusNotice: parts.statusNotice(),
    statusPosition: parts.statusPosition(),
    statusModule: parts.statusModule(),
    statusProcedure: parts.statusProcedure(),
    currentLine: bridge.currentLineDrawn(),
    sync: syncDialogProbe()?.state() ?? null,
    changes: changesPaneProbe()?.state() ?? null,
    scm: scmPaneProbe()?.state() ?? null,
    blame: (() => {
      const model = workspace.activeEditor().getModel();
      return model
        ? parts.blame.blameOn(model)
        : { on: false, lines: 0, uncommitted: 0, painted: 0, refused: null };
    })(),
    lenses: (() => {
      const editor = workspace.activeEditor();
      return {
        planned: parts.lenses.readingOf(editor),
        drawn: parts.lenses.drawnIn(editor),
        countsAsked: parts.lenses.countsAsked(),
      };
    })(),
    vim: parts.vim.state(),
    minimap: {
      setting: currentSettings().minimap,
      groups: workspace.editors().map((editor) => ({
        enabled: editor.getOption(monacoApi.editor.EditorOption.minimap).enabled,
        width: editor.getLayoutInfo().minimap.minimapWidth,
      })),
    },
    agent: agentDialogProbe()?.state() ?? null,
    extract: extractDialogProbe()?.state() ?? null,
    languageDialog: parts.languageDialogState(),
    codeStyleWelcome: parts.codeStyleWelcomeState(),
    longTasks: [...longTasks],
    semanticMisfits: readSemanticMisfits(),
    census: bridge.modelCensus(),
    search: parts.search.state(),
    bookmarks: (() => {
      const model = workspace.activeEditor().getModel();
      return model ? parts.bookmarks.marksOn(model) : [];
    })(),
    bookmarksPane: parts.bookmarksPane.state(),
    breakpointsPane: parts.breakpointsPane.state(),
    tagsPane: parts.tagsPane.state(),
    powerQuery: parts.powerQuery.state(),
    at: at ? describeAt(parts, at) : null,
  };
}
