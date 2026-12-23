/*
 * The code text's zoom (#201): Ctrl and the wheel over a code editor, three keys, and the figure
 * at the right end of the status bar with a minus and a plus beside it, as Excel has it.
 *
 * The zoom is a SETTING, `editorZoom`, and nothing here holds a second copy of it. A step is
 * applied to the page at once, so a turning wheel is felt under the hand, and posted to the host
 * a moment after the last one, so a burst of notches is one write of the settings file and the
 * host's echo cannot arrive in the middle of the burst and pull the text back a step.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";

import { showContextMenu } from "./contextmenu.js";
import "./i18nCatalog.js";
import { onDidChangeUiLanguage, uiT } from "./i18n.js";
import {
  applySettings,
  currentSettings,
  drawnEditorZoom,
  lowestDrawnZoom,
  onSettingsApplied,
  DEFAULT_EDITOR_ZOOM,
  MAX_EDITOR_ZOOM,
  type EditorSettings,
} from "./settings.js";
import { wheelStepper } from "./wheeltravel.js";

/** One notch of the wheel, one press of a key, one click of the minus or the plus. */
export const EDITOR_ZOOM_STEP = 10;

/** What the status bar's list offers. Any step in between is still reachable by the wheel. */
export const EDITOR_ZOOM_LEVELS = [50, 75, 90, 100, 110, 125, 150, 175, 200, 250, 300];

/** How long after the last step the host hears about it. */
const POST_DELAY_MS = 250;

let post: ((zoom: number) => void) | null = null;
let pending: ReturnType<typeof setTimeout> | undefined;

// Down to the lowest level that still draws smaller, not the setting's own minimum: at a large
// interface text size the levels under it all draw alike, and a step into them did nothing.
const clamp = (percent: number): number =>
  Math.min(MAX_EDITOR_ZOOM, Math.max(lowestDrawnZoom(currentSettings()), Math.round(percent)));

/** Sets the zoom: on the page now, in the settings file shortly. Answers what it became. */
export function setEditorZoom(percent: number): number {
  const next = clamp(percent);
  if (next === currentSettings().editorZoom) {
    return next;
  }

  applySettings({ ...currentSettings(), editorZoom: next });

  if (pending !== undefined) {
    clearTimeout(pending);
  }
  pending = setTimeout(() => {
    pending = undefined;
    // Whatever the settings are NOW: another setting may have changed while this one waited,
    // and posting the object as it stood at the first notch would take that change back.
    post?.(currentSettings().editorZoom);
  }, POST_DELAY_MS);

  return next;
}

/**
 * One step in or out. From a level that is not on the step - 125, say, picked from the list -
 * the step lands on the next multiple, so two presses never leave the zoom a few points off.
 */
export function stepEditorZoom(direction: 1 | -1): number {
  // From the level that is drawn: a setting under the floor steps in from the floor.
  const held = drawnEditorZoom(currentSettings());
  const next =
    direction > 0
      ? Math.floor(held / EDITOR_ZOOM_STEP) * EDITOR_ZOOM_STEP + EDITOR_ZOOM_STEP
      : Math.ceil(held / EDITOR_ZOOM_STEP) * EDITOR_ZOOM_STEP - EDITOR_ZOOM_STEP;
  return setEditorZoom(next);
}

export function resetEditorZoom(): number {
  return setEditorZoom(DEFAULT_EDITOR_ZOOM);
}

/** The three keys, and the same three names in the command palette, on one code editor. */
export function addZoomActions(editor: monaco.editor.IStandaloneCodeEditor): void {
  let disposables: monaco.IDisposable[] = [];
  const register = (): void => {
    for (const one of disposables) {
      one.dispose();
    }
    disposables = [
      editor.addAction({
        id: "xlide.zoomIn",
        label: uiT("ui.vbide.zoom.in"),
        keybindings: [
          monaco.KeyMod.CtrlCmd | monaco.KeyCode.Equal,
          monaco.KeyMod.CtrlCmd | monaco.KeyCode.NumpadAdd,
        ],
        run: () => void stepEditorZoom(1),
      }),
      editor.addAction({
        id: "xlide.zoomOut",
        label: uiT("ui.vbide.zoom.out"),
        keybindings: [
          monaco.KeyMod.CtrlCmd | monaco.KeyCode.Minus,
          monaco.KeyMod.CtrlCmd | monaco.KeyCode.NumpadSubtract,
        ],
        run: () => void stepEditorZoom(-1),
      }),
      editor.addAction({
        id: "xlide.zoomReset",
        label: uiT("ui.vbide.zoom.reset"),
        keybindings: [
          monaco.KeyMod.CtrlCmd | monaco.KeyCode.Digit0,
          monaco.KeyMod.CtrlCmd | monaco.KeyCode.Numpad0,
        ],
        run: () => void resetEditorZoom(),
      }),
    ];
  };

  register();
  const stopLang = onDidChangeUiLanguage(register);

  editor.onDidDispose(() => {
    stopLang();
    for (const one of disposables) {
      one.dispose();
    }
  });
}

/** Opens the list of levels above the status bar's figure. */
function openLevels(anchor: HTMLElement, focusBack: () => void): void {
  const held = drawnEditorZoom(currentSettings());
  const lowest = lowestDrawnZoom(currentSettings());
  const box = anchor.getBoundingClientRect();

  // The level in force is listed even when the wheel left it between two of the list's own,
  // and no level is listed that would draw the same as the one above it.
  const offered = EDITOR_ZOOM_LEVELS.filter((level) => level >= lowest);
  const levels = offered.includes(held) ? offered : [...offered, held].sort((a, b) => a - b);

  showContextMenu(
    box.left,
    box.top,
    levels.map((level) => ({
      label: `${level}%`,
      checked: level === held,
      run: () => void setEditorZoom(level),
    })),
    focusBack,
    "above",
  );
}

/**
 * Wires the page's one zoom control: the status bar's three buttons, and Ctrl+wheel over any
 * code editor - a module, a past version, the designer's markup. Not the Immediate window's
 * entry line, which is a pane and keeps a pane's size.
 */
export function installEditorZoom(options: {
  status: HTMLElement;
  editorArea: HTMLElement;
  post: (zoom: number) => void;
  focusBack: () => void;
}): void {
  post = options.post;

  const button = (id: string, text: string, label: string, run: () => void): HTMLButtonElement => {
    const made = document.createElement("button");
    made.type = "button";
    made.id = id;
    if (text.startsWith("codicon")) {
      // The icon font's own minus and plus: a typed hyphen is a third the width of the plus beside it.
      const icon = document.createElement("span");
      icon.className = `codicon ${text}`;
      icon.setAttribute("aria-hidden", "true");
      made.appendChild(icon);
    } else {
      made.textContent = text;
    }
    made.title = label;
    made.setAttribute("aria-label", label);
    made.addEventListener("click", run);
    return made;
  };

  const out = button(
    "status-zoom-out",
    "codicon-remove",
    uiT("ui.vbide.zoom.outTitle"),
    () => void stepEditorZoom(-1),
  );
  const level = button("status-zoom-level", "", "", () => openLevels(level, options.focusBack));
  level.setAttribute("aria-haspopup", "menu");
  const into = button(
    "status-zoom-in",
    "codicon-add",
    uiT("ui.vbide.zoom.inTitle"),
    () => void stepEditorZoom(1),
  );
  options.status.replaceChildren(out, level, into);

  const show = (settings: EditorSettings): void => {
    const drawn = drawnEditorZoom(settings);
    level.textContent = `${drawn}%`;
    const says = uiT("ui.vbide.zoom.levelTitle", { drawn });
    level.title = says;
    level.setAttribute("aria-label", says);
    out.title = uiT("ui.vbide.zoom.outTitle");
    out.setAttribute("aria-label", uiT("ui.vbide.zoom.outTitle"));
    into.title = uiT("ui.vbide.zoom.inTitle");
    into.setAttribute("aria-label", uiT("ui.vbide.zoom.inTitle"));
    out.disabled = drawn <= lowestDrawnZoom(settings);
    into.disabled = drawn >= MAX_EDITOR_ZOOM;
  };
  onSettingsApplied(show);
  onDidChangeUiLanguage(() => show(currentSettings()));
  show(currentSettings());

  // A step per notch of travel, not per event: a touchpad pinch is dozens of small events.
  const stepOf = wheelStepper();

  // Capturing and not passive: the editor scrolls on the same event, and a zoom that also
  // scrolls moves the line being looked at out from under the pointer.
  window.addEventListener(
    "wheel",
    (event) => {
      if (!event.ctrlKey || event.deltaY === 0) {
        return;
      }

      const over = event.target instanceof Element ? event.target.closest(".monaco-editor") : null;
      if (!over || !options.editorArea.contains(over)) {
        return;
      }

      event.preventDefault();
      event.stopPropagation();

      // Travel up is a negative delta, and zooms in.
      const step = stepOf(event);
      if (step !== 0) {
        stepEditorZoom(step < 0 ? 1 : -1);
      }
    },
    { capture: true, passive: false },
  );
}
