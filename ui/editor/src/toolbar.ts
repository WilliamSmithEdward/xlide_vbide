/*
 * The command bar above the editor.
 *
 * Two kinds of command live here and they are dispatched differently. Running, stepping and
 * breaking belong to the host: it owns the interpreter, and it is driven through its own menus so
 * that everything depending on it keeps working. Finding, commenting, indenting and formatting
 * belong to the editor and are run in the page, because that is where the text is.
 *
 * The distinction is in the data rather than in the caller, so adding a command is one entry.
 */

import { dismissPopups, registerPopupDisposer, showContextMenu } from "./contextmenu.js";
import { installEdgeScroll, type EdgeScroll } from "./edgescroll.js";
import { effectiveHotkeyFor } from "./hotkeys.js";
import "./i18nCatalog.js";
import { isImeComposing, uiT } from "./i18n.js";
import { hasOpenModal, registerModalBeforeOpen } from "./modal.js";
import { positionAnchoredPopup } from "./popupPosition.js";
import { currentSettings } from "./settings.js";
import { sf } from "./sf.js";

export type CommandTarget = "host" | "editor";

export interface ToolbarCommand {
  /** Stable name, sent to the host or used as the editor action id. */
  id: string;
  /** Where the command runs. */
  target: CommandTarget;
  /** Codicon name, from the icon font Monaco already ships. */
  icon: string;
  /** Spoken and hovered label. Includes the key, because that is how it is learned. */
  label: string;
  /** Optional localization catalog key overriding `label` for the active UI language. */
  labelKey?: string;
  /** Draws a divider before this one. */
  separatorBefore?: boolean;
  /** Only means something in break mode; drawn disabled until the host says stopped. */
  needsBreak?: boolean;
  /**
   * Which file the command is about, when it is about one. The VBE's own References and
   * Project Properties dialogs act on the ACTIVE project, so a command raised from a
   * project's row in the tree has to say which project was clicked or it opens the
   * dialog for whatever tab happens to be in front (the owner, 2026-08-20). Toolbar
   * commands never set this; they mean "whatever is in front" by definition.
   */
  project?: string;
  /**
   * The group the command is drawn in, a key of GROUPS. Consecutive commands of one group share a
   * single button on the strip whose rows open beneath it; see buildGroup. When every command of
   * a group needs break mode the group's own face is the button greyed outside a break; a group
   * does not mix commands that need one with commands that do not.
   */
  group?: string;
  /**
   * Keeps the command registered for keyboard shortcuts and optional custom toolbar pinning
   * without showing it on the default toolbar strip or flyout menus.
   */
  catalogOnly?: boolean;
}

/** The face of each command group: the icon on the strip, and the name it is announced by. */
export const GROUPS: Record<string, { icon: string; label: string; labelKey?: string }> = {
  stopped: {
    icon: "debug-alt",
    label: "While stopped: next statement, call stack",
    labelKey: "ui.vbide.toolbar.group.stopped",
  },
  find: {
    icon: "search",
    label: "Find, replace and go to",
    labelKey: "ui.vbide.toolbar.group.find",
  },
  lines: {
    icon: "comment",
    label: "Comment, indent and format",
    labelKey: "ui.vbide.toolbar.group.lines",
  },
  bookmarks: { icon: "bookmark", label: "Bookmarks", labelKey: "ui.vbide.toolbar.group.bookmarks" },
  folding: { icon: "fold", label: "Fold and unfold", labelKey: "ui.vbide.toolbar.group.folding" },
  more: {
    icon: "settings-gear",
    label: "Settings, rules and help",
    labelKey: "ui.vbide.toolbar.group.more",
  },
};

/*
 * WHAT STAYS ON THE STRIP AND WHAT GOES UNDER A FACE (the owner, 2026-12-04: the strip had 40
 * buttons and slid at any ordinary width).
 *
 * On the strip: what is pressed once, on its own, and often in the middle of something else, and
 * what says a state by being greyed or not - save, undo and redo, compile and the run cluster, the
 * three steps, the breakpoint pair, the Object Browser, sync, the agent, Panes.
 *
 * Under a face: what is reached for in a burst (comment, indent, the bookmarks), what has a key
 * everybody uses instead (find, replace, go to line), what only exists while stopped, and what
 * is visited once a week (settings, the rules, help, updates). A row carries its key, so a
 * group teaches the shortcut the button never did.
 */

/**
 * Editor action identifiers are Monaco's own. They are strings rather than an enumeration in
 * Monaco itself, and an unknown one is ignored rather than reported, so each is spelled once here.
 */
export const COMMANDS: ToolbarCommand[] = [
  {
    id: "save",
    target: "host",
    icon: "save",
    label: "Save (Ctrl+S)",
    labelKey: "ui.vbide.toolbar.cmd.save",
  },
  {
    id: "undo",
    target: "editor",
    icon: "discard",
    label: "Undo (Ctrl+Z)",
    labelKey: "ui.vbide.toolbar.cmd.undo",
  },
  {
    id: "redo",
    target: "editor",
    icon: "redo",
    label: "Redo (Ctrl+Shift+Z)",
    labelKey: "ui.vbide.toolbar.cmd.redo",
  },

  // Compile leads the run cluster the way it leads the editor's own Debug menu - the menu
  // that is gone as of 2026-08-05, its commands rehomed here.
  {
    id: "compile",
    target: "host",
    icon: "check-all",
    label: "Compile project (Ctrl+Shift+C)",
    labelKey: "ui.vbide.toolbar.cmd.compile",
    separatorBefore: true,
  },
  {
    id: "run",
    target: "host",
    icon: "play",
    label: "Run (F5)",
    labelKey: "ui.vbide.toolbar.cmd.run",
  },
  {
    id: "break",
    target: "host",
    icon: "debug-pause",
    label: "Break (Ctrl+F5)",
    labelKey: "ui.vbide.toolbar.cmd.break",
  },
  {
    id: "reset",
    target: "host",
    icon: "debug-stop",
    label: "Reset (Shift+F5)",
    labelKey: "ui.vbide.toolbar.cmd.reset",
  },
  // The Run menu's last item without a home, rehomed here the day that menu went (2026-08-09).
  // A toggle: pressing it again is where you started, which is why the label says so rather than
  // naming a direction the button cannot know it is going in.
  {
    id: "designMode",
    target: "host",
    icon: "edit",
    label: "Toggle design mode",
    labelKey: "ui.vbide.toolbar.cmd.designMode",
  },

  {
    id: "stepInto",
    target: "host",
    icon: "debug-step-into",
    label: "Step into (F8)",
    labelKey: "ui.vbide.toolbar.cmd.stepInto",
    separatorBefore: true,
  },
  {
    id: "stepOver",
    target: "host",
    icon: "debug-step-over",
    label: "Step over (Shift+F8)",
    labelKey: "ui.vbide.toolbar.cmd.stepOver",
  },
  {
    id: "stepOut",
    target: "host",
    icon: "debug-step-out",
    label: "Step out (Ctrl+Shift+F8)",
    labelKey: "ui.vbide.toolbar.cmd.stepOut",
  },
  // The rest of the Debug menu's stepping half, greyed outside a break like the Call Stack
  // button: each is disabled in the editor when nothing is stopped, and a click into
  // silence reads as a defect.
  // The four that exist only while stopped, under one face that is greyed anywhere else: the
  // native commands are disabled outside a break and a click into silence reads as a defect
  // ("won't appear again", 2026-08-05). Call Stack is the View menu's, rehomed when the menu
  // went: a break-mode dialog belongs beside the stepping it narrates.
  {
    id: "runToCursor",
    target: "host",
    icon: "debug-continue",
    label: "Run to cursor (Ctrl+F8)",
    labelKey: "ui.vbide.toolbar.cmd.runToCursor",
  },
  {
    id: "setNextStatement",
    target: "host",
    icon: "arrow-circle-right",
    label: "Set next statement (Ctrl+F9)",
    labelKey: "ui.vbide.toolbar.cmd.setNextStatement",
    needsBreak: true,
    group: "stopped",
  },
  {
    id: "showNextStatement",
    target: "host",
    icon: "target",
    label: "Show next statement",
    labelKey: "ui.vbide.toolbar.cmd.showNextStatement",
    needsBreak: true,
    group: "stopped",
  },
  {
    id: "callStack",
    target: "host",
    icon: "list-tree",
    label: "Call stack (Ctrl+L)",
    labelKey: "ui.vbide.toolbar.cmd.callStack",
    needsBreak: true,
    group: "stopped",
  },
  {
    id: "toggleBreakpoint",
    target: "host",
    icon: "debug-breakpoint",
    label: "Toggle breakpoint (F9)",
    labelKey: "ui.vbide.toolbar.cmd.toggleBreakpoint",
  },
  {
    id: "clearAllBreakpoints",
    target: "host",
    icon: "clear-all",
    label: "Clear all breakpoints (Ctrl+Shift+F9)",
    labelKey: "ui.vbide.toolbar.cmd.clearAllBreakpoints",
  },

  // The editing cluster is four faces. Each of these has a key that is used instead of its
  // button, or is pressed several at a time.
  {
    id: "xlide.search.open",
    target: "editor",
    icon: "search",
    label: "Find (Ctrl+F)",
    labelKey: "ui.vbide.toolbar.cmd.find",
    group: "find",
    separatorBefore: true,
  },
  {
    id: "xlide.search.replace",
    target: "editor",
    icon: "replace",
    label: "Replace (Ctrl+H)",
    labelKey: "ui.vbide.toolbar.cmd.replace",
    group: "find",
  },
  {
    id: "xlide.projectReplace",
    target: "editor",
    icon: "replace-all",
    label: "Replace across project (Ctrl+Shift+H)",
    labelKey: "ui.vbide.projreplace.title",
    group: "find",
  },
  {
    id: "editor.action.gotoLine",
    target: "editor",
    icon: "go-to-file",
    label: "Go to line (Ctrl+Shift+G)",
    labelKey: "ui.vbide.toolbar.cmd.gotoLine",
    group: "find",
  },
  {
    id: "editor.action.quickCommand",
    target: "editor",
    icon: "list-flat",
    label: "Command palette (F1)",
    labelKey: "ui.vbide.toolbar.cmd.quickCommand",
    group: "find",
  },

  // The comment suite, the way the native editor's Edit toolbar offered it: comment and
  // uncomment as their own rows for block work, the toggle for the quick single line.
  {
    id: "editor.action.addCommentLine",
    target: "editor",
    icon: "comment",
    label: "Comment lines",
    labelKey: "ui.vbide.toolbar.cmd.commentLines",
    group: "lines",
  },
  {
    id: "editor.action.removeCommentLine",
    target: "editor",
    icon: "comment-draft",
    label: "Uncomment lines",
    labelKey: "ui.vbide.toolbar.cmd.uncommentLines",
    group: "lines",
  },
  {
    id: "editor.action.commentLine",
    target: "editor",
    icon: "comment-discussion",
    label: "Toggle comment (Ctrl+/)",
    labelKey: "ui.vbide.toolbar.cmd.toggleComment",
    group: "lines",
  },
  {
    id: "editor.action.indentLines",
    target: "editor",
    icon: "arrow-right",
    label: "Indent (Tab)",
    labelKey: "ui.vbide.toolbar.cmd.indent",
    group: "lines",
  },
  {
    id: "editor.action.outdentLines",
    target: "editor",
    icon: "arrow-left",
    label: "Outdent (Shift+Tab)",
    labelKey: "ui.vbide.toolbar.cmd.outdent",
    group: "lines",
  },
  {
    id: "editor.action.formatDocument",
    target: "editor",
    icon: "symbol-namespace",
    label: "Format module",
    labelKey: "ui.vbide.toolbar.cmd.formatModule",
    group: "lines",
  },
  {
    id: "xlide.alignAs",
    target: "editor",
    icon: "list-flat",
    label: "Align 'As' keywords",
    labelKey: "ui.vbide.toolbar.cmd.alignAs",
    group: "lines",
  },

  // The native Edit toolbar's bookmark four, which the surface hides with the rest of that bar
  // (#111). One button rather than four: the strip is wide already, and these are reached for
  // in bursts rather than one at a time between other commands.
  {
    id: "xlide.bookmark.toggle",
    target: "editor",
    icon: "bookmark",
    label: "Toggle bookmark (Ctrl+Alt+K)",
    labelKey: "ui.vbide.toolbar.cmd.toggleBookmark",
    group: "bookmarks",
  },
  {
    id: "xlide.bookmark.next",
    target: "editor",
    icon: "arrow-down",
    label: "Next bookmark (Ctrl+Alt+N)",
    labelKey: "ui.vbide.toolbar.cmd.nextBookmark",
    group: "bookmarks",
  },
  {
    id: "xlide.bookmark.previous",
    target: "editor",
    icon: "arrow-up",
    label: "Previous bookmark (Ctrl+Alt+P)",
    labelKey: "ui.vbide.toolbar.cmd.previousBookmark",
    group: "bookmarks",
  },
  {
    id: "xlide.bookmark.clearAll",
    target: "editor",
    icon: "clear-all",
    label: "Clear all bookmarks (Ctrl+Alt+Shift+K)",
    labelKey: "ui.vbide.toolbar.cmd.clearAllBookmarks",
    group: "bookmarks",
  },

  {
    id: "editor.foldAll",
    target: "editor",
    icon: "fold",
    label: "Fold all",
    labelKey: "ui.vbide.toolbar.cmd.foldAll",
    group: "folding",
  },
  {
    id: "editor.unfoldAll",
    target: "editor",
    icon: "unfold",
    label: "Unfold all",
    labelKey: "ui.vbide.toolbar.cmd.unfoldAll",
    group: "folding",
  },
  {
    id: "editor.foldAllMarkerRegions",
    target: "editor",
    icon: "fold-down",
    label: "Fold all regions",
    labelKey: "ui.vbide.toolbar.cmd.foldAllRegions",
    group: "folding",
  },
  {
    id: "editor.unfoldAllMarkerRegions",
    target: "editor",
    icon: "fold-up",
    label: "Unfold all regions",
    labelKey: "ui.vbide.toolbar.cmd.unfoldAllRegions",
    group: "folding",
  },

  {
    id: "objectBrowser",
    target: "host",
    icon: "library",
    label: "Object browser (F2)",
    labelKey: "ui.vbide.toolbar.cmd.objectBrowser",
    separatorBefore: true,
  },

  {
    id: "openSync",
    target: "editor",
    icon: "repo-sync",
    label: "Import and export modules",
    labelKey: "ui.vbide.toolbar.cmd.openSync",
    separatorBefore: true,
  },
  {
    id: "openPowerQuery",
    target: "editor",
    icon: "database",
    label: "Power Query Explorer & Editor",
    labelKey: "ui.vbide.toolbar.cmd.openPowerQuery",
  },
  {
    id: "openAgent",
    target: "editor",
    icon: "robot",
    label: "Work with an AI agent",
    labelKey: "ui.vbide.toolbar.cmd.openAgent",
  },
  {
    id: "openPanes",
    target: "editor",
    icon: "layout",
    label: "Panes",
    labelKey: "ui.vbide.toolbar.cmd.openPanes",
    separatorBefore: true,
  },
  {
    id: "openHotkeys",
    target: "editor",
    icon: "keyboard",
    label: "Keyboard shortcuts",
    labelKey: "ui.vbide.toolbar.cmd.openHotkeys",
  },
  {
    id: "openThemes",
    target: "editor",
    icon: "symbol-color",
    label: "Color themes",
    labelKey: "ui.vbide.toolbar.cmd.openThemes",
  },
  // Settings first: it is what the gear is pressed for, and the rest are visited rarely.
  {
    id: "openSettings",
    target: "editor",
    icon: "settings-gear",
    label: "Settings",
    labelKey: "ui.vbide.toolbar.cmd.openSettings",
    group: "more",
  },
  {
    id: "openLanguagePicker",
    target: "editor",
    icon: "globe",
    label: "Select language...",
    labelKey: "ui.vbide.toolbar.cmd.openLanguagePicker",
    group: "more",
  },
  {
    id: "openAnalysisRules",
    target: "editor",
    icon: "checklist",
    label: "Analyzer rules",
    labelKey: "ui.vbide.toolbar.cmd.openAnalysisRules",
    group: "more",
  },
  {
    id: "openSnippets",
    target: "editor",
    icon: "symbol-snippet",
    label: "Code snippets",
    labelKey: "ui.vbide.toolbar.cmd.openSnippets",
    group: "more",
  },
  {
    id: "openReferenceMap",
    target: "editor",
    icon: "type-hierarchy",
    label: "Reference map...",
    labelKey: "ui.vbide.toolbar.cmd.openReferenceMap",
    group: "more",
  },
  {
    id: "openWorkbookHealth",
    target: "editor",
    icon: "pulse",
    label: "Workbook health",
    labelKey: "ui.vbide.health.title",
    group: "more",
  },
  {
    id: "openDepGraph",
    target: "editor",
    icon: "type-hierarchy-sub",
    label: "Module dependency graph",
    labelKey: "ui.vbide.depgraph.title",
    group: "more",
  },
  {
    id: "openModuleTemplates",
    target: "editor",
    icon: "new-file",
    label: "New module from template",
    labelKey: "ui.vbide.templates.title",
    catalogOnly: true,
  },
  {
    id: "restorePaneDefaults",
    target: "editor",
    icon: "discard",
    label: "Restore default pane layout",
    labelKey: "ui.vbide.toolbar.cmd.restorePaneDefaults",
    group: "more",
  },
  {
    id: "nativeVbeOptions",
    target: "host",
    icon: "settings",
    label: "Native VBE Options...",
    labelKey: "ui.vbide.toolbar.cmd.nativeVbeOptions",
    catalogOnly: true,
  },
  {
    id: "switchToNativeVbe",
    target: "host",
    icon: "window",
    label: "Switch to native VBE",
    labelKey: "ui.vbide.toolbar.cmd.switchToNativeVbe",
    group: "more",
  },
  {
    id: "toggleNativeImmediate",
    target: "host",
    icon: "terminal",
    label: "Toggle native Immediate window",
    labelKey: "ui.vbide.toolbar.cmd.toggleNativeImmediate",
    catalogOnly: true,
  },
  {
    id: "checkUpdates",
    target: "editor",
    icon: "cloud-download",
    label: "Check for updates",
    labelKey: "ui.vbide.toolbar.cmd.checkUpdates",
    group: "more",
  },
  {
    id: "openHelp",
    target: "editor",
    icon: "question",
    label: "About xlide",
    labelKey: "ui.vbide.toolbar.cmd.openHelp",
    group: "more",
  },
  {
    id: "openSponsor",
    target: "editor",
    icon: "heart",
    label: "Support xlide",
    labelKey: "ui.vbide.toolbar.cmd.openSponsor",
    group: "more",
  },
];

function commandLabel(command: ToolbarCommand): string {
  const base = command.labelKey ? uiT(command.labelKey) : command.label;
  const overrides = currentSettings().editorKeybindings;
  const hasOverride = Object.prototype.hasOwnProperty.call(overrides, command.id);
  const effectiveKey = effectiveHotkeyFor(command.id, overrides);
  if (hasOverride) {
    const stripped = base.replace(/\s*\([^)]*\)\s*$/, "").trim();
    return effectiveKey.length > 0 ? `${stripped} (${effectiveKey})` : stripped;
  }
  // Surface default keybindings from hotkeys.ts when the translated label omits a "(Key)" suffix.
  if (effectiveKey.length > 0 && !/\([^)]*\)\s*$/.test(base)) {
    return `${base} (${effectiveKey})`;
  }
  return base;
}

export interface ToolbarTrayOptions {
  pinnedCommands: readonly string[];
  onChangePinned: (next: string[]) => void;
  preservePicker?: boolean;
}

/**
 * Builds the toolbar.
 *
 * `available` is asked about every editor command before its button is drawn. Monaco resolves an
 * action id at run time and ignores an unknown one rather than reporting it, so a button for a
 * feature that was not bundled looks identical to one that works and does nothing when pressed.
 * Commands that cannot run are left out and named in the console, which is the difference between
 * a toolbar and a row of decorations.
 */
export function buildToolbar(
  root: HTMLElement,
  run: (command: ToolbarCommand) => void,
  available: (command: ToolbarCommand) => boolean = () => true,
  trayOptions?: ToolbarTrayOptions,
): void {
  // The menu button and the wordmark are the toolbar's fixed ends and they are NOT ours to
  // rebuild: the menu bar owns its own button and rebuilds it whenever the host's menus change,
  // and this runs again on every settings change. Taken out before the wipe and put back around
  // the strip, so the row reads menu, commands, wordmark at every width.
  const lead = root.querySelector("#menubar");
  const trail = root.querySelector("#brand");
  closeGroup();
  if (!trayOptions?.preservePicker) {
    closeTrayPicker();
  }
  root.replaceChildren();

  // The strip is one row that slides. A pane half a screen wide cannot show thirty commands, and
  // the alternatives all cost something worse: clipping takes them away with nothing to say they
  // existed, a menu hides them behind a second decision, and wrapping spends a row of a pane whose
  // height is the point. Chevrons appear only when there is something past the edge.
  const strip = document.createElement("div");
  strip.className = "toolbar-strip";
  strip.dataset.sf = sf("xl-toolbar-strip");

  if (lead) {
    root.append(lead);
  }
  root.append(strip);
  if (trail) {
    root.append(trail);
  }

  const missing: string[] = [];
  // The group the last drawn button opens, so the commands after it in that group join it.
  let group = null as { name: string; items: ToolbarCommand[] } | null;

  for (const command of COMMANDS) {
    if (command.catalogOnly) {
      continue;
    }
    if (command.target === "editor" && !available(command)) {
      missing.push(command.id);
      continue;
    }

    if (command.group !== undefined && command.group === group?.name) {
      group.items.push(command);
      continue;
    }

    if (command.separatorBefore) {
      const divider = document.createElement("span");
      divider.className = "toolbar-divider";
      divider.dataset.sf = sf("xl-toolbar-divider");
      // Decorative: the grouping is already conveyed by the labels.
      divider.setAttribute("aria-hidden", "true");
      strip.appendChild(divider);
    }

    if (command.group !== undefined) {
      group = { name: command.group, items: [command] };
      strip.appendChild(buildGroup(group.name, group.items, run, Boolean(trayOptions)));
      continue;
    }
    group = null;

    const button = document.createElement("button");
    button.type = "button";
    button.className = "toolbar-button";
    button.dataset.sf = sf("xl-toolbar-btn");
    button.dataset.command = command.id;
    const spoken = commandLabel(command);
    button.title = spoken;
    // The icon is decorative; the label is what carries the meaning.
    button.setAttribute("aria-label", spoken);

    // Disabled until the host says break mode: the shell flips these with setDebugState.
    if (command.needsBreak) {
      button.dataset.needsBreak = "1";
      button.disabled = true;
    }

    const icon = document.createElement("span");
    icon.className = `codicon codicon-${command.icon}`;
    icon.setAttribute("aria-hidden", "true");

    button.appendChild(icon);
    button.addEventListener("click", () => run(command));
    if (trayOptions) {
      attachCommandDragSource(button, command.id);
    }
    strip.appendChild(button);
  }

  // Custom toolbar tray (#463): user-pinned commands in their chosen order + '+' searchable picker.
  if (trayOptions) {
    const divider = document.createElement("span");
    divider.className = "toolbar-divider toolbar-tray-divider";
    divider.dataset.sf = sf("xl-toolbar-divider");
    divider.setAttribute("aria-hidden", "true");
    strip.appendChild(divider);

    const tray = buildCustomTray(run, available, trayOptions);
    strip.appendChild(tray);
  }

  // A face stands for its rows: where every one of them needs a break, the face is what the
  // shell greys outside one (setDebugState flips every [data-needs-break] on the strip).
  for (const face of strip.querySelectorAll<HTMLButtonElement>("button[data-group]")) {
    const items = groups.get(face)?.items ?? [];
    if (items.length > 0 && items.every((one) => one.needsBreak)) {
      face.dataset.needsBreak = "1";
      face.disabled = true;
    }
  }

  // The edges, and everything that makes the strip scroll. Shared with the tab strip so the two
  // cannot end up with different wheel or press-and-hold behaviour.
  scrollers.get(root)?.dispose();
  scrollers.set(root, installEdgeScroll(strip));

  if (missing.length > 0) {
    console.warn(`[xlide] toolbar commands not available in this build: ${missing.join(", ")}`);
  }
}

/** One scroller per toolbar, replaced whenever it is rebuilt, so rebuilds do not accumulate them. */
const scrollers = new WeakMap<HTMLElement, EdgeScroll>();

/*
 * COMMAND GROUPS. One button on the strip stands for several commands, and its rows open beneath
 * it: on hover after a short pause, so a pointer crossing the strip does not throw groups open;
 * on a click, for touch and for anyone who would rather; and on keyboard focus, with Down, Enter
 * or Space moving into the rows. Choosing a row runs it and closes the group.
 *
 * The rows are drawn in the page body rather than in the strip, because the strip clips
 * vertically (it scrolls sideways), and they are drawn when the group opens, so a rebuilt
 * toolbar never leaves a stale set behind.
 */

/** Hover pause before a group opens, and the grace a pointer gets to cross from face to rows. */
const OPEN_DELAY_MS = 150;
const CLOSE_DELAY_MS = 300;

/** Each group button's commands and runner, read when it opens. */
const groups = new WeakMap<
  HTMLButtonElement,
  {
    name: string;
    items: ToolbarCommand[];
    run: (command: ToolbarCommand) => void;
    allowDragToTray: boolean;
  }
>();

/** Active drag from any toolbar button, flyout row, or custom tray item. */
let activeToolbarDrag: { commandId: string; fromTray: boolean; sourceFlyout?: HTMLElement } | null =
  null;

function setTrayDropActive(active: boolean): void {
  const tray = document.getElementById("toolbar-custom-tray");
  if (!tray) {
    return;
  }
  tray.classList.toggle("tray-drop-active", active);
  if (!active) {
    tray.classList.remove("tray-drop-over");
    for (const el of tray.querySelectorAll(".drop-before, .drop-after")) {
      el.classList.remove("drop-before", "drop-after");
    }
  }
}

function attachCommandDragSource(
  element: HTMLElement,
  commandId: string,
  sourceFlyout?: HTMLElement,
): void {
  element.draggable = true;
  element.addEventListener("dragstart", (event) => {
    activeToolbarDrag = { commandId, fromTray: false, ...(sourceFlyout ? { sourceFlyout } : {}) };
    element.classList.add("dragging");
    if (sourceFlyout) {
      sourceFlyout.classList.add("dragging-source");
    }
    setTrayDropActive(true);
    if (event.dataTransfer) {
      event.dataTransfer.effectAllowed = "copyMove";
      event.dataTransfer.setData("text/plain", commandId);
    }
  });
  element.addEventListener("dragend", () => {
    const flyout = activeToolbarDrag?.sourceFlyout;
    activeToolbarDrag = null;
    element.classList.remove("dragging");
    setTrayDropActive(false);
    if (flyout) {
      flyout.classList.remove("dragging-source");
      closeGroup();
    }
  });
}

/** The open group, if any: one at a time. */
let openGroupState: { button: HTMLButtonElement; flyout: HTMLElement; dispose: () => void } | null =
  null;
let openTimer = 0;
let closeTimer = 0;
/** Set while Escape hands the focus back to a group's face, so that focus does not reopen it. */
let returningFocus = false;

registerModalBeforeOpen(() => {
  closeGroup();
  closeTrayPicker();
});
registerPopupDisposer("toolbar", () => {
  closeGroup();
  closeTrayPicker();
});

let openTrayPickerState: {
  button: HTMLButtonElement;
  popover: HTMLElement;
  dispose: () => void;
} | null = null;

function closeTrayPicker(): void {
  const state = openTrayPickerState;
  if (!state) {
    return;
  }
  openTrayPickerState = null;
  state.dispose();
}

function buildCustomTray(
  run: (command: ToolbarCommand) => void,
  available: (command: ToolbarCommand) => boolean,
  options: ToolbarTrayOptions,
): HTMLElement {
  const tray = document.createElement("div");
  tray.id = "toolbar-custom-tray";
  tray.className = "toolbar-custom-tray";
  tray.setAttribute("role", "group");
  tray.setAttribute("aria-label", uiT("ui.vbide.toolbar.tray.aria"));

  const byId = new Map<string, ToolbarCommand>(COMMANDS.map((cmd) => [cmd.id, cmd]));
  const pinned = options.pinnedCommands.filter((id) => {
    const cmd = byId.get(id);
    return cmd !== undefined && (cmd.target !== "editor" || available(cmd));
  });

  const moveItem = (id: string, delta: -1 | 1): void => {
    const next = [...pinned];
    const index = next.indexOf(id);
    const target = index + delta;
    if (index < 0 || target < 0 || target >= next.length) {
      return;
    }
    const [item] = next.splice(index, 1);
    next.splice(target, 0, item!);
    options.onChangePinned(next);
  };

  const removeItem = (id: string): void => {
    options.onChangePinned(pinned.filter((entry) => entry !== id));
  };

  const isValidCommandId = (id: string): boolean => {
    const cmd = byId.get(id);
    return cmd !== undefined && (cmd.target !== "editor" || available(cmd));
  };

  const dropCommandAt = (sourceId: string, targetId?: string, before?: boolean): void => {
    if (!isValidCommandId(sourceId)) {
      return;
    }
    const next = pinned.filter((entry) => entry !== sourceId);
    if (targetId && targetId !== sourceId) {
      const targetIdx = next.indexOf(targetId);
      if (targetIdx >= 0) {
        next.splice(before ? targetIdx : targetIdx + 1, 0, sourceId);
      } else {
        next.push(sourceId);
      }
    } else {
      next.push(sourceId);
    }
    options.onChangePinned(next);
  };

  for (let idx = 0; idx < pinned.length; idx++) {
    const id = pinned[idx]!;
    const command = byId.get(id)!;
    const button = document.createElement("button");
    button.type = "button";
    button.className = "toolbar-button toolbar-tray-item";
    button.dataset.sf = sf("xl-toolbar-btn");
    button.dataset.command = command.id;
    button.dataset.trayCommand = command.id;
    button.draggable = true;

    const spoken = commandLabel(command);
    button.title = spoken;
    button.setAttribute("aria-label", spoken);

    if (command.needsBreak) {
      button.dataset.needsBreak = "1";
      button.disabled = true;
    }

    const icon = document.createElement("span");
    icon.className = `codicon codicon-${command.icon}`;
    icon.setAttribute("aria-hidden", "true");
    button.appendChild(icon);

    button.addEventListener("click", () => run(command));

    button.addEventListener("contextmenu", (event) => {
      event.preventDefault();
      event.stopPropagation();
      showContextMenu(event.clientX, event.clientY, [
        {
          label: uiT("ui.vbide.toolbar.tray.moveLeft"),
          enabled: idx > 0,
          run: () => moveItem(id, -1),
        },
        {
          label: uiT("ui.vbide.toolbar.tray.moveRight"),
          enabled: idx < pinned.length - 1,
          run: () => moveItem(id, 1),
        },
        {},
        {
          label: uiT("ui.vbide.toolbar.tray.remove"),
          run: () => removeItem(id),
        },
        {
          label: uiT("ui.vbide.toolbar.tray.clearAll"),
          run: () => options.onChangePinned([]),
        },
      ]);
    });

    button.addEventListener("dragstart", (event) => {
      activeToolbarDrag = { commandId: id, fromTray: true };
      button.classList.add("dragging");
      setTrayDropActive(true);
      if (event.dataTransfer) {
        event.dataTransfer.effectAllowed = "move";
        event.dataTransfer.setData("text/plain", id);
      }
    });

    button.addEventListener("dragover", (event) => {
      const sourceId = activeToolbarDrag?.commandId ?? "";
      if (!sourceId || sourceId === id) {
        return;
      }
      event.preventDefault();
      event.stopPropagation();
      tray.classList.remove("tray-drop-over");
      if (event.dataTransfer) {
        event.dataTransfer.dropEffect = activeToolbarDrag?.fromTray ? "move" : "copy";
      }
      const rect = button.getBoundingClientRect();
      const before = event.clientX < rect.left + rect.width / 2;
      button.classList.toggle("drop-before", before);
      button.classList.toggle("drop-after", !before);
    });

    button.addEventListener("dragleave", () => {
      button.classList.remove("drop-before", "drop-after");
    });

    button.addEventListener("drop", (event) => {
      event.preventDefault();
      event.stopPropagation();
      const sourceId =
        activeToolbarDrag?.commandId ?? event.dataTransfer?.getData("text/plain") ?? "";
      const flyout = activeToolbarDrag?.sourceFlyout;
      activeToolbarDrag = null;
      setTrayDropActive(false);
      if (flyout) {
        flyout.classList.remove("dragging-source");
        closeGroup();
      }
      if (!sourceId || sourceId === id) {
        return;
      }
      const rect = button.getBoundingClientRect();
      const before = event.clientX < rect.left + rect.width / 2;
      dropCommandAt(sourceId, id, before);
    });

    button.addEventListener("dragend", () => {
      activeToolbarDrag = null;
      button.classList.remove("dragging", "drop-before", "drop-after");
      setTrayDropActive(false);
    });

    tray.appendChild(button);
  }

  tray.addEventListener("dragover", (event) => {
    const sourceId = activeToolbarDrag?.commandId ?? "";
    if (!sourceId) {
      return;
    }
    event.preventDefault();
    if (event.dataTransfer) {
      event.dataTransfer.dropEffect = activeToolbarDrag?.fromTray ? "move" : "copy";
    }
    tray.classList.add("tray-drop-over");
  });

  tray.addEventListener("dragleave", (event) => {
    const related = event.relatedTarget as Node | null;
    if (!related || !tray.contains(related)) {
      tray.classList.remove("tray-drop-over");
    }
  });

  tray.addEventListener("drop", (event) => {
    event.preventDefault();
    const sourceId =
      activeToolbarDrag?.commandId ?? event.dataTransfer?.getData("text/plain") ?? "";
    const flyout = activeToolbarDrag?.sourceFlyout;
    activeToolbarDrag = null;
    setTrayDropActive(false);
    if (flyout) {
      flyout.classList.remove("dragging-source");
      closeGroup();
    }
    if (!sourceId) {
      return;
    }
    dropCommandAt(sourceId);
  });

  const addButton = document.createElement("button");
  addButton.type = "button";
  addButton.id = "toolbar-tray-add";
  addButton.className = "toolbar-button toolbar-tray-add";
  addButton.dataset.sf = sf("xl-toolbar-btn");
  const addLabel = uiT("ui.vbide.toolbar.tray.add");
  addButton.title = addLabel;
  addButton.setAttribute("aria-label", addLabel);
  addButton.setAttribute("aria-haspopup", "dialog");
  addButton.setAttribute("aria-expanded", "false");
  addButton.innerHTML = '<span class="codicon codicon-add" aria-hidden="true"></span>';

  addButton.addEventListener("click", (event) => {
    event.stopPropagation();
    if (openTrayPickerState?.button === addButton) {
      closeTrayPicker();
      return;
    }
    openTrayPicker(addButton, available, options);
  });

  tray.appendChild(addButton);
  if (openTrayPickerState) {
    openTrayPickerState.button = addButton;
    addButton.setAttribute("aria-expanded", "true");
  }
  return tray;
}

function openTrayPicker(
  anchor: HTMLButtonElement,
  available: (command: ToolbarCommand) => boolean,
  options: ToolbarTrayOptions,
): void {
  dismissPopups();
  closeTrayPicker();

  const popover = document.createElement("div");
  popover.id = "toolbar-tray-picker";
  popover.className = "toolbar-tray-picker";
  popover.setAttribute("role", "dialog");
  popover.setAttribute("aria-label", uiT("ui.vbide.toolbar.tray.pickerTitle"));

  const search = document.createElement("input");
  search.id = "toolbar-tray-search";
  search.type = "search";
  search.className = "toolbar-tray-search";
  search.placeholder = uiT("ui.vbide.toolbar.tray.searchPlaceholder");
  search.setAttribute("aria-label", uiT("ui.vbide.toolbar.tray.searchPlaceholder"));

  const list = document.createElement("div");
  list.className = "toolbar-tray-picker-list";
  list.setAttribute("role", "listbox");

  const foot = document.createElement("div");
  foot.className = "toolbar-tray-picker-foot";
  const countLabel = document.createElement("span");
  countLabel.className = "toolbar-tray-picker-count";
  const clearBtn = document.createElement("button");
  clearBtn.type = "button";
  clearBtn.className = "toolbar-tray-clear";
  clearBtn.textContent = uiT("ui.vbide.toolbar.tray.clearAll");
  foot.append(countLabel, clearBtn);

  popover.append(search, list, foot);

  let currentPinned = [...options.pinnedCommands];
  const allAvailable = COMMANDS.filter((cmd) => cmd.target !== "editor" || available(cmd));

  const toggleCommand = (id: string): void => {
    if (currentPinned.includes(id)) {
      currentPinned = currentPinned.filter((entry) => entry !== id);
    } else {
      currentPinned = [...currentPinned, id];
    }
    options.onChangePinned(currentPinned);
    renderList();
  };

  clearBtn.addEventListener("click", () => {
    currentPinned = [];
    options.onChangePinned([]);
    renderList();
  });

  const renderList = (): void => {
    const needle = search.value.trim().toLowerCase();
    const matched = allAvailable.filter((cmd) => {
      if (needle.length === 0) {
        return true;
      }
      const label = commandLabel(cmd).toLowerCase();
      return label.includes(needle) || cmd.id.toLowerCase().includes(needle);
    });

    countLabel.textContent = uiT("ui.vbide.toolbar.tray.pinnedCount", {
      count: String(currentPinned.length),
    });
    clearBtn.disabled = currentPinned.length === 0;

    const fragment = document.createDocumentFragment();
    if (matched.length === 0) {
      const empty = document.createElement("div");
      empty.className = "toolbar-tray-picker-empty";
      empty.textContent = uiT("ui.vbide.toolbar.tray.noMatches");
      fragment.appendChild(empty);
      list.replaceChildren(fragment);
      return;
    }

    for (const cmd of matched) {
      const isPinned = currentPinned.includes(cmd.id);
      const row = document.createElement("button");
      row.type = "button";
      row.className = "menu-item toolbar-tray-picker-row" + (isPinned ? " pinned" : "");
      row.setAttribute("role", "option");
      row.setAttribute("aria-selected", String(isPinned));
      row.dataset.pickerCommand = cmd.id;

      const icon = document.createElement("span");
      icon.className = `codicon codicon-${cmd.icon}`;
      icon.setAttribute("aria-hidden", "true");

      const caption = document.createElement("span");
      caption.className = "menu-caption";
      caption.textContent = commandLabel(cmd);

      const check = document.createElement("span");
      check.className = "toolbar-tray-picker-check codicon" + (isPinned ? " codicon-check" : "");
      check.setAttribute("aria-hidden", "true");

      row.append(icon, caption, check);
      row.addEventListener("click", () => toggleCommand(cmd.id));
      fragment.appendChild(row);
    }

    list.replaceChildren(fragment);
  };

  const onPointerDown = (event: PointerEvent): void => {
    const target = event.target as Node | null;
    if (target && (popover.contains(target) || anchor.contains(target))) {
      return;
    }
    closeTrayPicker();
  };

  const onKeyDown = (event: KeyboardEvent): void => {
    if (isImeComposing(event)) {
      return;
    }
    if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      if (document.activeElement === search && search.value.length > 0) {
        search.value = "";
        renderList();
        return;
      }
      closeTrayPicker();
      anchor.focus();
      return;
    }

    if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      const rows = [...list.querySelectorAll<HTMLButtonElement>(".toolbar-tray-picker-row")];
      if (rows.length === 0) {
        return;
      }
      event.preventDefault();
      const idx = rows.indexOf(document.activeElement as HTMLButtonElement);
      if (event.key === "ArrowDown") {
        rows[idx < 0 ? 0 : (idx + 1) % rows.length]!.focus();
      } else {
        rows[idx <= 0 ? rows.length - 1 : idx - 1]!.focus();
      }
    }
  };

  search.addEventListener("input", renderList);
  search.addEventListener("keydown", (event) => {
    if (isImeComposing(event)) {
      return;
    }
    if (event.key === "Enter") {
      const first = list.querySelector<HTMLButtonElement>(".toolbar-tray-picker-row");
      if (first) {
        event.preventDefault();
        first.click();
      }
    }
  });

  renderList();
  document.body.appendChild(popover);
  anchor.setAttribute("aria-expanded", "true");

  const rect = anchor.getBoundingClientRect();
  const pos = positionAnchoredPopup(
    rect,
    { width: popover.offsetWidth, height: popover.offsetHeight },
    { width: window.innerWidth, height: window.innerHeight },
    { align: "end", rtl: document.documentElement.dir === "rtl", gap: 4, margin: 4 },
  );
  popover.style.left = `${pos.left}px`;
  popover.style.top = `${pos.top}px`;
  if (pos.maxHeight !== undefined) {
    popover.style.maxHeight = `${pos.maxHeight}px`;
  }

  document.addEventListener("pointerdown", onPointerDown, true);
  popover.addEventListener("keydown", onKeyDown);
  window.addEventListener("resize", closeTrayPicker);
  window.addEventListener("blur", closeTrayPicker);

  openTrayPickerState = {
    button: anchor,
    popover,
    dispose: () => {
      anchor.setAttribute("aria-expanded", "false");
      popover.remove();
      document.removeEventListener("pointerdown", onPointerDown, true);
      popover.removeEventListener("keydown", onKeyDown);
      window.removeEventListener("resize", closeTrayPicker);
      window.removeEventListener("blur", closeTrayPicker);
    },
  };

  search.focus();
}

function buildGroup(
  name: string,
  items: ToolbarCommand[],
  run: (command: ToolbarCommand) => void,
  allowDragToTray = false,
): HTMLButtonElement {
  const face = GROUPS[name] ?? { icon: items[0]?.icon ?? "ellipsis", label: name };
  const faceLabel = face.labelKey ? uiT(face.labelKey) : face.label;

  const button = document.createElement("button");
  button.type = "button";
  button.className = "toolbar-button toolbar-group";
  button.dataset.sf = sf("xl-toolbar-btn");
  button.dataset.group = name;
  button.title = faceLabel;
  button.setAttribute("aria-label", faceLabel);
  button.setAttribute("aria-haspopup", "menu");
  button.setAttribute("aria-expanded", "false");

  const icon = document.createElement("span");
  icon.className = `codicon codicon-${face.icon}`;
  icon.setAttribute("aria-hidden", "true");
  button.appendChild(icon);

  groups.set(button, { name, items, run, allowDragToTray });

  button.addEventListener("pointerenter", (event) => {
    if (event.pointerType === "touch") {
      return;
    }
    window.clearTimeout(closeTimer);
    window.clearTimeout(openTimer);
    openTimer = window.setTimeout(() => openGroup(button, false), OPEN_DELAY_MS);
  });
  button.addEventListener("pointerleave", () => {
    window.clearTimeout(openTimer);
    scheduleClose(button);
  });

  // A click opens and never closes: a pointer that rested long enough to open the group and then
  // clicked would otherwise shut what it just opened. Enter and Space arrive as a click with no
  // pointer behind it (detail 0), and those carry the focus into the rows.
  button.addEventListener("click", (event) => {
    window.clearTimeout(openTimer);
    openGroup(button, event.detail === 0);
  });
  button.addEventListener("keydown", (event) => {
    if (event.key === "ArrowDown") {
      event.preventDefault();
      openGroup(button, true);
    } else if (event.key === "Escape" && openGroupState?.button === button) {
      event.preventDefault();
      event.stopPropagation();
      closeGroup();
    }
  });
  button.addEventListener("focus", () => {
    if (!returningFocus && button.matches(":focus-visible")) {
      openGroup(button, false);
    }
  });
  button.addEventListener("focusout", (event) => closeIfFocusLeft(button, event.relatedTarget));

  return button;
}

/**
 * The row under the pointer or the arrow keys: marked, then focused.
 *
 * MARKED BY A CLASS, NOT BY :focus. The page sits inside the host's window, and the keyboard
 * can be in the host while the pointer is over the page: the document then has no focus, a
 * focused row does not match :focus, and the row under the pointer was painted like every
 * other. The menu bar and the context menu mark their row the same way.
 */
function chooseRow(row: HTMLButtonElement | null | undefined): void {
  if (!row) {
    return;
  }

  markRow(row);
  row.focus({ preventScroll: true });
}

function markRow(row: HTMLButtonElement): void {
  for (const one of row.parentElement?.querySelectorAll(".menu-item.highlight") ?? []) {
    if (one !== row) {
      one.classList.remove("highlight");
    }
  }

  row.classList.add("highlight");
}

function openGroup(button: HTMLButtonElement, focusFirst: boolean): void {
  const group = groups.get(button);
  if (!group || button.disabled || hasOpenModal()) {
    return;
  }

  window.clearTimeout(closeTimer);
  dismissPopups("toolbar");
  if (openGroupState?.button === button) {
    if (focusFirst) {
      chooseRow(openGroupState.flyout.querySelector<HTMLButtonElement>(".menu-item"));
    }
    return;
  }
  closeGroup();

  const priorFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null;
  const flyout = document.createElement("div");
  flyout.className = "menu-dropdown toolbar-flyout";
  flyout.dataset.sf = sf("xl-menu-dropdown");
  flyout.dataset.group = group.name;
  flyout.setAttribute("role", "menu");
  flyout.setAttribute("aria-label", button.getAttribute("aria-label") ?? group.name);

  let hasAnyShortcut = false;
  for (const command of group.items) {
    // The strip's labels carry their key in brackets, which is how a hover teaches it; in a row the
    // key is drawn apart, the way every other menu here draws it.
    const spoken = commandLabel(command);
    const [, caption = spoken, key] = /^(.*?)(?: \(([^)]*)\))?[ \t]*$/.exec(spoken) ?? [];

    const row = document.createElement("button");
    row.type = "button";
    row.className = "menu-item toolbar-flyout-item";
    row.dataset.command = command.id;
    row.setAttribute("role", "menuitem");
    row.tabIndex = -1;
    // No title: the row already shows the caption and the key, and a tooltip saying both again
    // opened over the row beneath. One that is cut gets its whole text from overflowtips.

    const icon = document.createElement("span");
    icon.className = `toolbar-flyout-icon codicon codicon-${command.icon}`;
    icon.setAttribute("aria-hidden", "true");

    const text = document.createElement("span");
    text.className = "menu-caption";
    text.textContent = caption;

    row.append(icon, text);
    if (key) {
      hasAnyShortcut = true;
      const shortcut = document.createElement("span");
      shortcut.className = "menu-shortcut";
      shortcut.textContent = key;
      row.appendChild(shortcut);
    }

    // THE POINTER MARKS A ROW AND TAKES NO FOCUS. It used to focus the row it crossed, which
    // took the keyboard out of the editor for a menu nobody had chosen from, and then kept the
    // menu open after the pointer left: an open group stays while the focus is in it, and the
    // pointer had just put it there. Only when the keyboard is already in the rows does the
    // pointer move the focus too, so Enter runs the row that is marked.
    row.addEventListener("pointerenter", () => {
      if (flyout.contains(document.activeElement)) {
        chooseRow(row);
      } else {
        markRow(row);
      }
    });
    // When drag-to-tray is active, keep mousedown default so HTML5 dragstart can fire; click
    // restores priorFocus to the editor before running the command so caret actions keep working.
    if (group.allowDragToTray) {
      attachCommandDragSource(row, command.id, flyout);
    } else {
      row.addEventListener("mousedown", (event) => event.preventDefault());
    }
    // Tab moves the focus without asking anything here; the mark follows it.
    row.addEventListener("focus", () => markRow(row));
    row.addEventListener("click", (event) => {
      // Chosen from the keyboard (detail 0), the focus goes back to the face before the rows are
      // removed from under it. Otherwise it would fall to the page, where no key does anything.
      const fromKeyboard = event.detail === 0 && flyout.contains(document.activeElement);
      closeGroup();
      if (fromKeyboard) {
        returningFocus = true;
        button.focus();
        returningFocus = false;
      } else if (
        group.allowDragToTray &&
        priorFocus &&
        priorFocus.isConnected &&
        priorFocus !== button
      ) {
        priorFocus.focus({ preventScroll: true });
      }
      group.run(command);
    });
    flyout.appendChild(row);
  }
  flyout.classList.toggle("has-shortcuts", hasAnyShortcut);

  flyout.addEventListener("pointerenter", () => window.clearTimeout(closeTimer));
  flyout.addEventListener("pointerleave", () => scheduleClose(button));
  flyout.addEventListener("focusout", (event) => closeIfFocusLeft(button, event.relatedTarget));
  flyout.addEventListener("keydown", (event) => {
    const rows = [...flyout.querySelectorAll<HTMLButtonElement>(".menu-item")];
    // From the marked row, which is the focused one whenever the keyboard is in here.
    const at = rows.findIndex((row) => row.classList.contains("highlight"));

    if (event.key === "ArrowDown" || event.key === "ArrowUp") {
      const delta = event.key === "ArrowDown" ? 1 : -1;
      const next =
        at < 0 ? (delta > 0 ? 0 : rows.length - 1) : (at + delta + rows.length) % rows.length;
      chooseRow(rows[next]);
    } else if (event.key === "Home" || event.key === "End") {
      chooseRow(rows[event.key === "Home" ? 0 : rows.length - 1]);
    } else if (event.key === "Escape") {
      closeGroup();
      // Back on the face, which a keyboard focus would otherwise open straight away again.
      returningFocus = true;
      button.focus();
      returningFocus = false;
    } else {
      return;
    }
    event.preventDefault();
    event.stopPropagation();
  });

  // Suppress the group button's native OS title tooltip while its flyout is open so the tooltip
  // never pops up on top of the dropdown rows (#466).
  const savedTitle = button.getAttribute("title");
  if (savedTitle !== null) {
    button.removeAttribute("title");
  }

  document.body.appendChild(flyout);

  // Under its button, clamped within viewport bounds and flipped above if needed (#466).
  const box = button.getBoundingClientRect();
  const pos = positionAnchoredPopup(
    box,
    { width: flyout.offsetWidth, height: flyout.offsetHeight },
    { width: window.innerWidth, height: window.innerHeight },
    { align: "start", rtl: document.documentElement.dir === "rtl", gap: 4, margin: 4 },
  );
  flyout.style.left = `${pos.left}px`;
  flyout.style.top = `${pos.top}px`;
  if (pos.maxHeight !== undefined) {
    flyout.style.maxHeight = `${pos.maxHeight}px`;
  }

  // Anything that moves the button out from under the rows closes them: the strip sliding, the
  // window resizing, the page losing the focus to the host.
  const strip = button.closest(".toolbar-strip");
  const onPointerDown = (event: PointerEvent): void => {
    const target = event.target as Node;
    if (!flyout.contains(target) && !button.contains(target)) {
      closeGroup();
    }
  };
  const onMove = (): void => closeGroup();
  document.addEventListener("pointerdown", onPointerDown, true);
  strip?.addEventListener("scroll", onMove);
  window.addEventListener("resize", onMove);
  window.addEventListener("blur", onMove);

  button.setAttribute("aria-expanded", "true");
  button.classList.add("open");
  openGroupState = {
    button,
    flyout,
    dispose: () => {
      document.removeEventListener("pointerdown", onPointerDown, true);
      strip?.removeEventListener("scroll", onMove);
      window.removeEventListener("resize", onMove);
      window.removeEventListener("blur", onMove);
      flyout.remove();
      button.setAttribute("aria-expanded", "false");
      button.classList.remove("open");
      if (savedTitle !== null) {
        button.setAttribute("title", savedTitle);
      }
    },
  };

  if (focusFirst) {
    chooseRow(flyout.querySelector<HTMLButtonElement>(".menu-item"));
  }
}

/** Closes the open group, if any. */
export function closeGroup(): void {
  window.clearTimeout(openTimer);
  window.clearTimeout(closeTimer);
  const state = openGroupState;
  openGroupState = null;
  state?.dispose();
}

/**
 * Closes the open group when its face has been greyed under it. The stopped set's rows are drawn
 * while the face is live; a run that ends with them open left them standing under a greyed
 * face, each one a press into silence.
 */
export function closeGroupIfDisabled(): void {
  if (openGroupState?.button.disabled) {
    closeGroup();
  }
}

function scheduleClose(button: HTMLButtonElement): void {
  window.clearTimeout(closeTimer);
  closeTimer = window.setTimeout(() => {
    // Kept open while the keyboard is in it or while dragging a command out of the flyout.
    const state = openGroupState;
    if (
      state?.button === button &&
      activeToolbarDrag?.sourceFlyout !== state.flyout &&
      !state.flyout.contains(document.activeElement) &&
      document.activeElement !== button
    ) {
      closeGroup();
    }
  }, CLOSE_DELAY_MS);
}

function closeIfFocusLeft(button: HTMLButtonElement, next: EventTarget | null): void {
  const state = openGroupState;
  if (state?.button !== button) {
    return;
  }
  const node = next as Node | null;
  if (!node || (!state.flyout.contains(node) && !button.contains(node))) {
    closeGroup();
  }
}

/** What the strip offers, grouped commands included, each with the group it is reached through. */
export function toolbarEntries(
  root: HTMLElement,
): { id: string; label: string; disabled: boolean; group?: string }[] {
  const entries: { id: string; label: string; disabled: boolean; group?: string }[] = [];
  for (const button of root.querySelectorAll<HTMLButtonElement>(
    "button[data-command], button[data-group]",
  )) {
    if (button.hidden) {
      continue;
    }
    const group = groups.get(button);
    if (group) {
      for (const command of group.items) {
        entries.push({
          id: command.id,
          label: commandLabel(command),
          disabled: button.disabled,
          group: group.name,
        });
      }
    } else {
      entries.push({
        id: button.dataset.command ?? "",
        label: button.title,
        disabled: button.disabled,
      });
    }
  }
  return entries;
}

/**
 * Presses a grouped command the way a person does: opens its group and clicks the row. Answers
 * null when no group on the strip holds the command.
 */
export function pressGroupedCommand(
  root: HTMLElement,
  id: string,
): { did: boolean; detail: string } | null {
  const wanted = id.trim().toLowerCase();
  for (const button of root.querySelectorAll<HTMLButtonElement>("button[data-group]")) {
    if (button.hidden) {
      continue;
    }
    const group = groups.get(button);
    if (!group?.items.some((command) => command.id.toLowerCase() === wanted)) {
      continue;
    }
    // A greyed face swallows the press, as its rows' own buttons did when they stood on the strip.
    if (button.disabled) {
      return {
        did: false,
        detail:
          `${id} is in the ${group.name} group, which is disabled` +
          (button.dataset.needsBreak === "1" ? "; it needs break mode" : ""),
      };
    }
    openGroup(button, false);
    const row = [
      ...(openGroupState?.flyout.querySelectorAll<HTMLButtonElement>(".menu-item") ?? []),
    ].find((one) => (one.dataset.command ?? "").toLowerCase() === wanted);
    if (!row) {
      closeGroup();
      return { did: false, detail: `the ${group.name} group opened without a row for ${id}` };
    }
    row.click();
    return { did: true, detail: `pressed ${id} in the ${group.name} group` };
  }
  return null;
}

/** Opens a group as a hover would and answers its rows, for looking at it. */
export function openToolbarGroup(
  root: HTMLElement,
  name: string,
): { did: boolean; detail: string; rows: string[] } {
  const button = [...root.querySelectorAll<HTMLButtonElement>("button[data-group]")].find(
    (one) => one.dataset.group === name,
  );
  if (!button) {
    return { did: false, detail: `the toolbar has no ${name} group`, rows: [] };
  }
  openGroup(button, false);
  const rows = [...(openGroupState?.flyout.querySelectorAll<HTMLElement>(".menu-item") ?? [])].map(
    (row) => row.dataset.command ?? "",
  );
  return { did: true, detail: `opened the ${name} group`, rows };
}
