import * as monaco from "monaco-editor/editor/editor.api.js";
import { CommandsRegistry } from "monaco-editor/platform/commands/common/commands.js";
import type { EditorBridge } from "../bridge.js";
import { showContextMenu } from "../contextmenu.js";
import { isPowerQueryFace } from "../documents.js";
import { openHelpDialog } from "../helpdialog.js";
import {
  canRunCustomHotkeyInImmediate,
  effectiveHotkeyFor,
  findCustomHotkeyCommand,
  findDisplacedDefaultHotkey,
  hotkeyFromKeyboardEvent,
  isAltGraphEvent,
  isHotkeysRecording,
  shortcutKeyFromEvent,
} from "../hotkeys.js";
import { isImeComposing, uiT } from "../i18n.js";
import { foldPeekIntoTheMenu } from "../mainEditorActions.js";
import { hasOpenModal } from "../modal.js";
import { isQuickOpenOpen } from "../quickopen.js";
import { currentSettings } from "../settings.js";
import type { Shell } from "../shell.js";
import { COMMANDS } from "../toolbar.js";
import type { Workspace } from "../workspace.js";

/*
 * NO SURFACE FALLS THROUGH TO THE BROWSER'S OWN CONTEXT MENU.
 *
 * This page is an EDITOR, and the menu the host would otherwise show offers Back, Refresh,
 * Save as, Print, Send tab to your devices and Inspect. Refresh and Back throw the developer
 * out of what they were doing; the rest are meaningless here. It surfaced on the empty end of a
 * tab strip (the owner, 2026-08-18) and the same hole was open on every surface that had not
 * thought to write a handler - a panel's background, a status bar, the gap between two docks.
 *
 * ONE BACKSTOP RATHER THAN A HANDLER PER SURFACE. Every place with something to offer already
 * calls preventDefault and shows its own menu, and this runs after them on the way up; it does
 * not replace them, it catches everything they do not claim. A surface that grows a menu later
 * needs nothing from here.
 *
 * A TEXT FIELD IS NOT AN EXCEPTION, though it was for one build. The thought was that the
 * browser's menu at least carries Cut, Copy and Paste - and then the owner right-clicked a
 * Properties value and got Emoji, IMPORT PASSWORDS, Writing direction, Send tab to your devices
 * and Inspect above them. A password importer in a VBA editor is not a convenience. So the
 * field gets the four items it actually needs, ours, and nothing else.
 *
 * Paste is the only one that cannot be done with `execCommand`, which browsers block for
 * reading: it goes through `navigator.clipboard.readText`, measured working in this host before
 * being offered, and says so rather than failing silently if it is ever refused. The text is
 * put in through `setRangeText` and an `input` event, because the row's own listener is what
 * commits a property edit - inserting the characters without it would show a value the model
 * never heard about.
 *
 * Monaco is a real exception and needs nothing: it brings its own menu and claims the event
 * before this ever runs.
 */
const NON_TEXT_INPUT_TYPES = new Set([
  "checkbox",
  "radio",
  "button",
  "submit",
  "reset",
  "range",
  "color",
  "file",
  "hidden",
  "image",
]);

const supportsSelectionRange = (field: HTMLInputElement | HTMLTextAreaElement): boolean =>
  field instanceof HTMLTextAreaElement || (field.type !== "number" && field.type !== "email");

export function installContextMenuBackstop(notify: (message: string) => void): void {
  document.addEventListener("contextmenu", (event) => {
    if (event.defaultPrevented) {
      return;
    }

    const field = (event.target as HTMLElement | null)?.closest<
      HTMLInputElement | HTMLTextAreaElement
    >("input, textarea");
    // Read-only text fields (such as the agent prompt preview) keep the native Copy/Select All menu.
    if (field && !field.disabled && field.readOnly) {
      return;
    }

    event.preventDefault();
    if (!field || field.disabled) {
      return;
    }
    if (field instanceof HTMLInputElement && NON_TEXT_INPUT_TYPES.has(field.type.toLowerCase())) {
      return;
    }

    const canSelectRange = supportsSelectionRange(field);
    const has = canSelectRange
      ? field.selectionStart !== field.selectionEnd
      : (window.getSelection()?.toString().length ?? 0) > 0 || field.value.length > 0;
    const run = (command: string): void => {
      field.focus();
      document.execCommand(command);
    };

    showContextMenu(event.clientX, event.clientY, [
      {
        label: uiT("ui.vbide.edit.undo"),
        run: () => {
          run("undo");
        },
      },
      {},
      {
        label: uiT("ui.vbide.edit.cut"),
        enabled: has,
        run: () => {
          run("cut");
        },
      },
      {
        label: uiT("ui.vbide.edit.copy"),
        enabled: has,
        run: () => {
          run("copy");
        },
      },
      {
        label: uiT("ui.vbide.edit.paste"),
        run: () => {
          field.focus();
          navigator.clipboard.readText().then(
            (text) => {
              if (canSelectRange) {
                const from = field.selectionStart ?? field.value.length;
                const to = field.selectionEnd ?? from;
                field.setRangeText(text, from, to, "end");
              } else if (!document.execCommand("insertText", false, text)) {
                field.value = text;
              }
              field.dispatchEvent(new Event("input", { bubbles: true }));
            },
            () => {
              notify(uiT("ui.vbide.edit.pasteMenuBlocked"));
            },
          );
        },
      },
      {},
      {
        label: uiT("ui.vbide.edit.selectAll"),
        run: () => {
          run("selectAll");
        },
      },
    ]);
  });
}

export interface GlobalHotkeysDeps {
  bridge: EditorBridge;
  workspace: Workspace;
  getShell: () => Shell | undefined;
  openSettings: () => void;
  openCodeStyle: () => void;
  openHotkeys: () => void;
  toggleQuickReference: () => void;
  openThemes: () => void;
  openReferenceMap: () => void;
  openLanguagePicker: () => void;
  openAnalysisRules: () => void;
  openQuickOpen: () => void;
}

export function installGlobalHotkeys(deps: GlobalHotkeysDeps): void {
  const {
    bridge,
    workspace,
    getShell,
    openSettings,
    openCodeStyle,
    openHotkeys,
    toggleQuickReference,
    openThemes,
    openReferenceMap,
    openLanguagePicker,
    openAnalysisRules,
    openQuickOpen,
  } = deps;

  const runCustomHotkeyCommand = (commandId: string): boolean => {
    const shell = getShell();
    const toolbarCmd = COMMANDS.find((cmd) => cmd.id === commandId);
    if (toolbarCmd) {
      if (toolbarCmd.id === "openSettings") {
        openSettings();
        return true;
      }
      if (toolbarCmd.id === "openHotkeys") {
        openHotkeys();
        return true;
      }
      if (toolbarCmd.id === "openThemes") {
        openThemes();
        return true;
      }
      if (toolbarCmd.id === "openReferenceMap") {
        openReferenceMap();
        return true;
      }
      if (toolbarCmd.id === "openHelp") {
        openHelpDialog(() => workspace.activeEditor().focus(), { openHotkeys });
        return true;
      }
      if (toolbarCmd.id === "openLanguagePicker") {
        openLanguagePicker();
        return true;
      }
      if (toolbarCmd.id === "openAnalysisRules") {
        openAnalysisRules();
        return true;
      }
      if (toolbarCmd.id === "openCodeStyle") {
        openCodeStyle();
        return true;
      }
      if (toolbarCmd.id === "openSnippets") {
        shell?.pressToolbarCommand("openSnippets");
        return true;
      }
      if (
        toolbarCmd.id === "openSync" ||
        toolbarCmd.id === "openPowerQuery" ||
        toolbarCmd.id === "openAgent"
      ) {
        shell?.pressToolbarCommand(toolbarCmd.id);
        return true;
      }
      bridge.runCommand(toolbarCmd);
      return true;
    }

    switch (commandId) {
      case "openCheatSheet":
        toggleQuickReference();
        return true;
      case "xlide.quickOpen":
        if (shell) openQuickOpen();
        return true;
      case "xlide.reopenClosedTab": {
        const last = workspace.popClosedTab();
        if (last) workspace.handlers.activate(last);
        return true;
      }
      case "xlide.splitEditor":
        workspace.splitActive("right");
        return true;
      case "xlide.pane.explorer":
        shell?.showExplorer();
        return true;
      case "xlide.pane.immediate":
        shell?.toggleImmediateFocus();
        return true;
      case "xlide.pane.breakpoints":
        shell?.showPane("breakpoints");
        return true;
      case "xlide.pane.callstack":
        shell?.showPane("callstack");
        return true;
      case "xlide.pane.callhierarchy":
        shell?.showPane("callhierarchy");
        return true;
      case "xlide.pane.profiler":
        shell?.showPane("profiler");
        return true;
      case "xlide.showCallHierarchy":
        bridge.productivity?.showCallHierarchy();
        return true;
      case "xlide.moduleDependencyGraph":
        bridge.productivity?.openDependencyGraph();
        return true;
      case "xlide.profileProcedure":
        void bridge.productivity?.profileActiveProcedure();
        return true;
      case "xlide.newModuleFromTemplate":
        bridge.productivity?.openModuleTemplates();
        return true;
      case "xlide.projectReplace":
        bridge.productivity?.openProjectReplace();
        return true;
      case "xlide.workbookHealth":
        if (bridge.productivity) {
          bridge.productivity.openWorkbookHealth();
        } else {
          shell?.openWorkbookHealth((module, line, project) =>
            bridge.navigate(module, line, 1, false, project ?? undefined),
          );
        }
        return true;
      case "xlide.pane.properties":
        shell?.revealProperties();
        return true;
      case "xlide.outline":
        shell?.showOutline(true);
        return true;
      case "actions.find":
      case "xlide.search.open": {
        const activeDoc = workspace.activeDocument();
        const targetId =
          !activeDoc || !activeDoc.face || isPowerQueryFace(activeDoc)
            ? "xlide.search.open"
            : commandId;
        workspace.activeEditor().getAction(targetId)?.run();
        return true;
      }
      case "editor.action.startFindReplaceAction":
      case "xlide.search.replace": {
        const activeDoc = workspace.activeDocument();
        const targetId =
          !activeDoc || !activeDoc.face || isPowerQueryFace(activeDoc)
            ? "xlide.search.replace"
            : commandId;
        workspace.activeEditor().getAction(targetId)?.run();
        return true;
      }
      case "xlide.search.project":
        workspace.activeEditor().getAction("xlide.search.project")?.run();
        return true;
      case "xlide.findReferences":
        workspace.activeEditor().getAction("xlide.findAllReferences")?.run();
        return true;
      case "cursorUndo":
        workspace.activeEditor().trigger("xlide", "cursorUndo", null);
        return true;
      default: {
        const editor = workspace.activeEditor();
        const action = editor.getAction(commandId);
        if (action) {
          void action.run();
          return true;
        }
        // Monaco registers newer EditorAction2 commands (such as editor.action.revealDefinition
        // and editor.action.quickFix) directly in CommandsRegistry rather than editor._actions, so
        // getAction() returns null even though editor.trigger() executes them via ICommandService (#588).
        if (CommandsRegistry.getCommand(commandId)) {
          const activeDoc = workspace.activeDocument();
          const showingCodeEditor =
            activeDoc !== null && (!activeDoc.face || isPowerQueryFace(activeDoc));
          if (showingCodeEditor && editor.getModel()) {
            if (!editor.hasTextFocus()) {
              editor.focus();
            }
            editor.trigger("xlide", commandId, null);
          }
          return true;
        }
        return false;
      }
    }
  };

  // Ctrl+W closes the active group's active tab from anywhere in the surface. The host's key
  // hook claims it first when it is listening; this is the page's own answer for every moment
  // it is not, so the shortcut never depends on which corner of the surface has focus.
  document.addEventListener(
    "keydown",
    (event) => {
      if (isImeComposing(event)) {
        return;
      }
      // Quick Reference cheat sheet toggle (#508): works when no modal is open OR when the
      // Keyboard Shortcuts modal itself is open (unless actively recording a new keystroke).
      const cheatSheetKey = effectiveHotkeyFor(
        "openCheatSheet",
        currentSettings().editorKeybindings,
      );
      if (
        cheatSheetKey.length > 0 &&
        !isHotkeysRecording() &&
        hotkeyFromKeyboardEvent(event) === cheatSheetKey &&
        (!hasOpenModal() || document.getElementById("hotkeys-backdrop") !== null)
      ) {
        event.preventDefault();
        event.stopPropagation();
        toggleQuickReference();
        return;
      }

      // Custom keybindings (#477): checked before built-in shortcuts when no modal is open and
      // focus is not inside a standalone input/select/textarea or Monaco's inline Find/Rename/Peek
      // embedded widgets (#538).
      if (!hasOpenModal()) {
        const target = event.target as HTMLElement | null;
        const inMonacoOverlayInput =
          target instanceof HTMLElement &&
          (target.closest(".find-widget") !== null ||
            target.closest(".rename-box") !== null ||
            target.closest(".zone-widget") !== null ||
            target.closest(".peekview-widget") !== null);
        const isEditableTarget =
          target instanceof HTMLElement &&
          (target.tagName === "INPUT" ||
            target.tagName === "TEXTAREA" ||
            target.tagName === "SELECT" ||
            target.isContentEditable ||
            target.classList.contains("native-edit-context") ||
            Boolean((target as HTMLElement & { editContext?: unknown }).editContext));
        const inStandaloneInput =
          target instanceof HTMLElement &&
          (inMonacoOverlayInput || !target.closest(".monaco-editor")) &&
          isEditableTarget;
        const inImmediatePanel =
          target instanceof HTMLElement && target.closest("#immediate") !== null;
        const keybindings = currentSettings().editorKeybindings;
        const customId = findCustomHotkeyCommand(event, keybindings);
        if (customId !== null) {
          const allowInImmediate = inImmediatePanel && canRunCustomHotkeyInImmediate(customId);
          if ((!inStandaloneInput || allowInImmediate) && runCustomHotkeyCommand(customId)) {
            event.preventDefault();
            event.stopPropagation();
            return;
          }
        }

        // Suppress default keys that the user explicitly remapped away or cleared so Monaco,
        // shell shortcuts, or Chromium built-ins (Find Next / Reload) do not keep firing on them.
        const displacedId = findDisplacedDefaultHotkey(event, keybindings);
        if (
          displacedId !== null &&
          (!inStandaloneInput || (inImmediatePanel && canRunCustomHotkeyInImmediate(displacedId)))
        ) {
          event.preventDefault();
          event.stopPropagation();
          return;
        }
      }

      const pressedKey = shortcutKeyFromEvent(event);

      // Ctrl+P opens/toggles Quick Open and always blocks the browser's Print dialog, even when a
      // modal is open. Stop propagation so Monaco's bubble-phase keybinding service never double-fires.
      if (
        event.ctrlKey &&
        !event.altKey &&
        !event.shiftKey &&
        !isAltGraphEvent(event) &&
        pressedKey === "P"
      ) {
        event.preventDefault();
        event.stopPropagation();
        if (
          getShell() &&
          (!hasOpenModal() || isQuickOpenOpen()) &&
          effectiveHotkeyFor("xlide.quickOpen", currentSettings().editorKeybindings) === "Ctrl+P"
        ) {
          openQuickOpen();
        }
        return;
      }

      if (hasOpenModal() || !event.ctrlKey || event.altKey || isAltGraphEvent(event)) {
        return;
      }

      // Ctrl+Shift+T reopens the most recently closed tab (skipping deleted PQ queries and modules).
      if (event.shiftKey && pressedKey === "T") {
        const last = workspace.popClosedTab();
        if (last) {
          event.preventDefault();
          workspace.handlers.activate(last);
        }
        return;
      }

      if (event.shiftKey) {
        return;
      }

      // Ctrl+\ splits, the studio's own key for it.
      if (pressedKey === "\\") {
        event.preventDefault();
        workspace.splitActive("right");
        return;
      }

      if (pressedKey !== "W" && pressedKey !== "F4") {
        return;
      }

      event.preventDefault();
      workspace.closeActive();
    },
    { capture: true },
  );
}

export function installMonacoKeybindingRules(): void {
  // Once, not per editor: the menu registry is the editor's, and every editor draws from it.
  foldPeekIntoTheMenu();

  // Shift+F2 is what a VBA developer's hands already do, so it names the editor's OWN Go to
  // Definition rather than an xlide action that forwards to it. A forwarding action would appear
  // in the command palette as a second Go to Definition - two entries, two keys, one thing - which
  // is the shape this menu has been getting rid of all morning. A rule adds the key and nothing
  // else, and the palette keeps one entry.
  monaco.editor.addKeybindingRule({
    keybinding: monaco.KeyMod.Shift | monaco.KeyCode.F2,
    command: "editor.action.revealDefinition",
  });

  // KEYS THE HOST TAKES BEFORE THE PAGE SEES THEM, unbound here so the menus stop promising them.
  // F2 is the Object Browser and F8 / Shift+F8 are Step Into and Step Over, claimed in the
  // browser's accelerator hook as the native editor's; the editor's own defaults put Rename on F2,
  // Change All Occurrences on Ctrl+F2 (which the hook reads as F2 too) and the next and previous
  // problem on F8 and Shift+F8, and the context menu and palette drew those keys beside commands
  // that could never receive them (#90). Rename moves to Ctrl+Shift+R, the key a generation of
  // VBA developers learned for it, taken off Refactor, whose menu stays one Ctrl+. away.
  monaco.editor.addKeybindingRules([
    { keybinding: monaco.KeyCode.F2, command: "-editor.action.rename" },
    {
      keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.KeyR,
      command: "-editor.action.refactor",
    },
    {
      keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.KeyR,
      command: "editor.action.rename",
    },
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyCode.F2, command: "-editor.action.changeAll" },
    { keybinding: monaco.KeyCode.F8, command: "-editor.action.marker.nextInFiles" },
    {
      keybinding: monaco.KeyMod.Shift | monaco.KeyCode.F8,
      command: "-editor.action.marker.prevInFiles",
    },
    { keybinding: monaco.KeyMod.Alt | monaco.KeyCode.F8, command: "editor.action.marker.next" },
    {
      keybinding: monaco.KeyMod.Shift | monaco.KeyMod.Alt | monaco.KeyCode.F8,
      command: "editor.action.marker.prev",
    },

    // THE NATIVE EDITOR'S OTHER KEYS, where the editor's own defaults did something else (the
    // owner, 2026-10-09: "change those to match native"). Ctrl+G, Ctrl+R, F4 and Ctrl+L are
    // answered in registerHostActions; Ctrl+Y, F7 and Shift+F7 by actions of their own below.
    // Here the defaults come off those keys, and the native IntelliSense keys go to the editor's
    // own popups: Ctrl+I quick info, Ctrl+J and Ctrl+Shift+J the member and constant lists, which
    // are one completion list here, and Ctrl+Shift+I parameter info. Redo keeps Ctrl+Shift+Z.
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyG, command: "-editor.action.gotoLine" },
    {
      keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.KeyG,
      command: "editor.action.gotoLine",
    },
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyY, command: "-redo" },
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyL, command: "-expandLineSelection" },
    { keybinding: monaco.KeyCode.F7, command: "-editor.action.wordHighlight.next" },
    {
      keybinding: monaco.KeyMod.Shift | monaco.KeyCode.F7,
      command: "-editor.action.wordHighlight.prev",
    },
    {
      keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyI,
      command: "-editor.action.triggerSuggest",
    },
    { keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyI, command: "editor.action.showHover" },
    {
      keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyCode.KeyJ,
      command: "editor.action.triggerSuggest",
    },
    {
      keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.KeyJ,
      command: "editor.action.triggerSuggest",
    },
    {
      keybinding: monaco.KeyMod.CtrlCmd | monaco.KeyMod.Shift | monaco.KeyCode.KeyI,
      command: "editor.action.triggerParameterHints",
    },
  ]);
}
