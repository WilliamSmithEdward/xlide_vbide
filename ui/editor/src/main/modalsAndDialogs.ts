import { CommandsRegistry } from "monaco-editor/platform/commands/common/commands.js";
import { openAgentDialog } from "../agentdialog.js";
import { openAnalysisRulesDialog } from "../analysisrulesdialog.js";
import type { EditorBridge } from "../bridge.js";
import { openCodeStyleDialog } from "../codestyledialog.js";
import { openCodeStyleWelcomeDialog } from "../codestylewelcome.js";
import { isPowerQueryFace } from "../documents.js";
import { openHelpDialog } from "../helpdialog.js";
import { openHotkeysDialog, toggleQuickReferenceHotkeys } from "../hotkeys.js";
import { localizeHostMessage } from "../hostmessagei18n.js";
import { uiT, type XlideLanguage } from "../i18n.js";
import { openLanguageDialog } from "../languagedialog.js";
import type { WelcomeStepIndicator } from "../welcomequeue.js";
import { openQuickOpenDialog } from "../quickopen.js";
import { writeUiPreference } from "../preferences.js";
import { openReferenceMapDialog } from "../referencemapdialog.js";
import { currentSettings } from "../settings.js";
import { openPanesMenu, openSettingsDialog } from "../settingsdialog.js";
import type { Shell } from "../shell.js";
import { openSnippetsDialog } from "../snippetsdialog.js";
import { openSponsorDialog } from "../sponsordialog.js";
import { openThemeDialog } from "../themedialog.js";
import type { CommandRef } from "../toolbar.js";
import { openSyncDialog } from "../syncdialog.js";
import { openUpdateDialog } from "../updatedialog.js";
import { VBA_LANGUAGE_ID } from "../vba.js";
import type { Workspace } from "../workspace.js";
import type { PowerQueryRuntime } from "./powerQueryRuntime.js";

/**
 * Forwards uncaught page errors and unhandled rejections to the host log with a strict budget,
 * deduplicating consecutive identical messages so a hot-loop fault cannot flood the UI bridge.
 */
export function installErrorForwarding(getBridge: () => EditorBridge | undefined): void {
  const errorBudget = 20;
  let errorsForwarded = 0;
  let lastReported = "";

  const reportToHost = (what: string, detail: string) => {
    const line = `page error: ${what}: ${detail}`;

    // A repeat costs nothing and buys nothing; it must not spend the budget either.
    if (line === lastReported || errorsForwarded > errorBudget) {
      return;
    }

    lastReported = line;
    errorsForwarded += 1;

    try {
      getBridge()?.trace(
        errorsForwarded > errorBudget
          ? `page error: too many page errors this session; the rest are in DevTools only`
          : line,
      );
    } catch {
      // The bridge may not exist yet; a page that fails before it is built is a page that
      // never reached ready, which the loader already reports.
    }
  };

  window.addEventListener("error", (event) => {
    const where = event.filename ? ` (${event.filename}:${event.lineno}:${event.colno})` : "";
    reportToHost("uncaught", `${event.message}${where}\n${event.error?.stack ?? ""}`.trim());
  });

  window.addEventListener("unhandledrejection", (event) => {
    const reason = event.reason;
    reportToHost(
      "unhandled rejection",
      reason instanceof Error ? `${reason.message}\n${reason.stack ?? ""}`.trim() : String(reason),
    );
  });
}

export interface ModalsAndDialogsDeps {
  bridge: EditorBridge;
  getWorkspace: () => Workspace | undefined;
  getShell: () => Shell | undefined;
  pqRuntime: PowerQueryRuntime;
  saveDirtyDesigners: () => Promise<{ saved: string[]; refused: string[] }>;
}

export interface ModalsAndDialogsController {
  openSettings(): void;
  openCodeStyle(
    onClosedOrOptions?: (() => void) | { onClosed?: () => void; focusRuleCode?: string },
  ): void;
  openCodeStyleWelcome(
    showDontShowAgain?: boolean,
    startup?: { step?: WelcomeStepIndicator | undefined; closed?: () => void },
  ): void;
  openHotkeys(): void;
  toggleQuickReference(): void;
  openReferenceMap(initialProject?: string): void;
  openThemes(): void;
  openLanguagePicker(
    showDontShowAgain?: boolean,
    startup?: {
      step?: WelcomeStepIndicator | undefined;
      closed?: (appliedLanguage: XlideLanguage | null) => void;
    },
  ): void;
  openQuickOpen(): void;
  openAnalysisRules(focusCode?: string): void;
  runShellCommand(command: CommandRef): void;
  isShellCommandAvailable(command: CommandRef): boolean;
}

export function createModalsAndDialogs(deps: ModalsAndDialogsDeps): ModalsAndDialogsController {
  const { bridge, getWorkspace, getShell, pqRuntime, saveDirtyDesigners } = deps;

  const focusActiveEditor = (): void => {
    getWorkspace()?.activeEditor().focus();
  };

  const openCodeStyle = (
    onClosedOrOptions?: (() => void) | { onClosed?: () => void; focusRuleCode?: string },
  ): void => {
    const onClosed =
      typeof onClosedOrOptions === "function" ? onClosedOrOptions : onClosedOrOptions?.onClosed;
    const focusRuleCode =
      typeof onClosedOrOptions === "object" && onClosedOrOptions !== null
        ? onClosedOrOptions.focusRuleCode
        : undefined;
    openCodeStyleDialog({
      changeSettings: (patch) => bridge.changeSettings(patch),
      activeModuleSource: () => {
        const active = getWorkspace()?.activeDocument();
        const model = getWorkspace()?.activeEditor().getModel();
        if (!active || active.face || !model || model.getLanguageId() !== VBA_LANGUAGE_ID) {
          return null;
        }
        return { name: active.module, source: model.getValue() };
      },
      ...(focusRuleCode ? { focusRuleCode } : {}),
      closed: () => {
        if (onClosed) {
          onClosed();
        } else {
          focusActiveEditor();
        }
      },
    });
  };

  const openCodeStyleWelcome = (
    showDontShowAgain = true,
    startup?: { step?: WelcomeStepIndicator | undefined; closed?: () => void },
  ): void => {
    openCodeStyleWelcomeDialog(
      {
        updateDismissed: (dontShowAgain) => {
          bridge.changeSetting("codeStyleWelcomeDismissed", dontShowAgain);
        },
        openCodeStyle: (onClosed) => openCodeStyle(onClosed),
        closed: () => {
          if (startup?.closed) {
            startup.closed();
          } else {
            focusActiveEditor();
          }
        },
      },
      { showDontShowAgain, ...(startup?.step ? { step: startup.step } : {}) },
    );
  };

  const openSettings = (): void => {
    openSettingsDialog(
      (key, value) => bridge.changeSetting(key, value),
      focusActiveEditor,
      () => {
        bridge.resetAllSettings();
        writeUiPreference("debugInlineValues", "true", { notify: true });
        getShell()?.restorePaneDefaultsNow();
      },
      () =>
        bridge.runCommand({
          id: "nativeVbeOptions",
          target: "host",
        }),
      openCodeStyle,
    );
  };

  const openHotkeys = (): void => {
    openHotkeysDialog(
      (next) => bridge.changeSetting("editorKeybindings", next),
      focusActiveEditor,
      (active) => bridge.setHotkeyRecording(active),
    );
  };

  const toggleQuickReference = (): void => {
    toggleQuickReferenceHotkeys(
      (next) => bridge.changeSetting("editorKeybindings", next),
      focusActiveEditor,
      (active) => bridge.setHotkeyRecording(active),
    );
  };

  const openReferenceMap = (initialProject?: string): void => {
    const unlocked = getShell()?.unlockedProjects() ?? [];
    const activeProject =
      initialProject ?? getWorkspace()?.activeDocument()?.project ?? unlocked[0] ?? null;
    openReferenceMapDialog({
      projects: unlocked,
      initialProject: activeProject,
      requestMap: (proj) => bridge.requestReferenceMap(proj),
      saveFile: (proj, ext, content) => bridge.saveReferenceMap(proj, ext, content),
      openDependencyGraph: (proj, tab) => {
        void bridge.productivity?.openDependencyGraph(proj, tab ? { tab } : undefined);
      },
      closed: focusActiveEditor,
    });
  };

  const openThemes = (): void => {
    openThemeDialog({
      saveSettings: (patch) => bridge.changeSettings(patch),
      restoreTheme: () => bridge.applyTheme(currentSettings().theme, { report: false }),
      closed: focusActiveEditor,
    });
  };

  const openLanguagePicker = (
    showDontShowAgain = false,
    startup?: {
      step?: WelcomeStepIndicator | undefined;
      closed?: (appliedLanguage: XlideLanguage | null) => void;
    },
  ): void => {
    openLanguageDialog(
      {
        apply: (language, dontShowAgain) => {
          bridge.changeSettings({ language, languageWelcomeDismissed: dontShowAgain });
        },
        updateDismissed: (dontShowAgain) => {
          bridge.changeSetting("languageWelcomeDismissed", dontShowAgain);
        },
        openExternal: (url) => bridge.openExternal(url),
        closed: (appliedLanguage) => {
          if (startup?.closed) {
            startup.closed(appliedLanguage);
          } else {
            focusActiveEditor();
          }
        },
      },
      { showDontShowAgain, ...(startup?.step ? { step: startup.step } : {}) },
    );
  };

  const openQuickOpen = (): void => {
    const shell = getShell();
    const workspace = getWorkspace();
    if (!shell || !workspace) {
      return;
    }
    const snap = workspace.snapshot();
    const activeDoc = workspace.activeDocument();
    const recent: Array<{ module: string; project?: string | null; active?: boolean }> = [];
    const pqOpenRank = new Map<string, { rank: number; active: boolean }>();
    let rankIdx = 0;
    for (const group of snap.groups) {
      for (const tab of group.tabs) {
        const isActive =
          activeDoc !== null &&
          (activeDoc.face ?? "") === (tab.face ?? "") &&
          activeDoc.module.toLowerCase() === tab.module.toLowerCase() &&
          (activeDoc.project ?? "").toLowerCase() === (tab.project ?? "").toLowerCase();
        if (isPowerQueryFace(tab)) {
          const key = `${(tab.project ?? "").toLowerCase()}\0${tab.module.toLowerCase()}`;
          if (!pqOpenRank.has(key)) {
            pqOpenRank.set(key, { rank: rankIdx++, active: isActive });
          }
          continue;
        }
        if (tab.face) {
          continue;
        }
        recent.push({ module: tab.module, project: tab.project ?? null, active: isActive });
        rankIdx++;
      }
    }
    // Place non-active open tabs first so Ctrl+P + Enter acts as a quick switch, with active right after.
    recent.sort((a, b) => Number(a.active === true) - Number(b.active === true));

    openQuickOpenDialog({
      projects: () => getShell()?.currentProjects() ?? [],
      recent: () => recent,
      powerQueries: () => pqRuntime.buildQuickOpenEntries(pqOpenRank),
      open: (module, project) => bridge.activateModule(module, project),
      openDesigner: (module, project) => bridge.activateModule(module, project, "design"),
      openPowerQuery: (project, queryName, modal) => {
        if (modal) {
          pqRuntime.modal.open({ project, queryName });
        } else {
          pqRuntime.openCodeTab(project, queryName);
        }
      },
      closed: focusActiveEditor,
    });
  };

  const analysisRulesAccess = {
    fetch: () => bridge.requestAnalysisRules(),
    set: (code: string, severity: string) => bridge.setRuleSeverity(code, severity),
  };

  const openAnalysisRules = (focusCode?: string): void =>
    openAnalysisRulesDialog(analysisRulesAccess, focusActiveEditor, focusCode);

  const runShellCommand = (command: CommandRef): void => {
    const shell = getShell();
    const workspace = getWorkspace();

    // The settings dialog is the page's own, not a Monaco action and not the host's.
    if (command.id === "openSettings") {
      openSettings();
      return;
    }

    if (command.id === "openLanguagePicker") {
      openLanguagePicker();
      return;
    }

    // The agent card: the api's own switch, and the address it hands out. Its own dialog rather
    // than a settings row, because turning it on is opening a door rather than setting a taste.
    if (command.id === "openAnalysisRules") {
      openAnalysisRules();
      return;
    }

    if (command.id === "openCodeStyle") {
      openCodeStyle();
      return;
    }

    if (command.id === "openSnippets") {
      openSnippetsDialog(focusActiveEditor);
      return;
    }

    if (command.id === "openPowerQuery") {
      if (!pqRuntime.store.isSupported()) {
        void pqRuntime.refreshList().then(() => {
          if (!pqRuntime.store.isSupported()) {
            const refusal = pqRuntime.store.getSnapshot().refusal;
            getShell()?.notify(
              refusal ? localizeHostMessage(refusal, uiT) : uiT("ui.vbide.pq.onlyInExcel"),
            );
            return;
          }
          const activeDoc = getWorkspace()?.activeDocument();
          pqRuntime.modal.open({
            project: activeDoc?.project ?? undefined,
            queryName: activeDoc && isPowerQueryFace(activeDoc) ? activeDoc.module : undefined,
          });
        });
        return;
      }
      const activeDoc = workspace?.activeDocument();
      pqRuntime.modal.open({
        project: activeDoc?.project ?? undefined,
        queryName: activeDoc && isPowerQueryFace(activeDoc) ? activeDoc.module : undefined,
      });
      return;
    }

    if (command.id === "openAgent") {
      openAgentDialog((args) => bridge.requestApi(args), focusActiveEditor);
      return;
    }

    // The Panes menu: its own dropdown under its own toolbar button, beside settings
    // (developer, 2026-08-06). Showing and hiding a pane is done while working, not
    // visited once like a preference.
    if (command.id === "openSync") {
      openSyncDialog(
        async (args, body) => {
          // EXPORT FLUSHES THE DESIGNERS FIRST (the owner, 2026-08-19): the document is the
          // transaction log and the form only catches up on a save, so an export that
          // skipped the save shipped the LAST save - the same bug Run had, fixed the same
          // way. A document that refuses to apply stops the export and says why, exactly
          // as it stops a run; exporting the stale form instead would be shipping a lie.
          if (args.direction === "export") {
            const flushed = await saveDirtyDesigners();
            if (flushed.refused.length > 0) {
              return {
                error: uiT("ui.vbide.sync.formsNotApplied", {
                  forms: flushed.refused.join("; "),
                }),
              } as never;
            }
          }
          return bridge.requestSync(args, body);
        },
        focusActiveEditor,
        // WHICH PROJECTS ARE OPEN, so the dialog can be pointed at one explicitly and say so
        // in every request. The tree's own list, and the project of the document being looked
        // at as the one to start on - which is the answer to "which file am I working on" that
        // the developer would give.
        {
          names: (shell?.currentProjects() ?? []).map((one) => one.name),
          current: workspace?.activeDocument()?.project ?? null,
        },
      );
      return;
    }
    if (command.id === "openHotkeys") {
      openHotkeys();
      return;
    }

    if (command.id === "openThemes") {
      openThemes();
      return;
    }

    if (command.id === "openReferenceMap") {
      openReferenceMap();
      return;
    }

    if (command.id === "openWorkbookHealth") {
      bridge.productivity?.openWorkbookHealth();
      return;
    }

    if (command.id === "openDepGraph") {
      bridge.productivity?.openDependencyGraph();
      return;
    }

    if (command.id === "openModuleTemplates") {
      bridge.productivity?.openModuleTemplates();
      return;
    }

    if (command.id === "openHelp") {
      openHelpDialog(focusActiveEditor, { openHotkeys });
      return;
    }

    // Check for updates: the card opens asking, and the host answers into it. The host does
    // the asking, the judging and the installing; the page only draws where it stands.
    if (command.id === "checkUpdates") {
      openUpdateDialog({ check: true }, focusActiveEditor);
      return;
    }

    // Beside About, because it answers the question About raises. The addresses are opened by
    // the HOST: this page is not allowed to navigate anywhere, and the host will only open the
    // three it holds.
    if (command.id === "openSponsor") {
      openSponsorDialog({ openExternal: (url) => bridge.openExternal(url) }, focusActiveEditor);
      return;
    }

    if (command.id === "openPanes") {
      const button = document.querySelector<HTMLElement>('#toolbar [data-command="openPanes"]');
      if (button && shell) {
        openPanesMenu(shell.paneVisibility(), button);
      }
      return;
    }
    if (command.id === "restorePaneDefaults") {
      shell?.confirmRestorePaneDefaults();
      return;
    }

    bridge.runCommand(command);
  };

  // Undo and redo are built in rather than registered, so they never resolve as actions and
  // would be dropped by a check that only knows about registered ones. The settings dialog
  // and the Panes menu are the page's own and always exist.
  const isShellCommandAvailable = (command: CommandRef): boolean =>
    command.id === "undo" ||
    command.id === "redo" ||
    command.id === "openSettings" ||
    command.id === "openLanguagePicker" ||
    command.id === "openPanes" ||
    command.id === "openHotkeys" ||
    command.id === "openThemes" ||
    command.id === "openHelp" ||
    command.id === "openSponsor" ||
    command.id === "openSync" ||
    command.id === "openPowerQuery" ||
    command.id === "openAgent" ||
    command.id === "restorePaneDefaults" ||
    command.id === "checkUpdates" ||
    command.id === "openAnalysisRules" ||
    command.id === "openCodeStyle" ||
    command.id === "openSnippets" ||
    command.id === "openReferenceMap" ||
    command.id === "openWorkbookHealth" ||
    command.id === "openDepGraph" ||
    command.id === "openModuleTemplates" ||
    getWorkspace()?.activeEditor().getAction(command.id) !== null ||
    Boolean(CommandsRegistry.getCommand(command.id));

  return {
    openSettings,
    openCodeStyle,
    openCodeStyleWelcome,
    openHotkeys,
    toggleQuickReference,
    openReferenceMap,
    openThemes,
    openLanguagePicker,
    openQuickOpen,
    openAnalysisRules,
    runShellCommand,
    isShellCommandAvailable,
  };
}
