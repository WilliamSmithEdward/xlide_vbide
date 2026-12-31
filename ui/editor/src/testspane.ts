/*
 * The Tests pane: the project's `@xlide-test` procedures as a tree, run and watched live.
 *
 * The pane is a PROJECTION of one message: the host sends its whole picture (support state,
 * run state, every test with its latest outcome) on every change, and the pane repaints from
 * it. Nothing here diffs, counts or remembers on its own - a panel that keeps a second copy
 * of the runner's state is a panel that drifts from it.
 *
 * Results stream: the host repaints per landing result, so a run fills the tree row by row
 * with the current test wearing the spinner - the live-host advantage over a runner that
 * stages a copy and reports at the end.
 */

import type { SetTestsState, TestRow } from "./bridge.js";
import { showContextMenu, type ContextMenuItem } from "./contextmenu.js";
import { localizeHostMessage } from "./hostmessagei18n.js";
import "./i18nCatalog.js";
import {
  compareLocaleStrings,
  formatLocaleDate,
  formatLocaleDateTime,
  formatLocaleTime,
  getActiveUiLanguage,
  onDidChangeUiLanguage,
  uiT,
} from "./i18n.js";
import { wireListKeyboardNav } from "./listnav.js";
import { ScopeSelect, type ScopeEntry } from "./scopeselect.js";
import { TagSelect, type TagEntry } from "./tagselect.js";

export interface TestsPaneDeps {
  /**
   * Press a runner verb: refresh, install, run, runFile, runModule, runOne, runFailed or
   * debug. `file` scopes it to one open file, which every verb needs once more than one file
   * can hold a module of the same name. `tags` and `outcomes` are the filter facets as comma
   * lists - Run Displayed sends them so the host runs exactly what the pane is showing.
   */
  act(action: string, test?: string, file?: string, tags?: string, outcomes?: string): void;
  /** Open the test's module at its declaration line, in the file that holds it. */
  navigate(module: string, line: number, file: string): void;
  /** Return focus to the active editor on Escape. */
  focusEditor?(): void;
}

/** A module's identity in a session: its name is only unique inside its own file. */
function moduleKey(file: string, module: string): string {
  return `${file.toLowerCase()}\0${module.toLowerCase()}`;
}

interface StatusShape {
  icon: string;
  className: string;
  wordKey: string;
}

/** What a control in the list is, in words that outlive a repaint: its test, its kind, its text. */
function focusKeyOf(element: HTMLElement): string {
  const test =
    element.closest<HTMLElement>("[data-test]")?.dataset.test ??
    element.closest<HTMLElement>("[data-module]")?.dataset.module ??
    "";
  const kind = element.classList.contains("tests-row")
    ? "row"
    : element.classList.contains("tests-name")
      ? "name"
      : element.classList.contains("tests-tag")
        ? `tag:${element.textContent ?? ""}`
        : element.dataset.act === "run" || element.classList.contains("codicon-play")
          ? "run"
          : element.dataset.act === "debug" || element.classList.contains("codicon-debug-alt")
            ? "debug"
            : `button:${element.textContent ?? ""}`;
  return `${test}|${kind}`;
}

const UNKNOWN_STATUS: StatusShape = {
  icon: "circle-large-outline",
  className: "tests-none",
  wordKey: "ui.vbide.tests.statusNotRun",
};

const STATUS_GLYPH: Record<string, StatusShape> = {
  none: UNKNOWN_STATUS,
  running: {
    icon: "loading codicon-modifier-spin",
    className: "tests-running",
    wordKey: "ui.vbide.tests.statusRunning",
  },
  passed: { icon: "pass", className: "tests-passed", wordKey: "ui.vbide.tests.statusPassed" },
  failed: { icon: "error", className: "tests-failed", wordKey: "ui.vbide.tests.statusFailed" },
  error: { icon: "warning", className: "tests-error", wordKey: "ui.vbide.tests.statusErrored" },
  skipped: {
    icon: "circle-slash",
    className: "tests-skipped",
    wordKey: "ui.vbide.tests.statusSkipped",
  },
  "skip-marked": {
    icon: "circle-slash",
    className: "tests-skipped",
    wordKey: "ui.vbide.tests.statusMarkedSkip",
  },
  // An expected failure is EXPECTED: a muted check, never the pass green - a green check over
  // a red message read as a contradiction (the owner, 2026-08-20). Its message mutes too.
  xfail: { icon: "pass", className: "tests-xfail", wordKey: "ui.vbide.tests.statusXFail" },
  xpass: { icon: "error", className: "tests-failed", wordKey: "ui.vbide.tests.statusXPass" },
};

/** The filter groups, the Problems pane's own idea: pressed shows, pressed-out hides. */
type TestGroup = "passed" | "failed" | "xfail" | "skipped" | "notRun";

const GROUP_ORDER: TestGroup[] = ["passed", "failed", "xfail", "skipped", "notRun"];

const GROUP_SHAPE: Record<TestGroup, { icon: string; manyKey: string }> = {
  passed: { icon: "pass", manyKey: "ui.vbide.tests.groupPassed" },
  failed: { icon: "error", manyKey: "ui.vbide.tests.groupFailed" },
  xfail: { icon: "pass", manyKey: "ui.vbide.tests.groupXFail" },
  skipped: { icon: "circle-slash", manyKey: "ui.vbide.tests.groupSkipped" },
  notRun: { icon: "circle-large-outline", manyKey: "ui.vbide.tests.groupNotRun" },
};

function groupOf(status: string): TestGroup | null {
  switch (status) {
    case "passed":
      return "passed";
    case "failed":
    case "error":
    case "xpass":
      return "failed";
    case "xfail":
      return "xfail";
    case "skipped":
    case "skip-marked":
      return "skipped";
    case "none":
      return "notRun";
    default:
      // A running test is never filtered away: hiding the row in flight is hiding the run.
      return null;
  }
}

/**
 * When the last run finished, said the way a person would: the clock alone for a run from
 * today, the date in front of it for an older one. Seconds are in because reruns land inside
 * the same minute all day, and the whole point of the readout is telling one from the next.
 */
function describeRun(iso: string | null): string {
  if (iso === null) {
    return "";
  }

  const at = new Date(iso);
  if (Number.isNaN(at.getTime())) {
    return "";
  }

  const clock = formatLocaleTime(at, {
    hour: "numeric",
    minute: "2-digit",
    second: "2-digit",
  });
  const now = new Date();
  const sameDay =
    at.getFullYear() === now.getFullYear() &&
    at.getMonth() === now.getMonth() &&
    at.getDate() === now.getDate();
  return sameDay
    ? uiT("ui.vbide.tests.ranToday", { clock })
    : uiT("ui.vbide.tests.ranDate", {
        date: formatLocaleDate(at, { month: "short", day: "numeric" }),
        clock,
      });
}

function fingerprintIdleTestsState(state: SetTestsState): string {
  const parts: string[] = [
    getActiveUiLanguage(),
    new Date().toDateString(),
    state.support,
    state.ranAt ?? "",
    state.currentTest ?? "",
    String(state.files.length),
  ];
  for (const f of state.files) {
    parts.push(f.file, f.support, String(f.tests));
  }
  parts.push(String(state.rows.length));
  for (const r of state.rows) {
    parts.push(
      r.id,
      r.file,
      r.module,
      r.procedure,
      String(r.line),
      r.status,
      String(r.durationMs),
      String(r.timeoutMs ?? ""),
      String(r.expectedError ?? ""),
      r.message ?? "",
      r.tags.join("\x1f"),
      r.output.join("\x1e"),
    );
  }
  return parts.join("\0");
}

/** How often, at most, a run in flight redraws the list. */
const STREAM_PAINT_MS = 60;

export class TestsPane {
  private readonly root: HTMLElement;
  private readonly deps: TestsPaneDeps;
  private readonly list: HTMLElement;
  private readonly summary: HTMLElement;
  private readonly ran: HTMLElement;
  private readonly install: HTMLButtonElement;
  private readonly runAll: HTMLButtonElement;
  private readonly runAllLabel: HTMLElement;
  private readonly runFailed: HTMLButtonElement;
  private readonly runShown: HTMLButtonElement;
  private readonly runShownLabel: HTMLElement;
  private readonly scope: ScopeSelect;
  private readonly tags: TagSelect;
  private readonly filterButtons = new Map<TestGroup, HTMLButtonElement>();
  private readonly filters: Record<TestGroup, boolean> = {
    passed: true,
    failed: true,
    xfail: true,
    skipped: true,
    notRun: true,
  };

  /** The active tab's module and file, for the Current Module scope. Pushed in by the shell. */
  private activeModule: string | null = null;
  private activeFile: string | null = null;

  /** Visible rows currently rendered in the list, indexed for roving keyboard navigation. */
  private renderedRows: TestRow[] = [];

  private state: SetTestsState = {
    support: "missing",
    running: false,
    currentTest: null,
    ranAt: null,
    files: [],
    rows: [],
  };

  constructor(root: HTMLElement, deps: TestsPaneDeps) {
    this.root = root;
    this.deps = deps;
    this.list = root.querySelector("#tests-list") as HTMLElement;
    this.summary = root.querySelector("#tests-summary") as HTMLElement;
    this.ran = root.querySelector("#tests-ran") as HTMLElement;
    this.install = root.querySelector("#tests-install") as HTMLButtonElement;
    this.runAll = root.querySelector("#tests-run") as HTMLButtonElement;
    this.runAllLabel = this.runAll.querySelector(".tests-label") as HTMLElement;
    this.runFailed = root.querySelector("#tests-run-failed") as HTMLButtonElement;
    this.runShown = root.querySelector("#tests-run-displayed") as HTMLButtonElement;
    this.runShownLabel = this.runShown.querySelector(".tests-label") as HTMLElement;

    // The scope sits with the run buttons, because it changes what they do, and left of the
    // outcome filters: which tests first, then which outcomes of them. The tag facet sits
    // between the two, because that is its place in the same sentence: which file, which
    // module, which tags, then which outcomes.
    this.scope = new ScopeSelect(
      "tests-scope",
      () => uiT("ui.vbide.pane.tests"),
      () => uiT("ui.vbide.pane.tests").toLocaleLowerCase(getActiveUiLanguage()),
      () => this.paint(this.state),
    );
    (root.querySelector("#tests-scope-seat") as HTMLElement).appendChild(this.scope.element);
    this.tags = new TagSelect("tests-tags", () => this.paint(this.state));
    (root.querySelector("#tests-tags-seat") as HTMLElement).appendChild(this.tags.element);
    onDidChangeUiLanguage(() => this.paint(this.state));

    // A run follows the scope. Scoped to a module or a file, Run All runs that, and Failed
    // reruns its failures alone - a button that ran tests the pane is not showing would be a
    // button that disagrees with the list above it. The file rides along every verb, because a
    // module name does not say which open file's copy of it to run.
    this.runAll.addEventListener("click", () => this.deps.act(...this.runTarget()));
    this.runFailed.addEventListener("click", () => {
      const [, target, file] = this.runTarget();
      this.deps.act("runFailed", target, file);
    });

    // Run Displayed adds the filter facets to the scope's own verb, so the host selects the
    // same set the pane is drawing - one brain, and the api's run&tags=&outcomes= is this
    // very press. Only a facet that is actually narrowing rides along: all chips pressed in
    // is no outcome facet, the way no tags chosen is no tag facet.
    this.runShown.addEventListener("click", () => {
      const [action, target, file] = this.runTarget();
      this.deps.act(action, target, file, this.tags.wire() || undefined, this.outcomeWire());
    });
    (root.querySelector("#tests-refresh") as HTMLButtonElement).addEventListener("click", () =>
      this.deps.act("refresh"),
    );

    // The chip installs where it is pointing: into one file when the pane is scoped to one,
    // into every file that needs it when the pane is speaking for the whole session.
    this.install.addEventListener("click", () =>
      this.deps.act("install", undefined, this.scope.scopeFile() ?? undefined),
    );

    // The outcome filters, the Problems pane's own gesture: each shows its count always and
    // hides its rows when pressed out.
    const filterRow = root.querySelector("#tests-filters") as HTMLElement;
    for (const group of GROUP_ORDER) {
      const shape = GROUP_SHAPE[group];
      const button = document.createElement("button");
      button.type = "button";
      button.className = `tests-filter tests-filter-${group}`;
      button.setAttribute("aria-pressed", "true");
      const icon = document.createElement("span");
      icon.className = `codicon codicon-${shape.icon}`;
      icon.setAttribute("aria-hidden", "true");
      const count = document.createElement("span");
      count.className = "filter-count";
      count.textContent = `0 ${uiT(shape.manyKey)}`;
      button.append(icon, count);
      button.title = uiT("ui.vbide.tests.filterChipTitle");
      // On POINTERDOWN, not click: the pane repaints itself whenever an analysis pass lands,
      // and a repaint between a real press and its release breaks the browser's click
      // pairing - the same churn that broke the canvas double-click. The down always fires
      // on the pressed node, whatever happens to the DOM after it.
      const press = (event: MouseEvent): void => {
        if (event.button !== 0) {
          return;
        }
        event.preventDefault();
        if (event.ctrlKey || event.metaKey) {
          // SOLO: only this group shows - and soloing the solo brings everything back.
          const alreadySolo =
            this.filters[group] &&
            GROUP_ORDER.every((other) => other === group || !this.filters[other]);
          for (const other of GROUP_ORDER) {
            this.filters[other] = alreadySolo || other === group;
          }
        } else {
          this.filters[group] = !this.filters[group];
        }

        for (const [other, otherButton] of this.filterButtons) {
          otherButton.setAttribute("aria-pressed", String(this.filters[other]));
        }

        button.setAttribute("aria-pressed", String(this.filters[group]));
        this.paint(this.state);
      };
      button.addEventListener("pointerdown", press);
      // Enter and Space make a click and no pointerdown, so the chips did nothing from the
      // keyboard. A click with no pointer behind it (detail 0) is one of those; a pointer's own
      // click has already been answered by its down.
      button.addEventListener("click", (event) => {
        if (event.detail === 0) {
          press(event);
        }
      });
      filterRow.appendChild(button);
      this.filterButtons.set(group, button);
    }

    wireListKeyboardNav(this.list, {
      indexAttr: "data-test-i",
      getCount: () => this.renderedRows.length,
      onActivate: (index) => {
        const row = this.renderedRows[index];
        if (row) {
          this.deps.navigate(row.module, row.line, row.file);
        }
      },
      onEscape: () => this.deps.focusEditor?.(),
      ignoreButtons: true,
    });
  }

  private pendingPaintOnShow = false;

  /** The pane asked to be shown: rediscover, so the tree matches the code as it stands. */
  shown(): void {
    // NOT "refresh": showing a pane is not a reason to re-read the project. On a large one
    // that walk is a third of a second of COM on the host thread (81,795 lines measured
    // 2026-08-20), and it buys nothing the analysis pass has not already told this pane -
    // auto-rediscovery keeps it current whether it is on screen or not. The refresh BUTTON
    // still forces the read, which is what a button labelled refresh is for.
    if (this.pendingPaintOnShow) {
      this.pendingPaintOnShow = false;
      this.paint(this.state);
    }
    this.deps.act("show");
  }

  /** The active tab moved. A Current Module scope follows it; every other scope holds still. */
  setActiveModule(module: string | null, file: string | null): void {
    if (module === this.activeModule && file === this.activeFile) {
      return;
    }

    this.activeModule = module;
    this.activeFile = file;
    if (this.scope.scopeKind() === "current") {
      if (this.root.hidden) {
        this.pendingPaintOnShow = true;
        this.syncScopeEntries(this.state);
      } else {
        this.paint(this.state);
      }
      return;
    }

    this.syncScopeEntries(this.state);
  }

  /** Migrates the active scope filter and standing rows when an unsaved workbook is saved under a new name. */
  renameProject(oldProject: string, newProject: string): void {
    const oldLow = oldProject.trim().toLowerCase();
    const nextTrimmed = newProject.trim();
    if (!oldLow || !nextTrimmed || oldLow === nextTrimmed.toLowerCase()) {
      return;
    }

    if (this.activeFile !== null && this.activeFile.toLowerCase() === oldLow) {
      this.activeFile = nextTrimmed;
    }
    this.state = {
      ...this.state,
      files: this.state.files.map((file) =>
        file.file.toLowerCase() === oldLow ? { ...file, file: nextTrimmed } : file,
      ),
      rows: this.state.rows.map((row) =>
        row.file.toLowerCase() === oldLow ? { ...row, file: nextTrimmed } : row,
      ),
    };
    this.scope.renameProject(oldProject, newProject);
    this.lastPaintedIdleSig = "";
    if (this.root.hidden) {
      this.pendingPaintOnShow = true;
      this.syncScopeEntries(this.state);
    } else {
      this.paint(this.state);
    }
  }

  private syncScopeEntries(state: SetTestsState): void {
    const scopes = new Map<string, ScopeEntry>();
    for (const row of state.rows) {
      const key = moduleKey(row.file, row.module);
      const already = scopes.get(key);
      if (already) {
        already.count++;
      } else {
        scopes.set(key, { key, name: row.module, file: row.file, count: 1 });
      }
    }

    const files = state.files.map((file) => ({ name: file.file, count: file.tests }));
    const activeKey =
      this.activeModule && this.activeFile ? moduleKey(this.activeFile, this.activeModule) : null;
    this.scope.setEntries(
      [...scopes.values()].sort(
        (a, b) => compareLocaleStrings(a.file, b.file) || compareLocaleStrings(a.name, b.name),
      ),
      activeKey && this.activeModule && this.activeFile
        ? { key: activeKey, name: this.activeModule, file: this.activeFile }
        : null,
      files,
    );
  }

  /** The pressed-in chip groups as the wire spells them, or undefined while all are in. */
  private outcomeWire(): string | undefined {
    const pressed = GROUP_ORDER.filter((group) => this.filters[group]);
    return pressed.length === GROUP_ORDER.length ? undefined : pressed.join(",");
  }

  /**
   * What the run buttons should ask for, from where the scope is pointing: the whole session,
   * one file, or one module of one file.
   */
  private runTarget(): [action: string, target: string | undefined, file: string | undefined] {
    const file = this.scope.scopeFile() ?? undefined;
    switch (this.scope.scopeKind()) {
      case "all":
        return ["run", undefined, undefined];
      case "file":
        return ["runFile", undefined, file];
      default:
        return ["runModule", this.scope.scopeName() ?? undefined, file];
    }
  }

  /**
   * The host's picture, as it arrives. While a run is under way the host sends the whole
   * picture again for every result that lands, and each one rebuilt every row: a run of 500
   * tests was 500 rebuilds of 500 rows. A running picture is drawn at most once in
   * STREAM_PAINT_MS, the first at once and the last always; anything else is drawn as it comes.
   *
   * A timer and not an animation frame: frames stop while the window is not showing, and the
   * list has to be right when it is next looked at or read.
   */
  update(state: SetTestsState): void {
    this.state = state;

    if (state.running && this.root.hidden) {
      this.cancelStreamPaint();
      this.pendingPaintOnShow = true;
      return;
    }

    if (!state.running) {
      this.cancelStreamPaint();
      if (!this.pendingPaintOnShow && this.paintedAt > 0) {
        if (fingerprintIdleTestsState(state) === this.lastPaintedIdleSig) {
          return;
        }
      }
      this.paint(state);
      return;
    }

    if (this.streamPaint !== null) {
      return;
    }

    const since = performance.now() - this.paintedAt;
    if (since >= STREAM_PAINT_MS) {
      this.paint(state);
      return;
    }

    this.streamPaint = setTimeout(() => {
      this.streamPaint = null;
      this.paint(this.state);
    }, STREAM_PAINT_MS - since);
  }

  private streamPaint: ReturnType<typeof setTimeout> | null = null;
  private paintedAt = 0;
  private lastPaintedIdleSig = "";

  private cancelStreamPaint(): void {
    if (this.streamPaint !== null) {
      clearTimeout(this.streamPaint);
      this.streamPaint = null;
    }
  }

  paint(state: SetTestsState): void {
    this.state = state;
    this.pendingPaintOnShow = false;
    this.paintedAt = performance.now();
    this.lastPaintedIdleSig = state.running ? "" : fingerprintIdleTestsState(state);
    this.cancelStreamPaint();

    this.syncScopeEntries(state);

    const shown = state.rows.filter((row) =>
      this.scope.admits(moduleKey(row.file, row.module), row.file),
    );

    // The tag facet's options come from the SCOPED rows, so the list follows the file and
    // module selects - and its counts stay put while chips are pressed, because a tag's count
    // shrinking under the pointer whenever an outcome toggles would make the popup dance.
    const tagCounts = new Map<string, TagEntry>();
    let untagged = 0;
    for (const row of shown) {
      if (row.tags.length === 0) {
        untagged++;
      }

      for (const tag of row.tags) {
        const held = tagCounts.get(tag.toLowerCase());
        if (held) {
          held.count++;
        } else {
          tagCounts.set(tag.toLowerCase(), { name: tag, count: 1 });
        }
      }
    }

    this.tags.setEntries([...tagCounts.values()], untagged);

    // The facets narrow in toolbar order: scope, then tags, then outcomes. The chip counts and
    // the tally count the TAG-FILTERED rows, because each chip governs exactly those - a chip
    // reading "7 Passed" over a smoke filter showing one would be counting rows it cannot show.
    const tagged = shown.filter((row) => this.tags.admits(row.tags));
    const counts: Record<TestGroup, number> = {
      passed: 0,
      failed: 0,
      xfail: 0,
      skipped: 0,
      notRun: 0,
    };
    for (const row of tagged) {
      const group = groupOf(row.status);
      if (group !== null) {
        counts[group]++;
      }
    }

    for (const [group, button] of this.filterButtons) {
      const label = button.querySelector(".filter-count");
      if (label) {
        label.textContent = `${counts[group]} ${uiT(GROUP_SHAPE[group].manyKey)}`;
      }
    }

    this.summary.textContent =
      tagged.length === 0
        ? ""
        : uiT("ui.vbide.tests.summary", {
            passed: counts.passed,
            failed: counts.failed,
            total: tagged.length,
          });

    // When the results landed. "7 passed" with no clock beside it cannot tell a result that
    // just arrived from one left over from an hour ago, and a rerun that changes nothing looks
    // identical to a rerun that never happened.
    this.ran.textContent = state.running ? uiT("ui.vbide.tests.running") : describeRun(state.ranAt);
    this.ran.hidden = this.ran.textContent.length === 0;
    this.ran.title =
      state.ranAt !== null && !state.running
        ? uiT("ui.vbide.tests.lastRunFinishedTitle", {
            when: formatLocaleDateTime(new Date(state.ranAt)),
          })
        : "";

    // The support chip speaks for WHAT THE FILE SELECT IS POINTING AT. XlideAssert is a module
    // inside a file, so a session with two files open has two answers: scoped to one file, the
    // chip is that file's and installs into it; on All Files it is the worst standing among all
    // of them, and installing fixes every one - which is what "All Files" has to mean once
    // choosing one file means that file (the owner, 2026-08-21).
    //
    // `needing` used to require tests > 0, which is why the chip could read green over a file
    // that plainly had no XlideAssert: with nothing open holding tests the list was empty and
    // the session answer was vacuously satisfied.
    const scopedFile = this.scope.scopeFile();
    const standing = scopedFile
      ? (state.files.find((file) => file.file.toLowerCase() === scopedFile.toLowerCase())
          ?.support ?? state.support)
      : state.support;
    const needing = state.files.filter((file) => file.support !== "installed");
    const wheres =
      scopedFile ??
      (needing.length > 1
        ? uiT("ui.vbide.tests.filesCount", { count: needing.length })
        : (needing[0]?.file ?? uiT("ui.vbide.tests.thisFile")));

    // TWO FILES CAN NEED DIFFERENT THINGS AT ONCE - one has no XlideAssert, the other has an old
    // one - and one verb cannot be true of both. The button takes the worse of the two, which is
    // what the press does first anyway, and says how many files it is speaking for; the tooltip
    // is where each file gets its own word (the owner, 2026-08-20).
    const spelt = needing
      .map((file) =>
        file.support === "missing"
          ? uiT("ui.vbide.tests.needsInstalled", { file: file.file })
          : uiT("ui.vbide.tests.needsUpdated", { file: file.file }),
      )
      .join("; ");

    this.install.hidden = false;
    if (standing === "installed") {
      this.install.textContent = uiT("ui.vbide.tests.assertInstalled");
      this.install.title = scopedFile
        ? uiT("ui.vbide.tests.assertInstalledFileTitle", { file: scopedFile })
        : uiT("ui.vbide.tests.assertInstalledAllTitle");
      this.install.classList.remove("tests-install-needed");
      this.install.classList.add("tests-install-ok");
      this.install.disabled = true;
    } else {
      const many = !scopedFile && needing.length > 1;
      this.install.textContent =
        standing === "missing"
          ? many
            ? uiT("ui.vbide.tests.installAssertMany", { count: needing.length })
            : uiT("ui.vbide.tests.installAssert")
          : many
            ? uiT("ui.vbide.tests.updateAssertMany", { count: needing.length })
            : uiT("ui.vbide.tests.updateAssert");
      this.install.title = many
        ? needing.length === 2
          ? uiT("ui.vbide.tests.fixBothTitle", { detail: spelt })
          : uiT("ui.vbide.tests.fixAllTitle", { detail: spelt })
        : standing === "missing"
          ? uiT("ui.vbide.tests.installAssertTitle", { target: wheres })
          : uiT("ui.vbide.tests.updateAssertTitle", { target: wheres });
      this.install.classList.remove("tests-install-ok");
      this.install.classList.add("tests-install-needed");
      this.install.disabled = state.running;
    }

    // What the filters leave on screen, decided here because two things below answer to it:
    // the Run Displayed button, and the list itself. A running test is never filtered away -
    // hiding the row in flight is hiding the run.
    const visible = tagged.filter((row) => {
      const group = groupOf(row.status);
      return group === null || this.filters[group];
    });

    // The run buttons say what the scope has made them: Run All means all of what is showing.
    const installedFiles = new Set(
      this.state.files
        .filter((file) => file.support === "installed")
        .map((file) => file.file.toLowerCase()),
    );
    const kind = this.scope.scopeKind();
    const only = this.scope.scopeName();
    const shownInstalled =
      shown.length > 0 && shown.every((row) => installedFiles.has(row.file.toLowerCase()));
    const canRun = shownInstalled && !state.running;
    const howMany =
      shown.length === 1
        ? uiT("ui.vbide.tests.oneTest")
        : uiT("ui.vbide.tests.manyTests", { count: shown.length });
    this.runAll.disabled = !canRun;
    this.runAllLabel.textContent =
      kind === "all"
        ? uiT("ui.vbide.shell.runAllTests")
        : kind === "file"
          ? uiT("ui.vbide.tests.runFile")
          : uiT("ui.vbide.tests.runModule");
    this.runAll.title = only
      ? uiT("ui.vbide.tests.runInScopeTitle", { count: howMany, target: only })
      : uiT("ui.vbide.shell.runAllTestsTitle");
    this.runFailed.disabled =
      !canRun ||
      !shown.some(
        (row) => row.status === "failed" || row.status === "error" || row.status === "xpass",
      );
    const runFailedLabel = this.runFailed.querySelector<HTMLElement>(".tests-label");
    if (runFailedLabel) {
      runFailedLabel.textContent = uiT("ui.vbide.shell.runFailedTests");
    }
    this.runFailed.title = only
      ? uiT("ui.vbide.tests.rerunFailedInTitle", { target: only })
      : uiT("ui.vbide.shell.runFailedTestsTitle");

    // Run Displayed's whole promise is the number on its face: exactly the rows the filters
    // are showing, project and all. Its title says which filters are doing the narrowing,
    // and says plainly when none is - the press still means what it says then, it just says
    // the same thing Run All does.
    const narrowingTags = this.tags.active();
    const narrowingChips = GROUP_ORDER.some((group) => !this.filters[group]);
    const showing =
      visible.length === 1
        ? uiT("ui.vbide.tests.oneTest")
        : uiT("ui.vbide.tests.manyTests", { count: visible.length });
    const visibleInstalled =
      visible.length > 0 && visible.every((row) => installedFiles.has(row.file.toLowerCase()));
    this.runShown.disabled = !visibleInstalled || state.running;
    this.runShownLabel.textContent = `${uiT("ui.vbide.shell.runDisplayedTests")} (${visible.length})`;
    this.runShown.title =
      visible.length === 0
        ? uiT("ui.vbide.shell.runDisplayedTestsTitle")
        : narrowingTags || narrowingChips
          ? uiT("ui.vbide.tests.runDisplayedFilteredTitle", {
              count: showing,
              filters: [
                narrowingTags ? this.tags.words() : null,
                narrowingChips
                  ? uiT("ui.vbide.tests.outcomesOnly", {
                      outcomes: GROUP_ORDER.filter((group) => this.filters[group])
                        .map((group) => uiT(GROUP_SHAPE[group].manyKey))
                        .join(", "),
                    })
                  : null,
              ]
                .filter(Boolean)
                .join("; "),
            })
          : uiT("ui.vbide.tests.runDisplayedAllTitle", { count: showing });

    // Every row is new after this, so the control the keyboard was on is gone: Run pressed by
    // key on one test left the focus on the page, and the next Tab started from the top. Capture
    // the key before teardown and restore synchronously after replaceChildren only when focus fell
    // to body/null (never via queueMicrotask, which can steal focus back from Monaco).
    const at = document.activeElement;
    const focused = at instanceof HTMLElement && this.list.contains(at) ? focusKeyOf(at) : null;

    const scrollTop = this.list.scrollTop;
    if (state.rows.length === 0) {
      this.renderedRows = [];
      const empty = document.createElement("div");
      empty.className = "tests-empty";
      empty.textContent =
        state.support === "missing"
          ? uiT("ui.vbide.tests.emptyMissingAssert")
          : uiT("ui.vbide.tests.empty");
      this.list.replaceChildren(empty);
      return;
    }

    // Scoped to a module or file with nothing in it - or to a tab that holds no tests - the
    // pane says so and offers its way back, rather than reading as a session that has lost its
    // tests.
    if (shown.length === 0) {
      this.renderedRows = [];
      const empty = document.createElement("div");
      empty.className = "tests-empty";
      const said = document.createElement("span");
      said.textContent = only
        ? uiT("ui.vbide.tests.emptyInFile", { file: only, count: String(state.rows.length) })
        : uiT("ui.vbide.tests.emptyActiveTab", { count: String(state.rows.length) });
      const showAll = document.createElement("button");
      showAll.type = "button";
      showAll.className = "panel-empty-act";
      showAll.textContent = uiT("ui.vbide.common.showAll");
      showAll.addEventListener("click", () => {
        this.scope.reset();
        this.paint(this.state);
      });
      empty.append(said, showAll);
      this.list.replaceChildren(empty);
      return;
    }

    // The filters decide what is left BEFORE any heading is drawn, so a heading whose every
    // row was filtered away is never drawn in the first place - and an emptied list says
    // WHICH filter emptied it, or a developer who left a tag pressed reads a clean project.
    if (visible.length === 0) {
      this.renderedRows = [];
      const empty = document.createElement("div");
      empty.className = "tests-empty";
      const said = document.createElement("span");
      const hiddenBy =
        narrowingTags && narrowingChips
          ? uiT("ui.vbide.tests.hiddenByTagAndOutcome")
          : narrowingTags
            ? uiT("ui.vbide.tests.hiddenByTag", { tags: this.tags.words() })
            : uiT("ui.vbide.tests.hiddenByOutcome");
      said.textContent = uiT("ui.vbide.tests.allHiddenBy", {
        count: shown.length,
        filter: hiddenBy,
      });
      const showAll = document.createElement("button");
      showAll.type = "button";
      showAll.className = "panel-empty-act";
      showAll.textContent = uiT("ui.vbide.tests.clearFilters");
      showAll.addEventListener("click", () => {
        for (const group of GROUP_ORDER) {
          this.filters[group] = true;
          this.filterButtons.get(group)?.setAttribute("aria-pressed", "true");
        }

        // clear() repaints through its own change; with no tags chosen the chips' reset
        // still needs the paint it used to do itself.
        if (this.tags.active()) {
          this.tags.clear();
        } else {
          this.paint(this.state);
        }
      });
      empty.append(said, showAll);
      this.list.replaceChildren(empty);
      return;
    }

    // Two headings, and the outer one only when it is telling the developer something: with one
    // file's tests on screen every row would carry the same file name, which is noise.
    this.renderedRows = visible;
    const fragment = document.createDocumentFragment();
    const manyFiles = new Set(visible.map((row) => row.file.toLowerCase())).size > 1;
    let lastFile = "";
    let lastModule = "";
    for (let rowIndex = 0; rowIndex < visible.length; rowIndex++) {
      const row = visible[rowIndex]!;
      if (manyFiles && row.file !== lastFile) {
        const fileHeading = document.createElement("div");
        fileHeading.className = "tests-file";
        const fileName = document.createElement("span");
        fileName.className = "tests-file-name";
        fileName.textContent = row.file;
        fileHeading.appendChild(fileName);
        fragment.appendChild(fileHeading);
      }

      if (row.module !== lastModule || row.file !== lastFile) {
        const heading = document.createElement("div");
        heading.className = "tests-module";
        heading.dataset.module = `${row.file}\0${row.module}`;
        const modName = document.createElement("span");
        modName.className = "tests-module-name";
        modName.textContent = row.module;
        heading.appendChild(modName);

        const modReady = installedFiles.has(row.file.toLowerCase());
        const runMod = document.createElement("button");
        runMod.type = "button";
        runMod.className = "tests-act tests-module-run";
        runMod.dataset.act = "run";
        const runModIcon = document.createElement("span");
        runModIcon.className = "codicon codicon-play";
        runModIcon.setAttribute("aria-hidden", "true");
        runMod.appendChild(runModIcon);
        const runModLabel = uiT("ui.vbide.tests.runAllInModule", { module: row.module });
        runMod.title = runModLabel;
        runMod.setAttribute("aria-label", runModLabel);
        runMod.disabled = this.state.running || !modReady;
        const modFile = row.file;
        const modId = row.module;
        runMod.addEventListener("click", (event) => {
          event.stopPropagation();
          this.deps.act("runModule", modId, modFile);
        });
        heading.appendChild(runMod);
        fragment.appendChild(heading);
      }

      lastFile = row.file;
      lastModule = row.module;
      fragment.appendChild(this.renderRow(row, rowIndex, installedFiles));
    }

    this.list.replaceChildren(fragment);
    if (scrollTop !== 0) {
      this.list.scrollTop = scrollTop;
    }

    if (
      focused !== null &&
      (document.activeElement === document.body || document.activeElement === null)
    ) {
      for (const one of this.list.querySelectorAll<HTMLElement>("button, .tests-row[tabindex]")) {
        if (focusKeyOf(one) === focused) {
          one.focus({ preventScroll: true });
          break;
        }
      }
    }
  }

  private renderRow(
    row: TestRow,
    rowIndex: number,
    installedFiles: ReadonlySet<string>,
  ): HTMLElement {
    const shape = STATUS_GLYPH[row.status] ?? UNKNOWN_STATUS;
    const line = document.createElement("div");
    line.className = `tests-row ${shape.className}`;
    line.setAttribute("role", "treeitem");
    line.tabIndex = 0;
    line.dataset.testI = String(rowIndex);
    line.dataset.test = `${row.file.toLowerCase()}!${row.id.toLowerCase()}`;
    line.addEventListener("click", (event) => {
      if ((event.target as HTMLElement | null)?.closest("button")) {
        return;
      }
      this.deps.navigate(row.module, row.line, row.file);
    });

    const statusWord = uiT(shape.wordKey);
    const glyph = document.createElement("span");
    glyph.className = `codicon codicon-${shape.icon} tests-glyph`;
    glyph.setAttribute("aria-label", statusWord);

    const name = document.createElement("button");
    name.type = "button";
    name.className = "tests-name";
    name.textContent = row.procedure;
    name.title = uiT("ui.vbide.tests.openTestTitle", {
      file: row.file,
      id: row.id,
      status: statusWord,
    });
    name.addEventListener("click", () => this.deps.navigate(row.module, row.line, row.file));

    // A row's tags are presses, not prose: each toggles its tag in the facet above, which is
    // the shortest road from "what is this test" to "show me the others like it". The other
    // facts stay words - a timeout is not a filter.
    const meta = document.createElement("span");
    meta.className = "tests-meta";
    for (const tag of row.tags) {
      if (meta.childNodes.length > 0) {
        meta.append(" · ");
      }

      const chip = document.createElement("button");
      chip.type = "button";
      chip.className = "tests-tag";
      chip.textContent = tag;
      const pressed = this.tags.has(tag);
      chip.setAttribute("aria-pressed", String(pressed));
      chip.title = pressed
        ? uiT("ui.vbide.tests.stopFilterTagTitle", { tag })
        : uiT("ui.vbide.tests.filterTagTitle", { tag });
      chip.addEventListener("click", () => this.tags.toggle(tag));
      meta.appendChild(chip);
    }

    const facts: string[] = [];
    if (row.timeoutMs !== null) {
      facts.push(uiT("ui.vbide.tests.timeoutMs", { ms: row.timeoutMs }));
    }

    if (row.expectedError !== null) {
      facts.push(uiT("ui.vbide.tests.expectsError", { error: row.expectedError }));
    }

    for (const fact of facts) {
      if (meta.childNodes.length > 0) {
        meta.append(" · ");
      }

      meta.append(fact);
    }

    const time = document.createElement("span");
    time.className = "tests-time";
    time.textContent =
      row.durationMs > 0
        ? uiT("ui.vbide.tests.durationMs", { ms: Math.round(row.durationMs) })
        : "";

    // A row's own acts name its file, because its id alone does not: the same test name can be
    // open in two files at once. Both are gated on THAT file's support module.
    const ready = installedFiles.has(row.file.toLowerCase());

    const run = document.createElement("button");
    run.type = "button";
    run.className = "tests-act";
    run.dataset.act = "run";
    const runIcon = document.createElement("span");
    runIcon.className = "codicon codicon-play";
    runIcon.setAttribute("aria-hidden", "true");
    run.appendChild(runIcon);
    const runLabel = uiT("ui.vbide.tests.runNamed", { procedure: row.procedure });
    run.title = runLabel;
    run.setAttribute("aria-label", runLabel);
    run.disabled = this.state.running || !ready;
    run.addEventListener("click", () => this.deps.act("runOne", row.id, row.file));

    const debug = document.createElement("button");
    debug.type = "button";
    debug.className = "tests-act";
    debug.dataset.act = "debug";
    const debugIcon = document.createElement("span");
    debugIcon.className = "codicon codicon-debug-alt";
    debugIcon.setAttribute("aria-hidden", "true");
    debug.appendChild(debugIcon);
    debug.title = uiT("ui.vbide.tests.debugNamedTitle", { procedure: row.procedure });
    debug.setAttribute(
      "aria-label",
      uiT("ui.vbide.tests.debugNamedAria", { procedure: row.procedure }),
    );
    debug.disabled = this.state.running || !ready;
    debug.addEventListener("click", () => this.deps.act("debug", row.id, row.file));

    line.append(glyph, name, meta, time, run, debug);

    line.addEventListener("contextmenu", (event) => {
      event.preventDefault();
      const items: ContextMenuItem[] = [
        {
          label: uiT("ui.vbide.tests.menuRunTest"),
          enabled: !this.state.running && ready,
          run: () => this.deps.act("runOne", row.id, row.file),
        },
        {
          label: uiT("ui.vbide.tests.menuDebugTest"),
          enabled: !this.state.running && ready,
          run: () => this.deps.act("debug", row.id, row.file),
        },
        {
          label: uiT("ui.vbide.tests.menuGoToTest"),
          run: () => this.deps.navigate(row.module, row.line, row.file),
        },
        {},
        {
          label: uiT("ui.vbide.tests.menuCopyTestName"),
          run: () => {
            void navigator.clipboard?.writeText(row.id).catch(() => {});
          },
        },
      ];
      if (row.message) {
        const failureText = row.message;
        items.push({
          label: uiT("ui.vbide.tests.menuCopyFailureDetails"),
          run: () => {
            const detail = `${row.id}: ${localizeHostMessage(failureText, uiT)}`;
            void navigator.clipboard?.writeText(detail).catch(() => {});
          },
        });
      }
      showContextMenu(event.clientX, event.clientY, items);
    });

    if (row.message || row.output.length > 0) {
      const holder = document.createElement("div");
      holder.className = `tests-row-block ${shape.className}`;
      holder.appendChild(line);
      if (row.message) {
        const message = document.createElement("div");
        message.className = "tests-message";
        message.textContent = localizeHostMessage(row.message, uiT);
        holder.appendChild(message);
      }
      for (const said of row.output) {
        const output = document.createElement("div");
        output.className = "tests-output";
        output.textContent = said;
        holder.appendChild(output);
      }

      return holder;
    }

    return line;
  }
}
