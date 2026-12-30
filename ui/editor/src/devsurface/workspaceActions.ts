import { currentSettings } from "../settings.js";
import { knownFace, namesTheSameProject } from "../documents.js";
import { agentDialogProbe } from "../agentdialog.js";
import type { DevSurfaceParts } from "../devsurfaceTypes.js";
import { cancelActiveWelcomeQueue } from "../welcomequeue.js";
import { dialogsUp, flag, type ActionMap } from "./shared.js";

export function createWorkspaceActions(parts: DevSurfaceParts): ActionMap {
  const { workspace, explorer, bridge } = parts;

  return {
    /*
     * Closing is a REQUEST, and saying otherwise is how this route lied for an afternoon.
     *
     * The host answers a close on a module with unsaved changes by asking the page to confirm,
     * and the tab stays until somebody answers. The first version reported `did: true, closed
     * Watcher` five times running while the tab never moved and a Save / Don't Save / Cancel box
     * stood on screen the whole time. A feature that reports its own success is reporting its
     * intent (lessons-2026-08-07, finding 14) and this was a fresh instance of it, in the very
     * route built to stop probes fooling themselves.
     */
    closeActive: () => {
      const before = workspace.activeDocument();
      if (!before) {
        return { did: false, detail: "nothing is active" };
      }

      workspace.closeActive();

      // WAITED FOR, because a synchronous answer here can only report the request. The close
      // crosses to the host and comes back either as the tab leaving or as a confirm box
      // standing, and neither has happened by the time this line runs. The `act` route awaits a
      // promise, so the honest answer is reachable; the first version returned immediately and
      // said `closed Watcher` five times over a tab that never moved.
      // The FACE too, as landed() compares it: a past-version tab or a designer tab beside its
      // module's code tab leaves the strip while a name-and-project check still finds the
      // code tab, and the close was reported as never answered (found in review, 2026-09-08).
      const held = () =>
        workspace
          .snapshot()
          .groups.some((group) =>
            group.tabs.some(
              (tab) =>
                tab.module === before.module &&
                tab.project === before.project &&
                (tab.face ?? undefined) === (before.face ?? undefined),
            ),
          );

      return (async () => {
        const deadline = Date.now() + 2000;
        let gone = 0;

        while (Date.now() < deadline) {
          await new Promise((wake) => setTimeout(wake, 50));

          // The DIALOG is checked first, and the tab's absence has to hold for two polls.
          // The two race: a close removes the tab locally before the host's confirm request
          // arrives, so a loop that took the tab's absence as the answer reported `closed`
          // with a Save / Don't Save / Cancel box standing on screen (2026-08-07).
          const standing = dialogsUp();
          if (standing.length > 0) {
            return {
              did: false,
              detail: `close of ${before.module} is waiting on: ${standing.map((one) => one.title).join(", ")}`,
            };
          }

          gone = held() ? 0 : gone + 1;
          if (gone >= 2) {
            return { did: true, detail: `closed ${before.module}` };
          }
        }

        return {
          did: false,
          detail: `close of ${before.module} was asked for and nothing came back`,
        };
      })();
    },

    /**
     * Answers the unsaved-changes box the way a person would.
     *
     * Without this the only way past it was a synthesised click on a button found by its text,
     * which is the guessing this module exists to end. `answer` is save, discard, or cancel.
     */
    answerCloseConfirm: (args) => {
      const answer = String(args.answer ?? "discard").toLowerCase();
      const wanted = { save: "Save", discard: "Don't Save", cancel: "Cancel" }[answer];
      if (!wanted) {
        return { did: false, detail: `answer must be save, discard or cancel; got ${answer}` };
      }

      const button = [...document.querySelectorAll("#close-confirm-buttons button")].find(
        (one) => (one.textContent ?? "").trim() === wanted,
      ) as HTMLButtonElement | undefined;

      if (!button) {
        return { did: false, detail: "no unsaved-changes box is up" };
      }

      button.click();
      return { did: true, detail: `answered ${wanted}` };
    },

    /**
     * Shows a module, THROUGH THE PATH A TAB CLICK TAKES, and reports whether it landed.
     *
     * This used to call `workspace.reveal` and answer `did: true` regardless. Reveal shows a
     * document the page already holds and tells the host nothing, and the page holds a document
     * only for modules that have been activated, not for every tab in the strip. So against any
     * of the other open tabs it moved nothing and said it had: seven tabs open, one document
     * held, and `activate` cheerfully reporting "revealed Consumer" while the page, the surface
     * and the native pane all stayed on Helpers (2026-08-07).
     *
     * A tab click goes through `selectTab`, which shows it page-locally AND asks the host to
     * activate the native pane behind it. That is the state a developer's click leaves, so it is
     * the state this must leave too.
     *
     * The name is resolved against the open tabs the way every other act resolves one:
     * case-insensitively, project optional. `pickTab` takes an exact identity - as it should,
     * a tab IS its identity - but until 2026-08-13 this act passed the caller's bare name
     * straight through, so `activate` with no project missed every tab whose project was set
     * and answered did:false about a tab that was on screen. A tab click needs no project, so
     * the act must not either. A name two projects both hold falls to the shown project's
     * tab; with no tab there it is refused by name rather than resolved to whichever project
     * answers first, which is the same refusal the routes give an unmatched project.
     */
    activate: (args) => {
      const module = String(args.module ?? "");
      const project =
        args.project === undefined || args.project === null ? null : String(args.project);
      if (!module) {
        return { did: false, detail: "no module given" };
      }

      const wantedModule = module.toLowerCase();
      // The FACE is part of the identity: a form's code tab, designer tab and past-version
      // tabs share a name, and without this an activate could pick any. No face means the
      // code tab.
      const wantedFace = knownFace(typeof args.face === "string" ? args.face : undefined);
      const open = workspace.snapshot().groups.flatMap((group) => group.tabs);
      const matches = open.filter(
        (tab) =>
          tab.module.toLowerCase() === wantedModule &&
          (project === null || namesTheSameProject(tab.project, project)) &&
          (tab.face ?? undefined) === wantedFace,
      );

      if (matches.length === 0) {
        // SAY WHICH HALF MISSED. Listing every open tab after "no tab answers to Massive" names
        // Massive among them whenever the project was the mismatch, which reads as the surface
        // contradicting itself and sends the caller looking at the wrong argument.
        const byName = open.filter((tab) => tab.module.toLowerCase() === wantedModule);
        if (byName.length > 0 && project !== null) {
          const elsewhere = [...new Set(byName.map((tab) => tab.project ?? "?"))].join(", ");
          return {
            did: false,
            detail: `${module} is open, but in ${elsewhere}, not in ${project}`,
          };
        }

        if (byName.length > 0 && wantedFace !== undefined) {
          const faceLabel =
            wantedFace === "pq" ? "Power Query" : wantedFace === "design" ? "designer" : wantedFace;
          return { did: false, detail: `${module} is open, but no ${faceLabel} tab for it is` };
        }

        const strip = open.map((tab) => tab.label).join(", ");
        return {
          did: false,
          detail: `no open tab answers to ${module}${project === null ? "" : ` in ${project}`}; open: ${strip.length > 0 ? strip : "nothing"}`,
        };
      }

      let picked = matches[0]!;
      if (matches.length > 1) {
        const shownProject = workspace.activeDocument()?.project ?? "";
        const inShown = matches.find((tab) => namesTheSameProject(tab.project, shownProject));
        if (!inShown) {
          return {
            did: false,
            detail: `${matches.length} projects hold an open ${module} and none is the shown project's; pass project`,
          };
        }
        picked = inShown;
      }

      const pickedFace = knownFace(picked.face);
      workspace.pickTab({
        module: picked.module,
        project: picked.project,
        ...(pickedFace ? { face: pickedFace } : {}),
      });

      /*
       * AWAITED, because the outcome is not synchronous the first time.
       *
       * A module whose text the page has never held is shown only once the host answers with the
       * document, so a check taken immediately reads the module that was there before. Measured:
       * the first visit to each of three modules reported did=false while all three had in fact
       * arrived a moment later, and the second visit reported did=true because by then the page
       * already held it (2026-08-07).
       *
       * The same shape `closeActive` and `format` use: report what actually happened, having
       * waited for it to happen. The whole identity is compared, not the name: with the same
       * name open from two projects, a name-only check would call the wrong project's tab
       * success.
       */
      const landed = () => {
        const active = workspace.activeDocument();
        return (
          active !== null &&
          active.module.toLowerCase() === picked.module.toLowerCase() &&
          (active.project ?? "").toLowerCase() === (picked.project ?? "").toLowerCase() &&
          (active.face ?? undefined) === (picked.face ?? undefined)
        );
      };

      return (async () => {
        const deadline = Date.now() + 4000;
        while (Date.now() < deadline) {
          if (landed()) {
            return { did: true, detail: `showing ${picked.module}` };
          }
          await new Promise((resolve) => setTimeout(resolve, 60));
        }

        const active = workspace.activeDocument();
        return {
          did: false,
          detail: `asked for ${module}; the page is showing ${active?.module ?? "nothing"}`,
        };
      })();
    },

    cycleTab: (args) => {
      const delta = Number(args.delta ?? 1);
      const landed = workspace.cycleTab(delta);
      return landed
        ? { did: true, detail: `moved to ${landed}` }
        : { did: false, detail: "nothing to cycle to" };
    },

    split: (args) => {
      const direction = args.direction === "down" ? "down" : "right";
      const before = workspace.groupCount();
      workspace.splitActive(direction);
      const after = workspace.groupCount();
      return after > before
        ? { did: true, detail: `split ${direction}, ${after} groups now` }
        : {
            did: false,
            detail: `could not split ${direction} (need at least 2 tabs in the active group)`,
          };
    },

    /** Closes an empty group a saved arrangement brought back: the close control on its strip. */
    closeEmptyGroup: (args) => {
      const index = args.index === undefined ? 0 : Number(args.index);
      return workspace.closeEmptyGroupAt(Number.isInteger(index) ? index : 0)
        ? { did: true, detail: `closed, ${workspace.groupCount()} group(s) now` }
        : { did: false, detail: "no empty group that may be closed" };
    },

    // The tree, through the same methods its rows reach, so a script exercises the code a click
    // exercises rather than a parallel path that can drift away from it.
    expandProject: (args) => {
      const project = String(args.project ?? "");
      const open = flag(args.open, true);
      return explorer.setProjectExpanded(project, open)
        ? { did: true, detail: `${project} ${open ? "expanded" : "collapsed"}` }
        : { did: false, detail: `no project named ${project}` };
    },

    unfoldModule: (args) => {
      const module = String(args.module ?? "");
      if (!module) {
        return { did: false, detail: "no module given" };
      }
      explorer.unfold(module, args.project === undefined ? undefined : String(args.project));
      return { did: true, detail: `toggled ${module}` };
    },

    /**
     * Picks the explorer's layout the way its tabs do: `act("explorerView", { view: "folders" })`.
     * A SETTINGS change, echoed by the host, so the tree has redrawn only once `ui.explorer.view`
     * says so - poll it rather than the reply.
     */
    explorerView: (args) => {
      const view = String(args.view ?? "");
      if (view !== "tree" && view !== "type" && view !== "folders") {
        return { did: false, detail: `view must be tree, type, or folders, not "${view}"` };
      }
      return parts.changeSetting("explorerView", view)
        ? {
            did: true,
            detail: `asked for the ${view} layout; ui.explorer.view says when it landed`,
          }
        : { did: false, detail: "explorerView is not a setting this page knows" };
    },

    /**
     * Picks how an unfolded module lists its members, through the header's own select:
     * `act("explorerSort", { sort: "kind" })`. A settings change like the layout's, so
     * `ui.explorer.sort` says when the tree has redrawn (#92).
     */
    explorerSort: (args) => {
      const sort = String(args.sort ?? "");
      if (sort !== "code" && sort !== "name" && sort !== "kind" && sort !== "visibility") {
        return { did: false, detail: `sort must be code, name, kind or visibility, not "${sort}"` };
      }
      const select = document.getElementById("explorer-sort") as HTMLSelectElement | null;
      if (!select) {
        return { did: false, detail: "the explorer's sort control is not on the page" };
      }
      select.value = sort;
      select.dispatchEvent(new Event("change", { bubbles: true }));
      return { did: true, detail: `asked for ${sort} order; ui.explorer.sort says when it landed` };
    },

    /**
     * The code window's Object and Procedure lists over the active editor (#101), read or picked
     * the way a click picks: `act("codeBar")` reads both lists, `act("codeBar", { object, procedure })`
     * picks - an event not handled yet asks the host to write its handler, as the native lists do.
     */
    codeBar: (args) => {
      const bar = workspace.activeCodeBar();
      if (!bar) {
        return { did: false, detail: "no code editor is showing" };
      }
      if (args.object === undefined) {
        return { did: true, detail: "the lists as they stand", data: bar.snapshot() };
      }
      const picked = bar.pick(
        String(args.object),
        args.procedure === undefined ? undefined : String(args.procedure),
      );
      return picked
        ? {
            did: true,
            detail: `picked ${String(args.object)}${args.procedure === undefined ? "" : ` / ${String(args.procedure)}`}`,
            data: bar.snapshot(),
          }
        : { did: false, detail: "no such entry in the lists", data: bar.snapshot() };
    },

    /**
     * Opens or shuts a folder row the way a click does: `act("expandFolder", { project, path,
     * open })`. The folder exists whether or not the folder layout is showing, so a script can
     * arrange the folders and then switch to them.
     */
    expandFolder: (args) => {
      const project = String(args.project ?? "");
      const path = String(args.path ?? "");
      const open = flag(args.open, true);
      return explorer.setFolderExpanded(project, path, open)
        ? { did: true, detail: `${project}: ${path} ${open ? "expanded" : "collapsed"}` }
        : { did: false, detail: `no folder ${path} in ${project}` };
    },

    /**
     * Opens or shuts a Type view bucket row the way a click does:
     * `act("expandTypeGroup", { project, group, open })` (#631).
     */
    expandTypeGroup: (args) => {
      const project = String(args.project ?? "");
      const group = String(args.group ?? "");
      const open = flag(args.open, true);
      return explorer.setTypeGroupExpanded(project, group, open)
        ? { did: true, detail: `${project}: ${group} ${open ? "expanded" : "collapsed"}` }
        : { did: false, detail: `no type group ${group} in ${project}` };
    },

    /**
     * Right-clicks a row of the tree and reports the menu it produced.
     *
     * Through the DOM, and deliberately: the menu hangs off a `contextmenu` listener on the tree,
     * so there is no method behind it to call. A real event on the real row is the only thing that
     * exercises what a right-click exercises - which row was marked, which project the menu was
     * told about, which items the component's class earns.
     *
     * `module` names a component row; `project` alone names a project row, and narrows a
     * component row when the same name lives in two open books. Matching is case-insensitive,
     * because the editor unifies identifier case and the name a caller has may not be the spelling
     * the tree is showing.
     */
    treeMenu: (args) => {
      const module = args.module === undefined ? "" : String(args.module);
      const project = args.project === undefined ? "" : String(args.project);
      const same = (a: string | undefined, b: string): boolean =>
        (a ?? "").toLowerCase() === b.toLowerCase();

      if (!module && !project) {
        return { did: false, detail: "name a module or a project" };
      }

      const row = module
        ? [...document.querySelectorAll<HTMLElement>("[data-component]")].find(
            (one) =>
              same(one.dataset.component, module) &&
              (!project || same(one.dataset.inProject, project)),
          )
        : [...document.querySelectorAll<HTMLElement>("[data-project]")].find((one) =>
            same(one.dataset.project, project),
          );

      if (!row) {
        return {
          did: false,
          detail: module
            ? `the tree has no row for ${module}${project ? ` in ${project}` : ""}` +
              " (an unexpanded project has no rows)"
            : `the tree has no row for the project ${project}`,
        };
      }

      const box = row.getBoundingClientRect();
      row.dispatchEvent(
        new MouseEvent("contextmenu", {
          bubbles: true,
          cancelable: true,
          clientX: Math.round(box.left + 8),
          clientY: Math.round(box.top + box.height / 2),
        }),
      );

      const labels = [...document.querySelectorAll(".menu-dropdown .menu-item")].map((one) =>
        (one.textContent ?? "").trim(),
      );

      return labels.length > 0
        ? { did: true, detail: labels.join(" | ") }
        : { did: false, detail: `right-clicking ${module || project} opened no menu` };
    },

    /**
     * Renames a module and everything that names it, the way the tree's Rename does.
     *
     * THE ONE STATE-CHANGING PRODUCT ACTION THAT NOTHING COULD DRIVE. It spans modules, it has an
     * engine behind it, and until now the only way to reach it was a person typing into
     * `window.prompt`, which no probe can answer. `component?action=rename` is not the same
     * operation: that is the fixture primitive, the bare `VBComponent.Name` setter, and it leaves
     * every reference to the old name pointing at a module that no longer answers to it.
     *
     * The prompt is the only thing skipped, because the prompt is where the human's answer comes
     * from. Everything after it is the code the menu item runs.
     *
     * Answers what the host answered: how many mentions were replaced, in how many modules, or the
     * refusal in the words the rename box would have shown.
     */
    renameModule: async (args) => {
      const module = String(args.module ?? "");
      const newName = String(args.newName ?? "");
      if (!module || !newName) {
        return { did: false, detail: "renameModule needs module and newName" };
      }

      const project =
        args.project === undefined || args.project === null ? null : String(args.project);

      const answer = await bridge.requestModuleRename(module, project, newName);
      if (answer.refused) {
        return { did: false, detail: answer.refused };
      }

      return {
        did: true,
        detail:
          `renamed ${module} to ${newName}: ${answer.replaced} mention(s) in ` +
          `${answer.modules.length} module(s) [${answer.modules.join(", ")}]`,
      };
    },

    /**
     * Presses a project row's plus and reports the menu it opened.
     *
     * The plus is hidden until the row is hovered, and CSS :hover cannot be provoked from script,
     * so a probe reaching for it by pointer has to move a real mouse. It is a real button and the
     * tree listens for a real click, so this presses it directly: the reveal is a presentation
     * rule and pressing a control that is styled invisible still runs everything pressing it runs.
     * Whether it becomes VISIBLE on hover is a separate question and belongs to a probe that can
     * move a pointer.
     */
    treeAdd: (args) => {
      const project = String(args.project ?? "");
      if (!project) {
        return { did: false, detail: "no project given" };
      }

      const plus = [...document.querySelectorAll<HTMLElement>("[data-add-project]")].find(
        (one) => (one.dataset.addProject ?? "").toLowerCase() === project.toLowerCase(),
      );

      if (!plus) {
        return { did: false, detail: `the tree has no row for the project ${project}` };
      }

      plus.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true }));

      const labels = [...document.querySelectorAll(".menu-dropdown .menu-item")].map((one) =>
        (one.textContent ?? "").trim(),
      );

      return labels.length > 0
        ? { did: true, detail: labels.join(" | ") }
        : { did: false, detail: `the plus on ${project} opened no menu` };
    },

    /**
     * Opens the surface's own menu - the wrench at the head of the toolbar - and reports it.
     *
     * Its items come from the HOST, so unlike every other menu on this surface it is not there the
     * moment the button is pressed. Awaited rather than slept on, and reported empty rather than
     * reported as nothing when the host does not answer, because "the menu is empty" and "the menu
     * never arrived" are different failures.
     */
    menuBar: async () => {
      const button = document.querySelector<HTMLElement>("#menubar .menu-top");
      if (!button) {
        return { did: false, detail: "the surface has no menu" };
      }

      const options = { bubbles: true, cancelable: true };
      button.dispatchEvent(new PointerEvent("pointerdown", options));
      button.dispatchEvent(new PointerEvent("pointerup", options));

      const items = () =>
        [...document.querySelectorAll(".menu-dropdown .menu-item")].map((one) =>
          (one.textContent ?? "").trim(),
        );

      for (let waited = 0; items().length === 0 && waited < 3000; waited += 25) {
        await new Promise((settle) => {
          setTimeout(settle, 25);
        });
      }

      const labels = items();
      return labels.length > 0
        ? { did: true, detail: labels.join(" | ") }
        : { did: false, detail: "the menu opened and the host sent no items in 3s" };
    },

    /**
     * Chooses an item of the open context menu by its label.
     *
     * On `pointerup`, which is what the menu listens for. A synthesised `click` lands on nothing
     * and reports having worked, the same trap as every other control in this product that arms
     * on a pointer event rather than on click.
     */
    chooseMenuItem: (args) => {
      const label = String(args.label ?? "");
      if (!label) {
        return { did: false, detail: "no label given" };
      }

      const rows = [...document.querySelectorAll<HTMLElement>(".menu-dropdown .menu-item")];
      if (rows.length === 0) {
        return { did: false, detail: "no context menu is open" };
      }

      // Prefix rather than equality: a destructive item wears a trailing ellipsis to say it will
      // ask first, and a caller should not have to spell the character to reach it.
      const wanted = rows.find((one) => {
        const text = (one.textContent ?? "").trim();
        return text === label || text.replace(/\.+$/, "") === label.replace(/\.+$/, "");
      });

      if (!wanted) {
        return {
          did: false,
          detail:
            `no item named ${label}; the menu offers ` +
            rows.map((one) => (one.textContent ?? "").trim()).join(" | "),
        };
      }

      if (wanted.classList.contains("disabled")) {
        return { did: false, detail: `${label} is disabled` };
      }

      wanted.dispatchEvent(
        new PointerEvent("pointerdown", { bubbles: true, cancelable: true, button: 0 }),
      );
      wanted.dispatchEvent(
        new PointerEvent("pointerup", { bubbles: true, cancelable: true, button: 0 }),
      );
      return { did: true, detail: `chose ${(wanted.textContent ?? "").trim()}` };
    },

    /**
     * Answers the box that asks before a component is removed. `answer` is remove or cancel.
     *
     * Its own action rather than a generic button-clicker, so a script cannot delete a module by
     * naming a button that happened to move. Cancel is what an unrecognised answer gets.
     */
    answerRemoveConfirm: (args) => {
      const answer = String(args.answer ?? "cancel").toLowerCase();
      const wanted = {
        remove: "Remove",
        export: "Export and Remove",
        exportandremove: "Export and Remove",
        cancel: "Cancel",
      }[answer];
      if (!wanted) {
        return { did: false, detail: `answer must be remove, export, or cancel; got ${answer}` };
      }

      const button = [...document.querySelectorAll("#remove-confirm-buttons button")].find(
        (one) => (one.textContent ?? "").trim() === wanted,
      ) as HTMLButtonElement | undefined;

      if (!button) {
        return { did: false, detail: "no remove-component box is up" };
      }

      button.click();
      return { did: true, detail: `answered ${wanted}` };
    },

    /**
     * Opens the settings dialog, or with `key` and `value`, changes one setting through the page.
     *
     * Bare, it is the wrench's Settings item. With arguments it is what a control in that dialog
     * does when the developer touches it, which is a genuinely different path from the `settings`
     * ROUTE: the route replaces one field of the stored settings on the host side, the page posts
     * the whole object as it believes it to be. Only the second one can drop a field, and for
     * months it dropped syncEngine on every change.
     */
    settings: (args) => {
      const key = args.key === undefined ? null : String(args.key);
      if (key === null) {
        parts.openSettings();
        return { did: true, detail: "settings dialog opened" };
      }

      const raw = String(args.value ?? "");
      const value =
        raw === "true"
          ? true
          : raw === "false"
            ? false
            : Number.isNaN(Number(raw))
              ? raw
              : Number(raw);

      return parts.changeSetting(key, value)
        ? { did: true, detail: `posted ${key}=${String(value)} the way the dialog does` }
        : {
            did: false,
            detail: `${key} is not a setting; try ${Object.keys(currentSettings()).join(", ")}`,
          };
    },

    sponsors: () => {
      parts.openSponsors();
      return { did: true, detail: "sponsor dialog opened" };
    },

    codeStyle: () => {
      parts.openCodeStyle();
      return { did: true, detail: "code style dialog opened" };
    },

    /**
     * The update dialog: `act("update")` opens it as the wrench's Check for updates does, and
     * `act("update", {button: "install"})` presses one of its buttons by action name - check,
     * install, notes, skip, cancel or close - through the button's own click, which is the path
     * a developer's pointer takes. The host's `update` route is the other half: it answers the
     * state the card draws, and the same actions without the card.
     */
    update: (args) =>
      parts.updateDialog(args.button === undefined ? undefined : String(args.button)),

    /**
     * Presses a lens above a procedure: `act("lens", {line: 12, title: "Run test"})`. The line is
     * the procedure's header line, and the title is what the lens says, or part of it -
     * "references" finds "3 references". It is pressed on the drawn anchor, through the editor's
     * own pointer handling, so what runs is whatever the editor wired to that anchor; a lens that
     * is planned and not drawn cannot be pressed, and `ui.lenses` says which are which.
     */
    lens: (args) => {
      const line = Number(args.line);
      const title = String(args.title ?? "");
      if (!Number.isInteger(line) || line < 1 || !title) {
        return {
          did: false,
          detail: "pass line (the procedure's header line) and title (what the lens says)",
        };
      }

      return parts.lenses.press(workspace.activeEditor(), line, title);
    },

    /**
     * Presses a toolbar command by id: `act("toolbar", {command: "openSync"})`.
     *
     * The strip is where thirty commands live and nothing could reach any of them. `press` is a
     * keyboard key and the shim's `command` route is the NATIVE editor's command by name, so the
     * only way to the Object Browser, the sync dialog, the Panes menu or Help was to find the
     * element by its data-command attribute and click it - which three harness files did, and
     * which keeps passing after the button is renamed, disabled, or left out of the build.
     *
     * With no argument it answers the strip's contents instead, which is the other half of the
     * same question: a command that is not there cannot be pressed, and menu-bar.mjs was reading
     * the DOM to find that out.
     */
    toolbar: (args) => {
      // `{group}` opens a command group as a hover does and answers its rows, the read side of a
      // grouped command; `{command}` presses one through its group the same way.
      if (args.group !== undefined) {
        const opened = parts.openToolbarGroup(String(args.group));
        return { did: opened.did, detail: opened.detail, data: { rows: opened.rows } };
      }

      const wanted = args.command === undefined ? null : String(args.command);
      if (wanted === null) {
        const shown = parts.toolbarCommands();
        return {
          did: true,
          detail: `${shown.length} command(s) on the strip`,
          data: { commands: shown },
        };
      }

      return parts.pressToolbar(wanted);
    },

    /**
     * Drives the agent card: `{press}` clicks a named control (toggle, copy, close). `ui.agent`
     * is the read side and carries the instruction text as it stands.
     *
     * THE TOGGLE IS A REAL SWITCH, not a rehearsal - pressing it opens or shuts the api door for
     * this session and writes the choice to the settings file, exactly as a developer's click
     * does. A check that drives it is changing the machine's state, which is the point: there is
     * no other way to prove the door actually moves.
     */
    agentCard: (args) => {
      const card = agentDialogProbe();
      if (!card) {
        return { did: false, detail: "the agent card is not open; use command openAgent first" };
      }

      if (args.press !== undefined) {
        const control = String(args.press);
        return card.press(control)
          ? { did: true, detail: `${control} pressed` }
          : { did: false, detail: `no control named ${control}; use toggle, copy or close` };
      }

      return { did: false, detail: "nothing asked; pass press=toggle|copy|close" };
    },

    // Every page dialog closes on Escape, and none of them expose a handle. This is the one
    // action that has to go through the DOM, and it goes through the key the user would press.
    closeDialogs: () => {
      cancelActiveWelcomeQueue();
      const up = dialogsUp();
      if (up.length === 0) {
        return { did: false, detail: "no dialog is up" };
      }
      for (const _ of up) {
        document.dispatchEvent(
          new KeyboardEvent("keydown", {
            key: "Escape",
            code: "Escape",
            bubbles: true,
            cancelable: true,
          }),
        );
      }
      return { did: true, detail: `escaped ${up.map((one) => one.title).join(", ")}` };
    },

    /**
     * Docks a pane on a side, THROUGH THE METHOD A DROP CALLS.
     *
     * The docking gestures had no coverage of any kind: `layout()` reported the arrangement and
     * `resetLayout()` restored it, and nothing in between could move a thing, so the surface was
     * drivable only by hand. Synthesising the drag was never the answer: the drop arms on
     * pointerdown and completes on pointerup against a compass that follows the pointer, so a
     * synthetic sequence would test the synthesiser.
     *
     * Answers the arrangement afterwards, so a caller can see where the pane landed rather than
     * having to ask separately.
     */
    dock: (args) => {
      const pane = String(args.pane ?? args.name ?? "");
      const side = String(args.side ?? args.to ?? "");

      if (!pane) {
        return { did: false, detail: 'no pane given; pass pane: "Immediate"' };
      }

      if (side !== "left" && side !== "right" && side !== "top" && side !== "bottom") {
        return {
          did: false,
          detail: `side must be left, right, top or bottom; got ${JSON.stringify(side)}`,
        };
      }

      const moved = parts.panes.moveTo(pane, side);
      return moved
        ? { did: true, detail: `${pane} docked ${side}`, data: { pane, side } }
        : { did: false, detail: `no pane named ${pane}` };
    },

    /** Opens or drives the Language Welcome / Select Language modal (#438). */
    languageDialog: (args) => {
      if (!parts.languageDialogState()) {
        parts.openLanguageDialog();
      }
      const selectCode = typeof args.select === "string" ? args.select.trim() : null;
      if (selectCode) {
        const select = document.getElementById(
          "language-welcome-select",
        ) as HTMLSelectElement | null;
        if (!select) {
          return { did: false, detail: "language-welcome-select is not mounted" };
        }
        select.value = selectCode;
        select.dispatchEvent(new Event("change", { bubbles: true }));
      }
      if (args.dontShowAgain !== undefined) {
        const checkbox = document.getElementById(
          "language-welcome-dismiss",
        ) as HTMLInputElement | null;
        if (checkbox) {
          checkbox.checked = flag(args.dontShowAgain, false);
          checkbox.dispatchEvent(new Event("change", { bubbles: true }));
        }
      }
      const press = typeof args.press === "string" ? args.press.trim().toLowerCase() : "";
      if (press === "apply") {
        const btn = document.getElementById("language-welcome-apply") as HTMLButtonElement | null;
        if (!btn) {
          return { did: false, detail: "language-welcome-apply is not mounted" };
        }
        btn.click();
        return { did: true, detail: "applied language dialog" };
      }
      if (press === "close" || press === "cancel") {
        const btn = document.getElementById("language-welcome-cancel") as HTMLButtonElement | null;
        if (!btn) {
          return { did: false, detail: "language-welcome-cancel is not mounted" };
        }
        btn.click();
        return { did: true, detail: "closed language dialog" };
      }
      return { did: true, detail: "language dialog open", data: parts.languageDialogState() };
    },

    /** Opens or drives the Code Style Welcome modal (#570). */
    codeStyleWelcome: (args) => {
      if (!parts.codeStyleWelcomeState()) {
        parts.openCodeStyleWelcome();
      }
      if (args.dontShowAgain !== undefined) {
        const checkbox = document.getElementById(
          "codestyle-welcome-dismiss",
        ) as HTMLInputElement | null;
        if (checkbox) {
          checkbox.checked = flag(args.dontShowAgain, false);
          checkbox.dispatchEvent(new Event("change", { bubbles: true }));
        }
      }
      const press = typeof args.press === "string" ? args.press.trim().toLowerCase() : "";
      if (press === "open") {
        const btn = document.getElementById("codestyle-welcome-open") as HTMLButtonElement | null;
        if (!btn) {
          return { did: false, detail: "codestyle-welcome-open is not mounted" };
        }
        btn.click();
        return { did: true, detail: "opened Code Style from welcome dialog" };
      }
      if (press === "close" || press === "cancel") {
        const btn = document.getElementById(
          "codestyle-welcome-close-btn",
        ) as HTMLButtonElement | null;
        if (!btn) {
          return { did: false, detail: "codestyle-welcome-close-btn is not mounted" };
        }
        btn.click();
        return { did: true, detail: "closed Code Style welcome dialog" };
      }
      return {
        did: true,
        detail: "Code Style welcome dialog open",
        data: parts.codeStyleWelcomeState(),
      };
    },
  };
}
