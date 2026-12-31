import { colourPickerState, pickColour } from "../colourpicker.js";
import { changesPaneProbe } from "../changespane.js";
import { scmPaneProbe } from "../scmpane.js";
import { syncDialogProbe } from "../syncdialog.js";
import type { ActResult, DevSurfaceParts } from "../devsurfaceTypes.js";
import type { ActionMap } from "./shared.js";

export function createPaneActions(parts: DevSurfaceParts): ActionMap {
  const { workspace, designer } = parts;

  return {
    /**
     * Drives the Changes pane through its own controls: `{press}` clicks a named button (refresh,
     * snapshot, accept, or rail for the full-size card's own show-and-hide), `{round, module}`
     * opens one module's comparison exactly as clicking its row does, `{file}` points the pane at
     * another open file, and `{expand}` shows the comparison full size or closes it. `ui.changes`
     * is the read side, and carries `full`, `fullChoices`, `railUp`, `railWidth`, and
     * `behind` - whether the host has recorded changes since these counts were read.
     *
     * `{round, module, in: "full"}` clicks the row in the FULL-SIZE card's rail instead of the
     * pane's list. Two controls onto the same comparison, so a check that drove one has not said
     * anything about the other.
     *
     * `{round, module, gesture: "double"}` double-clicks the row, which opens it full size. Sent
     * as a click THEN a dblclick, in that order, because that is what the row's two listeners see
     * from a mouse - a lone dblclick would exercise a path no developer can take.
     *
     * There is no revert here because there is none in the pane: the log shows, and writing is
     * done through `module`, where it lands in the log like any other write.
     */
    changesPane: (args) => {
      const pane = changesPaneProbe();
      if (!pane) {
        return { did: false, detail: "the Changes pane has not been built yet" };
      }

      if (args.press !== undefined) {
        const control = String(args.press);
        return pane.press(control)
          ? { did: true, detail: `${control} pressed` }
          : {
              did: false,
              detail: `no control named ${control}; use refresh, snapshot, accept, reject or rail`,
            };
      }

      if (args.summaryRow !== undefined) {
        const module = String(args.summaryRow);
        return pane.summaryRow(module)
          ? { did: true, detail: `summary row ${module} clicked` }
          : {
              did: false,
              detail: `the summary list shows no row for ${module} - press summary first`,
            };
      }

      if (args.restore !== undefined) {
        // The pane's own gesture: the row's Restore control (or the full card's, when a module
        // is named) and then the confirm its modal raises - so a suite that drives this proves
        // the buttons, not merely the route they share a worker with.
        const round = Number(args.restore);
        const module = args.module === undefined ? undefined : String(args.module);
        return pane.restore(round, module)
          ? {
              did: true,
              detail: `restore pressed and confirmed for round ${round}${module ? ` (${module})` : ""}`,
            }
          : {
              did: false,
              detail: module
                ? "no full-size comparison is up to restore from - open one first"
                : `no closed round ${round} offers a restore control`,
            };
      }

      if (args.module !== undefined) {
        const module = String(args.module);
        const round = Number(args.round ?? 0);
        const where = String(args.in ?? "pane") === "full" ? "full" : "pane";
        const gesture = String(args.gesture ?? "click") === "double" ? "double" : "click";
        return pane.show(round, module, where, gesture)
          ? {
              did: true,
              detail:
                `${gesture === "double" ? "double-clicked" : "showing"} ${module}` +
                ` from round ${round}, from the ${where}`,
            }
          : { did: false, detail: `the ${where} has no row for ${module} in round ${round}` };
      }

      if (args.file !== undefined) {
        const file = String(args.file);
        return pane.chooseFile(file)
          ? { did: true, detail: `pointed at ${file} through the select's own change` }
          : { did: false, detail: `${file} is not one of the open files the pane was given` };
      }

      if (args.expand !== undefined) {
        const open = args.expand !== false && args.expand !== "false";
        return pane.expand(open)
          ? {
              did: true,
              detail: open ? "the comparison is up full size" : "the comparison was closed",
            }
          : {
              did: false,
              detail: open ? "there is no comparison on screen to show" : "nothing was up",
            };
      }

      return {
        did: false,
        detail:
          "nothing asked; pass press, file, expand, or module (with round, and in=full for the card's rail)",
      };
    },

    /**
     * Drives the Source Control pane through its own controls, so a suite proves the pane and
     * not merely the route it shares a brain with: `{press}` clicks a named button (refresh,
     * commit, undo, export, import, fetch, pull, push, blame, init, abort, browse, use,
     * identity, remote, open, restore - the last presses the confirm too), `{file}` points it at
     * another open file through the select's own change, `{tick, on}` ticks a Changes row,
     * `{message}` types the commit message, `{module}` opens a row's comparison, `{commit}`
     * opens a commit (with `{module}` as well, a file under it), `{branch}` picks a branch
     * through the select, which is a checkout, `{create}` makes one through the select's New
     * branch... entry and the card it raises, `{name, email}` types the identity, `{url}` types
     * the remote URL the remote press then attaches, and `{width}` puts the divider where a
     * drag to that many pixels would leave it. `ui.scm` is the read side.
     */
    scmPane: (args) => {
      const pane = scmPaneProbe();
      if (!pane) {
        return { did: false, detail: "the Source Control pane has not been built yet" };
      }

      if (args.press !== undefined) {
        const control = String(args.press);
        return pane.press(control)
          ? { did: true, detail: `${control} pressed` }
          : {
              did: false,
              detail:
                `no control named ${control} is on screen and enabled; use refresh, commit, undo, export, ` +
                "import, fetch, pull, push, blame, init, abort, browse, use, identity, remote, open or restore",
            };
      }

      if (args.file !== undefined) {
        const file = String(args.file);
        return pane.chooseFile(file)
          ? { did: true, detail: `pointed at ${file} through the select's own change` }
          : { did: false, detail: `${file} is not one of the open files the pane was given` };
      }

      if (args.tick !== undefined) {
        const module = String(args.tick);
        const on = args.on !== false && args.on !== "false" && args.on !== 0 && args.on !== "0";
        return pane.tick(module, on)
          ? { did: true, detail: `${module} ${on ? "ticked" : "unticked"}` }
          : { did: false, detail: `no Changes row for ${module}` };
      }

      if (args.message !== undefined) {
        const text = String(args.message);
        return pane.setMessage(text)
          ? { did: true, detail: "message typed" }
          : {
              did: false,
              detail: "the message box is not on screen; there is no repository to commit to",
            };
      }

      if (args.commit !== undefined) {
        const short = String(args.commit);
        if (args.module !== undefined) {
          const module = String(args.module);
          return pane.showFile(short, module)
            ? { did: true, detail: `showing ${module} at ${short}` }
            : {
                did: false,
                detail: `no file ${module} is listed under commit ${short}; open the commit first`,
              };
        }

        return pane.openCommit(short)
          ? { did: true, detail: `commit ${short} clicked` }
          : { did: false, detail: `no commit ${short} in the history` };
      }

      if (args.module !== undefined) {
        const module = String(args.module);
        return pane.show(module)
          ? { did: true, detail: `showing ${module} against the branch head` }
          : { did: false, detail: `no Changes row for ${module}` };
      }

      if (args.branch !== undefined) {
        const branch = String(args.branch);
        return pane.chooseBranch(branch)
          ? { did: true, detail: `${branch} picked through the select, which is a checkout` }
          : {
              did: false,
              detail: `${branch} is not a branch the select offers, or the select is disabled`,
            };
      }

      if (args.create !== undefined) {
        const name = String(args.create);
        return pane.createBranch(name)
          ? {
              did: true,
              detail: `New branch... picked and ${name} typed into its card, and Create pressed`,
            }
          : {
              did: false,
              detail: "the branch select is not usable in this state; the repository must be ready",
            };
      }

      if (args.name !== undefined || args.email !== undefined) {
        return pane.setIdentity(String(args.name ?? ""), String(args.email ?? ""))
          ? { did: true, detail: "identity typed; press identity to save it" }
          : { did: false, detail: "the identity inputs are not on screen" };
      }

      if (args.url !== undefined) {
        return pane.setRemoteUrl(String(args.url))
          ? { did: true, detail: "remote URL typed; press remote to attach it" }
          : { did: false, detail: "the remote line is not on screen; the repository is not ready" };
      }

      if (args.width !== undefined) {
        return pane.resizeList(Number(args.width))
          ? {
              did: true,
              detail: `the rows take ${pane.state().listWidth}px, as a drag of the divider there would leave them`,
            }
          : {
              did: false,
              detail:
                "width must be a number of pixels, and the pane must be on screen to measure against",
            };
      }

      return {
        did: false,
        detail:
          "nothing asked; pass press, file, tick (with on), message, module, commit (with module for a file), " +
          "branch, create, name and email, url, or width",
      };
    },

    /**
     * Drives the OPEN sync dialog through its own controls: `{press}` clicks a named button
     * (apply, close, all, none, export, import), `{tick, on}` a row's checkbox by file name,
     * `{folder}` types the path through the input's own change event, and `{project}` points it
     * at another open project through the select's own change event. `ui.sync` is the read side,
     * and it carries `project` and `projects` so a driver can see the choice as well as make it.
     * Before this pair, driving the dialog meant querySelector against its private DOM from a
     * harness file, which tests the selector as much as the dialog.
     */
    syncDialog: (args) => {
      const dialog = syncDialogProbe();
      if (!dialog) {
        return {
          did: false,
          detail: 'the sync dialog is not open; act("toolbar", {command: "openSync"}) summons it',
        };
      }

      if (args.press !== undefined) {
        const control = String(args.press);
        return dialog.press(control)
          ? { did: true, detail: `${control} pressed` }
          : {
              did: false,
              detail: `no control named ${control}; use apply, close, all, none, export or import`,
            };
      }

      if (args.tick !== undefined) {
        const file = String(args.tick);
        const on = args.on !== false && args.on !== "false";
        return dialog.tick(file, on)
          ? { did: true, detail: `${file} ${on ? "ticked" : "unticked"}` }
          : { did: false, detail: `no row named ${file}` };
      }

      if (args.folder !== undefined) {
        dialog.setFolder(String(args.folder));
        return { did: true, detail: "folder set through the input's own change" };
      }

      if (args.project !== undefined) {
        const name = String(args.project);
        return dialog.chooseProject(name)
          ? { did: true, detail: `pointed at ${name} through the select's own change` }
          : { did: false, detail: `${name} is not one of the open projects the dialog was given` };
      }

      return { did: false, detail: "nothing asked; pass press, tick (with on), folder or project" };
    },

    /**
     * Edits a row of the Properties panel, the way touching its control does.
     *
     * **THIS CHANGES REAL COMPONENT STATE.** The panel is a view over the object model's own
     * property bag, and the host applies the write immediately: `(Name)` renames the component,
     * and a worksheet's rows are the worksheet's. There is no undo behind it.
     *
     * The panel shows whichever component is selected, so `act("selectComponent")` or a click in
     * the tree comes first; `ui.properties` says which one is up.
     */
    editProperty: (args) => {
      const name = String(args.name ?? "").trim();
      const value = args.value === undefined ? null : String(args.value);

      if (!name || value === null) {
        return { did: false, detail: "editProperty needs name and value" };
      }

      const shown = parts.properties();
      if (!shown.component) {
        return { did: false, detail: "no component is selected, so the panel is showing nothing" };
      }

      if (!parts.editProperty(name, value)) {
        const writable = shown.rows.filter((row) => row.writable).map((row) => row.name);
        return {
          did: false,
          detail:
            `${shown.component} has no writable property named ${name}; it offers ` +
            (writable.length > 0 ? writable.join(", ") : "none"),
        };
      }

      /*
       * A ROW ON A DESIGNER TAB IS ANSWERED FROM THE DOCUMENT, because no host answer is coming.
       *
       * Those edits stopped going to the host on 2026-08-17 (task #68): the panel now writes the
       * tab's document and Ctrl+S applies it, which is what gives them an undo step. This waited
       * for the host's republish regardless, so it sat out its two seconds and then called every
       * one of them refused - a verdict about a round trip that no longer happens. The document
       * IS the outcome here, so the document is what gets read back.
       */
      const active = workspace.activeDocument();
      const owning =
        active?.face === "design" ? designer.viewFor(active.module, active.project ?? null) : null;
      if (owning?.spells(shown.component, name)) {
        const spelled = new RegExp(
          `\\b${name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}\\s*=\\s*"([^"]*)"`,
          "i",
        );
        const held = spelled.exec(owning.markupText())?.[1] ?? null;
        return {
          did: true,
          detail:
            held === null
              ? `${shown.component}.${name} is at its default, so the document leaves it unspoken`
              : `${shown.component}.${name} is ${JSON.stringify(held)} in the document; Ctrl+S applies it`,
        };
      }

      // AND THE HOST'S ANSWER, not the page's request.
      //
      // The controls post the edit and do not wait; the host applies it, and on a refusal - an
      // illegal identifier, a property the object model will not take - it says so and republishes
      // the row with the value it still holds. So the panel is right a moment later and an act
      // that returned here would have reported every refused write as a success. It did, for the
      // first twenty minutes this existed, and the suite caught it: "set to 'not a legal name'"
      // for a name VBA cannot hold.
      // WAITING FOR THE HOST'S REPUBLISH, not for the row to hold what we just put in it. The
      // control sets the row as it posts, the way a responsive control does, so reading the value
      // back proves only that we asked. `round` changes when the host answers - applied or
      // refused, it republishes either way - and only then is the value worth comparing.
      const asked = shown.round;

      // A REFUSAL IS THE HOST SAYING SO, not the row failing to echo the request back.
      //
      // This compared the republished value against the text that was sent, which held only
      // while the panel showed values in exactly the spelling a caller typed. It does not any
      // more: a property whose type library names its values answers `fmCycleAllForms` to a
      // written `0`, and the honest write read as a refusal for two seconds and then lied
      // (2026-08-15). The host complains through the status line when it will not take a
      // value, so the notice is the signal - and the detail reports what the row HOLDS, which
      // is the answer the caller actually wanted.
      const saidBefore = parts.statusNotice();

      const settled = (): Promise<ActResult> =>
        new Promise((answer) => {
          const deadline = Date.now() + 2000;

          const look = (): void => {
            const now = parts.properties();
            const row = now.rows.find((one) => one.name.toLowerCase() === name.toLowerCase());
            const said = parts.statusNotice();

            if (now.round !== asked && (said === saidBefore || !said)) {
              answer({
                did: true,
                detail: `${now.component}.${row?.name ?? name} is ${JSON.stringify(row?.value ?? value)}`,
              });
              return;
            }

            if (Date.now() >= deadline) {
              const said = parts.statusNotice();
              answer({
                did: false,
                detail:
                  `${shown.component}.${name} was refused; it holds ` +
                  `${JSON.stringify(row?.value ?? null)}` +
                  (said ? `. The surface said: ${said}` : ""),
              });
              return;
            }

            setTimeout(look, 60);
          };

          look();
        });

      return settled();
    },

    /**
     * The colour picker, through the swatch and the swatch's own click. `property` names the
     * row, and `choose` - a `#rrggbb` from the palette or a system colour's NAME - presses that
     * choice; without it the picker is left standing, which is how a probe reads what it offers.
     *
     * The picker is a page widget over a host value, so this act stops at the page: the write it
     * causes is an ordinary property edit, and `editProperty`'s own wait is what proves the host
     * took it.
     */
    colourPicker: (args) => {
      const property = typeof args.property === "string" ? args.property : null;
      const choose = typeof args.choose === "string" ? args.choose : null;

      if (property) {
        const swatch = document.querySelector<HTMLElement>(
          `.prop-row[data-property="${CSS.escape(property)}"] .prop-swatch`,
        );
        if (!swatch) {
          const shown = parts.properties();
          const colours = shown.rows.filter((row) => row.swatch).map((row) => row.name);
          return {
            did: false,
            detail:
              `no colour row named ${property}; the panel offers ` +
              (colours.length > 0 ? colours.join(", ") : "none"),
          };
        }

        swatch.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, cancelable: true }));
      }

      const state = colourPickerState();
      if (!state) {
        return { did: false, detail: "no color picker is open" };
      }

      if (choose === null) {
        return {
          did: true,
          detail:
            `${state.property} is open on ${state.value}: ` +
            `${state.palette} palette colour(s), ${state.system} system colour(s)`,
          data: state,
        };
      }

      const picked = pickColour(choose);
      return picked === null
        ? { did: false, detail: `the picker offers no colour spelled ${choose}`, data: state }
        : {
            did: true,
            detail: `picked ${picked} for ${state.property}`,
            data: { ...state, picked },
          };
    },

    /**
     * Drives the Bookmarks pane through its own controls: `{row, press: "goto"}` is a click on
     * the row, `{row, press: "remove"}` is Delete on it, and `{press: "clear"}` is the bar's
     * Clear All. `row` is the 0-based index into `ui.bookmarksPane.rows`, the rows as drawn.
     * `{file}` picks a file in the bar's filter, `{file: "all"}` every file again.
     */
    bookmarksPane: (args) => {
      if (args.file !== undefined) {
        const file = String(args.file);
        const all = file.toLowerCase() === "all";
        const picked = parts.bookmarksPane.showFile(all ? null : file);
        return picked
          ? { did: true, detail: all ? "showing every file" : `showing ${file} only` }
          : {
              did: false,
              detail: `the filter does not offer ${file}; it offers ${parts.bookmarksPane.state().files.join(", ") || "nothing while one file is open"}`,
            };
      }

      const press = String(args.press ?? "goto").toLowerCase();
      if (press === "clear") {
        const narrowed = parts.bookmarksPane.state().file;
        parts.bookmarksPane.clearAll();
        return {
          did: true,
          detail: narrowed ? `pressed Clear File on ${narrowed}` : "pressed Clear All",
        };
      }

      const row = Number(args.row);
      const rows = parts.bookmarksPane.rows();
      if (!Number.isInteger(row) || row < 0 || row >= rows.length) {
        return {
          did: false,
          detail: `row must be 0 to ${rows.length - 1}; the pane has ${rows.length} row(s)`,
        };
      }
      const target = rows[row]!;
      const named = `${target.module} line ${target.line}`;

      if (press === "goto") {
        parts.bookmarksPane.goTo(row);
        return { did: true, detail: `went to ${named}` };
      }
      if (press === "remove") {
        parts.bookmarksPane.removeAt(row);
        return { did: true, detail: `removed the bookmark on ${named}` };
      }
      return { did: false, detail: `press must be goto, remove or clear; got ${press}` };
    },

    /**
     * Drives the Breakpoints pane through its controls (#637): `{query}`, `{file}` (workbook name
     * or "all"), `{press: "toggleAll" | "clear" | "copyAll"}`, `{row, press: "goto" | "toggle" |
     * "remove" | "edit"}`, or `{row, condition?, hitCount?, logMessage?}` to validate and apply
     * Condition / Hit Count (`>= N`, `= N`, `% N`) / `{expr}` Logpoint rules.
     */
    breakpointsPane: (args) => {
      if (args.query !== undefined) {
        const text = String(args.query);
        parts.breakpointsPane.setQuery(text);
        return {
          did: true,
          detail:
            text.length > 0 ? `filtered breakpoints by "${text}"` : "cleared breakpoint filter",
        };
      }

      if (args.file !== undefined) {
        const file = String(args.file);
        const all = file.toLowerCase() === "all" || file === "";
        const picked = parts.breakpointsPane.showFile(all ? null : file);
        return picked
          ? { did: true, detail: all ? "showing every file" : `showing ${file} only` }
          : { did: false, detail: `the filter does not offer ${file}` };
      }

      const rawPress = args.press !== undefined ? String(args.press).toLowerCase() : undefined;
      if (rawPress === "toggleall") {
        parts.breakpointsPane.toggleAll();
        return { did: true, detail: "toggled Disable All / Enable All on Breakpoints" };
      }
      if (rawPress === "clear") {
        parts.breakpointsPane.clearShown();
        return { did: true, detail: "pressed Clear on Breakpoints" };
      }
      if (rawPress === "copyall") {
        const copied = parts.breakpointsPane.copyShown();
        return copied
          ? { did: true, detail: "copied shown breakpoints to clipboard" }
          : { did: false, detail: "no shown breakpoints to copy" };
      }

      const row = Number(args.row);
      const rows = parts.breakpointsPane.rows();
      if (!Number.isInteger(row) || row < 0 || row >= rows.length) {
        return {
          did: false,
          detail: `row must be 0 to ${rows.length - 1}; the pane has ${rows.length} row(s)`,
        };
      }
      const target = rows[row]!;
      const named = `${target.module} line ${target.line}`;

      if (
        args.condition !== undefined ||
        args.hitCount !== undefined ||
        args.logMessage !== undefined
      ) {
        const res = parts.breakpointsPane.setRuleAt(row, {
          condition:
            args.condition !== undefined ? String(args.condition) : (target.condition ?? ""),
          hitCountRaw:
            args.hitCount !== undefined
              ? String(args.hitCount)
              : target.hitCount !== null
                ? `${target.hitCountMode === "eq" ? "= " : target.hitCountMode === "mod" ? "% " : ""}${target.hitCount}`
                : "",
          logMessage:
            args.logMessage !== undefined ? String(args.logMessage) : (target.logMessage ?? ""),
        });
        return res.ok
          ? { did: true, detail: `updated rule on ${named}` }
          : { did: false, detail: res.error ?? `invalid rule for ${named}` };
      }

      const press = rawPress ?? "goto";
      if (press === "goto") {
        parts.breakpointsPane.goTo(row);
        return { did: true, detail: `went to ${named}` };
      }
      if (press === "toggle") {
        parts.breakpointsPane.toggleAt(row);
        return { did: true, detail: `toggled enabled state on ${named}` };
      }
      if (press === "remove") {
        parts.breakpointsPane.removeAt(row);
        return { did: true, detail: `removed breakpoint on ${named}` };
      }
      if (press === "edit") {
        parts.breakpointsPane.openRuleEditorFor(
          target.project,
          target.module,
          target.line,
          args.focus === "logMessage" || args.focus === "hitCount" ? args.focus : "condition",
        );
        return { did: true, detail: `opened rule editor for ${named}` };
      }
      return {
        did: false,
        detail: `press must be goto, toggle, remove, edit, toggleAll, clear or copyAll; got ${press}`,
      };
    },

    /**
     * Drives the Tags pane through its own controls (#352): `{group}` ("tag" | "module" | "flat"),
     * `{tag}` (tag name or "all"), `{query}`, `{file}` (file name or "all"), `{press: "refresh"}`,
     * `{press: "reset"}`, or `{row, press: "goto"}`.
     */
    tagsPane: (args) => {
      if (args.group !== undefined) {
        const mode = String(args.group).toLowerCase();
        if (mode !== "tag" && mode !== "module" && mode !== "flat") {
          return { did: false, detail: `group must be tag, module or flat; got ${mode}` };
        }
        parts.tagsPane.setGroup(mode);
        return { did: true, detail: `grouped tags by ${mode}` };
      }

      if (args.tag !== undefined) {
        const tag = String(args.tag);
        const all = tag.toLowerCase() === "all" || tag === "";
        const picked = parts.tagsPane.setTagFilter(all ? null : tag);
        return picked
          ? {
              did: true,
              detail: all ? "showing all tags" : `filtering tags to ${tag.toUpperCase()}`,
            }
          : { did: false, detail: `tag filter does not offer ${tag}` };
      }

      if (args.query !== undefined) {
        const text = String(args.query);
        parts.tagsPane.setQuery(text);
        return {
          did: true,
          detail: text.length > 0 ? `filtered tags by "${text}"` : "cleared tag search",
        };
      }

      if (args.file !== undefined) {
        const file = String(args.file);
        const all = file.toLowerCase() === "all";
        const picked = parts.tagsPane.showFile(all ? null : file);
        return picked
          ? { did: true, detail: all ? "showing every file" : `showing ${file} only` }
          : { did: false, detail: `the filter does not offer ${file}` };
      }

      const press = String(args.press ?? "goto").toLowerCase();
      if (press === "refresh") {
        parts.tagsPane.refresh();
        return { did: true, detail: "pressed Refresh on Tags" };
      }
      if (press === "reset") {
        parts.tagsPane.resetFilters();
        return { did: true, detail: "reset Tags filters" };
      }

      const row = Number(args.row);
      const rows = parts.tagsPane.rows();
      if (!Number.isInteger(row) || row < 0 || row >= rows.length) {
        return {
          did: false,
          detail: `row must be 0 to ${rows.length - 1}; the pane has ${rows.length} row(s)`,
        };
      }
      const target = rows[row]!;
      if (press === "goto") {
        parts.tagsPane.goTo(row);
        return {
          did: true,
          detail: `went to ${target.module} line ${target.line} col ${target.column}`,
        };
      }
      return { did: false, detail: `press must be goto, refresh or reset; got ${press}` };
    },

    /**
     * Drives the Excel Power Query workbench and code tabs through the UI controls:
     * `{press: "openModal" | "closeModal" | "openCode" | "apply" | "refreshList" | "preview" | "load"}`,
     * with optional `{project, name, line, mode, step, maxRows, target, sheet, cell}`.
     */
    powerQuery: (args) => {
      const press = String(args.press ?? "openModal").toLowerCase();
      const project =
        typeof args.project === "string" && args.project.trim() ? args.project.trim() : undefined;
      const name = typeof args.name === "string" && args.name.trim() ? args.name.trim() : undefined;
      const line = args.line !== undefined ? Number(args.line) : undefined;

      if (press === "openmodal") {
        if (!parts.powerQuery.state().supported) {
          return { did: false, detail: "Power Query is only available in Microsoft Excel." };
        }
        parts.powerQuery.openModal(project, name);
        return {
          did: true,
          detail: name ? `opened Power Query modal on ${name}` : "opened Power Query modal",
        };
      }
      if (press === "closemodal") {
        const closed = parts.powerQuery.closeModal();
        return closed
          ? { did: true, detail: "closed Power Query modal" }
          : { did: false, detail: "Power Query modal is not open" };
      }
      if (press === "opencode") {
        const snap = parts.powerQuery.state();
        const targetProject = project ?? snap.workbooks[0]?.display;
        if (!targetProject || !name) {
          return { did: false, detail: "openCode requires name (and an open Excel workbook)" };
        }
        parts.powerQuery.openCode(targetProject, name, Number.isFinite(line) ? line : undefined);
        return { did: true, detail: `opened Power Query code tab ${name} in ${targetProject}` };
      }
      if (press === "apply") {
        const snap = parts.powerQuery.state();
        const targetProject = project ?? snap.activeTab?.project ?? snap.workbooks[0]?.display;
        const targetName = name ?? snap.activeTab?.queryName;
        if (!targetProject || !targetName) {
          return { did: false, detail: "apply requires an active Power Query tab or name" };
        }
        return parts.powerQuery.applyTab(targetProject, targetName).then((ok) => ({
          did: ok,
          detail: ok
            ? `applied Power Query ${targetName}`
            : `could not apply Power Query ${targetName}`,
        }));
      }
      if (press === "refreshlist") {
        return parts.powerQuery.refreshList().then(() => ({
          did: true,
          detail: "reloaded Power Query list from Excel",
        }));
      }
      if (press === "preview") {
        if (!parts.powerQuery.preview) {
          return { did: false, detail: "Power Query preview is not wired on this surface" };
        }
        const snap = parts.powerQuery.state();
        const targetProject = project ?? snap.activeTab?.project ?? snap.workbooks[0]?.display;
        const targetName = name ?? snap.activeTab?.queryName;
        if (!targetProject || !targetName) {
          return { did: false, detail: "preview requires an active Power Query tab or name" };
        }
        const mode = typeof args.mode === "string" && args.mode.trim() ? args.mode.trim() : "auto";
        const step = typeof args.step === "string" && args.step.length > 0 ? args.step : null;
        const maxRows =
          args.maxRows !== undefined && Number.isFinite(Number(args.maxRows))
            ? Number(args.maxRows)
            : 100;
        const formula = typeof args.formula === "string" ? args.formula : undefined;
        return parts.powerQuery
          .preview(targetProject, targetName, {
            mode,
            step,
            maxRows,
            ...(formula !== undefined ? { formula } : {}),
          })
          .then((reply) => {
            const r = reply as {
              ok?: boolean;
              refusal?: string;
              source?: string;
              rowCount?: number;
            };
            return {
              did: r?.ok === true,
              detail:
                r?.ok === true
                  ? `previewed ${targetName} (${r.source ?? mode}, ${r.rowCount ?? 0} row(s))`
                  : (r?.refusal ?? `preview failed for ${targetName}`),
            };
          });
      }
      if (press === "load") {
        if (!parts.powerQuery.load) {
          return { did: false, detail: "Power Query load is not wired on this surface" };
        }
        const snap = parts.powerQuery.state();
        const targetProject = project ?? snap.activeTab?.project ?? snap.workbooks[0]?.display;
        const targetName = name ?? snap.activeTab?.queryName;
        const target = String(args.target ?? "connectionOnly") as
          "connectionOnly" | "worksheet" | "dataModel" | "worksheetAndModel";
        if (!targetProject || !targetName) {
          return { did: false, detail: "load requires an active Power Query tab or name" };
        }
        if (!["connectionOnly", "worksheet", "dataModel", "worksheetAndModel"].includes(target)) {
          return { did: false, detail: `invalid load target: ${target}` };
        }
        const sheet =
          typeof args.sheet === "string" && args.sheet.trim() ? args.sheet.trim() : undefined;
        const cell =
          typeof args.cell === "string" && args.cell.trim() ? args.cell.trim() : undefined;
        return parts.powerQuery
          .load(targetProject, targetName, {
            target,
            ...(sheet ? { sheet } : {}),
            ...(cell ? { cell } : {}),
          })
          .then((reply) => {
            const r = reply as { ok?: boolean; detail?: string; refusal?: string };
            return {
              did: r?.ok === true,
              detail:
                r?.ok === true
                  ? (r.detail ?? `updated load target for ${targetName}`)
                  : (r?.refusal ?? `load failed for ${targetName}`),
            };
          });
      }
      return {
        did: false,
        detail: `press must be openModal, closeModal, openCode, apply, refreshList, preview or load; got ${press}`,
      };
    },
  };
}
