/*
 * The page's own answer to "what does the surface look like" and "do this to it".
 *
 * Everything here exists because the alternative was a bespoke DOM script per question, written
 * fresh each time by whoever was debugging. That is the most expensive habit in this repo's short
 * history: three of the findings in lessons-2026-08-07.md are probes that measured themselves, and
 * every one of them was a hand-rolled querySelectorAll. Two more went the other way and drove the
 * page by synthesising events that its handlers do not listen for, then reported a working feature
 * broken. The tab close box is the standing example: it arms at pointerdown and fires at pointerup,
 * so `element.click()` on it does nothing at all, silently.
 *
 * So the page reports its own state, from the fields the render reads rather than from the rendered
 * rows, and the page performs its own actions, through the same methods a click reaches. A probe
 * that asks `xlideUi.state()` cannot be looking at a stale render and calling it the state, and one
 * that calls `xlideUi.act("closeActive")` cannot miss because it guessed the wrong event name.
 *
 * Reached from the xlide api's `ui` and `act` routes, and from a devtools console. Shipped in every
 * build: it is a few hundred bytes of read-only reporting over objects the page already holds, and
 * a door that is only there in Debug is a door nobody trusts in the build that matters.
 */

export type {
  ActResult,
  AtPosition,
  DevSurfaceParts,
  LongTask,
  UiSnapshot,
} from "./devsurfaceTypes.js";
import type { ActResult, DevSurfaceParts } from "./devsurfaceTypes.js";
import { offsetFrom, type ActAnswer, type ActionMap } from "./devsurface/shared.js";
import { buildUiSnapshot, reportSemanticMisfits, watchLongTasks } from "./devsurface/snapshot.js";
import { createDesignerActions } from "./devsurface/designerActions.js";
import { createWorkspaceActions } from "./devsurface/workspaceActions.js";
import { createPaneActions } from "./devsurface/paneActions.js";
import { createEditorActions } from "./devsurface/editorActions.js";
import { createLanguageActions } from "./devsurface/languageActions.js";

export { reportSemanticMisfits };

export function installDevSurface(parts: DevSurfaceParts): void {
  const { workspace } = parts;

  // Installed at wiring time, not at first ask: `buffered: true` recovers what the observer
  // would have seen slightly earlier, but nothing recovers a stall that happened before the
  // page had an observer at all, and start-up is where the long ones live.
  watchLongTasks();

  const state = (at?: { lineNumber: number; column: number }) => buildUiSnapshot(parts, at);

  const actions: ActionMap = {
    ...createDesignerActions(parts),
    ...createWorkspaceActions(parts),
    ...createPaneActions(parts),
    ...createEditorActions(parts),
    ...createLanguageActions(parts),
  };

  const act = (name: string, args?: Record<string, unknown>): ActAnswer => {
    const action = actions[name];
    if (!action) {
      return {
        did: false,
        detail: `unknown action ${name}; try ${Object.keys(actions).sort().join(", ")}`,
      };
    }

    const named = (error: unknown): ActResult => ({
      did: false,
      detail: `${name} threw: ${error instanceof Error ? error.message : String(error)}`,
    });

    try {
      const answer = action(args ?? {});

      // A rejected promise walks straight past a try/catch, and an action is allowed to be
      // async now. Without this the door would carry a bare rejection with no stack and no
      // action name, which is the half worth having.
      return answer instanceof Promise ? answer.catch(named) : answer;
    } catch (error) {
      // Reported rather than thrown: the door carries a script error as a bare message with no
      // stack, and "which action failed" is the half that goes missing.
      return named(error);
    }
  };

  (globalThis as { xlideUi?: unknown }).xlideUi = {
    /**
     * `state()` for the whole surface; `state(line, column)` or `state(null, null, word)` to
     * also answer what is AT a position: its colour as painted and the squiggles covering it.
     */
    state: (line?: number, column?: number, word?: string) => {
      if (word !== undefined && word !== null && word !== "") {
        const offset = offsetFrom(workspace, { word });
        const model = workspace.activeEditor().getModel();
        const position = offset !== null && model ? model.getPositionAt(offset) : null;
        return state(
          position ? { lineNumber: position.lineNumber, column: position.column } : undefined,
        );
      }

      return state(
        typeof line === "number" && line >= 1
          ? { lineNumber: line, column: typeof column === "number" && column >= 1 ? column : 1 }
          : undefined,
      );
    },
    act,
    actions: () => Object.keys(actions).sort(),
  };
}
