import type * as monaco from "monaco-editor";
import * as monacoApi from "monaco-editor/editor/editor.api.js";

import { extractDialogProbe } from "../extractdialog.js";
import type { ActResult, DialogSnapshot } from "../devsurfaceTypes.js";
import type { Workspace } from "../workspace.js";

/** An action's answer. A promise for anything whose outcome crosses to the host and back. */
export type ActAnswer = ActResult | Promise<ActResult>;

/** Map of action names to their handlers on the dev surface. */
export type ActionMap = Record<string, (args: Record<string, unknown>) => ActAnswer>;

/** A token that never cancels: these calls are asked for deliberately and answered in full. */
export const NO_CANCEL = {
  isCancellationRequested: false,
  onCancellationRequested: () => ({ dispose: () => {} }),
} as never;

/** The trigger context monaco fills in. Nothing in these providers reads it. */
export const EMPTY_CONTEXT = {} as never;

/**
 * Every dialog this page builds already marks itself `aria-modal="true"`, because that is what
 * makes it a dialog to a screen reader. So a new dialog is reported the moment it exists, with no
 * list to remember to update. The name is its accessible label, its title text, or its id, in that
 * order of usefulness.
 */
export function dialogsUp(): DialogSnapshot[] {
  return [...document.querySelectorAll('[aria-modal="true"]')].map((element) => {
    // The card carries the modal marking; the backdrop is what holds it and what a close removes.
    const root = element.closest("[id]") ?? element;
    const label =
      element.getAttribute("aria-label") ??
      element.querySelector("[id$='-title']")?.textContent ??
      root.id;

    return { id: root.id || element.id, title: (label ?? "").trim() };
  });
}

/**
 * A boolean argument, from a caller that may have sent one or may have sent a query value.
 *
 * The `act` route carries arguments as query values, so `open=false` arrives as the STRING
 * "false", and `Boolean("false")` is true. That collapsed expand and collapse into one action
 * the first time it was driven through the door (2026-08-07), which is the whole reason the
 * coercion lives here rather than being written out per argument.
 */
export function flag(value: unknown, whenMissing: boolean): boolean {
  if (value === undefined || value === null || value === "") {
    return whenMissing;
  }
  if (typeof value === "string") {
    return !["false", "0", "no", "off"].includes(value.toLowerCase());
  }
  return Boolean(value);
}

/** The extract dialog once it is up, or null when it never came. Polled, never slept at. */
export async function waitForExtractDialog(): Promise<ReturnType<typeof extractDialogProbe>> {
  const until = Date.now() + 4000;
  while (Date.now() < until) {
    const dialog = extractDialogProbe();
    if (dialog) {
      return dialog;
    }

    await new Promise((settle) => setTimeout(settle, 20));
  }

  return null;
}

/**
 * A position argument as an offset into the active model.
 *
 * Takes `line`/`column`, or `word` to find the first occurrence of an identifier - which is
 * how a person describes where they are looking ("hover over Recalculate") without counting
 * columns. Null when nothing is open.
 */
export function offsetFrom(workspace: Workspace, args: Record<string, unknown>): number | null {
  const model = workspace.activeEditor().getModel();
  if (!model) {
    return null;
  }

  if (args.word !== undefined) {
    // CASE-INSENSITIVE, because VBA is: the language does not distinguish `total` from `Total`,
    // and the host RECASES identifiers on write to match their declaration - writing
    // `total = 1` through the object model comes back `Total = 1`. A case-sensitive lookup
    // therefore fails to find a word the caller can see on screen, and answers "no such word"
    // about a word that is right there (2026-08-08).
    // A WHOLE WORD, NOT A SUBSTRING. This was an `indexOf` over the module's text, which finds
    // `i` inside `Option` and `total` inside `subtotal` - so a caller asking about a one-letter
    // loop variable was answered about whichever longer word happened to contain that letter
    // first. Measured 2026-08-30: `references` for `i` replied "0 reference(s) to Option",
    // confidently, about a symbol nobody asked about. VBA is full of `i`, `n` and `x`.
    //
    // Monaco's own word separators decide what a word is, so this agrees with `getWordAtPosition`
    // - which is what every answer built on this offset is then keyed to.
    const wanted = String(args.word);
    const [found] = model.findMatches(
      wanted,
      false,
      false,
      false,
      workspace.activeEditor().getOption(monacoApi.editor.EditorOption.wordSeparators),
      false,
      1,
    );
    if (!found) {
      return null;
    }

    // The middle of the word, so a provider keyed on "inside an identifier" is satisfied.
    return model.getOffsetAt(found.range.getStartPosition()) + Math.floor(wanted.length / 2);
  }

  const line = Number(args.line ?? 0);
  const column = Number(args.column ?? 1);
  if (!Number.isFinite(line) || line < 1) {
    return null;
  }

  return model.getOffsetAt({ lineNumber: line, column });
}

/** A position as monaco wants it, with the model it belongs to. Null when nothing is open. */
export function positionFrom(
  workspace: Workspace,
  args: Record<string, unknown>,
): { model: monaco.editor.ITextModel; position: monaco.Position } | null {
  const model = workspace.activeEditor().getModel();
  const offset = offsetFrom(workspace, args);
  if (!model || offset === null) {
    return null;
  }

  const at = model.getPositionAt(offset);
  return { model, position: new monacoApi.Position(at.lineNumber, at.column) };
}
