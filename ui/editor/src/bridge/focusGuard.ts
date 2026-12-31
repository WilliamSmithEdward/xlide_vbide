export interface FocusGuardElement {
  tagName?: string;
  isContentEditable?: boolean;
  closest?: (selector: string) => unknown;
}

export interface FocusGuardContainer {
  contains(node: unknown): boolean;
}

/**
 * Returns true when DOM focus currently sits inside a non-main-editor interactive input or
 * widget (such as the Immediate panel input, Monaco Find/Replace widget, or a panel filter/inline
 * edit control) so passive Break Mode stop-follow updates reveal the new line without yanking
 * keyboard focus away from what the developer is typing.
 */
export function shouldPreserveControlFocus(
  active: FocusGuardElement | null,
  editorDom: FocusGuardContainer | null,
): boolean {
  if (!active) {
    return false;
  }
  if (
    typeof active.closest === "function" &&
    active.closest(
      '#immediate-input, #search-widget, .find-widget, .monaco-findInput, [role="dialog"], [role="alertdialog"]',
    )
  ) {
    return true;
  }
  const tag = (active.tagName ?? "").toUpperCase();
  const isEditable =
    tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT" || active.isContentEditable === true;
  if (!isEditable) {
    return false;
  }
  return !editorDom || !editorDom.contains(active);
}
