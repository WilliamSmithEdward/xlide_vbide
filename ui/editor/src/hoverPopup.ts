/*
 * Mouse hover Quick Info popup mode (#675).
 *
 * Controls whether resting the mouse pointer over a symbol in code editors opens Monaco's
 * content hover popup automatically:
 *   - "always"    (default): mouse hover opens Quick Info in both Design Mode and Break Mode.
 *   - "breakOnly": mouse hover opens Quick Info only while paused in Break Mode (native VBE
 *                  DataTip behavior); in Design Mode Quick Info opens only on Ctrl+I.
 *   - "never":     mouse hover never opens Quick Info; Ctrl+I still opens it on demand.
 *
 * Explicit keyboard Quick Info (Ctrl+I -> `editor.action.showHover`) calls Monaco's
 * `ContentHoverController.showContentHover` directly and continues working in every mode.
 */

export type HoverPopupMode = "always" | "breakOnly" | "never";

/** Default hover delay for VBA code editors (snappier than Monaco's 300 ms default). */
export const DEFAULT_CODE_HOVER_DELAY_MS = 120;

/** Normalizes an incoming `hoverPopup` setting value (#675). */
export function normalizeHoverPopup(value: unknown): HoverPopupMode {
  if (typeof value === "string") {
    const lower = value.trim().toLowerCase();
    if (
      lower === "breakonly" ||
      lower === "break" ||
      lower === "break-only" ||
      lower === "break_only" ||
      lower === "debug" ||
      lower === "debugonly" ||
      lower === "vbe"
    ) {
      return "breakOnly";
    }
    if (
      lower === "never" ||
      lower === "off" ||
      lower === "false" ||
      lower === "disabled" ||
      lower === "manual" ||
      lower === "ctrl+i" ||
      lower === "keyboard"
    ) {
      return "never";
    }
  }
  return "always";
}

/** Whether mouse hover should automatically trigger Quick Info under the given mode and debug state. */
export function isMouseHoverEnabled(mode: unknown, debugMode: string): boolean {
  const normalized = normalizeHoverPopup(mode);
  if (normalized === "never") {
    return false;
  }
  if (normalized === "breakOnly") {
    return debugMode.trim().toLowerCase() === "break";
  }
  return true;
}

/** Monaco `hover` editor options derived from `hoverPopup` and the current debug mode (#675). */
export function editorHoverOptions(
  mode: unknown,
  debugMode: string,
  delay: number = DEFAULT_CODE_HOVER_DELAY_MS,
): { enabled: "on" | "off"; delay: number } {
  return {
    enabled: isMouseHoverEnabled(mode, debugMode) ? "on" : "off",
    delay,
  };
}
