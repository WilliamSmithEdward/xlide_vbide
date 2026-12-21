/*
 * What a Python cell's shown text says about it. Kept free of imports: the Explorer uses these,
 * and the Explorer is bundled on its own (test/foldertree.mjs) without the editor behind it.
 */

/** The errors a Python cell shows: everything of the #...! kind except #BUSY!, which means it is running. */
export function isPythonError(shown: string | null | undefined): boolean {
  return !!shown && /^#[A-Z/0-9!?.]+$/.test(shown.trim()) && shown.trim() !== "#BUSY!";
}

/** True while Excel waits for the cell's answer from the cloud. */
export function isPythonBusy(shown: string | null | undefined): boolean {
  return shown?.trim() === "#BUSY!";
}
