/*
 * The questions the Names and Python editors ask before taking something out of a workbook:
 * deleting a name, clearing a Python cell. Neither can be undone from here, and what depends on
 * the item breaks the moment it goes, so each question says both.
 */

import { openModal } from "../modal.js";

interface DestructiveQuestion {
  /** Prefix of the backdrop and card ids: "name-delete" gives name-delete-card. */
  readonly idPrefix: string;
  readonly label: string;
  readonly title: string;
  readonly detail: string;
  readonly confirmText: string;
}

/** Asks a yes-or-no question about removing something; resolves true only on the explicit button. */
function confirmDestructive(question: DestructiveQuestion): Promise<boolean> {
  return new Promise((resolve) => {
    let settled = false;
    const finish = (confirmed: boolean): void => {
      if (settled) return;
      settled = true;
      resolve(confirmed);
    };

    const dlg = openModal({
      backdropId: `${question.idPrefix}-backdrop`,
      cardId: `${question.idPrefix}-card`,
      label: question.label,
      role: "alertdialog",
      closed: () => finish(false),
    });

    const title = document.createElement("h3");
    title.className = "modal-title";
    title.textContent = question.title;

    // An explanation, so it wraps rather than ending in an ellipsis.
    const detail = document.createElement("div");
    detail.className = "modal-detail";
    detail.textContent = question.detail;

    const buttons = document.createElement("div");
    buttons.className = "modal-buttons";
    const cancel = document.createElement("button");
    cancel.type = "button";
    cancel.className = "modal-button";
    cancel.textContent = "Cancel";
    cancel.addEventListener("click", () => {
      finish(false);
      dlg.dismiss();
    });
    const confirm = document.createElement("button");
    confirm.type = "button";
    confirm.className = "modal-button primary";
    confirm.textContent = question.confirmText;
    confirm.addEventListener("click", () => {
      finish(true);
      dlg.dismiss();
    });
    buttons.append(cancel, confirm);

    dlg.card.append(title, detail, buttons);
    cancel.focus();
  });
}

/** Asks whether to delete a defined name; resolves true only on an explicit Delete. */
export function confirmDeleteName(fullName: string, workbook: string): Promise<boolean> {
  return confirmDestructive({
    idPrefix: "name-delete",
    label: `Delete name ${fullName}`,
    title: `Delete the name "${fullName}"?`,
    detail: `It is removed from ${workbook}. Formulas that use it will show #NAME? until it is defined again.`,
    confirmText: "Delete",
  });
}

/** Asks whether to empty a Python cell; resolves true only on an explicit Clear. */
export function confirmClearPythonCell(fullName: string, workbook: string): Promise<boolean> {
  return confirmDestructive({
    idPrefix: "py-clear",
    label: `Clear Python cell ${fullName}`,
    title: `Clear the Python cell ${fullName}?`,
    detail: `Its code is removed from ${workbook} and the cell is left empty. Python cells after it that read its result will fail until it is written again.`,
    confirmText: "Clear",
  });
}

export function confirmDeleteScript(fullName: string): Promise<boolean> {
  return confirmDestructive({
    idPrefix: "osts-delete",
    label: `Delete Office Script ${fullName}`,
    title: `Delete the Office Script ${fullName}?`,
    detail: "Its file goes to the Recycle Bin, and OneDrive removes it from Excel's list of scripts. Power Automate flows that run it will fail until it is restored.",
    confirmText: "Delete",
  });
}

export function confirmDeleteLibraryItem(name: string, versions: number): Promise<boolean> {
  return confirmDestructive({
    idPrefix: "lib-delete",
    label: `Delete library item ${name}`,
    title: `Delete '${name}' from the library?`,
    detail: versions > 0
      ? `Its code and the ${versions} earlier version${versions === 1 ? "" : "s"} kept for it are removed from the library. Workbooks it was put into keep their copies.`
      : "Its code is removed from the library. Workbooks it was put into keep their copies.",
    confirmText: "Delete",
  });
}

/** Asks before an apply that saves, closes and reopens the workbook; resolves true only on the explicit button. */
export function confirmApplyRibbon(workbook: string): Promise<boolean> {
  return confirmDestructive({
    idPrefix: "rbx-apply",
    label: `Apply the ribbon to ${workbook}`,
    title: `Apply the ribbon to ${workbook}?`,
    detail: `The ribbon is kept in the file, and Excel shows a change to it only when it opens the file. So this saves ${workbook} (with any changes not saved yet), closes it, writes the ribbon into the file and opens it again.`,
    confirmText: "Save, Close and Apply",
  });
}

/** Asks whether to remove a custom UI part; resolves true only on an explicit Remove. */
export function confirmRemoveRibbonPart(part: string, workbook: string): Promise<boolean> {
  return confirmDestructive({
    idPrefix: "rbx-remove",
    label: `Remove ${part} from ${workbook}`,
    title: `Remove ${part} from ${workbook}?`,
    detail: `Its ribbon XML and its pictures go when the ribbon is next applied. Until then, discarding the changes keeps it.`,
    confirmText: "Remove",
  });
}

export function confirmDeleteMeasure(measure: string, workbook: string): Promise<boolean> {
  return confirmDestructive({
    idPrefix: "dax-delete",
    label: `Delete [${measure}] from ${workbook}`,
    title: `Delete the measure [${measure}] from ${workbook}?`,
    detail: `It goes from the Data Model now, and PivotTables and formulas that use it lose it. Undo cannot bring it back; closing the workbook without saving does.`,
    confirmText: "Delete",
  });
}

export function confirmDeleteSet(set: string, pivot: string, workbook: string): Promise<boolean> {
  return confirmDestructive({
    idPrefix: "mdx-delete",
    label: `Delete ${set} from ${pivot}`,
    title: `Delete the set ${set} from the PivotTable ${pivot} in ${workbook}?`,
    detail: `It goes from the PivotTable now, and from its rows or columns if it is on them. Undo cannot bring it back; closing the workbook without saving does.`,
    confirmText: "Delete",
  });
}
