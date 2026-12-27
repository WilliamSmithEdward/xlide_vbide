/*
 * Shared empty-state builder for workbench list/tree panes.
 * Every pane empty state uses StarfallCSS `xl-panel-empty` (`padding: 10px 12px`,
 * muted opacity, optional `@act` recovery button) so all panes stay visually uniform.
 */

import { sf, sfSlot } from "./sf.js";
export interface PanelEmptyAction {
  label: string;
  onClick: () => void;
}

export function createPanelEmpty(message: string, action?: PanelEmptyAction): HTMLDivElement {
  const empty = document.createElement("div");
  empty.className = "panel-empty";
  empty.dataset.sf = sf("xl-panel-empty");
  const said = document.createElement("span");
  said.textContent = message;
  empty.appendChild(said);
  if (action) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "panel-empty-act";
    btn.dataset.sf = sfSlot("xl-panel-empty", "@act");
    btn.textContent = action.label;
    btn.addEventListener("click", action.onClick);
    empty.appendChild(btn);
  }
  return empty;
}
