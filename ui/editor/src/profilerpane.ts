/*
 * Docked Procedure Profiler pane: displays non-destructive procedure timing hotspots
 * (calls, total ms, avg ms, % bar), with Run Profile, Clear, Copy Markdown, and
 * click-to-jump navigation.
 */

import { writeClipboardText } from "./clipboard.js";
import "./i18nCatalog.js";
import { onDidChangeUiLanguage, uiT } from "./i18n.js";
import { wireListKeyboardNav } from "./listnav.js";
import { createPanelEmpty } from "./panelempty.js";
import {
  aggregateProfilerSamples,
  formatProfilerReport,
  type ProfilerRow,
  type ProfilerSample,
} from "./profiler.js";

export interface ProfilerPaneHost {
  runProfile(): Promise<void>;
  navigateToProcedure(module: string, procedure: string): void;
  focusEditor?: () => void;
}

export class ProfilerPane {
  private readonly list: HTMLElement;
  private readonly runBtn: HTMLButtonElement;
  private readonly copyBtn: HTMLButtonElement;
  private readonly clearBtn: HTMLButtonElement;
  private readonly summary: HTMLElement;

  private samples: ProfilerSample[] = [];
  private rows: ProfilerRow[] = [];
  private running = false;
  private statusMessage = "";

  constructor(
    root: HTMLElement,
    private readonly host: ProfilerPaneHost,
  ) {
    this.list = root.querySelector("#profiler-list") as HTMLElement;
    this.runBtn = root.querySelector("#profiler-run") as HTMLButtonElement;
    this.copyBtn = root.querySelector("#profiler-copy") as HTMLButtonElement;
    this.clearBtn = root.querySelector("#profiler-clear") as HTMLButtonElement;
    this.summary = root.querySelector("#profiler-summary") as HTMLElement;

    this.runBtn.addEventListener("click", () => {
      void this.host.runProfile();
    });
    this.clearBtn.addEventListener("click", () => {
      this.clear();
    });
    this.copyBtn.addEventListener("click", () => {
      if (this.rows.length === 0) return;
      const md = formatProfilerReport(this.rows, "markdown");
      void writeClipboardText(md);
    });

    onDidChangeUiLanguage(() => this.render());

    this.list.addEventListener("click", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>("[data-prof-i]");
      if (!row) return;
      const item = this.rows[Number(row.dataset.profI)];
      if (item) {
        this.host.navigateToProcedure(item.module, item.procedure);
      }
    });

    wireListKeyboardNav(this.list, {
      indexAttr: "data-prof-i",
      getCount: () => this.rows.length,
      onActivate: (index) => {
        const item = this.rows[index];
        if (item) {
          this.host.navigateToProcedure(item.module, item.procedure);
        }
      },
      onEscape: () => this.host.focusEditor?.(),
    });

    this.render();
  }

  setRunning(running: boolean, status = ""): void {
    this.running = running;
    this.statusMessage = status;
    this.render();
  }

  setSamples(samples: readonly ProfilerSample[], status = ""): void {
    this.samples = [...samples];
    this.rows = aggregateProfilerSamples(this.samples);
    this.running = false;
    this.statusMessage = status;
    this.render();
  }

  clear(): void {
    this.samples = [];
    this.rows = [];
    this.statusMessage = "";
    this.render();
  }

  getRows(): readonly ProfilerRow[] {
    return this.rows;
  }

  render(): void {
    this.runBtn.disabled = this.running;
    this.copyBtn.disabled = this.rows.length === 0;
    this.clearBtn.disabled = this.rows.length === 0 && !this.statusMessage;

    if (this.running) {
      this.summary.textContent = this.statusMessage || uiT("ui.vbide.profiler.running");
    } else if (this.rows.length > 0) {
      const totalCalls = this.rows.reduce((sum, r) => sum + r.calls, 0);
      this.summary.textContent = uiT("ui.vbide.profiler.summary", {
        procs: String(this.rows.length),
        calls: String(totalCalls),
      });
    } else {
      this.summary.textContent = this.statusMessage;
    }

    if (this.rows.length === 0) {
      this.list.replaceChildren(
        createPanelEmpty(
          this.running ? uiT("ui.vbide.profiler.running") : uiT("ui.vbide.profiler.empty"),
        ),
      );
      return;
    }

    const fragment = document.createDocumentFragment();
    this.rows.forEach((rowData, index) => {
      const row = document.createElement("div");
      row.className = "row profiler-row";
      row.setAttribute("role", "listitem");
      row.tabIndex = 0;
      row.dataset.profI = String(index);

      const name = document.createElement("span");
      name.className = "message profiler-name";
      name.textContent = `${rowData.module}.${rowData.procedure}`;

      const calls = document.createElement("span");
      calls.className = "profiler-metric";
      calls.textContent = uiT("ui.vbide.profiler.callsValue", { count: String(rowData.calls) });

      const total = document.createElement("span");
      total.className = "profiler-metric profiler-ms";
      total.textContent = uiT("ui.vbide.profiler.msValue", { ms: rowData.totalMs.toFixed(2) });

      const barWrap = document.createElement("span");
      barWrap.className = "profiler-bar-wrap";
      const bar = document.createElement("span");
      bar.className = "profiler-bar";
      bar.style.width = `${Math.max(4, Math.min(100, Math.round(rowData.pct)))}%`;
      barWrap.appendChild(bar);

      row.append(name, calls, total, barWrap);
      fragment.appendChild(row);
    });

    this.list.replaceChildren(fragment);
  }
}
