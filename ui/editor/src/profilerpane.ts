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
import { readUiPreference, watchUiPreference, writeUiPreference } from "./preferences.js";
import {
  aggregateProfilerSamples,
  DEFAULT_PROFILER_TIMEOUT_MS,
  formatProfilerReport,
  normalizeProfilerTimeoutMs,
  PROFILER_TIMEOUT_OPTIONS_MS,
  profilerTimeoutLabelKey,
  type ProfilerRow,
  type ProfilerSample,
  type ProfilerTimeoutMs,
} from "./profiler.js";

export interface ProfilerPaneHost {
  runProfile(): Promise<void>;
  stopProfile?: () => void;
  navigateToProcedure(module: string, procedure: string): void;
  focusEditor?: () => void;
}

export class ProfilerPane {
  private readonly list: HTMLElement;
  private readonly runBtn: HTMLButtonElement;
  private readonly stopBtn: HTMLButtonElement | null;
  private readonly copyBtn: HTMLButtonElement;
  private readonly clearBtn: HTMLButtonElement;
  private readonly timeoutSelect: HTMLSelectElement | null;
  private readonly summary: HTMLElement;

  private samples: ProfilerSample[] = [];
  private rows: ProfilerRow[] = [];
  private running = false;
  private statusMessage = "";
  private timeoutMs: ProfilerTimeoutMs = DEFAULT_PROFILER_TIMEOUT_MS;

  constructor(
    root: HTMLElement,
    private readonly host: ProfilerPaneHost,
  ) {
    this.list = root.querySelector("#profiler-list") as HTMLElement;
    this.runBtn = root.querySelector("#profiler-run") as HTMLButtonElement;
    this.stopBtn = root.querySelector<HTMLButtonElement>("#profiler-stop");
    this.copyBtn = root.querySelector("#profiler-copy") as HTMLButtonElement;
    this.clearBtn = root.querySelector("#profiler-clear") as HTMLButtonElement;
    this.timeoutSelect = root.querySelector<HTMLSelectElement>("#profiler-timeout");
    this.summary = root.querySelector("#profiler-summary") as HTMLElement;

    const savedTimeout = readUiPreference("profilerTimeout");
    if (savedTimeout !== null) {
      this.timeoutMs = normalizeProfilerTimeoutMs(savedTimeout);
    }
    watchUiPreference("profilerTimeout", (value) => {
      this.timeoutMs = normalizeProfilerTimeoutMs(value);
      this.syncTimeoutSelect();
    });

    this.runBtn.addEventListener("click", () => {
      void this.host.runProfile();
    });
    this.stopBtn?.addEventListener("click", () => {
      this.host.stopProfile?.();
    });
    this.clearBtn.addEventListener("click", () => {
      this.clear();
    });
    this.copyBtn.addEventListener("click", () => {
      if (this.rows.length === 0) return;
      const md = formatProfilerReport(this.rows, "markdown");
      void writeClipboardText(md);
    });
    this.timeoutSelect?.addEventListener("change", () => {
      if (!this.timeoutSelect) return;
      this.setTimeoutMs(normalizeProfilerTimeoutMs(this.timeoutSelect.value));
    });

    onDidChangeUiLanguage(() => {
      this.syncTimeoutOptionLabels();
      this.render();
    });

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

    this.syncTimeoutOptionLabels();
    this.syncTimeoutSelect();
    this.render();
  }

  getTimeoutMs(): ProfilerTimeoutMs {
    return this.timeoutMs;
  }

  setTimeoutMs(ms: ProfilerTimeoutMs): void {
    const normalized = normalizeProfilerTimeoutMs(ms);
    this.timeoutMs = normalized;
    this.syncTimeoutSelect();
    writeUiPreference("profilerTimeout", String(normalized));
  }

  private syncTimeoutSelect(): void {
    if (this.timeoutSelect) {
      this.timeoutSelect.value = String(this.timeoutMs);
    }
  }

  private syncTimeoutOptionLabels(): void {
    if (!this.timeoutSelect) return;
    for (const ms of PROFILER_TIMEOUT_OPTIONS_MS) {
      const opt = this.timeoutSelect.querySelector<HTMLOptionElement>(`option[value="${ms}"]`);
      if (opt) {
        opt.textContent = uiT(profilerTimeoutLabelKey(ms));
      }
    }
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
    if (this.stopBtn) {
      this.stopBtn.hidden = !this.running;
      this.stopBtn.disabled = !this.running;
    }
    if (this.timeoutSelect) {
      this.timeoutSelect.disabled = this.running;
    }
    this.copyBtn.disabled = this.rows.length === 0;
    this.clearBtn.disabled = this.running || (this.rows.length === 0 && !this.statusMessage);

    if (this.running) {
      this.summary.textContent = this.statusMessage || uiT("ui.vbide.profiler.running");
    } else if (this.rows.length > 0) {
      const totalCalls = this.rows.reduce((sum, r) => sum + r.calls, 0);
      const baseSummary = uiT("ui.vbide.profiler.summary", {
        procs: String(this.rows.length),
        calls: String(totalCalls),
      });
      this.summary.textContent = this.statusMessage
        ? uiT("ui.vbide.profiler.summaryWithStatus", {
            summary: baseSummary,
            status: this.statusMessage,
          })
        : baseSummary;
    } else {
      this.summary.textContent = this.statusMessage;
    }

    if (this.rows.length === 0) {
      this.list.replaceChildren(
        createPanelEmpty(
          this.running
            ? this.statusMessage || uiT("ui.vbide.profiler.running")
            : this.statusMessage || uiT("ui.vbide.profiler.empty"),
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
