/** Session search and replace input histories (Alt+Up / Alt+Down). */
export class SearchInputHistory {
  private static readonly MAX_HISTORY = 30;
  private readonly findHistory: string[] = [];
  private readonly replaceHistory: string[] = [];
  private findHistoryIndex = -1;
  private replaceHistoryIndex = -1;
  private findHistoryDraft = "";
  private replaceHistoryDraft = "";
  private applyingHistory = false;

  onUserInput(kind: "find" | "replace"): void {
    if (this.applyingHistory) {
      return;
    }
    if (kind === "find") {
      this.findHistoryIndex = -1;
    } else {
      this.replaceHistoryIndex = -1;
    }
  }

  record(kind: "find" | "replace", value: string): void {
    const list = kind === "find" ? this.findHistory : this.replaceHistory;
    if (value.length > 0) {
      const existing = list.indexOf(value);
      if (existing >= 0) {
        list.splice(existing, 1);
      }
      list.unshift(value);
      if (list.length > SearchInputHistory.MAX_HISTORY) {
        list.length = SearchInputHistory.MAX_HISTORY;
      }
    }
    if (kind === "find") {
      this.findHistoryIndex = -1;
    } else {
      this.replaceHistoryIndex = -1;
    }
  }

  cycle(kind: "find" | "replace", target: HTMLTextAreaElement, older: boolean): boolean {
    const isFind = kind === "find";
    const list = isFind ? this.findHistory : this.replaceHistory;
    if (list.length === 0) {
      return false;
    }

    let idx = isFind ? this.findHistoryIndex : this.replaceHistoryIndex;
    if (older) {
      if (idx === -1) {
        if (isFind) {
          this.findHistoryDraft = target.value;
        } else {
          this.replaceHistoryDraft = target.value;
        }
      }
      const nextIdx = Math.min(list.length - 1, idx + 1);
      if (nextIdx === idx) {
        return true;
      }
      idx = nextIdx;
    } else {
      if (idx === -1) {
        return false;
      }
      idx -= 1;
    }

    if (isFind) {
      this.findHistoryIndex = idx;
    } else {
      this.replaceHistoryIndex = idx;
    }

    const nextValue =
      idx === -1 ? (isFind ? this.findHistoryDraft : this.replaceHistoryDraft) : (list[idx] ?? "");
    this.applyingHistory = true;
    try {
      target.value = nextValue;
      target.dispatchEvent(new Event("input", { bubbles: true }));
      target.setSelectionRange(nextValue.length, nextValue.length);
    } finally {
      this.applyingHistory = false;
    }
    return true;
  }
}
