/*
 * One side-by-side comparison, drawn one way.
 *
 * The import/export dialog and the Changes pane both show "this text became that text", and both
 * are handed the same rows by the same comparison in the host (ModuleSync.Diff). Drawing them
 * twice would be two chances for the two surfaces to disagree about what a removed line looks
 * like, so the drawing lives here and both call it.
 *
 * The rows come from the HOST rather than being worked out here on purpose: the comparison is
 * bounded there (a middle of more than 2,000 differing lines is answered as a block rather than
 * lined up, because the table for that is quadratic in memory), and a second implementation in
 * the page would not know that.
 */

/** One row of a side-by-side comparison, as the host reports it. */
export interface SyncDiffLine {
  leftNumber: number | null;
  rightNumber: number | null;
  left: string;
  right: string;
  kind: "equal" | "changed" | "added" | "removed" | "gap";
}

/** One segment of an intra-line diff: unchanged context or changed text. */
export interface InlineDiffSegment {
  text: string;
  changed: boolean;
}

const INLINE_TOKEN_RE = /[\p{L}\p{N}_]+|[ \t]+|[^\p{L}\p{N}_ \t]/gu;
const MAX_INLINE_LCS_CELLS = 4096;

function tokenizeInline(line: string): string[] {
  return line.match(INLINE_TOKEN_RE) ?? [];
}

function pushSegment(target: InlineDiffSegment[], text: string, changed: boolean): void {
  if (text.length === 0) {
    return;
  }
  const last = target[target.length - 1];
  if (last && last.changed === changed) {
    last.text += text;
  } else {
    target.push({ text, changed });
  }
}

/**
 * Computes token-level inline diff segments between a left (before) and right (after) line.
 * Trims common prefix/suffix in O(n) and runs bounded LCS on the differing middle so huge
 * lines remain fast while ordinary VBA edits highlight the exact changed identifiers/literals.
 */
export function diffInlineSegments(
  left: string,
  right: string,
): { left: InlineDiffSegment[]; right: InlineDiffSegment[] } {
  if (left === right) {
    const seg = left.length > 0 ? [{ text: left, changed: false }] : [];
    return { left: seg, right: seg.map((one) => ({ ...one })) };
  }

  const a = tokenizeInline(left);
  const b = tokenizeInline(right);

  let prefix = 0;
  const minLen = Math.min(a.length, b.length);
  while (prefix < minLen && a[prefix] === b[prefix]) {
    prefix++;
  }

  let suffix = 0;
  while (suffix < minLen - prefix && a[a.length - 1 - suffix] === b[b.length - 1 - suffix]) {
    suffix++;
  }

  const leftOut: InlineDiffSegment[] = [];
  const rightOut: InlineDiffSegment[] = [];

  if (prefix > 0) {
    const shared = a.slice(0, prefix).join("");
    pushSegment(leftOut, shared, false);
    pushSegment(rightOut, shared, false);
  }

  const midA = a.slice(prefix, a.length - suffix);
  const midB = b.slice(prefix, b.length - suffix);

  if (midA.length === 0) {
    pushSegment(rightOut, midB.join(""), true);
  } else if (midB.length === 0) {
    pushSegment(leftOut, midA.join(""), true);
  } else if (midA.length * midB.length > MAX_INLINE_LCS_CELLS) {
    pushSegment(leftOut, midA.join(""), true);
    pushSegment(rightOut, midB.join(""), true);
  } else {
    const m = midA.length;
    const n = midB.length;
    const cols = n + 1;
    const dp = new Uint16Array((m + 1) * cols);

    for (let i = m - 1; i >= 0; i--) {
      const rowOffset = i * cols;
      const nextRowOffset = (i + 1) * cols;
      for (let j = n - 1; j >= 0; j--) {
        if (midA[i] === midB[j]) {
          dp[rowOffset + j] = (dp[nextRowOffset + j + 1] ?? 0) + 1;
        } else {
          const down = dp[nextRowOffset + j] ?? 0;
          const rightCell = dp[rowOffset + j + 1] ?? 0;
          dp[rowOffset + j] = down >= rightCell ? down : rightCell;
        }
      }
    }

    let i = 0;
    let j = 0;
    while (i < m && j < n) {
      const leftTok = midA[i] ?? "";
      const rightTok = midB[j] ?? "";
      if (leftTok === rightTok) {
        pushSegment(leftOut, leftTok, false);
        pushSegment(rightOut, rightTok, false);
        i++;
        j++;
      } else if ((dp[(i + 1) * cols + j] ?? 0) >= (dp[i * cols + j + 1] ?? 0)) {
        pushSegment(leftOut, leftTok, true);
        i++;
      } else {
        pushSegment(rightOut, rightTok, true);
        j++;
      }
    }
    while (i < m) {
      pushSegment(leftOut, midA[i++] ?? "", true);
    }
    while (j < n) {
      pushSegment(rightOut, midB[j++] ?? "", true);
    }
  }

  if (suffix > 0) {
    const shared = a.slice(a.length - suffix).join("");
    pushSegment(leftOut, shared, false);
    pushSegment(rightOut, shared, false);
  }

  return { left: leftOut, right: rightOut };
}

function appendInlineSegments(
  cell: HTMLElement,
  segments: readonly InlineDiffSegment[],
  changedClass: string,
): void {
  for (const segment of segments) {
    if (!segment.changed) {
      cell.appendChild(document.createTextNode(segment.text));
      continue;
    }
    const span = document.createElement("span");
    span.className = changedClass;
    span.textContent = segment.text;
    cell.appendChild(span);
  }
}

/**
 * Draws the rows into `into`, replacing whatever was there.
 *
 * `prefix` names the css classes, so a pane can dress the rows as its own without the structure
 * being copied: `sync` gives `sync-diff-row`, `sync-gutter`, `sync-code`, `sync-gap`.
 */
export function drawDiffRows(
  into: HTMLElement,
  lines: readonly SyncDiffLine[],
  prefix = "sync",
  formatGap?: (raw: string) => string,
): void {
  const fragment = document.createDocumentFragment();

  for (const line of lines) {
    const row = document.createElement("div");
    row.className = `${prefix}-diff-row`;
    row.dataset.kind = line.kind;

    // A gap is a run of identical lines left out, and it spans the whole width: it belongs to
    // neither side, so drawing it in the left column would read as a line of the left file.
    if (line.kind === "gap") {
      const span = document.createElement("span");
      span.className = `${prefix}-gap`;
      span.textContent = formatGap ? formatGap(line.left) : line.left;
      row.appendChild(span);
      fragment.appendChild(row);
      continue;
    }

    // A line only one side has carries no number for the other, and the host spells that absence
    // as null rather than as a missing field. Tested for loosely on purpose: `=== undefined` let a
    // literal "null" through into the gutter.
    const leftNumber = document.createElement("span");
    leftNumber.className = `${prefix}-gutter`;
    leftNumber.textContent = line.leftNumber == null ? "" : String(line.leftNumber);

    const leftText = document.createElement("span");
    leftText.className = `${prefix}-code`;

    const rightNumber = document.createElement("span");
    rightNumber.className = `${prefix}-gutter`;
    rightNumber.textContent = line.rightNumber == null ? "" : String(line.rightNumber);

    const rightText = document.createElement("span");
    rightText.className = `${prefix}-code`;

    if (line.kind === "changed" && line.left.length > 0 && line.right.length > 0) {
      const inline = diffInlineSegments(line.left, line.right);
      appendInlineSegments(leftText, inline.left, `${prefix}-inline-del`);
      appendInlineSegments(rightText, inline.right, `${prefix}-inline-add`);
    } else {
      leftText.textContent = line.left;
      rightText.textContent = line.right;
    }

    row.append(leftNumber, leftText, rightNumber, rightText);
    fragment.appendChild(row);
  }

  into.replaceChildren(fragment);
}

/** Formats a side-by-side SyncDiffLine list into standard unified-diff text for clipboard export. */
export function formatUnifiedDiff(title: string, rows: readonly SyncDiffLine[]): string {
  const lines = [`--- ${title} (before)`, `+++ ${title} (after)`];
  for (const row of rows) {
    if (row.kind === "equal") {
      lines.push(` ${row.right}`);
    } else if (row.kind === "added") {
      lines.push(`+${row.right}`);
    } else if (row.kind === "removed") {
      lines.push(`-${row.left}`);
    } else if (row.kind === "changed") {
      lines.push(`-${row.left}`);
      lines.push(`+${row.right}`);
    } else if (row.kind === "gap") {
      lines.push("@@ ... @@");
    }
  }
  return lines.join("\n");
}
