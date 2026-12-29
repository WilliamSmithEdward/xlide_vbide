/*
 * Safe, zero-dependency Markdown renderer for release notes in the Update Available modal (#581).
 *
 * Release notes arrive from the GitHub Releases feed and may be truncated at ReleaseFeed.NotesLimit
 * (6000 chars). Every node is constructed via DOM APIs (createElement / createTextNode) with zero
 * innerHTML usage, raw HTML tags stay escaped as plain text, remote images are never loaded, unsafe
 * link schemes are rejected, and all scans stay linear-time on pathological inputs.
 */

/** Exact external URLs permitted by the host's OpenExternal allowlist. */
export const ALLOWED_HOST_EXTERNAL_URLS: ReadonlySet<string> = new Set([
  "https://github.com/sponsors/WilliamSmithEdward",
  "https://www.paypal.com/donate/?business=ML855BRLNR838&no_recurring=0&item_name=VBA+has+always+treated+me+well.+It+was+how+I+first+grew+professional+as+a+programmer%2C+I%27m+happy+to+show+it+some+love+%E2%9D%A4%EF%B8%8F&currency_code=USD",
  "https://cash.app/$williamesmithjcil",
  "https://github.com/WilliamSmithEdward/xlide_vbide/blob/main/locales/README.md",
  "https://github.com/WilliamSmithEdward/xlide_vbide/issues",
]);

export interface ReleaseNotesRenderOptions {
  /** The release's own GitHub page URL, if available. */
  releasePageUrl?: string | null | undefined;
  /** Opens the release page through the host updater action ("notes"). */
  openReleasePage?: (() => void) | undefined;
  /** Opens a host-allowlisted external product URL. */
  openExternal?: ((url: string) => void) | undefined;
  /** Override allowed external URLs (defaults to ALLOWED_HOST_EXTERNAL_URLS). */
  allowedExternalUrls?: ReadonlySet<string> | undefined;
}

const MAX_BLOCK_DEPTH = 4;
const MAX_INLINE_DEPTH = 6;
const ASCII_PUNCT = "!\"#$%&'()*+,-./:;<=>?@[\\]^_`{|}~";

function hasControlOrSpace(value: string): boolean {
  for (let i = 0; i < value.length; i += 1) {
    const code = value.charCodeAt(i);
    if (code <= 0x20 || code === 0x7f) {
      return true;
    }
  }
  return false;
}

/**
 * Parses and validates an external release-note URL. Allows clean `https:` URLs without embedded
 * credentials or control characters, and rejects `javascript:`, `data:`, `file:`, `http:`, etc.
 */
export function parseSafeReleaseUrl(raw: string): string | null {
  const trimmed = raw.trim();
  if (!trimmed || hasControlOrSpace(trimmed)) {
    return null;
  }
  try {
    const parsed = new URL(trimmed);
    if (parsed.protocol !== "https:") {
      return null;
    }
    if (!parsed.hostname || parsed.username || parsed.password) {
      return null;
    }
    return parsed.href;
  } catch {
    return null;
  }
}

/** Renders release-note Markdown into a safe DocumentFragment built strictly via DOM APIs. */
export function renderReleaseNotesMarkdown(
  markdown: string,
  options: ReleaseNotesRenderOptions = {},
): DocumentFragment {
  const fragment = document.createDocumentFragment();
  if (!markdown) {
    return fragment;
  }
  const normalized = markdown.replace(/\r\n?/g, "\n");
  const lines = normalized.split("\n");
  renderBlocks(lines, 0, lines.length, fragment, options, 0);
  return fragment;
}

interface ListItemMatch {
  indent: number;
  ordered: boolean;
  start: number;
  content: string;
}

function measureIndent(prefix: string): number {
  let width = 0;
  for (let i = 0; i < prefix.length; i += 1) {
    width += prefix[i] === "\t" ? 2 : 1;
  }
  return width;
}

function matchFenceStart(line: string): { char: "`" | "~"; length: number } | null {
  const match = /^ {0,3}(`{3,}|~{3,})(.*)$/.exec(line);
  if (!match) {
    return null;
  }
  const fence = match[1] ?? "";
  const info = match[2] ?? "";
  // CommonMark: backtick fence info strings may not contain backticks (keeps ```code``` inline).
  if (fence[0] === "`" && info.includes("`")) {
    return null;
  }
  return { char: fence[0] === "~" ? "~" : "`", length: fence.length };
}

function isFenceEnd(line: string, char: "`" | "~", minLength: number): boolean {
  const match = /^ {0,3}(`{3,}|~{3,})[ \t]*$/.exec(line);
  const fence = match?.[1];
  return Boolean(fence && fence[0] === char && fence.length >= minLength);
}

function matchHeading(line: string): { level: number; text: string } | null {
  const match = /^ {0,3}(#{1,6})(?:[ \t]+(.*))?$/.exec(line);
  if (!match) {
    return null;
  }
  const hashes = match[1] ?? "#";
  let text = (match[2] ?? "").trim();
  // Strip optional closing ATX hashes preceded by whitespace (or a line of hashes only).
  text = text.replace(/(?:^|[ \t])#+[ \t]*$/, "").trim();
  return { level: hashes.length, text };
}

function isHorizontalRule(line: string): boolean {
  return /^ {0,3}(?:(?:\*[ \t]*){3,}|(?:-[ \t]*){3,}|(?:_[ \t]*){3,})$/.test(line);
}

function matchBlockquote(line: string): string | null {
  const match = /^ {0,3}> ?(.*)$/.exec(line);
  return match ? (match[1] ?? "") : null;
}

function matchListItem(line: string): ListItemMatch | null {
  const ul = /^([ \t]*)([-*+])[ \t]+(.*)$/.exec(line);
  if (ul) {
    return {
      indent: measureIndent(ul[1] ?? ""),
      ordered: false,
      start: 1,
      content: ul[3] ?? "",
    };
  }
  const ol = /^([ \t]*)(\d{1,9})[.)][ \t]+(.*)$/.exec(line);
  if (ol) {
    return {
      indent: measureIndent(ol[1] ?? ""),
      ordered: true,
      start: Number.parseInt(ol[2] ?? "1", 10) || 1,
      content: ol[3] ?? "",
    };
  }
  return null;
}

function isBlockStart(line: string): boolean {
  return (
    matchFenceStart(line) !== null ||
    matchHeading(line) !== null ||
    isHorizontalRule(line) ||
    matchBlockquote(line) !== null ||
    matchListItem(line) !== null
  );
}

function renderBlocks(
  lines: string[],
  start: number,
  end: number,
  container: Node,
  options: ReleaseNotesRenderOptions,
  depth: number,
): void {
  let i = start;
  while (i < end) {
    const line = lines[i] ?? "";
    if (line.trim().length === 0) {
      i += 1;
      continue;
    }

    // Fenced code block
    const fence = matchFenceStart(line);
    if (fence) {
      i += 1;
      const codeLines: string[] = [];
      while (i < end) {
        const current = lines[i] ?? "";
        if (isFenceEnd(current, fence.char, fence.length)) {
          break;
        }
        codeLines.push(current);
        i += 1;
      }
      if (i < end) {
        i += 1; // consume closing fence
      }
      const pre = document.createElement("pre");
      pre.className = "update-notes-pre";
      pre.dir = "ltr";
      const code = document.createElement("code");
      code.textContent = codeLines.join("\n");
      pre.appendChild(code);
      container.appendChild(pre);
      continue;
    }

    // ATX Heading
    const heading = matchHeading(line);
    if (heading) {
      const tag = heading.level === 1 ? "h3" : heading.level === 2 ? "h4" : "h5";
      const el = document.createElement(tag);
      renderInline(heading.text, el, options, 0, false);
      container.appendChild(el);
      i += 1;
      continue;
    }

    // Horizontal rule
    if (isHorizontalRule(line)) {
      const hr = document.createElement("hr");
      hr.className = "update-notes-hr";
      container.appendChild(hr);
      i += 1;
      continue;
    }

    // Blockquote
    if (matchBlockquote(line) !== null) {
      const inner: string[] = [];
      while (i < end) {
        const quoted = matchBlockquote(lines[i] ?? "");
        if (quoted === null) {
          break;
        }
        inner.push(quoted);
        i += 1;
      }
      const bq = document.createElement("blockquote");
      bq.className = "update-notes-quote";
      if (depth < MAX_BLOCK_DEPTH) {
        renderBlocks(inner, 0, inner.length, bq, options, depth + 1);
      } else {
        appendParagraph(inner, bq, options);
      }
      container.appendChild(bq);
      continue;
    }

    // Ordered or unordered list (supports nested sub-lists and continuation lines)
    const firstItem = matchListItem(line);
    if (firstItem) {
      i = renderList(lines, i, end, firstItem, container, options, depth);
      continue;
    }

    // Paragraph (coalesces consecutive non-block lines)
    const paraLines: string[] = [line];
    i += 1;
    while (i < end) {
      const nextLine = lines[i] ?? "";
      if (nextLine.trim().length === 0 || isBlockStart(nextLine)) {
        break;
      }
      paraLines.push(nextLine);
      i += 1;
    }
    appendParagraph(paraLines, container, options);
  }
}

function renderList(
  lines: string[],
  start: number,
  end: number,
  firstItem: ListItemMatch,
  container: Node,
  options: ReleaseNotesRenderOptions,
  depth: number,
): number {
  const listEl = document.createElement(firstItem.ordered ? "ol" : "ul");
  if (firstItem.ordered && firstItem.start !== 1) {
    listEl.setAttribute("start", String(firstItem.start));
  }
  const baseIndent = firstItem.indent;
  let i = start;

  while (i < end) {
    const item = matchListItem(lines[i] ?? "");
    if (!item || item.ordered !== firstItem.ordered || item.indent !== baseIndent) {
      break;
    }

    const li = document.createElement("li");
    const leadLines: string[] = [item.content];
    const nestedLines: string[] = [];
    let collectingNested = false;
    i += 1;

    while (i < end) {
      const next = lines[i] ?? "";
      if (next.trim().length === 0) {
        // Look ahead past blank lines to see if indented content continues this list item.
        let look = i + 1;
        while (look < end && (lines[look] ?? "").trim().length === 0) {
          look += 1;
        }
        if (look < end) {
          const lookLine = lines[look] ?? "";
          const nextIndent = measureIndent((/^([ \t]*)/.exec(lookLine) ?? ["", ""])[1] ?? "");
          const nextItem = matchListItem(lookLine);
          if (nextIndent > baseIndent && (!nextItem || nextItem.indent > baseIndent)) {
            collectingNested = true;
            nestedLines.push("");
            i += 1;
            continue;
          }
        }
        break;
      }

      const nextIndent = measureIndent((/^([ \t]*)/.exec(next) ?? ["", ""])[1] ?? "");
      const nextItem = matchListItem(next);

      // A sibling item or outdented block ends this item.
      if (nextItem && nextItem.indent <= baseIndent) {
        break;
      }
      if (nextIndent <= baseIndent && isBlockStart(next)) {
        break;
      }

      if (nextIndent > baseIndent) {
        const stripped = stripLeadingIndent(next, Math.min(nextIndent, baseIndent + 2));
        if (!collectingNested && !isBlockStart(stripped)) {
          leadLines.push(stripped.trim());
        } else {
          collectingNested = true;
          nestedLines.push(stripped);
        }
        i += 1;
        continue;
      }

      // Lazy continuation line belonging to the current item's lead text.
      if (!collectingNested) {
        leadLines.push(next.trim());
        i += 1;
        continue;
      }
      break;
    }

    appendInlineLines(leadLines, li, options);
    if (nestedLines.length > 0) {
      if (depth < MAX_BLOCK_DEPTH) {
        renderBlocks(nestedLines, 0, nestedLines.length, li, options, depth + 1);
      } else {
        appendParagraph(nestedLines, li, options);
      }
    }
    listEl.appendChild(li);

    // Skip single blank line between loose list items of the same list.
    if (i < end && (lines[i] ?? "").trim().length === 0) {
      let look = i + 1;
      while (look < end && (lines[look] ?? "").trim().length === 0) {
        look += 1;
      }
      if (look < end) {
        const upcoming = matchListItem(lines[look] ?? "");
        if (upcoming && upcoming.ordered === firstItem.ordered && upcoming.indent === baseIndent) {
          i = look;
        }
      }
    }
  }

  container.appendChild(listEl);
  return i;
}

function stripLeadingIndent(line: string, columns: number): string {
  let col = 0;
  let idx = 0;
  while (idx < line.length && col < columns) {
    if (line[idx] === "\t") {
      col += 2;
      idx += 1;
    } else if (line[idx] === " ") {
      col += 1;
      idx += 1;
    } else {
      break;
    }
  }
  return line.slice(idx);
}

function appendParagraph(
  paraLines: string[],
  container: Node,
  options: ReleaseNotesRenderOptions,
): void {
  const p = document.createElement("p");
  appendInlineLines(paraLines, p, options);
  container.appendChild(p);
}

function appendInlineLines(
  lines: string[],
  container: Node,
  options: ReleaseNotesRenderOptions,
): void {
  let segment = "";
  for (let idx = 0; idx < lines.length; idx += 1) {
    const raw = lines[idx] ?? "";
    const hasHardBreak = idx < lines.length - 1 && /(?: {2,}|\\)$/.test(raw);
    const cleaned = hasHardBreak ? raw.replace(/(?: {2,}|\\)$/, "") : raw.trim();
    if (segment.length > 0) {
      segment += " " + cleaned;
    } else {
      segment = cleaned;
    }
    if (hasHardBreak) {
      renderInline(segment, container, options, 0, false);
      container.appendChild(document.createElement("br"));
      segment = "";
    }
  }
  if (segment.length > 0) {
    renderInline(segment, container, options, 0, false);
  }
}

function isAsciiWordChar(ch: string | undefined): boolean {
  return ch !== undefined && /[A-Za-z0-9]/.test(ch);
}

function isWhitespace(ch: string | undefined): boolean {
  return ch !== undefined && /\s/.test(ch);
}

function findMatchingBackticks(text: string, from: number, count: number): number {
  let idx = from;
  while (idx < text.length) {
    if (text[idx] === "`") {
      let run = 1;
      while (idx + run < text.length && text[idx + run] === "`") {
        run += 1;
      }
      if (run === count) {
        return idx;
      }
      idx += run;
    } else {
      idx += 1;
    }
  }
  return -1;
}

function findClosingDelimiter(text: string, from: number, delim: string): number {
  const isUnderscore = delim[0] === "_";
  const dLen = delim.length;
  let idx = from;

  while (idx <= text.length - dLen) {
    const ch = text[idx];
    if (ch === "\\" && idx + 1 < text.length) {
      idx += 2;
      continue;
    }
    // Skip inline code spans so delimiters inside `code` never close emphasis prematurely.
    if (ch === "`") {
      let run = 1;
      while (idx + run < text.length && text[idx + run] === "`") {
        run += 1;
      }
      const closeTick = findMatchingBackticks(text, idx + run, run);
      if (closeTick !== -1) {
        idx = closeTick + run;
        continue;
      }
      idx += run;
      continue;
    }

    if (text.startsWith(delim, idx)) {
      const prev = idx > 0 ? text[idx - 1] : undefined;
      const next = text[idx + dLen];
      // For `**` / `__` meeting a trailing `***` / `___` (e.g. `**bold *italic***`), match the
      // trailing pair so the inner single delimiter stays intact.
      if (
        dLen === 2 &&
        next === delim[0] &&
        text[idx + dLen + 1] !== delim[0] &&
        !isWhitespace(prev)
      ) {
        if (!isUnderscore || !isAsciiWordChar(text[idx + dLen + 1])) {
          return idx + 1;
        }
      }
      // For single `*` or `_`, require an exact single delimiter (never split a `**` / `__` run).
      const exactRun = dLen > 1 || (prev !== delim && next !== delim);
      const validClose =
        !isWhitespace(prev) && exactRun && (!isUnderscore || !isAsciiWordChar(next));
      if (validClose && idx > from) {
        return idx;
      }
    }
    idx += 1;
  }
  return -1;
}

function parseLinkOrImage(
  text: string,
  openBracket: number,
): { label: string; url: string; endIndex: number } | null {
  let idx = openBracket + 1;
  let bracketDepth = 1;
  while (idx < text.length && bracketDepth > 0) {
    const ch = text[idx];
    if (ch === "\\" && idx + 1 < text.length) {
      idx += 2;
      continue;
    }
    if (ch === "`") {
      let run = 1;
      while (idx + run < text.length && text[idx + run] === "`") {
        run += 1;
      }
      const closeTick = findMatchingBackticks(text, idx + run, run);
      idx = closeTick !== -1 ? closeTick + run : idx + run;
      continue;
    }
    if (ch === "[") {
      bracketDepth += 1;
    } else if (ch === "]") {
      bracketDepth -= 1;
      if (bracketDepth === 0) {
        break;
      }
    }
    idx += 1;
  }
  if (bracketDepth !== 0 || text[idx + 1] !== "(") {
    return null;
  }

  const label = text.slice(openBracket + 1, idx);
  let p = idx + 2;
  while (p < text.length && isWhitespace(text[p])) {
    p += 1;
  }

  let rawUrl: string;
  if (text[p] === "<") {
    const closeAngle = text.indexOf(">", p + 1);
    if (closeAngle === -1) {
      return null;
    }
    rawUrl = text.slice(p + 1, closeAngle);
    p = closeAngle + 1;
  } else {
    const urlStart = p;
    let parenDepth = 0;
    while (p < text.length) {
      const ch = text[p];
      if (ch === "\\" && p + 1 < text.length) {
        p += 2;
        continue;
      }
      if (isWhitespace(ch)) {
        break;
      }
      if (ch === "(") {
        parenDepth += 1;
      } else if (ch === ")") {
        if (parenDepth === 0) {
          break;
        }
        parenDepth -= 1;
      }
      p += 1;
    }
    rawUrl = text.slice(urlStart, p);
  }

  // Skip optional whitespace and optional quoted title before closing ')'.
  while (p < text.length && isWhitespace(text[p])) {
    p += 1;
  }
  if (p < text.length && (text[p] === '"' || text[p] === "'")) {
    const quote = text[p];
    p += 1;
    while (p < text.length && text[p] !== quote) {
      if (text[p] === "\\" && p + 1 < text.length) {
        p += 2;
      } else {
        p += 1;
      }
    }
    if (text[p] !== quote) {
      return null;
    }
    p += 1;
    while (p < text.length && isWhitespace(text[p])) {
      p += 1;
    }
  }

  if (text[p] !== ")") {
    return null;
  }

  return { label, url: rawUrl, endIndex: p + 1 };
}

function renderInline(
  text: string,
  container: Node,
  options: ReleaseNotesRenderOptions,
  depth: number,
  inLink: boolean,
): void {
  if (!text) {
    return;
  }
  if (depth >= MAX_INLINE_DEPTH) {
    container.appendChild(document.createTextNode(text));
    return;
  }

  const allowedUrls = options.allowedExternalUrls ?? ALLOWED_HOST_EXTERNAL_URLS;
  const safeReleasePage = options.releasePageUrl
    ? parseSafeReleaseUrl(options.releasePageUrl)
    : null;

  // Linear-time guards: once a delimiter or bracket fails to find a match before EOF, skip rescanning.
  const failedDelims = new Set<string>();
  const failedTickRuns = new Set<number>();
  let failedLinks = false;

  let plain = "";
  const flushPlain = (): void => {
    if (plain.length > 0) {
      container.appendChild(document.createTextNode(plain));
      plain = "";
    }
  };

  let i = 0;
  while (i < text.length) {
    const ch = text[i];

    // 1. Backslash escape for ASCII punctuation
    const nextChar = text[i + 1];
    if (ch === "\\" && nextChar !== undefined && ASCII_PUNCT.includes(nextChar)) {
      plain += nextChar;
      i += 2;
      continue;
    }

    // 2. Inline code span (`code` or ``code``)
    if (ch === "`") {
      let run = 1;
      while (i + run < text.length && text[i + run] === "`") {
        run += 1;
      }
      if (!failedTickRuns.has(run)) {
        const close = findMatchingBackticks(text, i + run, run);
        if (close !== -1) {
          flushPlain();
          let codeText = text.slice(i + run, close);
          if (
            codeText.length >= 2 &&
            codeText.startsWith(" ") &&
            codeText.endsWith(" ") &&
            !/^ +$/.test(codeText)
          ) {
            codeText = codeText.slice(1, -1);
          }
          const code = document.createElement("code");
          code.dir = "ltr";
          code.textContent = codeText;
          container.appendChild(code);
          i = close + run;
          continue;
        }
        failedTickRuns.add(run);
      }
      plain += text.slice(i, i + run);
      i += run;
      continue;
    }

    // 3. Markdown image (![alt](url)): never issue remote image loads; render alt text safely.
    if (ch === "!" && text[i + 1] === "[" && !failedLinks) {
      const parsed = parseLinkOrImage(text, i + 1);
      if (parsed) {
        if (parsed.label.trim().length > 0) {
          flushPlain();
          renderInline(parsed.label, container, options, depth + 1, true);
        }
        i = parsed.endIndex;
        continue;
      }
    }

    // 4. Markdown link ([label](url))
    if (ch === "[" && !inLink && !failedLinks) {
      const parsed = parseLinkOrImage(text, i);
      if (parsed) {
        flushPlain();
        const safeUrl = parseSafeReleaseUrl(parsed.url);
        if (!safeUrl) {
          // Reject unsafe schemes (javascript:, data:, file:, http:, etc.): render label only.
          renderInline(parsed.label, container, options, depth + 1, true);
        } else if (safeReleasePage && safeUrl === safeReleasePage && options.openReleasePage) {
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "update-notes-link";
          btn.title = safeUrl;
          btn.addEventListener("click", () => options.openReleasePage?.());
          renderInline(parsed.label, btn, options, depth + 1, true);
          container.appendChild(btn);
        } else if (options.openExternal && allowedUrls.has(safeUrl)) {
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "update-notes-link";
          btn.title = safeUrl;
          btn.addEventListener("click", () => options.openExternal?.(safeUrl));
          renderInline(parsed.label, btn, options, depth + 1, true);
          container.appendChild(btn);
        } else {
          // Valid https: URL outside host's exact-list OpenExternal allowlist: show label with safe URL tooltip.
          const span = document.createElement("span");
          span.className = "update-notes-link-ref";
          span.title = safeUrl;
          renderInline(parsed.label, span, options, depth + 1, true);
          container.appendChild(span);
        }
        i = parsed.endIndex;
        continue;
      }
      if (text.indexOf("](", i + 1) === -1) {
        failedLinks = true;
      }
    }

    // 5. Strikethrough (~~text~~)
    if (ch === "~" && text[i + 1] === "~" && !failedDelims.has("~~")) {
      if (!isWhitespace(text[i + 2])) {
        const close = findClosingDelimiter(text, i + 2, "~~");
        if (close !== -1) {
          flushPlain();
          const del = document.createElement("del");
          renderInline(text.slice(i + 2, close), del, options, depth + 1, inLink);
          container.appendChild(del);
          i = close + 2;
          continue;
        }
        failedDelims.add("~~");
      }
    }

    // 6. Emphasis / Strong (*, **, ***, _, __, ___)
    if (ch === "*" || ch === "_") {
      const isUnderscore = ch === "_";
      const prev = i > 0 ? text[i - 1] : undefined;
      let run = 1;
      while (i + run < text.length && text[i + run] === ch) {
        run += 1;
      }
      if (run > 3) {
        plain += text.slice(i, i + run);
        i += run;
        continue;
      }
      const canOpen = !isWhitespace(text[i + run]) && (!isUnderscore || !isAsciiWordChar(prev));
      if (canOpen) {
        let matched = false;
        for (let tryLen = run; tryLen >= 1; tryLen -= 1) {
          const delim = ch.repeat(tryLen);
          if (failedDelims.has(delim)) {
            continue;
          }
          if (isWhitespace(text[i + tryLen])) {
            continue;
          }
          const close = findClosingDelimiter(text, i + tryLen, delim);
          if (close !== -1) {
            flushPlain();
            const inner = text.slice(i + tryLen, close);
            if (tryLen === 3) {
              const strong = document.createElement("strong");
              const em = document.createElement("em");
              renderInline(inner, em, options, depth + 1, inLink);
              strong.appendChild(em);
              container.appendChild(strong);
            } else {
              const el = document.createElement(tryLen === 2 ? "strong" : "em");
              renderInline(inner, el, options, depth + 1, inLink);
              container.appendChild(el);
            }
            i = close + tryLen;
            matched = true;
            break;
          }
          failedDelims.add(delim);
        }
        if (matched) {
          continue;
        }
      }
    }

    plain += ch;
    i += 1;
  }

  flushPlain();
}
