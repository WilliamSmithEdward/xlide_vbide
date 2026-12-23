/**
 * Finds the 0-based closing line index of the form markup element whose opening tag begins on
 * `startIndex`, balancing nested open/close tags by tag name across multi-line tags, double-quoted
 * attribute values (including VBA doubled quotes `""` and literal `>`), and `<!-- ... -->` comments.
 *
 * Returns `-1` when the element never closes (or an enclosing ancestor closes before it does).
 */
export function findElementEndLine(
  lines: readonly string[],
  startIndex: number,
  startCol = 0,
): number {
  if (startIndex < 0 || startIndex >= lines.length) {
    return -1;
  }

  const stack: string[] = [];
  let opened = false;
  let inComment = false;
  let inTag = false;
  let inQuote = false;
  let tagIsClose = false;
  let sawTagContent = false;
  let readingName = false;
  let tagName = "";
  let lastNonSpace = "";

  for (let line = startIndex; line < lines.length; line += 1) {
    const text = lines[line] ?? "";
    let col = line === startIndex ? Math.max(0, startCol) : 0;

    while (col < text.length) {
      if (inComment) {
        const end = text.indexOf("-->", col);
        if (end < 0) {
          col = text.length;
        } else {
          inComment = false;
          col = end + 3;
        }
        continue;
      }

      if (!inTag) {
        const lt = text.indexOf("<", col);
        if (lt < 0) {
          break;
        }
        if (text.startsWith("<!--", lt)) {
          inComment = true;
          col = lt + 4;
          continue;
        }
        inTag = true;
        inQuote = false;
        tagIsClose = false;
        sawTagContent = false;
        readingName = false;
        tagName = "";
        lastNonSpace = "";
        col = lt + 1;
        continue;
      }

      const ch = text[col] ?? "";
      if (inQuote) {
        if (ch === '"') {
          if (text[col + 1] === '"') {
            col += 2;
            continue;
          }
          inQuote = false;
          lastNonSpace = '"';
        }
        col += 1;
        continue;
      }

      if (ch === '"') {
        inQuote = true;
        readingName = false;
        sawTagContent = true;
        lastNonSpace = '"';
        col += 1;
        continue;
      }

      if (ch === ">") {
        const lower = tagName.toLowerCase();
        if (tagIsClose) {
          const matchIndex = stack.lastIndexOf(lower);
          if (matchIndex < 0) {
            return -1;
          }
          stack.length = matchIndex;
        } else if (lastNonSpace === "/") {
          opened = true;
        } else if (lower.length > 0) {
          stack.push(lower);
          opened = true;
        }
        inTag = false;
        if (opened && stack.length === 0) {
          return line;
        }
        col += 1;
        continue;
      }

      if (ch === " " || ch === "\t" || ch === "\r") {
        if (readingName && tagName.length > 0) {
          readingName = false;
        }
        col += 1;
        continue;
      }

      if (!sawTagContent && ch === "/") {
        tagIsClose = true;
        sawTagContent = true;
        lastNonSpace = ch;
        col += 1;
        continue;
      }

      if (!sawTagContent || (tagIsClose && !readingName && tagName.length === 0)) {
        readingName = true;
      }
      if (readingName) {
        if (ch === "/") {
          readingName = false;
        } else {
          tagName += ch;
        }
      }

      sawTagContent = true;
      lastNonSpace = ch;
      col += 1;
    }

    if (!inTag && !inComment && opened && stack.length === 0) {
      return line;
    }
  }

  return -1;
}

export interface TagAttribute {
  name: string;
  value: string;
  /** Offset of the attribute's leading whitespace inside the scanned string. */
  fullStart: number;
  /** Offset of the attribute name inside the scanned string. */
  start: number;
  /** Offset immediately after the attribute value inside the scanned string. */
  end: number;
}

function scanTagCloseSegment(
  text: string,
  start: number,
  initialQuoted: boolean,
): { close: number; quoted: boolean } {
  let scan = start;
  let quoted = initialQuoted;
  while (scan < text.length) {
    const ch = text[scan];
    if (ch === '"') {
      if (quoted && text[scan + 1] === '"') {
        scan += 2;
        continue;
      }
      quoted = !quoted;
    } else if (ch === ">" && !quoted) {
      return { close: scan, quoted };
    }
    scan += 1;
  }
  return { close: -1, quoted };
}

/**
 * Finds the closing `>` of a single-line opening tag starting at `open`, respecting VBA-style
 * doubled quotes (`""`) inside quoted attribute values. Returns -1 when unclosed or unbalanced.
 */
export function findTagClose(text: string, open: number): number {
  return scanTagCloseSegment(text, open + 1, false).close;
}

/**
 * Escapes double quotes (`""`), control characters (`&#13;`, `&#10;`, `&#9;`, `&#N;`), and `&#`
 * sequences (`&#38;#`) for single-line form markup quoted attributes, matching `FormMarkup.Quoted`.
 */
export function escapeMarkupQuoted(value: string): string {
  let out = "";
  for (let i = 0; i < value.length; i += 1) {
    const ch = value[i]!;
    const code = value.charCodeAt(i);
    if (ch === '"') {
      out += '""';
    } else if (ch === "&" && value[i + 1] === "#") {
      out += "&#38;";
    } else if (code < 0x20 || code === 0x7f) {
      out += `&#${code};`;
    } else {
      out += ch;
    }
  }
  return out;
}

/**
 * Decodes numeric character references (`&#10;`, `&#13;`, `&#x0A;`, `&#38;`) inside a scanned
 * quoted attribute value, leaving non-matching `&` sequences (such as `&OK` or `&H8000000F&`) intact.
 */
export function unescapeMarkupNumericEntities(raw: string): string {
  if (!raw.includes("&#")) {
    return raw;
  }
  return raw.replace(
    /&#(?:([0-9]{1,7})|[xX]([0-9A-Fa-f]{1,6}));/g,
    (whole, dec?: string, hex?: string) => {
      const cp = dec !== undefined ? Number.parseInt(dec, 10) : Number.parseInt(hex!, 16);
      if (!Number.isFinite(cp) || cp < 0 || cp > 0x10ffff || (cp >= 0xd800 && cp <= 0xdfff)) {
        return whole;
      }
      return String.fromCodePoint(cp);
    },
  );
}

export interface OpeningTagSpan {
  /** 0-based inclusive end line index where the opening tag's closing `>` sits. */
  endLineIndex: number;
  /** Joined `\n`-delimited text of lines `startLineIndex..endLineIndex`. */
  text: string;
  /** Offset of `<` inside `text`. */
  openOffset: number;
  /** Offset of closing `>` inside `text` (`-1` when unclosed). */
  closeOffset: number;
}

/**
 * Reads the opening tag beginning at `openCol` (or the first `<` on `startLineIndex`), joining
 * continuation lines when attributes or multi-line quoted strings wrap across lines.
 */
export function readOpeningTagSpan(
  lines: readonly string[],
  startLineIndex: number,
  openCol = 0,
): OpeningTagSpan | null {
  if (startLineIndex < 0 || startLineIndex >= lines.length) {
    return null;
  }
  const first = lines[startLineIndex] ?? "";
  const openOffset = first.indexOf("<", openCol);
  if (openOffset < 0) {
    return null;
  }
  let state = scanTagCloseSegment(first, openOffset + 1, false);
  if (state.close >= 0) {
    return {
      endLineIndex: startLineIndex,
      text: first,
      openOffset,
      closeOffset: state.close,
    };
  }

  const parts: string[] = [first];
  let prefixLen = first.length;
  for (let idx = startLineIndex + 1; idx < lines.length; idx += 1) {
    const nextLine = lines[idx] ?? "";
    state = scanTagCloseSegment(nextLine, 0, state.quoted);
    parts.push(nextLine);
    if (state.close >= 0) {
      return {
        endLineIndex: idx,
        text: parts.join("\n"),
        openOffset,
        closeOffset: prefixLen + 1 + state.close,
      };
    }
    prefixLen += 1 + nextLine.length;
  }

  return {
    endLineIndex: startLineIndex,
    text: first,
    openOffset,
    closeOffset: -1,
  };
}

/**
 * Scans attributes from the inside of an opening tag (e.g. `<Label Name="L1" Caption="A ""B""">`,
 * passed without the trailing `>` or `/>`). Honors VBA doubled quotes so attribute-like substrings
 * inside quoted values are never misread as attributes.
 */
export function scanTagAttributes(inner: string): TagAttribute[] {
  const attrs: TagAttribute[] = [];
  let i = 0;

  while (i < inner.length && (inner[i] === " " || inner[i] === "\t" || inner[i] === "<")) {
    i += 1;
  }
  while (i < inner.length && !/[\s/>=]/.test(inner[i]!)) {
    i += 1;
  }

  while (i < inner.length) {
    const fullStart = i;
    while (i < inner.length && /\s/.test(inner[i]!)) {
      i += 1;
    }
    if (i >= inner.length || inner[i] === "/") {
      break;
    }

    const nameStart = i;
    while (i < inner.length && /[A-Za-z0-9_.-]/.test(inner[i]!)) {
      i += 1;
    }
    const name = inner.slice(nameStart, i);
    if (name.length === 0) {
      i += 1;
      continue;
    }

    while (i < inner.length && /\s/.test(inner[i]!)) {
      i += 1;
    }
    if (inner[i] !== "=") {
      continue;
    }
    i += 1;
    while (i < inner.length && /\s/.test(inner[i]!)) {
      i += 1;
    }

    if (inner[i] === '"') {
      i += 1;
      let value = "";
      while (i < inner.length) {
        if (inner[i] === '"') {
          if (inner[i + 1] === '"') {
            value += '"';
            i += 2;
            continue;
          }
          i += 1;
          break;
        }
        value += inner[i];
        i += 1;
      }
      attrs.push({
        name,
        value: unescapeMarkupNumericEntities(value),
        fullStart,
        start: nameStart,
        end: i,
      });
    } else {
      const valueStart = i;
      while (i < inner.length && !/[\s/>]/.test(inner[i]!)) {
        i += 1;
      }
      attrs.push({
        name,
        value: inner.slice(valueStart, i),
        fullStart,
        start: nameStart,
        end: i,
      });
    }
  }

  return attrs;
}

export interface ControlHeaderLocation {
  /** 1-based line number where the opening `<` sits. */
  readonly line: number;
  /** 0-based column index of `<` on `line`. */
  readonly openCol: number;
  /** Tag name (e.g. `Form`, `Frame`, `Label`, `Tab`). */
  readonly tagName: string;
  /** Raw `Name` attribute value. */
  readonly name: string;
}

function walkOpeningControlTags(
  lines: readonly string[],
  visit: (loc: ControlHeaderLocation) => boolean | void,
): void {
  let inComment = false;

  for (let lineIdx = 0; lineIdx < lines.length; lineIdx++) {
    let text = lines[lineIdx] ?? "";
    let col = 0;

    while (col < text.length) {
      if (inComment) {
        const close = text.indexOf("-->", col);
        if (close < 0) {
          break;
        }
        inComment = false;
        col = close + 3;
        continue;
      }

      const open = text.indexOf("<", col);
      if (open < 0) {
        break;
      }

      if (text.startsWith("<!--", open)) {
        inComment = true;
        col = open + 4;
        continue;
      }

      if (text[open + 1] === "/" || !/[A-Za-z_]/.test(text[open + 1] ?? "")) {
        col = open + 1;
        continue;
      }

      const startLine = lineIdx + 1;
      const span = readOpeningTagSpan(lines, lineIdx, open);
      const spanText = span ? span.text : text;
      const close = span ? span.closeOffset : -1;
      const rawBody = close >= 0 ? spanText.slice(open, close) : spanText.slice(open);
      const inner = rawBody.trimEnd().endsWith("/")
        ? rawBody.slice(0, rawBody.lastIndexOf("/"))
        : rawBody;
      const tagName = /^<([A-Za-z_][\w.]*)/.exec(inner)?.[1] ?? "";
      const attrs = scanTagAttributes(inner);
      const nameAttr = attrs.find((attr) => attr.name.toLowerCase() === "name");
      if (nameAttr) {
        const stop = visit({
          line: startLine,
          openCol: open,
          tagName,
          name: nameAttr.value,
        });
        if (stop === true) {
          return;
        }
      }

      if (span && span.endLineIndex > lineIdx && close >= 0) {
        const lastNewline = spanText.lastIndexOf("\n", close);
        lineIdx = span.endLineIndex;
        text = lines[lineIdx] ?? "";
        col = lastNewline >= 0 ? close - lastNewline : text.length;
      } else {
        col = close >= 0 ? close + 1 : text.length;
      }
    }
  }
}

/**
 * Indexes every control's opening tag location (`{ line, openCol, tagName, name }`) by lowercased
 * `Name` in a single O(L) pass, distinguishing multiple tags declared on the same line.
 */
export function indexControlHeaderSpans(
  lines: readonly string[],
): Map<string, ControlHeaderLocation> {
  const index = new Map<string, ControlHeaderLocation>();
  walkOpeningControlTags(lines, (loc) => {
    const key = loc.name.toLowerCase();
    if (!index.has(key)) {
      index.set(key, loc);
    }
  });
  return index;
}

/**
 * Indexes every control's opening tag line (1-based) by lowercased Name in a single O(L) pass.
 * Keeps multi-select DesignerView operations O(L + M) instead of O(M * L).
 */
export function indexControlHeaderLines(lines: readonly string[]): Map<string, number> {
  const index = new Map<string, number>();
  walkOpeningControlTags(lines, (loc) => {
    const key = loc.name.toLowerCase();
    if (!index.has(key)) {
      index.set(key, loc.line);
    }
  });
  return index;
}

/**
 * Returns the 1-based line number of the opening tag declaring `Name="<name>"` (case-insensitive),
 * skipping XML comments and respecting quoted `>` and `""` escapes. Returns 0 when not found.
 */
export function findControlHeaderLine(lines: readonly string[], name: string): number {
  const target = name.toLowerCase();
  let foundLine = 0;
  walkOpeningControlTags(lines, (loc) => {
    if (loc.name.toLowerCase() === target) {
      foundLine = loc.line;
      return true;
    }
  });
  return foundLine;
}
