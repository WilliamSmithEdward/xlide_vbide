/**
 * Finds the 0-based closing line index of the form markup element whose opening tag begins on
 * `startIndex`, balancing nested open/close tags by tag name across multi-line tags, double-quoted
 * attribute values (including VBA doubled quotes `""` and literal `>`), and `<!-- ... -->` comments.
 *
 * Returns `-1` when the element never closes (or an enclosing ancestor closes before it does).
 */
export function findElementEndLine(lines: readonly string[], startIndex: number): number {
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
    let col = 0;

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
        if (ch === "\"") {
          if (text[col + 1] === "\"") {
            col += 2;
            continue;
          }
          inQuote = false;
          lastNonSpace = "\"";
        }
        col += 1;
        continue;
      }

      if (ch === "\"") {
        inQuote = true;
        readingName = false;
        sawTagContent = true;
        lastNonSpace = "\"";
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

/**
 * Finds the closing `>` of a single-line opening tag starting at `open`, respecting VBA-style
 * doubled quotes (`""`) inside quoted attribute values. Returns -1 when unclosed or unbalanced.
 */
export function findTagClose(text: string, open: number): number {
  let scan = open + 1;
  let quoted = false;
  while (scan < text.length) {
    const ch = text[scan];
    if (ch === "\"") {
      if (quoted && text[scan + 1] === "\"") {
        scan += 2;
        continue;
      }
      quoted = !quoted;
    } else if (ch === ">" && !quoted) {
      return scan;
    }
    scan += 1;
  }
  return -1;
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
    while (i < inner.length && (inner[i] === " " || inner[i] === "\t" || inner[i] === "\r")) {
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

    while (i < inner.length && (inner[i] === " " || inner[i] === "\t")) {
      i += 1;
    }
    if (inner[i] !== "=") {
      continue;
    }
    i += 1;
    while (i < inner.length && (inner[i] === " " || inner[i] === "\t")) {
      i += 1;
    }

    if (inner[i] === "\"") {
      i += 1;
      let value = "";
      while (i < inner.length) {
        if (inner[i] === "\"") {
          if (inner[i + 1] === "\"") {
            value += "\"";
            i += 2;
            continue;
          }
          i += 1;
          break;
        }
        value += inner[i];
        i += 1;
      }
      attrs.push({ name, value, fullStart, start: nameStart, end: i });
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

/**
 * Returns the 1-based line number of the opening tag declaring `Name="<name>"` (case-insensitive),
 * skipping XML comments and respecting quoted `>` and `""` escapes. Returns 0 when not found.
 */
/**
 * Indexes every control's opening tag line (1-based) by lowercased Name in a single O(L) pass.
 * Keeps multi-select DesignerView operations O(L + M) instead of O(M * L).
 */
export function indexControlHeaderLines(lines: readonly string[]): Map<string, number> {
  const index = new Map<string, number>();
  let inComment = false;

  for (let lineIdx = 0; lineIdx < lines.length; lineIdx++) {
    const text = lines[lineIdx] ?? "";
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

      const close = findTagClose(text, open);
      const rawBody = close >= 0 ? text.slice(open, close) : text.slice(open);
      const inner = rawBody.trimEnd().endsWith("/")
        ? rawBody.slice(0, rawBody.lastIndexOf("/"))
        : rawBody;
      const attrs = scanTagAttributes(inner);
      const nameAttr = attrs.find((attr) => attr.name.toLowerCase() === "name");
      if (nameAttr) {
        const key = nameAttr.value.toLowerCase();
        if (!index.has(key)) {
          index.set(key, lineIdx + 1);
        }
      }

      col = close >= 0 ? close + 1 : text.length;
    }
  }

  return index;
}

export function findControlHeaderLine(lines: readonly string[], name: string): number {
  const target = name.toLowerCase();
  let inComment = false;

  for (let lineIdx = 0; lineIdx < lines.length; lineIdx++) {
    const text = lines[lineIdx] ?? "";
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

      const close = findTagClose(text, open);
      const rawBody = close >= 0 ? text.slice(open, close) : text.slice(open);
      const inner = rawBody.trimEnd().endsWith("/")
        ? rawBody.slice(0, rawBody.lastIndexOf("/"))
        : rawBody;
      const attrs = scanTagAttributes(inner);
      if (attrs.some((attr) => attr.name.toLowerCase() === "name" && attr.value.toLowerCase() === target)) {
        return lineIdx + 1;
      }

      col = close >= 0 ? close + 1 : text.length;
    }
  }

  return 0;
}
