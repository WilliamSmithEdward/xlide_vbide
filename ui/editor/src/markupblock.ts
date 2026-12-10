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
