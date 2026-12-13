import { lexM, type MToken } from "./mLexer";

interface LetFrame {
  readonly baseIndent: number;
  readonly parenDepth: number;
  readonly bracketDepth: number;
  readonly braceDepth: number;
  inBody: boolean;
}

/**
 * Checks whether a `[` at `all[openIdx]` is a field selector / projection (`[2026Q1]`, `[let]`,
 * `[Q1.2026]`, `[[A],[B]]`) rather than a record literal / record type (`[A = 1, B = 2]`).
 */
function isFieldSelectorBracket(all: readonly MToken[], openIdx: number): boolean {
  let depth = 0;
  for (let i = openIdx; i < all.length; i++) {
    const t = all[i]!;
    if (t.kind === "comment") continue;
    if (t.kind === "punct" && t.value === "[") {
      depth++;
    } else if (t.kind === "punct" && t.value === "]") {
      depth--;
      if (depth === 0) return true;
    } else if (depth === 1 && t.kind === "operator" && t.value === "=") {
      return false;
    }
  }
  return true;
}

/**
 * Deterministic Power Query M code formatter.
 * Formats `let ... in ...` blocks cleanly with consistent indentation, preserves all comments,
 * string literals, and field selectors (`[2026Q1]`, `[Q1.2026]`, `[let]`) verbatim, and handles
 * nested `let ... in` expressions and `section` documents without runaway indentation.
 */
export function formatMDocument(source: string, indentUnit = "    "): string {
  const lex = lexM(source);
  // Bail out cleanly if the source has unclosed strings/comments so formatting never corrupts text.
  if (lex.errors.length > 0) return source;
  const all = lex.allTokens;
  if (all.length === 0) return source;

  const lines: string[] = [];
  let indent = 0;
  let currentLine = "";

  const pushIndent = (): string => indentUnit.repeat(Math.max(0, indent));

  const flushLine = (): void => {
    const trimmed = currentLine.replace(/[ \t]+$/g, "");
    lines.push(trimmed);
    currentLine = "";
  };

  const ensureNewLine = (): void => {
    if (currentLine.trim().length > 0) {
      flushLine();
    }
  };

  const append = (text: string): void => {
    if (currentLine.length === 0 && text.length > 0) {
      currentLine = pushIndent() + text;
    } else {
      currentLine += text;
    }
  };

  let parenDepth = 0;
  let bracketDepth = 0;
  let braceDepth = 0;
  const letStack: LetFrame[] = [];
  const bracketIsSelectorStack: boolean[] = [];
  let lastCodeTok: MToken | undefined;
  let lastWasUnarySign = false;

  const topLet = (): LetFrame | undefined => letStack[letStack.length - 1];

  const isInActiveLetHeader = (): boolean => {
    const top = topLet();
    return (
      top !== undefined &&
      !top.inBody &&
      top.parenDepth === parenDepth &&
      top.bracketDepth === bracketDepth &&
      top.braceDepth === braceDepth
    );
  };

  const closeFinishedInBodiesAtCurrentDepth = (): void => {
    while (letStack.length > 0) {
      const top = letStack[letStack.length - 1]!;
      if (
        top.inBody &&
        top.parenDepth === parenDepth &&
        top.bracketDepth === bracketDepth &&
        top.braceDepth === braceDepth
      ) {
        letStack.pop();
        indent = top.baseIndent;
      } else {
        break;
      }
    }
  };

  const insideFieldSelector = (): boolean =>
    bracketIsSelectorStack.length > 0 && bracketIsSelectorStack[bracketIsSelectorStack.length - 1] === true;

  for (let i = 0; i < all.length; i++) {
    const tok = all[i]!;
    const prev: MToken | undefined = i > 0 ? all[i - 1] : undefined;
    const next: MToken | undefined = i + 1 < all.length ? all[i + 1] : undefined;

    if (tok.kind === "comment") {
      if (prev && prev.endLine === tok.startLine && currentLine.trim().length > 0) {
        currentLine += " " + tok.text;
        // Only force a newline for single-line // comments or when followed by a newline in source
        if (tok.text.startsWith("//") || !next || next.startLine > tok.endLine) {
          flushLine();
        }
      } else {
        ensureNewLine();
        append(tok.text);
        flushLine();
      }
      continue;
    }

    // Inside a field selector `[2026Q1]`, `[Q1.2026]`, `[let]`, preserve exact token adjacency!
    if (insideFieldSelector()) {
      if (tok.kind === "punct" && tok.value === "[") {
        bracketDepth++;
        bracketIsSelectorStack.push(isFieldSelectorBracket(all, i));
        append(tok.text);
        lastCodeTok = tok;
        lastWasUnarySign = false;
        continue;
      }
      if (tok.kind === "punct" && tok.value === "]") {
        if (bracketDepth > 0) bracketDepth--;
        bracketIsSelectorStack.pop();
        append(tok.text);
        lastCodeTok = tok;
        lastWasUnarySign = false;
        continue;
      }
      const adjacent = prev !== undefined && prev.kind !== "comment" && prev.end === tok.start;
      if (!adjacent && currentLine.trim().length > 0 && !currentLine.endsWith(" ") && !currentLine.endsWith("[")) {
        currentLine += " ";
      }
      append(tok.text);
      lastCodeTok = tok;
      lastWasUnarySign = false;
      continue;
    }

    if (tok.kind === "keyword" && tok.value === "let") {
      if (
        lastCodeTok &&
        lastCodeTok.kind !== "operator" &&
        lastCodeTok.kind !== "keyword" &&
        !(lastCodeTok.kind === "punct" && (lastCodeTok.value === "(" || lastCodeTok.value === "[" || lastCodeTok.value === "{" || lastCodeTok.value === ",")) &&
        currentLine.trim().length > 0
      ) {
        ensureNewLine();
      } else if (
        currentLine.trim().length > 0 &&
        !currentLine.endsWith(" ") &&
        !currentLine.endsWith("(") &&
        !currentLine.endsWith("[") &&
        !currentLine.endsWith("{")
      ) {
        currentLine += " ";
      }
      const baseIndent = indent;
      append("let");
      flushLine();
      letStack.push({
        baseIndent,
        parenDepth,
        bracketDepth,
        braceDepth,
        inBody: false,
      });
      indent = baseIndent + 1;
      lastCodeTok = tok;
      lastWasUnarySign = false;
      continue;
    }

    if (tok.kind === "keyword" && tok.value === "in") {
      closeFinishedInBodiesAtCurrentDepth();
      const top = topLet();
      if (
        top &&
        !top.inBody &&
        top.parenDepth === parenDepth &&
        top.bracketDepth === bracketDepth &&
        top.braceDepth === braceDepth
      ) {
        ensureNewLine();
        indent = top.baseIndent;
        append("in");
        flushLine();
        top.inBody = true;
        indent = top.baseIndent + 1;
        lastCodeTok = tok;
        lastWasUnarySign = false;
        continue;
      }
    }

    if (tok.kind === "punct") {
      if (tok.value === "(") {
        parenDepth++;
        const needsSpaceBefore =
          currentLine.trim().length > 0 &&
          !lastWasUnarySign &&
          lastCodeTok !== undefined &&
          (lastCodeTok.kind === "keyword" ||
            (lastCodeTok.kind === "operator" && lastCodeTok.value !== "@" && lastCodeTok.value !== "!") ||
            lastCodeTok.value === ",");
        if (needsSpaceBefore && !currentLine.endsWith(" ")) {
          currentLine += " ";
        }
        append(tok.text);
        lastCodeTok = tok;
        lastWasUnarySign = false;
        continue;
      }

      if (tok.value === "[") {
        const selector = isFieldSelectorBracket(all, i);
        bracketDepth++;
        bracketIsSelectorStack.push(selector);
        const needsSpaceBefore =
          currentLine.trim().length > 0 &&
          !lastWasUnarySign &&
          lastCodeTok !== undefined &&
          (lastCodeTok.kind === "keyword" ||
            (lastCodeTok.kind === "operator" && lastCodeTok.value !== "@" && lastCodeTok.value !== "!") ||
            lastCodeTok.value === ",");
        if (needsSpaceBefore && !currentLine.endsWith(" ")) {
          currentLine += " ";
        }
        append(tok.text);
        lastCodeTok = tok;
        lastWasUnarySign = false;
        continue;
      }

      if (tok.value === "{") {
        braceDepth++;
        const needsSpaceBefore =
          currentLine.trim().length > 0 &&
          !lastWasUnarySign &&
          lastCodeTok !== undefined &&
          (lastCodeTok.kind === "keyword" ||
            (lastCodeTok.kind === "operator" && lastCodeTok.value !== "@" && lastCodeTok.value !== "!") ||
            lastCodeTok.value === ",");
        if (needsSpaceBefore && !currentLine.endsWith(" ")) {
          currentLine += " ";
        }
        append(tok.text);
        lastCodeTok = tok;
        lastWasUnarySign = false;
        continue;
      }

      if (tok.value === ",") {
        closeFinishedInBodiesAtCurrentDepth();
        append(",");
        if (isInActiveLetHeader()) {
          // Keep same-line trailing comment attached to the step's comma instead of detaching onto next line
          const hasSameLineComment = next !== undefined && next.kind === "comment" && next.startLine === tok.endLine;
          if (!hasSameLineComment) {
            flushLine();
          }
        } else {
          currentLine += " ";
        }
        lastCodeTok = tok;
        lastWasUnarySign = false;
        continue;
      }

      if (tok.value === ";") {
        closeFinishedInBodiesAtCurrentDepth();
        append(";");
        const hasSameLineComment = next !== undefined && next.kind === "comment" && next.startLine === tok.endLine;
        if (!hasSameLineComment) {
          flushLine();
        }
        lastCodeTok = tok;
        lastWasUnarySign = false;
        continue;
      }

      // Closing delimiter ), ], }
      closeFinishedInBodiesAtCurrentDepth();
      if (tok.value === ")" && parenDepth > 0) parenDepth--;
      else if (tok.value === "]" && bracketDepth > 0) {
        bracketDepth--;
        bracketIsSelectorStack.pop();
      } else if (tok.value === "}" && braceDepth > 0) braceDepth--;

      currentLine = currentLine.replace(/ +$/g, "");
      append(tok.text);
      lastCodeTok = tok;
      lastWasUnarySign = false;
      continue;
    }

    if (tok.kind === "operator") {
      if (tok.value === "?" || tok.value === "!" || tok.value === "..") {
        append(tok.text);
        lastCodeTok = tok;
        lastWasUnarySign = false;
        continue;
      }

      if (tok.value === "@") {
        const needsSpaceBefore =
          currentLine.trim().length > 0 &&
          !currentLine.endsWith(" ") &&
          !currentLine.endsWith("(") &&
          !currentLine.endsWith("[") &&
          !currentLine.endsWith("{") &&
          lastCodeTok !== undefined &&
          (lastCodeTok.kind === "keyword" || lastCodeTok.kind === "operator" || lastCodeTok.value === ",");
        if (needsSpaceBefore) {
          currentLine += " ";
        }
        append("@");
        lastCodeTok = tok;
        lastWasUnarySign = false;
        continue;
      }

      // Unary +/- after open delimiter, comma, keyword, or non-postfix operator (NOT after postfix `?` or `!`)
      const prevIsPostfix = lastCodeTok?.kind === "operator" && (lastCodeTok.value === "?" || lastCodeTok.value === "!");
      const isUnary =
        (tok.value === "+" || tok.value === "-") &&
        (!lastCodeTok ||
          (lastCodeTok.kind === "operator" && !prevIsPostfix) ||
          lastCodeTok.kind === "keyword" ||
          (lastCodeTok.kind === "punct" &&
            (lastCodeTok.value === "(" || lastCodeTok.value === "[" || lastCodeTok.value === "{" || lastCodeTok.value === ",")));
      if (isUnary) {
        if (
          currentLine.trim().length > 0 &&
          !currentLine.endsWith(" ") &&
          !currentLine.endsWith("(") &&
          !currentLine.endsWith("[") &&
          !currentLine.endsWith("{")
        ) {
          currentLine += " ";
        }
        append(tok.text);
        lastCodeTok = tok;
        lastWasUnarySign = true;
        continue;
      }

      if (currentLine.trim().length > 0 && !currentLine.endsWith(" ")) {
        currentLine += " ";
      }
      append(tok.text);
      if (next && next.kind !== "comment") {
        currentLine += " ";
      }
      lastCodeTok = tok;
      lastWasUnarySign = false;
      continue;
    }

    // Keywords, intrinsics, identifiers, strings, numbers
    const noSpaceAfterPrev =
      lastCodeTok !== undefined &&
      ((lastCodeTok.kind === "punct" && (lastCodeTok.value === "(" || lastCodeTok.value === "[" || lastCodeTok.value === "{")) ||
        (lastCodeTok.kind === "operator" && (lastCodeTok.value === "@" || lastCodeTok.value === "!" || lastCodeTok.value === "..")) ||
        lastWasUnarySign);

    if (currentLine.trim().length > 0 && !currentLine.endsWith(" ") && !noSpaceAfterPrev) {
      currentLine += " ";
    }
    append(tok.text);
    lastCodeTok = tok;
    lastWasUnarySign = false;
  }

  if (currentLine.trim().length > 0) {
    flushLine();
  }

  return lines.join("\r\n");
}
