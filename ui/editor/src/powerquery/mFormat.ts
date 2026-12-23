import { lexM, type MToken } from "./mLexer";

interface LetFrame {
  readonly baseIndent: number;
  readonly parenDepth: number;
  readonly bracketDepth: number;
  readonly braceDepth: number;
  inBody: boolean;
  ifDepth: number;
  tryDepth: number;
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

const VALUE_KEYWORDS = new Set(["null", "true", "false"]);

/**
 * Deterministic Power Query M code formatter.
 * Formats `let ... in ...` blocks cleanly with consistent indentation, preserves all comments,
 * string literals, and field selectors (`[2026Q1]`, `[Q1.2026]`, `[let]`) verbatim, and handles
 * nested `let ... in` expressions and `section` documents without runaway indentation.
 */
export function formatMDocument(source: string, indentUnit = "    ", eol = "\r\n"): string {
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
  let lastWasInlineComment = false;
  let pendingFlushAfterComment = false;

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

  const closeFinishedInBodiesAtCurrentDepth = (boundary?: "else" | "tryHandler"): boolean => {
    let popped = false;
    while (letStack.length > 0) {
      const top = letStack[letStack.length - 1]!;
      if (
        top.inBody &&
        top.parenDepth === parenDepth &&
        top.bracketDepth === bracketDepth &&
        top.braceDepth === braceDepth
      ) {
        if (boundary === "else" && top.ifDepth > 0) {
          top.ifDepth--;
          break;
        }
        if (boundary === "tryHandler" && top.tryDepth > 0) {
          top.tryDepth--;
          break;
        }
        letStack.pop();
        indent = top.baseIndent;
        popped = true;
      } else {
        break;
      }
    }
    return popped;
  };

  const insideFieldSelector = (): boolean =>
    bracketIsSelectorStack.length > 0 &&
    bracketIsSelectorStack[bracketIsSelectorStack.length - 1] === true;

  for (let i = 0; i < all.length; i++) {
    const tok = all[i]!;
    const prev: MToken | undefined = i > 0 ? all[i - 1] : undefined;
    const next: MToken | undefined = i + 1 < all.length ? all[i + 1] : undefined;

    if (tok.kind === "comment") {
      if (prev && prev.endLine === tok.startLine && currentLine.trim().length > 0) {
        if (
          !currentLine.endsWith(" ") &&
          !currentLine.endsWith("(") &&
          !currentLine.endsWith("[") &&
          !currentLine.endsWith("{")
        ) {
          currentLine += " ";
        }
        currentLine += tok.text;
        const nextIsSameLineComment =
          next !== undefined && next.kind === "comment" && next.startLine === tok.endLine;
        const mustFlush =
          tok.text.startsWith("//") ||
          !next ||
          next.startLine > tok.endLine ||
          (pendingFlushAfterComment && !nextIsSameLineComment);
        if (mustFlush) {
          flushLine();
          lastWasInlineComment = false;
          pendingFlushAfterComment = false;
        } else {
          lastWasInlineComment = true;
        }
      } else {
        ensureNewLine();
        append(tok.text);
        flushLine();
        lastWasInlineComment = false;
        pendingFlushAfterComment = false;
      }
      continue;
    }

    const hadInlineComment = lastWasInlineComment;
    lastWasInlineComment = false;
    pendingFlushAfterComment = false;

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
      if (
        !adjacent &&
        currentLine.trim().length > 0 &&
        !currentLine.endsWith(" ") &&
        !currentLine.endsWith("[")
      ) {
        currentLine += " ";
      }
      append(tok.text);
      lastCodeTok = tok;
      lastWasUnarySign = false;
      continue;
    }

    // Inside a record literal `[let = 1, in = 2]`, keywords used as field keys before `=`
    // are identifiers, not block-structure keywords.
    if (
      tok.kind === "keyword" &&
      bracketIsSelectorStack.length > 0 &&
      bracketIsSelectorStack[bracketIsSelectorStack.length - 1] === false
    ) {
      let nextCode: MToken | undefined;
      for (let j = i + 1; j < all.length; j++) {
        if (all[j]!.kind !== "comment") {
          nextCode = all[j];
          break;
        }
      }
      if (nextCode?.kind === "operator" && nextCode.value === "=") {
        if (
          currentLine.trim().length > 0 &&
          !currentLine.endsWith(" ") &&
          !currentLine.endsWith("[")
        ) {
          currentLine += " ";
        }
        append(tok.text);
        lastCodeTok = tok;
        lastWasUnarySign = false;
        continue;
      }
    }

    if (tok.kind === "keyword" && tok.value === "let") {
      if (
        lastCodeTok &&
        lastCodeTok.kind !== "operator" &&
        lastCodeTok.kind !== "keyword" &&
        !(
          lastCodeTok.kind === "punct" &&
          (lastCodeTok.value === "(" ||
            lastCodeTok.value === "[" ||
            lastCodeTok.value === "{" ||
            lastCodeTok.value === ",")
        ) &&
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
        ifDepth: 0,
        tryDepth: 0,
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

    // Track nested `if` / `try` inside a `let`'s `in` body so inner `else` / `otherwise` / `catch`
    // does not prematurely dedent the enclosing `let` frame.
    const activeInTop = topLet();
    if (
      activeInTop &&
      activeInTop.inBody &&
      activeInTop.parenDepth === parenDepth &&
      activeInTop.bracketDepth === bracketDepth &&
      activeInTop.braceDepth === braceDepth
    ) {
      if (tok.kind === "keyword" && tok.value === "if") {
        activeInTop.ifDepth++;
      } else if (tok.kind === "keyword" && tok.value === "try") {
        activeInTop.tryDepth++;
      }
    }

    // Close finished nested `let ... in` bodies when outer `else`, `otherwise`, or `catch (...)` begins.
    const isElseBoundary = tok.kind === "keyword" && tok.value === "else";
    const isTryHandlerBoundary =
      (tok.kind === "keyword" && tok.value === "otherwise") ||
      (tok.kind === "identifier" &&
        tok.value === "catch" &&
        next !== undefined &&
        next.kind === "punct" &&
        next.value === "(");
    if (isElseBoundary || isTryHandlerBoundary) {
      if (closeFinishedInBodiesAtCurrentDepth(isElseBoundary ? "else" : "tryHandler")) {
        ensureNewLine();
      }
    }

    if (tok.kind === "punct") {
      if (tok.value === "(") {
        parenDepth++;
        const needsSpaceBefore =
          currentLine.trim().length > 0 &&
          (hadInlineComment ||
            (!lastWasUnarySign &&
              lastCodeTok !== undefined &&
              (lastCodeTok.kind === "keyword" ||
                (lastCodeTok.kind === "identifier" &&
                  (lastCodeTok.value === "catch" || lastCodeTok.value === "function")) ||
                (lastCodeTok.kind === "operator" &&
                  lastCodeTok.value !== "@" &&
                  lastCodeTok.value !== "!" &&
                  lastCodeTok.value !== "?" &&
                  lastCodeTok.value !== "..") ||
                lastCodeTok.value === ",")));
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
        const isEmptyOrEllipsis =
          next !== undefined &&
          next.kind === "punct" &&
          (next.value === "]" || next.value === "...");
        bracketDepth++;
        bracketIsSelectorStack.push(selector);
        const needsSpaceBefore =
          currentLine.trim().length > 0 &&
          (hadInlineComment ||
            (!lastWasUnarySign &&
              lastCodeTok !== undefined &&
              (lastCodeTok.kind === "keyword" ||
                (lastCodeTok.kind === "identifier" &&
                  (lastCodeTok.value === "nullable" ||
                    (lastCodeTok.value === "table" && (!selector || isEmptyOrEllipsis)))) ||
                (lastCodeTok.kind === "operator" &&
                  lastCodeTok.value !== "@" &&
                  lastCodeTok.value !== "!" &&
                  lastCodeTok.value !== "?" &&
                  lastCodeTok.value !== "..") ||
                lastCodeTok.value === ",")));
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
          (hadInlineComment ||
            (!lastWasUnarySign &&
              lastCodeTok !== undefined &&
              (lastCodeTok.kind === "keyword" ||
                (lastCodeTok.kind === "identifier" && lastCodeTok.value === "nullable") ||
                (lastCodeTok.kind === "operator" &&
                  lastCodeTok.value !== "@" &&
                  lastCodeTok.value !== "!" &&
                  lastCodeTok.value !== "?" &&
                  lastCodeTok.value !== "..") ||
                lastCodeTok.value === ",")));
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
          // Keep same-line trailing comment attached to the step's comma, then flush right after it.
          const hasSameLineComment =
            next !== undefined && next.kind === "comment" && next.startLine === tok.endLine;
          if (hasSameLineComment) {
            pendingFlushAfterComment = true;
          } else {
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
        const hasSameLineComment =
          next !== undefined && next.kind === "comment" && next.startLine === tok.endLine;
        if (hasSameLineComment) {
          pendingFlushAfterComment = true;
        } else {
          flushLine();
        }
        lastCodeTok = tok;
        lastWasUnarySign = false;
        continue;
      }

      // Open-record ellipsis `...` or standalone `.` punctuation (NOT a closing delimiter).
      if (tok.value === "..." || tok.value === ".") {
        if (hadInlineComment && currentLine.trim().length > 0 && !currentLine.endsWith(" ")) {
          currentLine += " ";
        }
        append(tok.text);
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
          (lastCodeTok.kind === "keyword" ||
            lastCodeTok.kind === "operator" ||
            lastCodeTok.value === ",");
        if (needsSpaceBefore) {
          currentLine += " ";
        }
        append("@");
        lastCodeTok = tok;
        lastWasUnarySign = false;
        continue;
      }

      // Unary +/- after open delimiter, comma, non-value keyword, or non-postfix operator (NOT after `?`, `!`, `null`, `true`, `false`)
      const prevIsPostfix =
        lastCodeTok?.kind === "operator" &&
        (lastCodeTok.value === "?" || lastCodeTok.value === "!");
      const isUnary =
        (tok.value === "+" || tok.value === "-") &&
        (!lastCodeTok ||
          (lastCodeTok.kind === "operator" && !prevIsPostfix) ||
          (lastCodeTok.kind === "keyword" && !VALUE_KEYWORDS.has(lastCodeTok.value)) ||
          (lastCodeTok.kind === "punct" &&
            (lastCodeTok.value === "(" ||
              lastCodeTok.value === "[" ||
              lastCodeTok.value === "{" ||
              lastCodeTok.value === ",")));
      if (isUnary) {
        if (
          currentLine.trim().length > 0 &&
          !currentLine.endsWith(" ") &&
          !currentLine.endsWith("(") &&
          !currentLine.endsWith("[") &&
          !currentLine.endsWith("{") &&
          !currentLine.endsWith("..")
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
      !hadInlineComment &&
      lastCodeTok !== undefined &&
      ((lastCodeTok.kind === "punct" &&
        (lastCodeTok.value === "(" || lastCodeTok.value === "[" || lastCodeTok.value === "{")) ||
        (lastCodeTok.kind === "operator" &&
          (lastCodeTok.value === "@" ||
            lastCodeTok.value === ".." ||
            (lastCodeTok.value === "!" && tok.kind !== "keyword"))) ||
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

  return lines.join(eol);
}
