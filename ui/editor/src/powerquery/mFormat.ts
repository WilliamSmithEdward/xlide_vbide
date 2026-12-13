import { lexM, type MToken } from "./mLexer";

/**
 * Deterministic Power Query M code formatter.
 * Formats `let ... in ...` blocks cleanly with consistent 4-space step indentation,
 * preserves all comments and string literals verbatim, and normalizes spacing around
 * `=`, `,`, and `=>` without altering semantics or quoting.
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
  const letStack: number[] = [];

  for (let i = 0; i < all.length; i++) {
    const tok = all[i]!;
    const prev: MToken | undefined = i > 0 ? all[i - 1] : undefined;
    const next: MToken | undefined = i + 1 < all.length ? all[i + 1] : undefined;

    if (tok.kind === "comment") {
      if (prev && prev.endLine === tok.startLine && currentLine.trim().length > 0) {
        currentLine += " " + tok.text;
        flushLine();
      } else {
        ensureNewLine();
        append(tok.text);
        flushLine();
      }
      continue;
    }

    const inLetBody =
      letStack.length > 0 &&
      parenDepth === 0 &&
      bracketDepth === 0 &&
      braceDepth === 0;

    if (tok.kind === "keyword" && tok.value === "let") {
      if (prev && prev.kind !== "operator" && prev.kind !== "keyword" && currentLine.trim().length > 0) {
        ensureNewLine();
      } else if (currentLine.trim().length > 0 && !currentLine.endsWith(" ")) {
        currentLine += " ";
      }
      append("let");
      flushLine();
      letStack.push(indent);
      indent++;
      continue;
    }

    if (tok.kind === "keyword" && tok.value === "in" && letStack.length > 0 && parenDepth === 0 && bracketDepth === 0 && braceDepth === 0) {
      ensureNewLine();
      indent = letStack.pop()!;
      append("in");
      flushLine();
      indent++;
      // Emit the `in` body on the next line at indent + 1, then restore indent after.
      // Find whether there are remaining tokens in this expression.
      if (next && next.kind !== "comment") {
        // Leave indent elevated for the result expression; outer close or EOF finishes cleanly.
      }
      continue;
    }

    if (tok.kind === "punct") {
      if (tok.value === "(") parenDepth++;
      else if (tok.value === ")" && parenDepth > 0) parenDepth--;
      else if (tok.value === "[") bracketDepth++;
      else if (tok.value === "]" && bracketDepth > 0) bracketDepth--;
      else if (tok.value === "{") braceDepth++;
      else if (tok.value === "}" && braceDepth > 0) braceDepth--;

      if (tok.value === ",") {
        append(",");
        if (inLetBody) {
          flushLine();
        } else {
          currentLine += " ";
        }
        continue;
      }

      if (tok.value === ";") {
        append(";");
        flushLine();
        continue;
      }

      if (tok.value === "(" || tok.value === "[" || tok.value === "{") {
        const needsSpaceBefore =
          currentLine.trim().length > 0 &&
          prev !== undefined &&
          (prev.kind === "keyword" || prev.kind === "operator" || prev.value === ",");
        if (needsSpaceBefore && !currentLine.endsWith(" ")) {
          currentLine += " ";
        }
        append(tok.text);
        continue;
      }

      // Closing delimiter ), ], }
      currentLine = currentLine.replace(/ +$/g, "");
      append(tok.text);
      continue;
    }

    if (tok.kind === "operator") {
      if (tok.value === "?" || tok.value === "@" || tok.value === "!" || tok.value === "..") {
        append(tok.text);
        continue;
      }
      // Unary +/- after open delimiter, comma, keyword, or another operator
      const isUnary =
        (tok.value === "+" || tok.value === "-") &&
        (!prev ||
          prev.kind === "operator" ||
          prev.kind === "keyword" ||
          (prev.kind === "punct" && (prev.value === "(" || prev.value === "[" || prev.value === "{" || prev.value === ",")));
      if (isUnary) {
        if (currentLine.trim().length > 0 && !currentLine.endsWith(" ") && !currentLine.endsWith("(") && !currentLine.endsWith("[") && !currentLine.endsWith("{")) {
          currentLine += " ";
        }
        append(tok.text);
        continue;
      }
      if (currentLine.trim().length > 0 && !currentLine.endsWith(" ")) {
        currentLine += " ";
      }
      append(tok.text);
      if (next && next.kind !== "comment") {
        currentLine += " ";
      }
      continue;
    }

    // Keywords, intrinsics, identifiers, strings, numbers
    const noSpaceAfterPrev =
      prev !== undefined &&
      ((prev.kind === "punct" && (prev.value === "(" || prev.value === "[" || prev.value === "{")) ||
        (prev.kind === "operator" && (prev.value === "@" || prev.value === "!" || prev.value === "..")) ||
        ((prev.value === "+" || prev.value === "-") && currentLine.endsWith(prev.value)));

    if (currentLine.trim().length > 0 && !currentLine.endsWith(" ") && !noSpaceAfterPrev) {
      currentLine += " ";
    }
    append(tok.text);
  }

  if (currentLine.trim().length > 0) {
    flushLine();
  }

  return lines.join("\r\n");
}
