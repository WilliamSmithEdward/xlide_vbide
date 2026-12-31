// Finds text across the modules the engine already holds.
//
// The engine is the one place every open workbook's every module exists as text - seeded at
// analysis, overlaid by the live keystroke stream - so scoped search belongs here rather than
// in the host, which would have to read every module through the object model per search.
//
// ONE MATCHER FOR EVERY KIND OF QUERY (#259). A plain query is a pattern with its special
// characters escaped, so plain text, a regular expression and a query that spans lines all go
// through the same loop and report the same shape: where the match starts, where it ends, the
// text it matched, and - when a replacement was asked for - what that match becomes. The host
// applies those ranges and never matches anything itself. It used to: it re-ran the plain-text
// match line by line in C#, which a pattern could not survive, because the two languages'
// expression engines do not agree and a replace must change exactly what the search listed.

import { Script } from 'node:vm';
import type { SearchMatchPayload, SearchParams, SearchResult } from './protocol';

/** Enough for a results list; past this the query needs narrowing, not scrolling. */
const MATCH_LIMIT = 500;

/**
 * A replace is not a list to read: it must reach every match, or it leaves a project half
 * changed and says it is done. The cap of 500 used to apply to it too, and the panel then
 * read "500 occurrences replaced. No matches remain." over a project that still held the
 * rest. This one is only there to bound the answer's size; the panel says when it is reached.
 */
const REPLACE_LIMIT = 20000;

/**
 * How long a pattern may run. A regular expression can backtrack without end - `(.*)*x`
 * over a line with no x in it never comes back - and the find box searches as it is typed, so
 * a pattern half written is run. Nothing can interrupt a match from inside JavaScript, and
 * this thread is the one that analyses: one such query ended analysis until the editor was
 * reopened. The run is handed to the vm, whose timeout does stop it.
 */
const PATTERN_BUDGET_MS = 2000;

// Any letter, not an ASCII one. Whole-word search over `Calculér` matched `Calcul` and then
// refused it for having a letter after it, so whole-word search could not find a name with an
// accent in it (2026-08-09). The `u` flag is required or \p{L} matches nothing.
const WORD_CHARACTER = /[\p{L}\p{M}\p{N}_]/u;

const SPECIAL = /[.*+?^${}()|[\]\\]/g;

/**
 * The expression a query means, or null when it is a pattern that does not parse.
 *
 * Lines end in `\n` here whatever the module holds (see `searchModules`), so a line break in
 * the query is normalised the same way and `\n` in a pattern matches a line end. `m` makes `^`
 * and `$` mean the line's ends, which is what they mean in every editor's find box. No `s`:
 * `.` stops at the line end, so `a.*b` cannot run away down the module.
 */
function searchExpression(
    params: Pick<SearchParams, 'query' | 'regex' | 'matchCase'>,
): RegExp | null {
    const query = params.query.replace(/\r\n?/g, '\n');
    const source = params.regex ? query : query.replace(SPECIAL, '\\$&');
    try {
        return new RegExp(source, `gmu${params.matchCase ? '' : 'i'}`);
    } catch {
        return null;
    }
}

/**
 * Adapts `replacement` to match the capitalization style of `matched` (ALL CAPS, all lowercase,
 * Capitalized / PascalCase, or camelCase). Mirrors ui/editor/src/searchreplace.ts.
 */
export function preserveCaseReplacement(matched: string, replacement: string): string {
    if (matched.length === 0 || replacement.length === 0) {
        return replacement;
    }

    if (matched.toUpperCase() === matched.toLowerCase()) {
        return replacement;
    }

    if (matched === matched.toUpperCase()) {
        return replacement.toUpperCase();
    }

    if (matched === matched.toLowerCase()) {
        return replacement.toLowerCase();
    }

    const firstMatch = Array.from(matched)[0] ?? '';
    const firstRepChars = Array.from(replacement);
    const firstRep = firstRepChars[0];
    if (!firstRep) {
        return replacement;
    }
    const restMatch = matched.slice(firstMatch.length);
    const restRep = firstRepChars.slice(1).join('');

    const firstIsUpper =
        firstMatch === firstMatch.toUpperCase() && firstMatch !== firstMatch.toLowerCase();
    const firstIsLower =
        firstMatch === firstMatch.toLowerCase() && firstMatch !== firstMatch.toUpperCase();

    if (firstIsUpper) {
        const repIsAllUpper =
            replacement === replacement.toUpperCase() && replacement !== replacement.toLowerCase();
        const matchTailIsLower = restMatch === restMatch.toLowerCase();
        return (
            firstRep.toUpperCase() +
            (repIsAllUpper && matchTailIsLower ? restRep.toLowerCase() : restRep)
        );
    }

    if (firstIsLower) {
        const repIsAllUpper =
            replacement === replacement.toUpperCase() && replacement !== replacement.toLowerCase();
        return firstRep.toLowerCase() + (repIsAllUpper ? restRep.toLowerCase() : restRep);
    }

    return replacement;
}

/**
 * What one match becomes. For a plain query the replacement is literal. For a pattern it may
 * name what was captured: `$1` to `$99`, `$<name>` for named capture groups, `$&` for the whole
 * match, `$$` for a dollar sign, and `\n` and `\t` for a line break and a tab - the notation of
 * the find box in VS Code, which is where the request came from.
 */
export function expandReplacement(
    replacement: string,
    match: RegExpExecArray,
    regex: boolean,
    preserveCase: boolean = false,
): string {
    const text = replacement.replace(/\r\n?/g, '\n');
    const expanded = !regex
        ? text
        : text.replace(
              /\$(\$|&|\d{1,2}|<([^>\r\n]+)>)|\\([nt\\])/g,
              (
                  whole,
                  dollar: string | undefined,
                  groupName: string | undefined,
                  escaped: string | undefined,
              ) => {
                  if (escaped !== undefined) {
                      return escaped === 'n' ? '\n' : escaped === 't' ? '\t' : '\\';
                  }
                  if (groupName !== undefined) {
                      return match.groups !== undefined ? (match.groups[groupName] ?? '') : whole;
                  }
                  if (dollar === '$') {
                      return '$';
                  }
                  if (dollar === '&') {
                      return match[0];
                  }

                  // Two digits when that group exists, else the first digit and the second kept as text:
                  // `$10` with nine groups is group 1 followed by a zero, as JavaScript's own replace reads it.
                  const digits = dollar ?? '';
                  const both = Number(digits);
                  if (both >= 1 && both < match.length) {
                      return match[both] ?? '';
                  }
                  const first = Number(digits[0]);
                  if (digits.length === 2 && first >= 1 && first < match.length) {
                      return (match[first] ?? '') + digits[1];
                  }
                  return whole;
              },
          );

    return preserveCase ? preserveCaseReplacement(match[0], expanded) : expanded;
}

interface NonCodeSpan {
    readonly start: number;
    readonly end: number;
}

const VBA_CONTINUATION_TAIL = /(?:^|\s)_[\t ]*$/;
const VBA_REM_AT = /^[\t ]*Rem(?:[\t ]|$)/i;

function buildVbaNonCodeSpans(text: string): NonCodeSpan[] {
    const spans: NonCodeSpan[] = [];
    const len = text.length;
    let lineStart = 0;
    let inContinuedComment = false;

    while (lineStart <= len) {
        let lineEnd = lineStart;
        while (
            lineEnd < len &&
            text.charCodeAt(lineEnd) !== 10 &&
            text.charCodeAt(lineEnd) !== 13
        ) {
            lineEnd++;
        }
        const lineText = text.slice(lineStart, lineEnd);

        if (inContinuedComment) {
            if (lineEnd > lineStart) {
                spans.push({ start: lineStart, end: lineEnd });
            }
            inContinuedComment = lineText.trim().length > 0 && VBA_CONTINUATION_TAIL.test(lineText);
        } else {
            let i = 0;
            let atStatementStart = true;
            while (i < lineText.length) {
                if (atStatementStart) {
                    const remMatch = VBA_REM_AT.exec(lineText.slice(i));
                    if (remMatch) {
                        const leadingWs = /^[\t ]*/.exec(remMatch[0])?.[0].length ?? 0;
                        spans.push({ start: lineStart + i + leadingWs, end: lineEnd });
                        inContinuedComment = VBA_CONTINUATION_TAIL.test(lineText);
                        break;
                    }
                    atStatementStart = false;
                }

                const ch = lineText.charCodeAt(i);
                if (ch === 34) {
                    const strStart = lineStart + i;
                    i++;
                    while (i < lineText.length) {
                        if (lineText.charCodeAt(i) === 34) {
                            if (lineText.charCodeAt(i + 1) === 34) {
                                i += 2;
                                continue;
                            }
                            i++;
                            break;
                        }
                        i++;
                    }
                    spans.push({ start: strStart, end: lineStart + i });
                    continue;
                }

                if (ch === 39) {
                    spans.push({ start: lineStart + i, end: lineEnd });
                    inContinuedComment = VBA_CONTINUATION_TAIL.test(lineText);
                    break;
                }

                if (ch === 58 && lineText.charCodeAt(i + 1) !== 61) {
                    atStatementStart = true;
                }
                i++;
            }
        }

        if (lineEnd >= len) {
            break;
        }
        if (text.charCodeAt(lineEnd) === 13 && text.charCodeAt(lineEnd + 1) === 10) {
            lineStart = lineEnd + 2;
        } else {
            lineStart = lineEnd + 1;
        }
    }

    return spans;
}

function overlapsNonCodeSpan(
    spans: readonly NonCodeSpan[],
    matchStart: number,
    matchEnd: number,
): boolean {
    if (spans.length === 0) {
        return false;
    }

    let low = 0;
    let high = spans.length - 1;
    while (low <= high) {
        const mid = (low + high) >> 1;
        const span = spans[mid]!;
        if (span.end <= matchStart) {
            low = mid + 1;
        } else if (span.start > matchEnd || (matchEnd > matchStart && span.start >= matchEnd)) {
            high = mid - 1;
        } else {
            return true;
        }
    }
    return false;
}

export function searchModules(
    modules: Iterable<{ projectId: string; module: string; source: string }>,
    params: SearchParams,
    budgetMs: number = PATTERN_BUDGET_MS,
): SearchResult {
    // Plain text cannot backtrack: only a pattern is run against the clock.
    if (params.regex !== true) {
        return matchModules(modules, params);
    }

    const slot = globalThis as { __xlideSearch?: () => SearchResult };
    slot.__xlideSearch = () => matchModules(modules, params);
    try {
        return new Script('globalThis.__xlideSearch()').runInThisContext({
            timeout: budgetMs,
        }) as SearchResult;
    } catch (error) {
        if ((error as { code?: string }).code === 'ERR_SCRIPT_EXECUTION_TIMEOUT') {
            // Answered as a pattern that could not be run. The page checks that a pattern
            // parses before it asks, so this answer reaching it means the pattern ran away.
            return { matches: [], truncated: false, invalid: true };
        }
        throw error;
    } finally {
        delete slot.__xlideSearch;
    }
}

function matchModules(
    modules: Iterable<{ projectId: string; module: string; source: string }>,
    params: SearchParams,
): SearchResult {
    const matches: SearchMatchPayload[] = [];
    const limit = params.replacement === undefined ? MATCH_LIMIT : REPLACE_LIMIT;

    if (params.query.length === 0) {
        return { matches, truncated: false };
    }

    const expression = searchExpression(params);
    if (expression === null) {
        return { matches, truncated: false, invalid: true };
    }

    const regex = params.regex === true;
    const plainSingleLine = !regex && !params.query.includes('\n') && !params.query.includes('\r');
    const prefilter = plainSingleLine
        ? new RegExp(params.query.replace(SPECIAL, '\\$&'), `u${params.matchCase ? '' : 'i'}`)
        : null;

    for (const entry of modules) {
        if (prefilter !== null && !prefilter.test(entry.source)) {
            continue;
        }

        // One line ending, so an offset is a line and a column by counting `\n`, and `$` sits
        // where a line ends. The host turns the positions back into lines of the module.
        const text = entry.source.includes('\r')
            ? entry.source.replace(/\r\n?/g, '\n')
            : entry.source;

        // Built lazily on the first match so non-matching modules never scan all newlines.
        let lineStarts: number[] | undefined;
        let nonCodeSpans: NonCodeSpan[] | undefined;
        const starts = (): number[] => {
            if (lineStarts === undefined) {
                lineStarts = [0];
                for (let at = text.indexOf('\n'); at >= 0; at = text.indexOf('\n', at + 1)) {
                    lineStarts.push(at + 1);
                }
            }
            return lineStarts;
        };

        // The last line start at or before the offset, by bisection: a module of 60,000 lines
        // with a match on most of them would otherwise walk the list once a match.
        const lineOf = (offset: number): number => {
            const list = starts();
            let low = 0;
            let high = list.length - 1;
            while (low < high) {
                const middle = (low + high + 1) >> 1;
                if ((list[middle] ?? 0) <= offset) {
                    low = middle;
                } else {
                    high = middle - 1;
                }
            }
            return low;
        };

        expression.lastIndex = 0;
        for (let found = expression.exec(text); found !== null; found = expression.exec(text)) {
            const start = found.index;
            const end = start + found[0].length;

            // A pattern can match nothing at all (`x*`, `^`), and would match it at the same
            // place for ever. Advance by the full UTF-16 width of the next code point so a `/u`
            // regex never stalls on a surrogate pair.
            if (found[0].length === 0) {
                const cp = text.codePointAt(end);
                expression.lastIndex = end + (cp !== undefined && cp > 0xffff ? 2 : 1);
            }

            if (params.wholeWord) {
                const matched = found[0];
                const startsWord = matched.length > 0 && WORD_CHARACTER.test(matched[0]!);
                const endsWord =
                    matched.length > 0 && WORD_CHARACTER.test(matched[matched.length - 1]!);
                const before = start > 0 ? text[start - 1] : undefined;
                const after = end < text.length ? text[end] : undefined;
                if (
                    (startsWord && before !== undefined && WORD_CHARACTER.test(before)) ||
                    (endsWord && after !== undefined && WORD_CHARACTER.test(after))
                ) {
                    continue;
                }
            }

            if (params.codeOnly) {
                nonCodeSpans ??= buildVbaNonCodeSpans(text);
                if (overlapsNonCodeSpan(nonCodeSpans, start, end)) {
                    continue;
                }
            }

            if (matches.length >= limit) {
                return { matches, truncated: true };
            }

            const list = starts();
            const line = lineOf(start);
            const endLine = lineOf(end);
            const lineStart = list[line] ?? 0;
            const nextStart = list[line + 1];
            const lineText = text.slice(
                lineStart,
                nextStart === undefined ? text.length : nextStart - 1,
            );

            matches.push({
                projectId: entry.projectId,
                module: entry.module,
                line: line + 1,
                column: start - lineStart + 1,
                // What is selected when the row is clicked: the match as far as its first line goes.
                length: Math.min(end, lineStart + lineText.length) - start,
                preview: lineText.length > 200 ? lineText.slice(0, 200) : lineText,
                endLine: endLine + 1,
                endColumn: end - (list[endLine] ?? 0) + 1,
                matched: found[0],
                ...(params.replacement === undefined
                    ? {}
                    : {
                          replacement: expandReplacement(
                              params.replacement,
                              found,
                              regex,
                              params.preserveCase === true,
                          ),
                      }),
            });
        }
    }

    return { matches, truncated: false };
}
