import { escapeMStringLiteral, formatMFieldSelector, formatMIdentifier } from "../mCatalog.js";
import { parseMDocument } from "../mParser.js";
import { asTaggedCell, formatCellText } from "./dataModel.js";

export function escapeMQuotedText(text: string): string {
  return `"${escapeMStringLiteral(text)}"`;
}

export function formatMColumnSelector(columnName: string): string {
  return `[${formatMFieldSelector(columnName)}]`;
}

export const CHANGE_TYPE_TARGETS: readonly { label: string; labelKey: string; mType: string }[] = [
  { label: "Text (type text)", labelKey: "ui.vbide.pq.preview.typeText", mType: "type text" },
  {
    label: "Whole Number (Int64.Type)",
    labelKey: "ui.vbide.pq.preview.typeWholeNumber",
    mType: "Int64.Type",
  },
  {
    label: "Decimal Number (type number)",
    labelKey: "ui.vbide.pq.preview.typeDecimal",
    mType: "type number",
  },
  {
    label: "Currency (Currency.Type)",
    labelKey: "ui.vbide.pq.preview.typeCurrency",
    mType: "Currency.Type",
  },
  { label: "Date (type date)", labelKey: "ui.vbide.pq.preview.typeDate", mType: "type date" },
  {
    label: "DateTime (type datetime)",
    labelKey: "ui.vbide.pq.preview.typeDateTime",
    mType: "type datetime",
  },
  {
    label: "Logical (type logical)",
    labelKey: "ui.vbide.pq.preview.typeLogical",
    mType: "type logical",
  },
];

export function buildInsertedStepSnippet(
  action:
    | "filterNotNull"
    | "filterEquals"
    | "filterNotEquals"
    | "sortAsc"
    | "sortDesc"
    | "removeColumn"
    | "changeType",
  prevStepIdent: string,
  columnName: string,
  targetArg = "type text",
): { stepName: string; expression: string } {
  const colText = escapeMQuotedText(columnName);
  const colBracket = formatMColumnSelector(columnName);
  switch (action) {
    case "filterNotNull":
      return {
        stepName: "Filtered Rows",
        expression: `Table.SelectRows(${prevStepIdent}, each ${colBracket} <> null and ${colBracket} <> "")`,
      };
    case "filterEquals":
      return {
        stepName: "Filtered Rows",
        expression: `Table.SelectRows(${prevStepIdent}, each ${colBracket} = ${targetArg})`,
      };
    case "filterNotEquals":
      return {
        stepName: "Filtered Rows",
        expression: `Table.SelectRows(${prevStepIdent}, each ${colBracket} <> ${targetArg})`,
      };
    case "sortAsc":
      return {
        stepName: "Sorted Rows",
        expression: `Table.Sort(${prevStepIdent}, {{${colText}, Order.Ascending}})`,
      };
    case "sortDesc":
      return {
        stepName: "Sorted Rows",
        expression: `Table.Sort(${prevStepIdent}, {{${colText}, Order.Descending}})`,
      };
    case "removeColumn":
      return {
        stepName: "Removed Columns",
        expression: `Table.RemoveColumns(${prevStepIdent}, {${colText}})`,
      };
    case "changeType":
      return {
        stepName: "Changed Type",
        expression: `Table.TransformColumnTypes(${prevStepIdent}, {{${colText}, ${targetArg}}})`,
      };
  }
}

export function formatMLiteralValue(val: unknown): string {
  if (val === null || val === undefined) return "null";
  if (typeof val === "boolean") return val ? "true" : "false";
  if (typeof val === "number") {
    if (Number.isNaN(val)) return "#nan";
    if (!Number.isFinite(val)) return val > 0 ? "#infinity" : "-#infinity";
    return String(val);
  }
  if (typeof val === "string") return escapeMQuotedText(val);
  const tag = asTaggedCell(val);
  if (tag && tag.text) {
    if (tag.__xlide === "specialNumber") {
      if (tag.text === "Infinity" || tag.text === "#infinity") return "#infinity";
      if (tag.text === "-Infinity" || tag.text === "-#infinity") return "-#infinity";
      if (tag.text === "NaN" || tag.text === "#nan") return "#nan";
    }
    if (tag.__xlide === "date") {
      const m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(tag.text);
      if (m) return `#date(${Number(m[1])}, ${Number(m[2])}, ${Number(m[3])})`;
    }
    if (tag.__xlide === "time") {
      const m = /^(\d{1,2}):(\d{1,2}):(\d{1,2}(?:\.\d+)?)/.exec(tag.text);
      if (m) return `#time(${Number(m[1])}, ${Number(m[2])}, ${Number(m[3])})`;
    }
    if (tag.__xlide === "datetime") {
      const m = /^(\d{4})-(\d{1,2})-(\d{1,2})[T ](\d{1,2}):(\d{1,2}):(\d{1,2}(?:\.\d+)?)/.exec(
        tag.text,
      );
      if (m) {
        return `#datetime(${Number(m[1])}, ${Number(m[2])}, ${Number(m[3])}, ${Number(m[4])}, ${Number(m[5])}, ${Number(m[6])})`;
      }
    }
    if (tag.__xlide === "datetimezone") {
      const m =
        /^(\d{4})-(\d{1,2})-(\d{1,2})[T ](\d{1,2}):(\d{1,2}):(\d{1,2}(?:\.\d+)?)(Z|[+-]\d{2}:\d{2})$/i.exec(
          tag.text,
        );
      if (m) {
        let offH = 0;
        let offM = 0;
        if (m[7]!.toUpperCase() !== "Z") {
          const sign = m[7]![0] === "-" ? -1 : 1;
          const [hh, mm] = m[7]!.slice(1).split(":").map(Number);
          offH = sign * (hh ?? 0);
          offM = sign * (mm ?? 0);
        }
        return `#datetimezone(${Number(m[1])}, ${Number(m[2])}, ${Number(m[3])}, ${Number(m[4])}, ${Number(m[5])}, ${Number(m[6])}, ${offH}, ${offM})`;
      }
    }
    if (tag.__xlide === "duration") {
      const m = /^(-)?(?:(\d+)\.)?(\d{1,2}):(\d{1,2}):(\d{1,2}(?:\.\d+)?)$/.exec(tag.text);
      if (m) {
        const sign = m[1] ? "-" : "";
        return `${sign}#duration(${Number(m[2] ?? 0)}, ${Number(m[3])}, ${Number(m[4])}, ${Number(m[5])})`;
      }
    }
  }
  return escapeMQuotedText(formatCellText(val));
}

export function insertStepIntoMFormulaDetailed(
  formula: string,
  baseStepName: string,
  expressionTemplate: string,
  indentUnit = "    ",
): { formula: string; stepName: string } | null {
  const analysis = parseMDocument(formula);
  // Only insert into a top-level `let ... in <Step>` query (never a custom function or nested `let`).
  const firstTok = analysis.tokens[0];
  if (!firstTok || firstTok.kind !== "keyword" || firstTok.value !== "let") return null;

  const letScope = analysis.scopes.find(
    (s) => s.kind === "let" && s.parentId === 0 && s.startOffset === firstTok.start,
  );
  if (!letScope || letScope.bindings.length === 0) return null;

  // Require the `in` clause to be a single result step identifier so complex `in` expressions are never lost.
  const resultStep = letScope.bindings.find((b) => b.isResultStep);
  if (!resultStep) return null;

  let pDepth = 0;
  let bDepth = 0;
  let cDepth = 0;
  let letDepth = 0;
  let inTokIdx = -1;
  for (let idx = 0; idx < analysis.tokens.length; idx++) {
    const tok = analysis.tokens[idx]!;
    if (tok.kind === "punct") {
      if (tok.value === "(") pDepth++;
      else if (tok.value === ")" && pDepth > 0) pDepth--;
      else if (tok.value === "[") bDepth++;
      else if (tok.value === "]" && bDepth > 0) bDepth--;
      else if (tok.value === "{") cDepth++;
      else if (tok.value === "}" && cDepth > 0) cDepth--;
    } else if (tok.kind === "keyword" && pDepth === 0 && bDepth === 0 && cDepth === 0) {
      if (tok.value === "let") letDepth++;
      else if (tok.value === "in") {
        if (letDepth === 1) {
          inTokIdx = idx;
          break;
        }
        if (letDepth > 1) letDepth--;
      }
    }
  }
  if (inTokIdx < 1 || inTokIdx + 2 !== analysis.tokens.length) return null;

  const existingNames = new Set(letScope.bindings.map((b) => b.name.toLowerCase()));
  let chosen = baseStepName;
  let suffix = 1;
  while (existingNames.has(chosen.toLowerCase())) {
    chosen = `${baseStepName} ${suffix++}`;
  }

  const prevIdent = formatMIdentifier(resultStep.name);
  const newIdent = formatMIdentifier(chosen);
  // Use a function replacer so `$&` or `$1` inside step names is never interpreted by String.prototype.replace.
  const expr = expressionTemplate.replace(/__PREV__/g, () => prevIdent);

  const inTok = analysis.tokens[inTokIdx]!;
  const lastCodeBeforeIn = analysis.tokens[inTokIdx - 1]!;
  const eol = formula.includes("\r\n") ? "\r\n" : "\n";
  const alreadyHasComma = lastCodeBeforeIn.kind === "punct" && lastCodeBeforeIn.value === ",";

  // Insert the comma right after the last non-comment token before `in` so trailing `//` comments stay intact!
  const beforeLastCodeEnd = formula.slice(0, lastCodeBeforeIn.end);
  const trailingBetween = formula
    .slice(lastCodeBeforeIn.end, inTok.start)
    .replace(/[ \t\r\n]+$/, "");
  const comma = alreadyHasComma ? "" : ",";

  const trailingAfterResult = formula.slice(analysis.tokens[inTokIdx + 1]!.end);
  const nextFormula = `${beforeLastCodeEnd}${comma}${trailingBetween}${eol}${indentUnit}${newIdent} = ${expr}${eol}in${eol}${indentUnit}${newIdent}${trailingAfterResult}`;
  return { formula: nextFormula, stepName: chosen };
}
