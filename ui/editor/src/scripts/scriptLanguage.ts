/*
 * TypeScript, for Office Scripts.
 *
 * The page loads Monaco's editor without its language bundle or the TypeScript worker, so the
 * grammar is Monaco's own TypeScript definition registered by hand, and completion is a list of
 * the Office Scripts API members a script reaches for most: the entry point, then, after a dot,
 * the common methods of a workbook, worksheet, range, table and their formats. It does not type
 * check: Excel's Code Editor does that when the script runs.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import { conf, language } from "monaco-editor/languages/definitions/typescript/typescript.js";

export const SCRIPT_LANGUAGE_ID = "typescript";

let registered = false;

/** [method, owner, signature] for the members offered after a dot. */
const MEMBERS: readonly (readonly [string, string, string])[] = [
  ["getActiveWorksheet", "Workbook", "getActiveWorksheet(): Worksheet"],
  ["getWorksheet", "Workbook", "getWorksheet(name: string): Worksheet | undefined"],
  ["getWorksheets", "Workbook", "getWorksheets(): Worksheet[]"],
  ["addWorksheet", "Workbook", "addWorksheet(name?: string): Worksheet"],
  ["getTable", "Workbook", "getTable(name: string): Table | undefined"],
  ["getTables", "Workbook | Worksheet", "getTables(): Table[]"],
  ["getSelectedRange", "Workbook", "getSelectedRange(): Range"],
  ["getActiveCell", "Workbook", "getActiveCell(): Range"],
  ["getNamedItem", "Workbook", "getNamedItem(name: string): NamedItem | undefined"],
  ["addNamedItem", "Workbook", "addNamedItem(name: string, reference: Range | string, comment?: string): NamedItem"],
  ["refreshAllDataConnections", "Workbook", "refreshAllDataConnections(): void"],
  ["getRange", "Worksheet | Table", "getRange(address?: string): Range"],
  ["getUsedRange", "Worksheet | Range", "getUsedRange(valuesOnly?: boolean): Range"],
  ["getCell", "Worksheet | Range", "getCell(row: number, column: number): Range"],
  ["getName", "Worksheet | Table | NamedItem", "getName(): string"],
  ["setName", "Worksheet | Table", "setName(name: string): void"],
  ["activate", "Worksheet", "activate(): void"],
  ["delete", "Worksheet | Table | Range", "delete(): void"],
  ["addTable", "Worksheet", "addTable(address: Range | string, hasHeaders: boolean): Table"],
  ["addChart", "Worksheet", "addChart(type: ChartType, sourceData: Range, seriesBy?: ChartSeriesBy): Chart"],
  ["getCharts", "Worksheet", "getCharts(): Chart[]"],
  ["getFreezePanes", "Worksheet", "getFreezePanes(): WorksheetFreezePanes"],
  ["getAutoFilter", "Worksheet | Table", "getAutoFilter(): AutoFilter"],
  ["getValues", "Range", "getValues(): (string | number | boolean)[][]"],
  ["setValues", "Range", "setValues(values: (string | number | boolean)[][]): void"],
  ["getValue", "Range", "getValue(): string | number | boolean"],
  ["setValue", "Range", "setValue(value: string | number | boolean): void"],
  ["getFormulas", "Range", "getFormulas(): string[][]"],
  ["setFormulas", "Range", "setFormulas(formulas: string[][]): void"],
  ["getFormula", "Range", "getFormula(): string"],
  ["setFormula", "Range", "setFormula(formula: string): void"],
  ["getTexts", "Range", "getTexts(): string[][]"],
  ["getText", "Range", "getText(): string"],
  ["getAddress", "Range", "getAddress(): string"],
  ["getRowCount", "Range | Table", "getRowCount(): number"],
  ["getColumnCount", "Range", "getColumnCount(): number"],
  ["getOffsetRange", "Range", "getOffsetRange(rowOffset: number, columnOffset: number): Range"],
  ["getResizedRange", "Range", "getResizedRange(deltaRows: number, deltaColumns: number): Range"],
  ["getRow", "Range", "getRow(row: number): Range"],
  ["getColumn", "Range", "getColumn(column: number): Range"],
  ["getEntireRow", "Range", "getEntireRow(): Range"],
  ["getEntireColumn", "Range", "getEntireColumn(): Range"],
  ["getNumberFormat", "Range", "getNumberFormat(): string"],
  ["setNumberFormat", "Range", "setNumberFormat(numberFormat: string): void"],
  ["clear", "Range", "clear(applyTo?: ClearApplyTo): void"],
  ["select", "Range", "select(): void"],
  ["find", "Range", "find(text: string, criteria: SearchCriteria): Range"],
  ["copyFrom", "Range", "copyFrom(sourceRange: Range | string, copyType?: RangeCopyType): void"],
  ["getFormat", "Range", "getFormat(): RangeFormat"],
  ["getFont", "RangeFormat", "getFont(): RangeFont"],
  ["getFill", "RangeFormat", "getFill(): RangeFill"],
  ["autofitColumns", "RangeFormat", "autofitColumns(): void"],
  ["autofitRows", "RangeFormat", "autofitRows(): void"],
  ["setHorizontalAlignment", "RangeFormat", "setHorizontalAlignment(alignment: HorizontalAlignment): void"],
  ["setWrapText", "RangeFormat", "setWrapText(wrapText: boolean): void"],
  ["setBold", "RangeFont", "setBold(bold: boolean): void"],
  ["setItalic", "RangeFont", "setItalic(italic: boolean): void"],
  ["setColor", "RangeFont | RangeFill", "setColor(color: string): void"],
  ["setSize", "RangeFont", "setSize(size: number): void"],
  ["getHeaderRowRange", "Table", "getHeaderRowRange(): Range"],
  ["getRangeBetweenHeaderAndTotal", "Table", "getRangeBetweenHeaderAndTotal(): Range"],
  ["addRow", "Table", "addRow(index?: number, values?: (string | number | boolean)[]): void"],
  ["addRows", "Table", "addRows(index?: number, values?: (string | number | boolean)[][]): void"],
  ["getColumnByName", "Table", "getColumnByName(key: string): TableColumn | undefined"],
  ["getColumns", "Table", "getColumns(): TableColumn[]"],
  ["getSort", "Table", "getSort(): TableSort"],
];

export function registerScriptLanguage(): void {
  if (registered) return;
  registered = true;

  if (!monaco.languages.getLanguages().some((one) => one.id === SCRIPT_LANGUAGE_ID)) {
    monaco.languages.register({ id: SCRIPT_LANGUAGE_ID, aliases: ["TypeScript", "ts", "Office Script"], extensions: [".ts", ".osts"] });
  }
  monaco.languages.setMonarchTokensProvider(SCRIPT_LANGUAGE_ID, language as monaco.languages.IMonarchLanguage);
  monaco.languages.setLanguageConfiguration(SCRIPT_LANGUAGE_ID, conf as monaco.languages.LanguageConfiguration);

  monaco.languages.registerCompletionItemProvider(SCRIPT_LANGUAGE_ID, {
    triggerCharacters: ["."],
    provideCompletionItems(model, position) {
      const word = model.getWordUntilPosition(position);
      const range = new monaco.Range(position.lineNumber, word.startColumn, position.lineNumber, word.endColumn);
      const before = model.getLineContent(position.lineNumber).slice(0, word.startColumn - 1);

      if (/\.\s*$/.test(before)) {
        return {
          suggestions: MEMBERS.map(([name, owner, signature]) => ({
            label: name,
            kind: monaco.languages.CompletionItemKind.Method,
            detail: `${owner}: ${signature}`,
            insertText: signature.includes("()") ? `${name}()` : `${name}($1)`,
            insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
            range,
          })),
        };
      }

      return {
        suggestions: [
          {
            label: "main",
            kind: monaco.languages.CompletionItemKind.Snippet,
            detail: "The script's entry point",
            documentation: "Excel runs main, passing the workbook the script runs in.",
            insertText: "function main(workbook: ExcelScript.Workbook) {\n\t$0\n}",
            insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
            range,
          },
          {
            label: "ExcelScript",
            kind: monaco.languages.CompletionItemKind.Module,
            detail: "The Office Scripts API: types and enums (ExcelScript.Range, ExcelScript.ChartType, ...)",
            insertText: "ExcelScript",
            range,
          },
          {
            label: "workbook",
            kind: monaco.languages.CompletionItemKind.Variable,
            detail: "ExcelScript.Workbook: main's parameter",
            insertText: "workbook",
            range,
          },
          {
            label: "console.log",
            kind: monaco.languages.CompletionItemKind.Function,
            detail: "Writes to the Output pane of Excel's Code Editor",
            insertText: "console.log($1)",
            insertTextRules: monaco.languages.CompletionItemInsertTextRule.InsertAsSnippet,
            range,
          },
        ],
      };
    },
  });
}
