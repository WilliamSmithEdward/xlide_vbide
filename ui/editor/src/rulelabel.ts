/**
 * Formats a diagnostic rule for user-facing action labels as `<localized title> (<code>)`,
 * matching upstream `xlide_vscode`'s `formatDiagnosticRuleLabel(code)` and falling back to `code`
 * when no localized title is available or the title already matches the code (#606).
 */
export function formatDiagnosticRuleLabel(code: string, title?: string | null): string {
  const trimmedCode = code.trim();
  const trimmedTitle = title?.trim();
  if (!trimmedTitle || trimmedTitle.toLowerCase() === trimmedCode.toLowerCase()) {
    return code;
  }
  return `${trimmedTitle} (${trimmedCode})`;
}
