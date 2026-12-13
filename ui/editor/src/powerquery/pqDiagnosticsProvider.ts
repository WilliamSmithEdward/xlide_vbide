import { diagnoseMDocument, type MAnalyzeOptions, type MDiagnostic } from "./mDiagnostics";
import type { MDocumentAnalysis } from "./mParser";

export type PqDiagnosticsSource = "builtin" | "upstream";

export interface PqDiagnosticsResult {
  readonly diagnostics: MDiagnostic[];
  readonly source: PqDiagnosticsSource;
}

/**
 * Pluggable Power Query static-analysis provider seam.
 *
 * Defaults to the lightweight built-in M syntax/catalog checker (`diagnoseMDocument`).
 * When upstream `xlide_vscode` ships Power Query static analysis in the bundled `engine/`
 * sidecar, a sidecar-backed provider can register here without changing the Explorer,
 * Problems pane, Monaco markers, modal workbench, or HTTP API.
 */
export interface PqDiagnosticsProvider {
  readonly id: string;
  readonly source: PqDiagnosticsSource;
  diagnose(analysis: MDocumentAnalysis, options: MAnalyzeOptions): MDiagnostic[];
}

const builtinProvider: PqDiagnosticsProvider = {
  id: "xlide-builtin-pq",
  source: "builtin",
  diagnose(analysis, options) {
    return diagnoseMDocument(analysis, options);
  },
};

let activeProvider: PqDiagnosticsProvider = builtinProvider;
let providerVersion = 1;

export function registerPqDiagnosticsProvider(provider: PqDiagnosticsProvider | null): void {
  activeProvider = provider ?? builtinProvider;
  providerVersion++;
}

export function getPqDiagnosticsProvider(): PqDiagnosticsProvider {
  return activeProvider;
}

export function getPqDiagnosticsProviderVersion(): number {
  return providerVersion;
}

export function runPqDiagnostics(
  analysis: MDocumentAnalysis,
  options: MAnalyzeOptions = {},
): PqDiagnosticsResult {
  return {
    diagnostics: activeProvider.diagnose(analysis, options),
    source: activeProvider.source,
  };
}
