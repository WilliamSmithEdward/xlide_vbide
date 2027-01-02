import type { CodeTagItem } from "./codetags.js";
import type { SystemColour } from "./colourpicker.js";
import type { ExplorerProject } from "./explorer.js";
import type { MenuItem } from "./menubar.js";
import type { ReferenceMapData } from "./referencemap.js";
import type { EditorSettings, IncomingSettings } from "./settings.js";
import type { ShellFinding, ShellProperty } from "./shell.js";
import type { UpdateState } from "./updatedialog.js";

/*
 * Position convention
 * -------------------
 * Every line and column that crosses this boundary is 1-BASED, in both directions.
 * Monaco is also 1-based for lines (lineNumber) and 1-based for columns (column: column 1 is
 * before the first character), so the host numbers map straight onto monaco.IRange with no
 * arithmetic. The conversion helpers below exist to make that explicit and to keep the
 * clamping in one place, not to shift any origin.
 *
 * An end position is exclusive in the usual text-range sense: a range that starts and ends at
 * the same position is an insertion point.
 */

export interface HostRange {
  /** 1-based. */
  startLine: number;
  /** 1-based; column 1 is before the first character on the line. */
  startColumn: number;
  /** 1-based. */
  endLine: number;
  /** 1-based. */
  endColumn: number;
}

export interface HostTextChange extends HostRange {
  text: string;
}

// The PAGE's vocabulary. The analyzer's own word for the third one is `information`, and that is
// what arrives on the wire - pageSeverity() translates it where findings enter, so everything
// past that point may rely on these four.
export type HostSeverity = "error" | "warning" | "info" | "hint";

export interface HostMarker extends HostRange {
  severity: HostSeverity;
  message: string;
  code?: string;

  /**
   * `unnecessary` where the range is code the module does not need - the analyzer's dead-code
   * rules. Monaco fades a marker carrying that tag instead of relying on its squiggle alone,
   * which is the difference between forty findings reading as forty mistakes and forty lines
   * reading as doing nothing.
   */
  tag?: string;
}

export type AnalysisStatus = "starting" | "ready" | "restarting" | "unavailable";

export type HostMessage =
  | {
      type: "openDocument";
      moduleName: string;
      project?: string | null;
      text: string;
      seq?: number;
    }
  | { type: "clearDocuments" }
  | { type: "renameProject"; oldProject: string; newProject: string }
  | {
      type: "syncDocument";
      moduleName: string;
      project?: string | null;
      text: string;
      seq?: number;
    }
  | { type: "resendDocument"; moduleName: string; project?: string | null }
  | {
      type: "adoptLines";
      moduleName: string;
      project?: string | null;
      seq: number;
      lines: { line: number; expected: string; text: string }[];
    }
  | { type: "notice"; text: string; sticky?: boolean }
  | { type: "editorCommand"; id: string }
  | { type: "immediateResult"; text: string; failed: boolean }
  | {
      type: "setModules";
      modules: string[];
      projects?: (string | null)[];
      active: string | null;
      activeProject?: string | null;
      dirty?: boolean[];
      faces?: (string | null)[];
      activeFace?: string | null;
      revision?: number;
    }
  | { type: "setFindings"; findings: ShellFinding[] }
  | { type: "setAnalysisStatus"; status: AnalysisStatus; detail?: string }
  | { type: "setProjects"; projects: ExplorerProject[]; host?: string }
  | { type: "setDiagnostics"; moduleName: string; project?: string | null; markers: HostMarker[] }
  | { type: "analysisMoved" }
  | { type: "setCurrentLine"; line: number | null }
  | {
      type: "setBreakpoints";
      lines: number[];
      module?: string | null;
      project?: string | null;
      clearAll?: boolean;
    }
  | { type: "confirmClose"; name: string; project?: string | null }
  | {
      type: "confirmBreakEdit";
      name: string;
      project?: string | null;
      reason?: string | null;
      followUp?: string | null;
      closeModule?: string | null;
      closeProject?: string | null;
    }
  | { type: "setUiState"; values: Record<string, string>; preferShared: boolean }
  | {
      type: "formMarkup";
      moduleName: string;
      project?: string | null;
      markup: string | null;
      reason: string | null;
      form?: FormMarkupBox | null;
      controls?: FormMarkupControl[] | null;
    }
  | {
      type: "formMarkupApplied";
      moduleName: string;
      project?: string | null;
      ok: boolean;
      added: string[];
      removed: string[];
      set: number;
      refused?: string | null;
    }
  | {
      type: "formMarkupLint";
      moduleName: string;
      project?: string | null;
      findings: FormMarkupLintFinding[];
      draftForm?: FormMarkupBox | null;
      draft?: FormMarkupControl[] | null;
    }
  | { type: "formMarkupVocabulary"; kinds: FormMarkupKind[] }
  | { type: "designerApplySave"; moduleName: string; project?: string | null; run?: boolean }
  | { type: "revealLine"; line: number }
  | {
      type: "setCaret";
      line: number;
      column: number;
      endLine?: number;
      endColumn?: number;
      module?: string;
      project?: string;
      preserveFocus?: boolean;
    }
  | { type: "setMenu"; path: number[]; items: MenuItem[] }
  | { type: "setChrome"; menuBar: boolean }
  | { type: "setNativeImmediate"; open: boolean }
  | {
      type: "resumeDocumentDrag";
      phase: "start" | "move" | "drop" | "cancel";
      module: string;
      project?: string | null;
      line?: number | null;
      member?: string | null;
      kind?: number | null;
      isProjectMap?: boolean;
      clientX: number;
      clientY: number;
    }
  | { type: "setInstallPath"; path: string | null }
  | { type: "setSystemColours"; colours: SystemColour[] }
  | { type: "setProperties"; component: string; kind: string; properties: ShellProperty[] }
  | { type: "completionResult"; id: number; items: HostCompletionItem[] }
  | { type: "hoverResult"; id: number; hover: HostHoverPayload | null }
  | { type: "signatureHelpResult"; id: number; signature: HostSignatureInfo | null }
  | { type: "canonicalCaseResult"; id: number; edits: HostTextEdit[] }
  | { type: "codeActionResult"; id: number; actions: HostCodeAction[] }
  | { type: "refactoringsResult"; id: number; verdicts: HostRefactorVerdict[] }
  | {
      type: "analysisRulesResult";
      id: number;
      rules: HostAnalysisRule[];
      overrides: Record<string, string>;
      failed?: boolean;
    }
  | { type: "semanticTokensResult"; id: number; tokens: HostSemanticToken[]; failed?: boolean }
  | { type: "navigationResult"; id: number; locations: HostLocation[] }
  | { type: "referenceCountResult"; id: number; count: number }
  | {
      type: "renameResult";
      id: number;
      oldName?: string | null;
      newName?: string | null;
      modules: string[];
      replaced: number;
      refused?: string | null;
    }
  | {
      type: "extractResult";
      id: number;
      procedure?: string | null;
      from?: string | null;
      signature?: string | null;
      module?: string | null;
      refused?: string | null;
    }
  | {
      type: "implementResult";
      id: number;
      interfaces: string[];
      added: string[];
      module?: string | null;
      refused?: string | null;
    }
  | {
      type: "encapsulateResult";
      id: number;
      field?: string | null;
      backingField?: string | null;
      accessors: string[];
      module?: string | null;
      refused?: string | null;
    }
  | {
      type: "extractVariableResult";
      id: number;
      variable?: string | null;
      declaredType?: string | null;
      isObject: boolean;
      expression?: string | null;
      module?: string | null;
      refused?: string | null;
    }
  | {
      type: "inlineVariableResult";
      id: number;
      variable?: string | null;
      value?: string | null;
      replaced: number;
      module?: string | null;
      refused?: string | null;
    }
  | {
      type: "moveToModuleResult";
      id: number;
      moved?: string | null;
      from?: string | null;
      to?: string | null;
      modules: string[];
      requalified: number;
      refused?: string | null;
    }
  | {
      type: "introduceParameterResult";
      id: number;
      parameter?: string | null;
      declaredType?: string | null;
      value?: string | null;
      procedure?: string | null;
      modules: string[];
      callSites: number;
      refused?: string | null;
    }
  | {
      type: "outlineResult";
      id: number;
      procedures: HostProcedure[];
      symbols?: HostProcedure[];
      failed?: boolean;
      fallback?: boolean;
    }
  | { type: "referenceMapResult"; id: number; map: ReferenceMapData | null; error?: string }
  | { type: "codeObjectsResult"; id: number; objects: HostCodeObject[]; failed?: boolean }
  | { type: "designerAutoSizeResult"; id: number; width: number | null; height: number | null }
  | { type: "syncResult"; id: number; json: string }
  | { type: "changesResult"; id: number; json: string }
  | { type: "scmResult"; id: number; json: string }
  | { type: "apiResult"; id: number; json: string }
  | { type: "changesStamp"; stamp: number }
  | { type: "scmStamp"; stamp: number }
  | { type: "powerQueryResult"; id: number; json: string }
  | { type: "powerQueryStamp"; stamp: number }
  | { type: "powerQueryApplySave"; queryName: string; project?: string | null }
  | { type: "formatBeforeSave"; moduleName: string; project?: string | null }
  | { type: "setLanguageFacts"; types: string[]; procedures: string[] }
  | { type: "setTags"; tags: CodeTagItem[] }
  | ({ type: "setTests" } & SetTestsState)
  | {
      type: "setLocals";
      stopped: boolean;
      context: string | null;
      rows: {
        expression: string;
        value: string;
        kind: string;
        depth?: number;
        expandable?: boolean;
        expanded?: boolean;
        nativeIndex?: number;
      }[];
    }
  | { type: "setLocalValueResult"; id: number; ok: boolean; error?: string | null }
  | {
      type: "setWatches";
      stopped: boolean;
      context?: string | null;
      rows: {
        expression: string;
        value: string;
        kind: string;
        context: string;
        depth?: number;
        expandable?: boolean;
        expanded?: boolean;
        nativeIndex?: number;
      }[];
    }
  | {
      type: "setCallStack";
      stopped: boolean;
      frames: {
        index: number;
        project: string | null;
        module: string;
        procedure: string;
        line: number | null;
        raw: string;
        navigable?: boolean;
      }[];
      activeIndex?: number;
      fullChain?: boolean;
    }
  | {
      type: "setDebugState";
      mode: string;
      pendingEdits?: string | null;
      blockingModule?: string | null;
      blockingReason?: string | null;
    }
  | { type: "obLibrariesResult"; id: number; libraries: ObLibrary[] }
  /** The Object Browser palette's theme and language, from the host, which hears it from the editor (#114, #438). */
  | { type: "setTheme"; light: boolean; theme?: string; language?: string }
  | { type: "obTypesResult"; id: number; types: ObType[] }
  | { type: "obMembersResult"; id: number; members: ObMember[] }
  | {
      type: "searchResult";
      id: number;
      matches: HostSearchMatch[];
      truncated: boolean;
      replaced?: number;
      invalid?: boolean;
      singleModule?: string | null;
      singleProject?: string | null;
    }
  /** Where the self-updater stands; `open` asks for its dialog now. */
  | { type: "setUpdate"; open: boolean; state: UpdateState }
  | ({ type: "setSettings" } & IncomingSettings);

/** One test as the Tests pane draws it: identity, place, directive facts, and outcome. */
export interface TestRow {
  id: string;
  /** The file the test lives in, as it is shown: a module name is not an identity across files. */
  file: string;
  module: string;
  procedure: string;
  line: number;
  status: string;
  message: string | null;
  durationMs: number;
  output: string[];
  tags: string[];
  owner: string | null;
  requirement: string | null;
  timeoutMs: number | null;
  expectedError: string | null;
}

/** The Tests pane's whole picture, sent whole on every change so nothing drifts. */
/** One open file's standing: the support module is installed per file, so this is per file. */
export interface TestFileState {
  file: string;
  support: string;
  tests: number;
}

export interface SetTestsState {
  /** The session's worst support standing across the files that hold tests. */
  support: string;
  running: boolean;
  currentTest: string | null;
  /** When the last run finished, ISO 8601 with offset; null before any run this session. */
  ranAt: string | null;
  files: TestFileState[];
  rows: TestRow[];
}

/**
 * One library the Object Browser lists: a referenced type library, or an open project
 * itself - the kind says which, and only a project's members can be navigated to.
 */
export interface ObLibrary {
  name: string;
  description: string;
  kind: "project" | "library";
}

/** One browsable type of a library. */
export interface ObType {
  name: string;
  kind: string;
}

/**
 * One member of a type, its signature spelled the way VBA would. The line is where the
 * member lives in its module - meaningful only for project members, zero elsewhere.
 */
export interface ObMember {
  name: string;
  kind: string;
  signature: string;
  description: string;
  line: number;
}

/** The form's own box as the markup layer projects it. Bounds are points, like the markup's;
 * colours arrive as CSS, already through the system palette; insides are the designer's own
 * client area - the parity numbers. */
export interface FormMarkupBox {
  caption?: string | null;
  width?: number | null;
  height?: number | null;
  backColor?: string | null;
  foreColor?: string | null;
  insideWidth?: number | null;
  insideHeight?: number | null;
  picture?: FormMarkupPicture | null;
  buttonFace?: string | null;
}

/**
 * A picture and how it sits. Display truth of the purest kind: the dialect cannot speak a
 * picture - it is binary in the form's .frx and MSForms does not remember the file it came
 * from - so it rides the projection or the canvas draws bounds where the developer put an image.
 *
 * The two placements are the two MSForms has, and a control has one or the other: a SURFACE
 * picture (the form, an Image, a Frame, a Page) is placed by size mode, alignment and tiling; a
 * CAPTION picture (a button, a Label, a check box) by its position around the caption.
 */
export interface FormMarkupPicture {
  src: string;
  sizeMode?: number | null;
  alignment?: number | null;
  tiling?: boolean | null;
  position?: number | null;
}

/**
 * One control of the form projection, flat with a parent NAME - the walk's shape. Bounds are
 * points relative to the parent's client area (MSForms' own model); the canvas composes them
 * by nesting rather than by arithmetic.
 */
export interface FormMarkupControl {
  type: string;
  name: string;
  caption?: string | null;
  left?: number | null;
  top?: number | null;
  width?: number | null;
  height?: number | null;
  parent?: string | null;
  fontName?: string | null;
  fontSize?: number | null;
  fontBold?: boolean | null;
  fontItalic?: boolean | null;
  backColor?: string | null;
  foreColor?: string | null;
  insideWidth?: number | null;
  insideHeight?: number | null;
  tabs?: string[] | null;
  /** Where the control sits in its container's TAB ORDER - display truth, like the fonts and the
   * client areas: the dialect prints no tab index, and the tab-order dialog reads it here. */
  tabIndex?: number | null;
  /** Whether Tab STOPS here, which is a different question from holding a place in the order:
   * a Label is in the sequence with this false, so Tab walks past it while its accelerator still
   * moves focus to the control after it. Null for a control with no TabStop at all - an Image,
   * which has no TabIndex either. */
  tabStop?: boolean | null;
  picture?: FormMarkupPicture | null;
  backStyle?: number | null;
  borderStyle?: number | null;
  borderColor?: string | null;
  specialEffect?: number | null;
  textAlign?: number | null;
  alignment?: number | null;
  checked?: boolean | null;
  enabled?: boolean | null;
  wordWrap?: boolean | null;
  text?: string | null;
  passwordChar?: string | null;
  multiLine?: boolean | null;
  tabStyle?: number | null;
  tabOrientation?: number | null;
  fontUnderline?: boolean | null;
  fontStrikethrough?: boolean | null;
  orientation?: number | null;
  showDropButtonWhen?: number | null;
  multiRow?: boolean | null;
  accelerator?: string | null;
}

/** A form's projection as one answer: the markup text and the spec it prints. */
export interface FormMarkupPayload {
  markup: string | null;
  reason: string | null;
  form?: FormMarkupBox | null;
  controls?: FormMarkupControl[] | null;
}

/** One squiggle for the markup document: 1-based line, reason, "error" or "warning". */
export interface FormMarkupLintFinding {
  line: number;
  message: string;
  severity: string;
}

/** The DRAFT a lint round trip parsed out of the document: dialect fields only - the text
 * has no walk beside it - for the canvas to preview while the document is dirty. */
export interface FormMarkupDraft {
  form: FormMarkupBox | null;
  controls: FormMarkupControl[];
}

/**
 * One kind the markup language knows, as the host measured it: a bare instance of its coclass,
 * read through its own type library. The vocabulary the designer tab's completions and hovers
 * answer from - `Form` rides here too, described from the live form rather than from a coclass.
 */
export interface FormMarkupKind {
  kind: string;
  progId: string | null;
  container: boolean;
  properties: FormMarkupProperty[];
  /** What the kind is, in a line. The wording is the product's: MSForms ships no help strings. */
  doc?: string | null;
}

/** One property a document line may set: what it takes, what an untouched control holds, what
 * the type library says about it, and its enum's members where it has them. */
export interface FormMarkupProperty {
  name: string;
  type: string | null;
  default: string | null;
  doc: string | null;
  members: { name: string; value: number }[] | null;
  colour: boolean;
  /** Values worth offering that are not an enum's members, because the machine can be asked what
   * they are: a font's faces. The property still takes anything typed instead. */
  values?: string[] | null;
}

/** How an apply of the designer tab's document ended; the fresh projection follows it. */
export interface FormMarkupApplied {
  ok: boolean;
  added: string[];
  removed: string[];
  set: number;
  refused?: string | null;
}

/** One procedure or symbol in a module's outline: the kind as the tree spells it, and its 1-based line. */
export interface HostProcedure {
  name: string;
  kind: string;
  line: number;
  endLine?: number;
  visibility?: "Public" | "Private" | "Friend";
  detail?: string;
  children?: HostProcedure[];
}

export interface HostOutlinePayload {
  procedures: HostProcedure[];
  symbols: HostProcedure[];
  fallback?: boolean;
}

/** One entry of the code window's Object list: the name its handlers take, and its events (#101). */
export interface HostCodeObject {
  name: string;
  events: { name: string; params: string }[];
  /** The event whose handler a pick of the object itself goes to, writing it when absent. */
  defaultEvent?: string | null;
}

/** One search hit as the host answers it; project is the display name, or null unsaid. */
export interface HostSearchMatch {
  project?: string | null;
  module: string;
  line: number;
  column: number;
  length: number;
  preview: string;
}
/** A text replacement, UTF-16 offsets into the live source; an insertion has start === end. */
export interface HostTextEdit {
  start: number;
  end: number;
  text: string;
}

/**
 * One quick fix from the host's engine: what to call it, the finding it answers, and the edits
 * that apply it. The code and span belong to the finding, so the fix can be attached to the
 * squiggle it belongs to rather than floating free of it.
 */
/** One analyzer rule as the host lists it, with the override values the analyzer permits. */
export interface HostAnalysisRule {
  code: string;
  title: string;
  category: string;
  defaultSeverity: string;
  /** Empty means the rule cannot be changed - most error rules mirror a VBE compile failure. */
  allowed: string[];
}

/** The rules modal's one payload: catalog and standing machine-wide overrides together. */
export interface HostAnalysisRules {
  rules: HostAnalysisRule[];
  overrides: Record<string, string>;
}

export interface HostCodeAction {
  title: string;
  isPreferred: boolean;
  code?: string | null;
  start: number;
  end: number;
  edits: HostTextEdit[];
  /**
   * A fix the HOST performs when chosen, instead of edits the page applies: applying a module's
   * annotations to its attributes re-imports the module, which no text edit can do. The page
   * posts `hostAction` with the command and its arguments.
   */
  command?: string | null;
  arguments?: (string | null)[] | null;
  /**
   * Why this fix is WITHHELD, when it is (#187): the engine tried it on a copy of the text and
   * it would leave an error the module does not have. Never offered; listed with this reason.
   */
  refused?: string | null;
}

/**
 * One refactoring the lightbulb would offer, asked of the host before it is offered: the kind,
 * and what that kind's planner is asked with - the offset of the word under the caret, the span
 * of a selection, the lines of whole statements, or the name on a declaration or `Implements`
 * line.
 */
export type HostRefactorCandidate =
  | { kind: "inlineVariable" | "introduceParameter" | "moveToModule"; offset: number }
  | { kind: "extractVariable"; startOffset: number; endOffset: number }
  | { kind: "extractMethod"; startLine: number; endLine: number }
  | { kind: "encapsulateField"; fieldName: string }
  | { kind: "implementInterface"; interfaceName: string };

/** One candidate's verdict: `applies` true when the planner would carry it out as asked. */
export interface HostRefactorVerdict {
  kind: string;
  applies: boolean;
  refused?: string | null;
}

/**
 * One coloured span from the host's engine, UTF-16 offsets into the live source. The type is the
 * analyzer's vocabulary; the only modifier it uses is `defaultLibrary`, for host globals.
 */
export interface HostSemanticToken {
  start: number;
  end: number;
  type: string;
  modifiers?: string[] | null;
}

/**
 * One place in a project: which module, the project when the host names one, and a 1-based
 * line and column into that module's live text.
 */
export interface HostLocation {
  module: string;
  project?: string | null;
  line: number;
  column: number;
  length: number;
  /** The line it sits on, so a module with no tab open can still be listed. */
  preview?: string | null;
  /** read | write | readwrite, from the analyzer; absent where nothing classifies. */
  kind?: string | null;
}

/** What a rename did, or the reason it did nothing. */
export interface HostRenameAnswer {
  modules: string[];
  replaced: number;
  refused: string | null;
}

/** What an Extract Method made, or the reason it made nothing. */
export interface HostExtractAnswer {
  procedure: string | null;
  from: string | null;
  signature: string | null;
  module: string | null;
  refused: string | null;
}

/** What an Implement Interface wrote, or the reason it wrote nothing. */
export interface HostImplementAnswer {
  interfaces: string[];
  added: string[];
  module: string | null;
  refused: string | null;
}

/** What an Encapsulate Field made, or the reason it made nothing. */
export interface HostEncapsulateAnswer {
  field: string | null;
  backingField: string | null;
  accessors: string[];
  module: string | null;
  refused: string | null;
}

/** What an Extract Variable made, or the reason it made nothing. */
export interface HostExtractVariableAnswer {
  variable: string | null;
  declaredType: string | null;
  isObject: boolean;
  expression: string | null;
  module: string | null;
  refused: string | null;
}

/** What an Inline Variable did, or the reason it did nothing. */
export interface HostInlineVariableAnswer {
  variable: string | null;
  value: string | null;
  replaced: number;
  module: string | null;
  refused: string | null;
}

/** What a Move to Module did, or the reason it did nothing. */
export interface HostMoveToModuleAnswer {
  moved: string | null;
  from: string | null;
  to: string | null;
  modules: string[];
  requalified: number;
  refused: string | null;
}

/** What an Introduce Parameter did, or the reason it did nothing. */
export interface HostIntroduceParameterAnswer {
  parameter: string | null;
  declaredType: string | null;
  value: string | null;
  procedure: string | null;
  modules: string[];
  callSites: number;
  refused: string | null;
}

/** One parameter slot, its label exactly as it appears in the signature line. */
export interface HostSignatureParameter {
  label: string;
  documentation?: string | null;
}

/** A resolved call tip from the host's engine. */
export interface HostSignatureInfo {
  label: string;
  parameters: HostSignatureParameter[];
  activeParameter: number;
  documentation?: string | null;
  details?: string[] | null;
}

/** A resolved hover from the host's engine. Spans are UTF-16 offsets into the live source. */
export interface HostHoverPayload {
  signature: string;
  details: string[];
  documentation?: string | null;
  start: number;
  end: number;
  liveExpression?: string | null;
  liveValue?: string | null;
}

/** One completion from the host's engine. The kind is the analyzer's own vocabulary. */
export interface HostCompletionItem {
  label: string;
  kind: string;
  detail?: string | null;
  documentation?: string | null;
  insertText?: string | null;
  filterText?: string | null;
  sortText?: string | null;
}

/**
 * Where the page's start-up time went, measured from navigation start.
 *
 * Reported rather than inferred. The surface sits over a code pane, so every millisecond here is
 * time the developer spends looking at a pane that has not been replaced yet, and the only way to
 * know which stage owns it is to have the page say so.
 */
export interface BootTimings {
  /** Fetching, parsing and evaluating the bundle: the module body runs at this mark. */
  scriptMs: number;
  /** Constructing the editor widget. */
  createMs: number;
  /** Everything, to the moment this message is posted. */
  totalMs: number;
  /** Build stamp of the bundle actually running, so a cached stale one is visible. */
  build?: string;
  /** When the bundle's bytes had fully arrived; scriptMs minus this is compile-and-run. */
  fetchMs?: number;
  /** Bytes that crossed the wire for the bundle. Zero means the browser's cache served it. */
  transferBytes?: number;
  /** When the document itself had arrived: everything before this is the browser starting. */
  htmlMs?: number;
  /** When the bundle's request left: the gap after htmlMs is parse-and-queue, not serving. */
  requestStartMs?: number;
}

export type ClientMessage =
  | { type: "ready"; timings?: BootTimings }
  /**
   * A change to a module's text. `source` names what made it when that was not the keyboard:
   * the host holds findings back about a line being typed, and a format that moves a single
   * line is indistinguishable from a keystroke by shape alone.
   */
  | {
      type: "contentChanged";
      moduleName: string;
      project?: string;
      revision: number;
      changes: HostTextChange[];
      fullLength: number;
      source?: "format" | "adopt";
      seq?: number;
    }
  | { type: "documentText"; moduleName: string; project?: string; seq: number; text: string }
  | {
      type: "selectionChanged";
      startLine: number;
      startColumn: number;
      endLine: number;
      endColumn: number;
    }
  | { type: "breakpointToggleRequested"; line: number }
  /**
   * `answering` marks an activation the page chose itself in answer to one tab list - the
   * fallback after the list closed the tab on screen, or what it shows when the list named
   * nothing - with that list's revision. The host leaves alone an answer to a list it has since
   * replaced. The developer's own activations carry none.
   */
  | {
      type: "activateModule";
      moduleName: string;
      project?: string;
      face?: string;
      answering?: number;
    }
  | {
      type: "navigate";
      module: string;
      line: number;
      column: number;
      endColumn?: number;
      project?: string;
    }
  | { type: "command"; name: string; project?: string }
  | { type: "evaluate"; text: string }
  | { type: "setLocalValue"; id: number; expression: string; value: string }
  | { type: "openExternal"; url: string }
  /** The update dialog's choice: check, install, skip, notes, cancel or dismiss. */
  | { type: "update"; action: string }
  | { type: "requestDocument"; module: string; project?: string }
  | { type: "panel"; name: string; open: boolean }
  | { type: "menu"; path: number[] }
  | { type: "menuExecute"; path: number[] }
  | { type: "editProperty"; component: string; name: string; value: string }
  | { type: "pickPicture"; component: string; name: string }
  | { type: "selectComponent"; name: string; project?: string }
  | { type: "closeModule"; name: string; project?: string; action?: string; face?: string }
  | { type: "requestFormMarkup"; module: string; project?: string }
  | { type: "applyFormMarkup"; module: string; project?: string; markup: string }
  | { type: "lintFormMarkup"; module: string; project?: string; markup: string }
  | { type: "requestFormMarkupVocabulary"; module: string; project?: string }
  | { type: "designerEventStub"; module: string; project?: string; control?: string }
  | { type: "designerZOrder"; module: string; project?: string; control: string; front: boolean }
  | { type: "designerAutoSize"; id: number; module: string; project?: string; control: string }
  | {
      type: "designerSetProperty";
      module: string;
      project?: string;
      control: string;
      property: string;
      value: string;
    }
  | { type: "designerSelection"; module: string; project?: string; control?: string }
  | { type: "insertComponent"; kind: number; project?: string }
  | { type: "removeComponent"; name: string; project?: string; exportFirst?: boolean }
  | { type: "exportComponent"; name: string; project?: string }
  | {
      type: "dragExportComponent";
      name: string;
      project?: string;
      asText?: boolean;
      line?: number;
      member?: string;
    }
  | { type: "copyComponentToProject"; name: string; sourceProject?: string; targetProject: string }
  | { type: "referenceMap"; id: number; project?: string }
  | { type: "saveReferenceMap"; project: string; ext: string; content: string }
  | { type: "dragProjectReferenceMap"; project: string }
  | { type: "hostAction"; command: string; arguments: (string | null)[] }
  | { type: "completion"; id: number; offset: number; triggerCharacter?: string }
  /** The page's window took the focus back; the host re-reads what can change while away (#98). */
  | { type: "surfaceFocused" }
  /** Pauses or resumes host accelerator interception while recording a custom shortcut. */
  | { type: "hotkeyRecording"; active: boolean }
  | { type: "codeObjects"; id: number; module: string; project?: string; text: string }
  | { type: "eventHandler"; module: string; project?: string; object: string; event: string }
  | {
      type: "immediateCompletion" | "immediateHover" | "immediateSignatureHelp";
      id: number;
      text: string;
      offset: number;
      triggerCharacter?: string;
    }
  | { type: "hover"; id: number; offset: number }
  | { type: "signatureHelp"; id: number; offset: number }
  | {
      type: "canonicalCase";
      id: number;
      start: number;
      end: number;
      fullLength: number;
      single?: boolean;
      completeHeader?: boolean;
    }
  | {
      type: "codeAction";
      id: number;
      start: number;
      end: number;
      module?: string;
      project?: string | null;
    }
  | { type: "refactorings"; id: number; candidates: HostRefactorCandidate[] }
  | { type: "semanticTokens"; id: number; module: string; project?: string }
  | { type: "definition"; id: number; offset: number }
  | {
      type: "references";
      id: number;
      offset: number;
      includeDeclaration: boolean;
      excludeReturnAssignments?: boolean;
      module?: string;
      project?: string;
    }
  | { type: "referenceCount"; id: number; module: string; project?: string; offset: number }
  | { type: "rename"; id: number; offset: number; newName: string }
  | { type: "extractMethod"; id: number; startLine: number; endLine: number; newName: string }
  | { type: "implementInterface"; id: number; interfaceName?: string }
  | { type: "encapsulateField"; id: number; fieldName: string }
  | { type: "extractVariable"; id: number; startOffset: number; endOffset: number; newName: string }
  | { type: "inlineVariable"; id: number; offset: number }
  | { type: "moveToModule"; id: number; offset: number; targetModule: string }
  | { type: "introduceParameter"; id: number; offset: number }
  | { type: "renameModule"; id: number; module: string; project?: string; newName: string }
  | { type: "undoRename"; id: number }
  | { type: "outline"; id: number; module: string; project?: string }
  | ({ type: "sync"; id: number; body: string } & Record<string, string | number>)
  | ({ type: "changes"; id: number } & Record<string, string | number>)
  | ({ type: "scm"; id: number; body: string } & Record<string, string | number>)
  | ({ type: "powerQuery"; id: number; body: string } & Record<string, string | number>)
  | { type: "pqModalState"; open: boolean }
  | { type: "pqDirtyState"; dirty: boolean }
  | ({ type: "api"; id: number } & Record<string, string | number>)
  | { type: "obLibraries"; id: number }
  | { type: "obTypes"; id: number; library: string }
  | { type: "obMembers"; id: number; library: string; typeName: string }
  | { type: "close" }
  | { type: "setTitle"; title: string }
  | {
      type: "search";
      id: number;
      query: string;
      matchCase: boolean;
      wholeWord: boolean;
      regex: boolean;
      codeOnly: boolean;
      scope: string;
    }
  | {
      type: "replaceAll";
      id: number;
      query: string;
      matchCase: boolean;
      wholeWord: boolean;
      regex: boolean;
      codeOnly: boolean;
      preserveCase: boolean;
      scope: string;
      replacement: string;
      targets?: readonly {
        project?: string | undefined;
        module: string;
        line: number;
        column: number;
      }[];
      excludeTargets?: readonly {
        project?: string | undefined;
        module: string;
        line: number;
        column: number;
      }[];
    }
  | {
      type: "replaceMatch";
      id: number;
      query: string;
      matchCase: boolean;
      wholeWord: boolean;
      regex: boolean;
      codeOnly: boolean;
      preserveCase: boolean;
      scope: string;
      replacement: string;
      targetModule: string;
      targetProject?: string | undefined;
      targetLine: number;
      targetColumn: number;
    }
  // Spread rather than restated, and that is the whole fix. Written out member by member, this
  // shape fell one member short of the inbound one - syncEngine - and the compiler had no way to
  // notice, because neither shape referred to the other or to EditorSettings. The effect was not a
  // setting that could not be changed but a setting that got RESET: every other change posted a
  // payload with no syncEngine in it, and the host read the absence as the default.
  | ({ type: "updateSettings" } & Partial<EditorSettings>)
  | { type: "resetAllSettings" }
  | { type: "uiStateChanged"; key: string; value: string }
  | { type: "themeShown"; light: boolean; theme: string; ground: string | null }
  | { type: "analysisRules"; id: number }
  | { type: "setRuleSeverity"; code: string; severity: string }
  | { type: "suppressFinding"; module: string; project: string | null; line: number; code: string }
  | {
      type: "testsAction";
      action: string;
      test?: string;
      file?: string;
      tags?: string;
      outcomes?: string;
    }
  | { type: "requestTags"; refresh?: boolean }
  | { type: "selectCallStackFrame"; index: number }
  | {
      type: "confirmBreakEditApply";
      followUp?: string;
      closeModule?: string;
      closeProject?: string;
    }
  | { type: "reviewBreakEdit" }
  | { type: "trace"; text: string };

export interface HostTransport {
  post(message: ClientMessage): void;
  subscribe(handler: (message: HostMessage) => void): void;
}
