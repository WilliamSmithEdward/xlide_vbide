import type {
  FormMarkupApplied,
  FormMarkupDraft,
  FormMarkupKind,
  FormMarkupLintFinding,
  FormMarkupPayload,
} from "./bridge.js";
import type { ShellProperty } from "./shellTypes.js";

export const PT = 4 / 3;

/*
 * A FRAME'S CAPTION BAND: TWO measurements, because it answers two questions.
 *
 * MSForms draws a group box the way Windows does: the caption occupies a band at the top of
 * the control's own rectangle, the rule runs through the MIDDLE of that band, and the client
 * area begins BELOW it. So a frame at top 112 shows its line at about 116 and its first child
 * lower still - which is why a button placed level with the frame looks level in a designer that
 * draws the line at 112 and is not (the owner's side-by-side, 2026-08-16).
 *
 * ONE CONSTANT WAS ANSWERING BOTH, and that is what left the children out (2026-08-18). The rule
 * was drawn at half the band and the client at the whole of it, which ties the two together at a
 * ratio the runtime does not keep: measured against the running form, the rule sits 4.69pt below
 * the control's top and the client begins 6.05pt below it - a gap of 1.36pt, not a factor of two.
 * With one number they could not both be right, and the client was 2.9pt low, so every control
 * inside a Frame sat almost three points below where it runs.
 *
 * HOW THEY WERE MEASURED, since the next person will want to redo it. designer-parity.mjs names
 * a control and prints the runtime's own column of pixels through it. An OptionButton was added
 * to the FORM to get the kind's own glyph offset with no container in the way - `ParityProbe` at
 * top 120 put its first ink at 124.22, so an OptionButton's glyph starts 4.22pt below its top.
 * PickGround, the same kind inside the Frame, put its ink at 136.27, so its control top is
 * 132.05; its Top is 14 within the frame, so the frame's client begins at 118.05 on a frame whose
 * own top is 112. The rule came off the same table. Neither number is reasoned about.
 */
export const FRAME_RULE_TOP = 6.25;
export const FRAME_CLIENT_TOP = 8;

/** How near an edge has to be, in POINTS, before a gesture lines up with it. Three is about
 * four device pixels at 100%: close enough that a hand aiming at an edge finds it, far enough
 * that a hand aiming between two of them is not dragged to either. */
export const ALIGN_REACH = 3;

/** A line the canvas draws while a gesture is lining up with something: which axis it runs
 * along, and where it sits in POINTS from the container's own origin. */
export interface Guide {
  axis: "x" | "y";
  at: number;
}

/** The tab strip's own height, as the stylesheet draws it. The rule below the tabs cannot sit
 * higher than this or the tabs hang through the line, and the runtime's band measures within
 * a point of it - so it is also the truer of the two numbers available. */
export const PAGE_STRIP_HEIGHT = 20;

/*
 * AND HOW FAR INSIDE THE BODY A PAGE'S CHILDREN BEGIN, which is not where the body's edge is.
 *
 * The MultiPage had the Frame's defect in its own dialect (2026-08-18): the body's visible top
 * and the origin its children are placed from were one number, and the runtime keeps them about
 * two points apart. Measured the same way - a CheckBox on the FORM to get the kind's glyph offset
 * with no container in the way (Taxable, top 40, ink at 42.88, so 2.88pt), then the same kind on
 * a Page (Agree, ink at 216.1, so its top is 213.22; its Top is 8 within the page, so the page's
 * client begins at 205.22 on a MultiPage whose own top is 188). That is 17.22pt, against a body
 * edge measured at 15.3pt. The difference is the body's own inset and it is what this carries.
 */
export const PAGE_CLIENT_INSET = 3;

/** How far a press must travel before it is a DRAG rather than a click, in CSS pixels. Below
 * it a press is a selection and nothing moves, which is what keeps a click a click. */
export const DRAG_THRESHOLD = 3;

/**
 * The synthetic pointer the designer's instruments send at the canvas.
 *
 * Every field here is load-bearing: the press must BUBBLE to reach the handler, `pointerId` and
 * `isPrimary` are what a captured pointer is matched by, and `buttons` has to drop to zero on
 * the release or the drop reads as another move. Three instruments spelled all of that out
 * separately - a toolbox drop, a marquee and a drag - which is three places for one of those
 * fields to go quietly wrong.
 *
 * `alt` is held for a whole gesture, the way a hand on the key is: the move and the drop both
 * read it, so the preview and the commit agree about the snapping override.
 */
export function sendPointer(
  target: EventTarget,
  type: string,
  x: number,
  y: number,
  alt = false,
): void {
  target.dispatchEvent(
    new PointerEvent(type, {
      bubbles: true,
      cancelable: true,
      pointerId: 1,
      isPrimary: true,
      button: 0,
      buttons: type === "pointerup" ? 0 : 1,
      clientX: x,
      clientY: y,
      altKey: alt,
    }),
  );
}

/** How long the lint waits after a KEYSTROKE: long enough that a word is not asked about
 * mid-typing, and the canvas's draft follows the same beat. A GESTURE does not wait it out -
 * see `lintNow` - because a drop or a delete is finished the moment it happens. */
export const TYPING_DEBOUNCE = 350;

/** The arrow keys' vocabulary: one point a press, the finest move the document can spell. */
export const NUDGE: Readonly<Record<string, { dx: number; dy: number }>> = {
  ArrowLeft: { dx: -1, dy: 0 },
  ArrowRight: { dx: 1, dy: 0 },
  ArrowUp: { dx: 0, dy: -1 },
  ArrowDown: { dx: 0, dy: 1 },
};

/** A declaring line in the document, split at its geometry: everything before the clauses, the
 * position and the size each clause spells (null where the line carries none), and whether this
 * is the FORM's line, which takes a size and never a position. The shape a move or a resize
 * rewrites. */
export interface HeaderLine {
  line: number;
  startCol: number;
  endLine: number;
  endCol: number;
  /** The opening tag (from `<`) with its GEOMETRY attributes taken out and its closing removed,
   * so a gesture rebuilds the tag span as `head` + the geometry it wants + `close`. */
  head: string;
  /** How the tag ended: `/>` for a childless element, `>` for one that opens a block. */
  close: string;
  at: { left: number; top: number } | null;
  size: { width: number; height: number } | null;
  form: boolean;
}

/** A box in POINTS, the document's unit: what a gesture is proposing. */
export interface Box {
  left: number;
  top: number;
  width: number;
  height: number;
}

/** A press that may become a gesture: what it grabbed, which handle if any, where it started,
 * the box it started from (in CSS pixels), and whether it has travelled far enough to count. */
export interface CanvasDrag {
  name: string;
  element: HTMLElement;
  edge: string | null;
  pointerId: number;
  startX: number;
  startY: number;
  origin: Box;
  moved: boolean;
  /** The container the element sits in right now, by name - "" for the form's own ground. A move
   * that crosses into another container carries the element there as it goes, so this changes
   * mid-gesture and `where` is what it started as. */
  parent: string;
  where: string;
  /** Where inside the control the press landed, in CSS pixels. A reparent puts the control back
   * under the pointer by this offset, which is what a hand carrying something expects - and the
   * only way to place it that does not depend on how far the last pointer event jumped. */
  grabX: number;
  grabY: number;
  /** Cached sibling/container snap coordinates for the current parent, avoiding per-move reflows. */
  neighbours?: { parent: string; x: number[]; y: number[] } | undefined;
}

/** The smallest a gesture may make something, in points. A control can be tiny - the renderer
 * floors its own boxes at four - but a form small enough to lose its title bar is a mistake
 * rather than a design. */
export const MIN_CONTROL = 4;
export const MIN_FORM = 24;

/*
 * The palette's kinds and their drop sizes moved to formmarkuplang.ts, because the language
 * service scaffolds a header from the same numbers: what a new Label looks like is one fact,
 * whether it arrives by a drag from the palette or by accepting a completion.
 */

/**
 * The palette's icons, 16x16, drawn for the palette rather than borrowed from the canvas.
 *
 * The first landing put a real canvas control in each button at 15px, on the theory that the
 * palette and the form should not hold two opinions about what a kind looks like. At that size
 * every kind is the same grey rectangle - what tells a ComboBox from a ListBox on the canvas is
 * its children, and children that small are noise (the owner, one look: "glyphs don't look
 * great"). So these are icons: the shape a person recognises, in `currentColor`, at the one size
 * they are ever drawn.
 */
export const TOOL_ICON: Readonly<Record<string, string>> = {
  Label: '<path d="M2.5 5h11M2.5 8h8M2.5 11h5"/>',
  TextBox:
    '<rect x="1.5" y="4.5" width="13" height="7" rx="1"/><path d="M4 6.5v3M3 6.5h2M3 9.5h2"/>',
  ComboBox:
    '<rect x="1.5" y="4.5" width="13" height="7" rx="1"/><path d="M10.5 4.5v7"/><path d="M11.5 7.5l1 1.5 1-1.5z" fill="currentColor"/>',
  ListBox:
    '<rect x="1.5" y="2.5" width="13" height="11" rx="1"/><path d="M4 5.5h8M4 8h8M4 10.5h5"/>',
  CheckBox: '<rect x="1.5" y="3.5" width="9" height="9" rx="1"/><path d="M3.5 8l2.5 2.5 4-5"/>',
  OptionButton:
    '<circle cx="6" cy="8" r="4.5"/><circle cx="6" cy="8" r="1.8" fill="currentColor" stroke="none"/>',
  ToggleButton:
    '<rect x="1.5" y="4.5" width="13" height="7" rx="1.5" fill="currentColor" fill-opacity="0.28"/><path d="M4.5 6.5v3"/>',
  Frame: '<path d="M4.5 3.5H14v10H2v-10h1"/><path d="M3.5 3.5h1"/>',
  CommandButton: '<rect x="1.5" y="4" width="13" height="8" rx="1.5"/><path d="M5 8h6"/>',
  TabStrip: '<path d="M1.5 5.5h5v-2h4v2h5v8h-14z"/>',
  MultiPage:
    '<path d="M1.5 5.5h5v-2h4v2h5v8h-14z"/><path d="M2.5 5.5h4v-1h3v1" fill="currentColor" fill-opacity="0.35" stroke="none"/><path d="M4 9h8M4 11h5"/>',
  ScrollBar:
    '<rect x="5.5" y="1.5" width="5" height="13" rx="1"/><path d="M6.8 4.4L8 3l1.2 1.4zM6.8 11.6L8 13l1.2-1.4z" fill="currentColor"/>',
  SpinButton:
    '<rect x="5.5" y="3.5" width="5" height="9" rx="1"/><path d="M6.8 7L8 5.6 9.2 7zM6.8 9L8 10.4 9.2 9z" fill="currentColor"/>',
  Image:
    '<rect x="1.5" y="3.5" width="13" height="9" rx="1"/><circle cx="5" cy="6.5" r="1.2" fill="currentColor" stroke="none"/><path d="M2 11.5l3.5-3 2.5 2 2-1.5 4 2.5"/>',
};

/** What a palette button says when the kind's own name is too long for one: short enough to
 * read at a glance, and the full name is on the tooltip either way. */
export const SHORT_KIND: Readonly<Record<string, string>> = {
  OptionButton: "Option",
  ToggleButton: "Toggle",
  CommandButton: "Button",
  ScrollBar: "Scroll",
  SpinButton: "Spin",
};

/** The cursor each handle's pull deserves, worn by the whole canvas while that pull runs. */
export const EDGE_CURSOR: Readonly<Record<string, string>> = {
  nw: "nwse-resize",
  n: "ns-resize",
  ne: "nesw-resize",
  e: "ew-resize",
  se: "nwse-resize",
  s: "ns-resize",
  sw: "nesw-resize",
  w: "ew-resize",
};

export interface DesignerViewDeps {
  /** Ask the host for the form's projection; the answer arrives through watch. */
  request(): void;
  /** Subscribe to the form's projection answers; returns the unwatch. */
  watch(listener: (payload: FormMarkupPayload) => void): () => void;
  /** Apply the document to the form; the outcome arrives through watchApplied, and a fresh
   * projection follows it through watch. */
  apply(markup: string): void;
  /** Subscribe to the form's apply outcomes; returns the unwatch. */
  watchApplied(listener: (outcome: FormMarkupApplied) => void): () => void;
  /** The document's unapplied-edit state changed; the tab wears the dot. */
  dirtyChanged(dirty: boolean): void;
  /** Lint the document as it stands; findings return through watchLint. */
  lint(markup: string): void;
  /** Subscribe to the form's lint answers - squiggles, and the DRAFT the document parsed
   * to, which the canvas previews while the document is dirty; returns the unwatch. */
  watchLint(
    listener: (findings: FormMarkupLintFinding[], draft: FormMarkupDraft | null) => void,
  ): () => void;
  /** Bring to Front / Send to Back: the one canvas gesture that writes the MODEL rather than the
   * document, because MSForms' collection order is not z-order and the dialect cannot say it. */
  zorder(control: string, front: boolean): void;

  /** F7, the native editor's View Code: the form's code face comes forward. */
  viewCode(): void;

  /** Writes one of a control's properties straight at the model, through the same host call the
   * Properties panel makes. The tab-order dialog's Move Up is a TabIndex write and nothing else. */
  setProperty(control: string, property: string, value: string): void;

  /** Asks the host for the markup language's vocabulary: the kinds and their properties, which
   * the document's completions and hovers answer from. Once per session is enough. */
  requestVocabulary(): void;
  /** Subscribe to the vocabulary; returns the unwatch. Not keyed by form - the language is the
   * same in every document, so whichever tab asked, every tab is answered. */
  watchVocabulary(listener: (kinds: FormMarkupKind[]) => void): () => void;
  /** Finish the gesture that asked for the apply, once the form holds the document.
   * Ctrl+S's second half is the host's raw File Save; F5's is the launch INSTEAD - the
   * native editor never saves on Run, and the save that rode under F5 raised Save As over
   * a never-saved project and wedged it behind the modal form (the owner, 2026-08-27). */
  saveOrRun(run: boolean): void;
  /** Subscribe to the HOST's Ctrl+S and F5: neither accelerator reaches the page, so the host
   * asks the tab to apply-then-save through this - `run` is F5's - and returns the unwatch. */
  watchApplySave(listener: (run: boolean) => void): () => void;
  /** A canvas double-click: the host writes or shows the control's default event handler.
   * Null means the form itself. */
  eventStub(control: string | null): void;
  /** The selection changed: the Properties panel follows. Null is the form itself. */
  selection(control: string | null): void;
  /** Displays synthesized properties for a draft (unapplied) control in the Properties panel. */
  showDraftProperties(component: string, kind: string, properties: ShellProperty[]): void;
  /** Writes one setting through the host - the same call the settings dialog's controls make,
   * so the grid's switch here and its row there are two views of one fact. */
  changeSetting(key: string, value: unknown): void;

  /** Opens this form's code half at a line - the Sub an annotated handler is defined on. */
  openHandler(line: number): void;

  /** The form's own procedures, for showing which controls have handlers written against them.
   * Answers null when the host cannot say, which is a shrug rather than "there are none". */
  handlers(): Promise<{ name: string; kind: string; line: number }[] | null>;

  /** What MSForms' own AutoSize would make a control - the only thing that knows a control's
   * natural size, since a check box's glyph, a button's chrome and a picture at natural size are
   * none of them in the caption's ink. The host measures and puts the control back; null is a
   * control that has no natural size to give. */
  autoSize(control: string): Promise<{ width: number; height: number } | null>;

  /** Says something on the status line - the same place a refused host write says its piece.
   * For gestures that can decline: Ctrl+V with nothing copied, a Page pasted where no MultiPage
   * is. A gesture that silently does nothing is indistinguishable from one that is unwired. */
  notify(text: string): void;
}

export const KNOWN_TYPES = new Set([
  "Label",
  "TextBox",
  "ComboBox",
  "ListBox",
  "CheckBox",
  "OptionButton",
  "ToggleButton",
  "Frame",
  "CommandButton",
  "TabStrip",
  "MultiPage",
  "Page",
  "ScrollBar",
  "SpinButton",
  "Image",
]);
