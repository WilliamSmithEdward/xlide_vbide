/*
 * Bookmarks, the surface's own. The native editor's bookmarks live in the pane the surface
 * covers, and their menu - the Edit menu's last survivor - is gone (2026-08-05), so the job
 * moved here whole: toggle a mark on a line, hop between marks, clear them all.
 *
 * The marks are Monaco decorations, which ride the text as it is edited, so bookmarks shift
 * with their lines for free. Models stay alive for as long as their modules are open
 * (decision 12), so a live model's marks simply persist on it; a model being disposed - its
 * pane closed - has its lines captured at the last moment they exist, and restored if the
 * module returns, keyed by the model's URI.
 *
 * One store serves every editor group: the marks belong to the DOCUMENT, and jumping walks
 * the marks of whichever document the acting editor shows. Like the native editor's, they
 * last as long as the session; nothing persists them. The Bookmarks pane lists every module's
 * marks at once (bookmarkspane.ts), which the native editor never had.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import { docUriOf } from "./documents.js";
import { onDidChangeUiLanguage, uiT } from "./i18n.js";

/** The scheme of a live module's model (documents.ts docUriOf). */
const LIVE_SCHEME = "xlide";

interface HeldMark {
  line: number;
  text: string;
}

/** One mark, wherever it is. `projectKey` is the project as the model URI carries it, lowercased. */
export interface BookmarkEntry {
  uri: string;
  module: string;
  projectKey: string;
  line: number;
  text: string;
}

/**
 * The module and project a live model URI names: `xlide://doc/<project>/<module>`. Uri.parse has
 * already decoded the path, and neither a VBA module name nor a file name holds a slash.
 */
function nameOf(uri: monaco.Uri): { module: string; projectKey: string } {
  const [projectKey = "", module = ""] = uri.path.replace(/^\//, "").split("/");
  return { module, projectKey };
}

export class Bookmarks {
  /**
   * The context menu group all four commands share. The native editor reached bookmarks only
   * through its Edit menu and Edit toolbar, with no keys, and the surface hides both, so the
   * context menu is where a VBA developer finds them (#111). Their own group keeps the four
   * together between separators.
   */
  private static readonly menuGroup = "2_xlide_bookmarks";

  /**
   * Marks by model URI, for models that have been disposed: the line, and its text as it stood
   * when the model went, so the Bookmarks pane can still say what is there.
   */
  private readonly held = new Map<string, HeldMark[]>();

  /** Live decoration ids per model URI. */
  private readonly ids = new Map<string, string[]>();

  /** Models already being watched for disposal, so an editor swap does not double-register. */
  private readonly watched = new WeakSet<monaco.editor.ITextModel>();

  /** Told whenever a mark is set, cleared, or moved by an edit: the Bookmarks pane. */
  private readonly listeners = new Set<() => void>();

  /** Subscribes to changes in any module's marks. Answers the unsubscribe. */
  onDidChange(listener: () => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private changed(): void {
    for (const listener of this.listeners) {
      listener();
    }
  }

  /**
   * Every module's marks, for the Bookmarks pane: the live ones read from their decorations, the
   * held ones as they were left. Past versions of a module (another URI scheme) are left out;
   * a mark there is on text that no longer exists.
   */
  everywhere(): BookmarkEntry[] {
    const entries: BookmarkEntry[] = [];
    for (const model of monaco.editor.getModels()) {
      const key = model.uri.toString();
      if (model.uri.scheme !== LIVE_SCHEME || !this.ids.has(key)) {
        continue;
      }
      for (const line of this.lines(model)) {
        entries.push({ ...nameOf(model.uri), uri: key, line, text: model.getLineContent(line) });
      }
    }
    for (const [key, marks] of this.held) {
      const uri = monaco.Uri.parse(key);
      if (uri.scheme !== LIVE_SCHEME) {
        continue;
      }
      for (const mark of marks) {
        entries.push({ ...nameOf(uri), uri: key, line: mark.line, text: mark.text });
      }
    }
    return entries;
  }

  /**
   * Lets go of the held marks of modules that are no longer there.
   *
   * A closed TAB keeps its marks, held here by the module's address until it is opened again.
   * A closed FILE, a removed module and a renamed one leave the same held marks behind, and
   * those have nothing to come back to: the pane went on listing them, under a project it could
   * no longer name, and a row went to whichever open project had a module of that name. Asked
   * of the caller, who knows what is open; a project it cannot see into (locked) answers true.
   */
  prune(exists: (projectKey: string, module: string) => boolean): void {
    let dropped = false;
    for (const key of [...this.held.keys()]) {
      const uri = monaco.Uri.parse(key);
      if (uri.scheme !== LIVE_SCHEME) {
        continue;
      }
      const { module, projectKey } = nameOf(uri);
      if (!exists(projectKey, module)) {
        this.held.delete(key);
        dropped = true;
      }
    }
    if (dropped) {
      this.changed();
    }
  }

  /** Re-keys held bookmark entries when an unsaved project changes display name on Save As (#658). */
  renameProject(oldProject: string, newProject: string): void {
    const oldLow = oldProject.trim().toLowerCase();
    const nextTrimmed = newProject.trim();
    if (!oldLow || !nextTrimmed || oldLow === nextTrimmed.toLowerCase()) {
      return;
    }
    let moved = false;
    for (const [key, marks] of [...this.held]) {
      const uri = monaco.Uri.parse(key);
      if (uri.scheme !== LIVE_SCHEME) {
        continue;
      }
      const { module, projectKey } = nameOf(uri);
      if (projectKey.toLowerCase() === oldLow) {
        this.held.delete(key);
        this.held.set(docUriOf(module, nextTrimmed).toString(), marks);
        moved = true;
      }
    }
    if (moved) {
      this.changed();
    }
  }

  /** Takes one mark away, on a live module or a closed one. */
  remove(uri: string, line: number): void {
    const model = monaco.editor.getModels().find((one) => one.uri.toString() === uri);
    if (model && this.ids.has(uri)) {
      this.decorate(
        model,
        this.lines(model).filter((one) => one !== line),
      );
      return;
    }
    const held = this.held.get(uri);
    if (held) {
      const left = held.filter((mark) => mark.line !== line);
      if (left.length > 0) {
        this.held.set(uri, left);
      } else {
        this.held.delete(uri);
      }
      this.changed();
    }
  }

  /** Every module's marks gone, the way the native command clears them. */
  clearAll(): void {
    this.held.clear();
    for (const model of monaco.editor.getModels()) {
      if (this.ids.has(model.uri.toString())) {
        this.decorate(model, []);
      }
    }
    this.changed();
  }

  /** Current bookmark lines of a model, read from its live decorations. */
  private lines(model: monaco.editor.ITextModel): number[] {
    const found = (this.ids.get(model.uri.toString()) ?? [])
      .map((id) => model.getDecorationRange(id)?.startLineNumber)
      .filter((line): line is number => line !== undefined);
    return [...new Set(found)].sort((a, b) => a - b);
  }

  private decorate(model: monaco.editor.ITextModel, marks: number[]): void {
    const key = model.uri.toString();
    this.ids.set(
      key,
      model.deltaDecorations(
        this.ids.get(key) ?? [],
        marks.map((line) => ({
          range: new monaco.Range(line, 1, line, 1),
          options: {
            glyphMarginClassName: "xlide-bookmark codicon codicon-bookmark",
            glyphMarginHoverMessage: { value: uiT("ui.vbide.editor.bookmarkHover") },
            stickiness: monaco.editor.TrackedRangeStickiness.NeverGrowsWhenTypingAtEdges,
          },
        })),
      ),
    );
    this.changed();
  }

  /**
   * The marks on a model right now, for the xlide api's `ui` route.
   *
   * Read from the live decorations rather than from the held map, because the decorations ARE
   * the truth: they ride the text as it is edited, so the held copy is only what was last
   * saved off. A reporter that read the map would describe where the marks were put, not where
   * they are - which is the whole behaviour worth checking.
   */
  marksOn(model: monaco.editor.ITextModel): number[] {
    return this.lines(model);
  }

  /** Adopts a model: restores held marks if its module was closed before, watches disposal. */
  adopt(model: monaco.editor.ITextModel): void {
    if (model.uri.scheme !== LIVE_SCHEME || this.watched.has(model)) {
      return;
    }

    this.watched.add(model);
    const key = model.uri.toString();

    const restored = this.held.get(key);
    if (restored && restored.length > 0) {
      this.held.delete(key);
      this.decorate(
        model,
        restored.map((mark) => mark.line),
      );
    }

    // An edit moves marks with their lines and changes what they say; the pane reads both.
    model.onDidChangeContent(() => {
      if ((this.ids.get(key)?.length ?? 0) > 0) {
        this.changed();
      }
    });

    model.onWillDispose(() => {
      const marks = this.lines(model);
      if (marks.length > 0) {
        this.held.set(
          key,
          marks.map((line) => ({ line, text: model.getLineContent(line) })),
        );
      }
      this.ids.delete(key);
    });
  }

  /** Wires the bookmark actions into one editor. Called once per editor group. */
  attach(editor: monaco.editor.IStandaloneCodeEditor): void {
    const model = editor.getModel();
    if (model) {
      this.adopt(model);
    }
    const disposables: monaco.IDisposable[] = [
      editor.onDidChangeModel(() => {
        const next = editor.getModel();
        if (next) {
          this.adopt(next);
        }
      }),
    ];

    const jump = (line: number): void => {
      editor.setPosition({ lineNumber: line, column: 1 });
      editor.revealLineInCenterIfOutsideViewport(line);
      editor.focus();
    };

    const actionDisposables: monaco.IDisposable[] = [];
    const registerActions = (): void => {
      for (const one of actionDisposables.splice(0)) {
        one.dispose();
      }
      actionDisposables.push(
        editor.addAction({
          id: "xlide.bookmark.toggle",
          label: uiT("ui.vbide.margin.toggleBookmark"),
          keybindings: [monaco.KeyMod.CtrlCmd | monaco.KeyMod.Alt | monaco.KeyCode.KeyK],
          contextMenuGroupId: Bookmarks.menuGroup,
          contextMenuOrder: 1,
          precondition: "editorLangId == vba",
          run: () => {
            const target = editor.getModel();
            const at = editor.getPosition()?.lineNumber;
            if (
              !target ||
              at === undefined ||
              target.uri.scheme !== LIVE_SCHEME ||
              target.getLanguageId() === "powerquery"
            ) {
              return;
            }

            const marks = this.lines(target);
            this.decorate(
              target,
              marks.includes(at) ? marks.filter((line) => line !== at) : [...marks, at],
            );
          },
        }),
        editor.addAction({
          id: "xlide.bookmark.next",
          label: uiT("ui.vbide.hotkeys.cmd.nextBookmark"),
          keybindings: [monaco.KeyMod.CtrlCmd | monaco.KeyMod.Alt | monaco.KeyCode.KeyN],
          contextMenuGroupId: Bookmarks.menuGroup,
          contextMenuOrder: 2,
          precondition: "editorLangId == vba",
          run: () => {
            const target = editor.getModel();
            if (
              !target ||
              target.uri.scheme !== LIVE_SCHEME ||
              target.getLanguageId() === "powerquery"
            ) {
              return;
            }

            const marks = this.lines(target);
            const at = editor.getPosition()?.lineNumber ?? 0;
            const next = marks.find((line) => line > at) ?? marks[0];
            if (next !== undefined) {
              jump(next);
            }
          },
        }),
        editor.addAction({
          id: "xlide.bookmark.previous",
          label: uiT("ui.vbide.hotkeys.cmd.prevBookmark"),
          keybindings: [monaco.KeyMod.CtrlCmd | monaco.KeyMod.Alt | monaco.KeyCode.KeyP],
          contextMenuGroupId: Bookmarks.menuGroup,
          contextMenuOrder: 3,
          precondition: "editorLangId == vba",
          run: () => {
            const target = editor.getModel();
            if (
              !target ||
              target.uri.scheme !== LIVE_SCHEME ||
              target.getLanguageId() === "powerquery"
            ) {
              return;
            }

            const marks = this.lines(target);
            const at = editor.getPosition()?.lineNumber ?? 0;
            const previous =
              [...marks].reverse().find((line) => line < at) ?? marks[marks.length - 1];
            if (previous !== undefined) {
              jump(previous);
            }
          },
        }),
        editor.addAction({
          id: "xlide.bookmark.clearAll",
          label: uiT("ui.vbide.bookmarks.clearAll"),
          keybindings: [
            monaco.KeyMod.CtrlCmd | monaco.KeyMod.Alt | monaco.KeyMod.Shift | monaco.KeyCode.KeyK,
          ],
          contextMenuGroupId: Bookmarks.menuGroup,
          contextMenuOrder: 4,
          precondition: "editorLangId == vba",
          run: () => this.clearAll(),
        }),
      );
    };

    registerActions();
    const stopLang = onDidChangeUiLanguage(registerActions);

    editor.onDidDispose(() => {
      stopLang();
      for (const one of actionDisposables.splice(0)) {
        one.dispose();
      }
      for (const one of disposables) {
        one.dispose();
      }
    });
  }
}
