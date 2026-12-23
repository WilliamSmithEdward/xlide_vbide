/*
 * The agent card: the api's switch, and the address it hands out.
 *
 * WHAT THIS IS FOR. A developer wants an agent - Claude, Codex, whatever they have - to work on
 * the VBA in front of them. The agent needs to know that this api exists, where it is, and how to
 * behave once it is in. All of that is one paste, and this is where the paste comes from.
 *
 * THE TEXT IS TAILORED, WHICH IS THE WHOLE POINT (the owner, 2026-08-22: "the instructions should
 * be tailored to that specific instance, including port etc."). Generic instructions would send
 * the agent hunting for a discovery file and guessing which of several running Excels it found.
 * These carry this session's port, this session's token, this host application and this process,
 * so the first request the agent makes is the right one against the right instance.
 *
 * AND THE SWITCH IS HERE BECAUSE THE CONSEQUENCE IS HERE. Turning the api on opens a door into
 * the open projects; the sentence explaining that belongs beside the control that does it, not in
 * a settings list three screens away.
 */

import { openModal } from "./modal.js";

/** How the card reaches the host. One function, because there is only one kind of request. */
export type ApiRequest = (args: Record<string, string>) => Promise<Record<string, unknown>>;

/** The door as the host reports it. */
export interface ApiState {
  on: boolean;
  leansOpen: boolean;
  remembered: boolean;
  host: string;
  pid: number;
  port: number;
  token: string;
  baseUrl: string;
  agentUrl: string;
  progId: string;
  discovery: string;
  project: string;
  error?: string;
}

/** What the card can be driven and read through, for the dev surface. */
export interface AgentDialogProbe {
  state(): {
    open: boolean;
    api: boolean;
    busy: boolean;
    /** The instruction text as it stands, so a check can read what a developer would paste. */
    text: string;
    copied: boolean;
  };
  /** Presses a named control: toggle, copy, close. False when unknown. */
  press(control: string): boolean;
}

let liveDialog: AgentDialogProbe | null = null;

/** The agent card's probe, or null when it is not up. */
export const agentDialogProbe = (): AgentDialogProbe | null => liveDialog;

const BLANK: ApiState = {
  on: false,
  leansOpen: false,
  remembered: false,
  host: "",
  pid: 0,
  port: 0,
  token: "",
  baseUrl: "",
  agentUrl: "",
  progId: "",
  discovery: "",
  project: "",
};

/**
 * The paste itself.
 *
 * Written to be READ BY A MODEL, so it leads with the address and the first call rather than with
 * prose about what xlide is: an agent that has the URL can ask the api to describe itself, and
 * `agent` answers better than any summary kept in step by hand here. What cannot be discovered by
 * asking - which instance this is, and how to behave while writing someone's code - is what the
 * rest of it spends its words on.
 */
export function instructionsFor(state: ApiState): string {
  if (!state.on) {
    return "";
  }

  const where = state.project ? state.project : "no project open yet";
  const isExcel = !state.host || state.host.toLowerCase() === "excel";
  const pqJobLines = isExcel
    ? [
        "  Power Query        powerquery: list, get, preview (loaded sheet/model or live Mashup with",
        "                     step= / drillPath= / draft body), create, update (rename +",
        "                     rewriteReferences=1), delete, open/close (code tab or modal=1), load",
        "                     (worksheet, dataModel, worksheetAndModel, connectionOnly), refresh,",
        "                     refreshAll, fastCombine, analyze, outline, lineage, references, format,",
        "                     catalog (Excel M standard library)",
      ]
    : [];
  const pqBehaviorLines = isExcel
    ? [
        "- Power Query M is case-sensitive. Inspect queries and load targets with `GET powerquery`",
        "  or `GET powerquery?action=get&name=<query>` before editing, and look up Excel M library",
        "  signatures and enum constants with `GET powerquery?action=catalog&name=Table.Join` (or",
        "  `namespace=Table`, `search=join`) instead of guessing.",
        "- Preview real query output with `GET powerquery?action=preview&name=<query>&maxRows=50`",
        "  (instant read for worksheet/Data Model queries, or live Mashup evaluation with `mode=live`,",
        "  `step=<letStep>` for intermediate steps, `drillPath=` for nested tables/records/lists, or",
        "  a POST raw M draft body without modifying the saved query).",
        "- Validate M before or after writing with `POST powerquery?action=analyze` (raw M body) or",
        "  `GET powerquery?action=analyze&name=<query>`, and format with",
        "  `POST powerquery?action=format&name=<query>&apply=1`. Both `create` and `update` accept",
        "  either a raw M formula body (with `name=` in the query string) or JSON.",
        "- Rename queries safely with `POST powerquery?action=update&name=<old>&newName=<new>` plus",
        "  `&rewriteReferences=1` so downstream queries are updated automatically; inspect dependencies",
        "  with `GET powerquery?action=lineage` or `GET powerquery?action=references&name=<query>`.",
        "- Load a query to a sheet table (`POST powerquery?action=load&name=<q>&target=worksheet`",
        "  `&sheet=Out&cell=A1`), the Data Model (`target=dataModel`), both (`worksheetAndModel`), or",
        "  back to connection-only (`target=connectionOnly`). `refresh` and `refreshAll` run live",
        "  queries and may wait on external sources or credential dialogs; `command?name=save` saves",
        "  the workbook.",
      ]
    : [];
  return [
    `xlide is running inside ${state.host || "Office"} and has opened a local api for you.`,
    "",
    `  Base URL    ${state.baseUrl}`,
    `  Start here  GET ${state.agentUrl}`,
    "",
    "That first GET describes itself: what this api is, which application it is running in, and",
    "where to go next. Follow it rather than guessing - `agent/routes` lists every route with its",
    "arguments and an example, `agent/route?name=<route>` explains one, and `agent/examples` gives",
    "runnable recipes. Every reply carries `next` links, so there is no step where you have to",
    "already know the answer.",
    "",
    `This session: ${state.host || "Office"}, process ${state.pid}, showing ${where}.`,
    `Several editors can be open at once - this address is THIS one, and the \`agent\` reply's`,
    "`pid` is how you confirm you are talking to it.",
    "",
    "What is here, by job (`agent/routes` has every argument):",
    "",
    "  Read the project   projects, project, documents, module, outline, problems, attributes,",
    "                     tests, changes, breakpoints, locals, watches, state",
    "  Change code        module (POST, body = the module's whole text), component (add, remove,",
    "                     rename), attributes?action=apply, sync (import or export a folder),",
    "                     settings",
    ...pqJobLines,
    "  Run and debug      compile, command (run, save, stepInto and the rest), caret, breakpoint,",
    "                     immediate, tests?action=run",
    "  Undo and review    changes: text, diff, snapshot, accept, restore, reject",
    "  Look and drive     ui, act, capture (a PNG), dialogs, dismiss, assert, layout, windows",
    "  Health             doctor, log, journal, stats, analyzer, analysis, model, sessions",
    "",
    "How to behave in here:",
    "",
    `- Put \`by=<your name>\` on every write. It is what the developer sees in the Changes pane,`,
    "  and a write without it is recorded as `unattributed`.",
    "- Read a module before you write it. A write replaces the module's whole text.",
    "- Undo is the change log. `changes?action=restore&round=N` puts the project back to the",
    "  state after round N, or one module with `module=`; `action=reject` returns to the accept",
    "  mark. A restore is itself a round under your name, so it can be restored away too.",
    "- Give the analyzer its moment. A write is analysed asynchronously and `problems` answers",
    "  the last COMPLETED pass, so read it straight after a write and you may read the pass",
    "  before yours. Wait instead: `GET assert?that=problemFree&timeoutMs=8000` answers the",
    "  moment the project is clean or when the wait runs out, and `POST mark?text=<label>` then",
    "  `GET log?match=analysis:&waitMs=10000` answers when the next pass has reported.",
    "  `tests?action=run` and `compile` answer only when they have finished.",
    ...pqBehaviorLines,
    "- The project itself is a line away. `POST immediate?text=?ActiveSheet.Name` evaluates a",
    "  line in the Immediate window against the live project; a statement there, such as",
    '  `Range("A1").Value = 1`, takes effect at once and Excel\'s own undo does not cover it.',
    "  For more than a line, write a Sub, aim `caret` at it and `command?name=run`.",
    "  `model?type=Worksheet` says what the host's object model has. Nothing here saves the",
    "  project; `command?name=save` does.",
    "- Prefer the named routes to `eval`. `eval` runs script in the editor's own page; it exists",
    "  for diagnosis, not for getting work done.",
    "",
    "Write for the second time it runs:",
    "",
    "- Ask what it is for before you build it. Handed a data set, find out whether this is a",
    "  one-off or something that runs again next month against more rows and fewer columns.",
    "  Then say which of the two you built.",
    "- Read the shape you find rather than the shape you were shown. Size ranges from the sheet",
    "  itself - the last used row, a ListObject, CurrentRegion - so that adding a row does not",
    "  quietly leave it out. A total that names row 47 is wrong the first time someone inserts",
    "  one.",
    "- Write formulas into the cells, not the answers, wherever the developer will want the",
    "  number to follow the data. A `=SUMIFS(...)` left in the sheet keeps being right; a pasted",
    "  value stops being right the moment anything changes.",
    "- Leave it readable. Fit the columns so numbers do not land as ###, give a table its header",
    "  row and a blank row or column against whatever it sits next to, and set number formats",
    "  for money, dates and percentages rather than leaving raw doubles on the sheet.",
    "",
    "Keep this address to yourself. It is loopback-only, but it carries a token that is the whole",
    "of its security: anything holding it can read, write and run code in the open projects. Do",
    "not paste it into code, commits, issues, or anywhere it outlives this conversation.",
    "",
    `From VBA or another local process on this machine: GetObject(, "${state.progId}").`,
  ].join("\n");
}

/**
 * Opens the card. One at a time; a second call while one stands does nothing.
 */
export function openAgentDialog(ask: ApiRequest, closed?: () => void): void {
  if (liveDialog) {
    return;
  }

  let state: ApiState = BLANK;
  let busy = false;
  let copied = false;
  let copiedTimer = 0;

  const { card, dismiss } = openModal({
    backdropId: "agent-backdrop",
    cardId: "agent-card",
    label: "Work with an agent",
    closed: () => {
      window.clearTimeout(copiedTimer);
      copiedTimer = 0;
      liveDialog = null;
      closed?.();
    },
  });

  const head = document.createElement("div");
  head.id = "agent-head";
  head.className = "modal-head";

  const title = document.createElement("h2");
  title.id = "agent-title";
  title.textContent = "Work with an agent";

  const close = document.createElement("button");
  close.type = "button";
  close.id = "agent-close";
  close.title = "Close (Esc)";
  close.setAttribute("aria-label", "Close");
  close.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';
  close.addEventListener("click", () => dismiss());

  head.append(title, close);

  // ---- the switch ------------------------------------------------------------------------

  const gate = document.createElement("div");
  gate.id = "agent-gate";

  const toggle = document.createElement("input");
  toggle.type = "checkbox";
  toggle.id = "agent-toggle";
  toggle.setAttribute("aria-describedby", "agent-consequence");

  const toggleLabel = document.createElement("label");
  toggleLabel.htmlFor = "agent-toggle";
  toggleLabel.id = "agent-toggle-label";
  toggleLabel.textContent = "Let agents reach this editor";

  const lit = document.createElement("span");
  lit.id = "agent-lit";

  const consequence = document.createElement("p");
  consequence.id = "agent-consequence";

  gate.append(toggle, toggleLabel, lit);

  // ---- the paste -------------------------------------------------------------------------

  const paste = document.createElement("div");
  paste.id = "agent-paste";

  const pasteLabel = document.createElement("label");
  pasteLabel.htmlFor = "agent-text";
  pasteLabel.id = "agent-paste-label";
  pasteLabel.textContent = "Paste this to your agent";

  const copy = document.createElement("button");
  copy.type = "button";
  copy.id = "agent-copy";
  copy.className = "agent-action";
  const copyIcon = document.createElement("span");
  copyIcon.className = "codicon codicon-copy";
  copyIcon.setAttribute("aria-hidden", "true");
  const copyWord = document.createElement("span");
  copyWord.id = "agent-copy-word";
  copyWord.textContent = "Copy";
  copy.append(copyIcon, copyWord);

  const pasteHead = document.createElement("div");
  pasteHead.id = "agent-paste-head";
  pasteHead.append(pasteLabel, copy);

  const text = document.createElement("textarea");
  text.id = "agent-text";
  text.rows = 16;
  text.spellcheck = false;
  text.readOnly = true;

  // Said out loud when it changes, because the button's own label going back to "Copy" after two
  // seconds is a change nobody watching the text area would see.
  const said = document.createElement("p");
  said.id = "agent-said";
  said.setAttribute("role", "status");

  paste.append(pasteHead, text, said);

  card.append(head, gate, consequence, paste);

  // ---- drawing ---------------------------------------------------------------------------

  const draw = (): void => {
    toggle.checked = state.on;
    toggle.disabled = busy;
    lit.textContent = state.on ? "on" : "off";
    lit.className = state.on ? "agent-lit-on" : "agent-lit-off";

    consequence.textContent = state.on
      ? "A program on this machine that has your token can read, write and run code in the open" +
        " projects, exactly as this editor can. It stays on until you turn it off, including" +
        " after a restart."
      : "Off, nothing outside this editor can reach your projects. Turning it on opens a door on" +
        " this machine only - no network - and writes a token to a file under your profile." +
        " Anything running as you can read that file.";

    const script = instructionsFor(state);
    text.value =
      script ||
      (state.error
        ? `The agent settings could not be read: ${state.error}`
        : "Turn the switch on to get the text to give your agent.");
    text.disabled = !state.on;
    copy.disabled = !state.on || busy;
    paste.classList.toggle("agent-paste-shut", !state.on);
    if (state.error) {
      said.textContent = state.error;
    } else if (!copied && said.textContent) {
      said.textContent = "";
    }
  };

  const refresh = async (action: "state" | "on" | "off"): Promise<void> => {
    window.clearTimeout(copiedTimer);
    copiedTimer = 0;
    copied = false;
    copyWord.textContent = "Copy";
    busy = true;
    draw();
    try {
      const answer = await ask({ action });
      state = { ...BLANK, ...(answer as unknown as ApiState) };
    } catch {
      state = { ...state, error: "No response." };
    } finally {
      busy = false;
      if (card.isConnected) {
        draw();
        if (!card.contains(document.activeElement)) {
          toggle.focus();
        }
      }
    }
  };

  toggle.addEventListener("change", () => {
    void refresh(toggle.checked ? "on" : "off");
  });

  const copyOut = async (): Promise<void> => {
    const script = instructionsFor(state);
    if (!script) {
      return;
    }

    let done: boolean;
    try {
      await navigator.clipboard.writeText(script);
      done = true;
    } catch {
      // The page is served over loopback, which IS a secure context, so the clipboard api is
      // normally there - but a host that has withheld the permission would otherwise leave the
      // button doing nothing at all, and a button that silently fails is worse than no button.
      text.disabled = false;
      text.select();
      done = document.execCommand("copy");
      text.disabled = !state.on;
    }

    if (!card.isConnected) {
      return;
    }

    copied = done;
    said.textContent = done
      ? "Copied. Paste it into your agent's chat."
      : "Could not reach the clipboard - select the text and copy it yourself.";
    copyWord.textContent = done ? "Copied" : "Copy";

    window.clearTimeout(copiedTimer);
    copiedTimer = window.setTimeout(() => {
      copiedTimer = 0;
      if (!card.isConnected) {
        return;
      }
      copied = false;
      if (!state.error) {
        said.textContent = "";
      }
      copyWord.textContent = "Copy";
    }, 4000);
  };

  copy.addEventListener("click", () => void copyOut());

  liveDialog = {
    state: () => ({ open: true, api: state.on, busy, text: text.value, copied }),
    press: (control) => {
      if (control === "toggle") {
        if (toggle.disabled) {
          return false;
        }
        toggle.checked = !toggle.checked;
        toggle.dispatchEvent(new Event("change"));
        return true;
      }

      if (control === "copy") {
        copy.click();
        return true;
      }

      if (control === "close") {
        dismiss();
        return true;
      }

      return false;
    },
  };

  draw();
  toggle.focus();
  void refresh("state");
}
