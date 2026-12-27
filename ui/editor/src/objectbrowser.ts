/*
 * The xlide Object Browser page: the whole document of the floating palette window the host
 * opens beside the editor (the developer's choice, 2026-08-05 - the native browser can
 * neither float nor be adopted, lesson 32, so it retired in favour of this).
 *
 * A library picker chooses the subject: each open project, or any type library
 * the projects reference - Excel, VBA, Office, stdole - served by the host's typelib reader.
 * Types on the left, members with VBA-spelled signatures on the right, the selected member's
 * full signature in the detail strip. Project members carry their line and jump to their
 * definition in the editor; Escape asks the host to hide the window, exactly like its
 * close box.
 *
 * The page speaks to its own host window directly - it is a second browser surface with its
 * own transport, not a view inside the editor page.
 */

import { webView2Transport } from "./bridge.js";
import type { HostTransport, ObLibrary, ObMember, ObType } from "./bridge.js";
import { showContextMenu } from "./contextmenu.js";
import {
  compareLocaleStrings,
  getActiveUiLanguage,
  isImeComposing,
  loadAndApplyUiLanguage,
  onDidChangeUiLanguage,
  uiT,
} from "./i18n.js";
import "./i18nCatalog.js";
import { installSplitterDrag } from "./livedrag.js";
import { effectiveTheme, isThemeSetting, showTheme, THEME_DARK, THEME_LIGHT } from "./theme.js";
import { sf, sfSlot } from "./sf.js";

const TYPE_KIND_KEYS: Readonly<Record<string, string>> = {
  module: "ui.vbide.objbrowser.kind.module",
  class: "ui.vbide.objbrowser.kind.class",
  document: "ui.vbide.objbrowser.kind.document",
  enum: "ui.vbide.objbrowser.kind.enum",
  type: "ui.vbide.objbrowser.kind.type",
  form: "ui.vbide.objbrowser.kind.form",
};

function localizeTypeKind(kind: string): string {
  const key = TYPE_KIND_KEYS[kind.toLowerCase()];
  return key ? uiT(key) : kind;
}

const TYPE_ICONS: Record<string, string> = {
  class: "symbol-class",
  enum: "symbol-enum",
  module: "symbol-namespace",
  type: "symbol-structure",
  form: "window",
  document: "file",
};

function memberIcon(kind: string): string {
  if (kind.startsWith("Property")) {
    return "symbol-property";
  }

  switch (kind) {
    case "Const":
      return "symbol-constant";
    case "Field":
      return "symbol-field";
    case "Event":
      return "symbol-event";
    case "Enum":
      return "symbol-enum";
    case "Type":
      return "symbol-structure";
    default:
      return "symbol-method";
  }
}

const byName = <T extends { name: string }>(a: T, b: T): number =>
  compareLocaleStrings(a.name, b.name);

/** The palette's questions to its host, id-matched with a timeout apiece. */
class PaletteHost {
  private nextId = 1;
  private readonly pending = new Map<number, { resolve(rows: unknown): void; timer: number }>();

  constructor(private readonly transport: HostTransport) {
    transport.subscribe((message) => {
      // The editor's theme, which the host passes on: this page never sees the settings (#114).
      if (message.type === "setTheme") {
        // The editor's theme by name, colour themes included (#265); a host that names
        // none, or one this page does not know, still says light or dark.
        showTheme(
          isThemeSetting(message.theme) && message.theme !== "system"
            ? effectiveTheme(message.theme)
            : message.light
              ? THEME_LIGHT
              : THEME_DARK,
        );
        if (typeof message.language === "string") {
          void loadAndApplyUiLanguage(message.language);
        }
        return;
      }
      if (
        message.type === "obLibrariesResult" ||
        message.type === "obTypesResult" ||
        message.type === "obMembersResult"
      ) {
        const waiter = this.pending.get(message.id);
        if (waiter) {
          this.pending.delete(message.id);
          clearTimeout(waiter.timer);
          waiter.resolve(
            message.type === "obLibrariesResult"
              ? (message.libraries ?? [])
              : message.type === "obTypesResult"
                ? (message.types ?? [])
                : (message.members ?? []),
          );
        }
      }
    });
  }

  libraries(): Promise<ObLibrary[] | null> {
    return this.ask((id) => ({ type: "obLibraries", id }));
  }

  types(library: string): Promise<ObType[] | null> {
    return this.ask((id) => ({ type: "obTypes", id, library }));
  }

  members(library: string, typeName: string): Promise<ObMember[] | null> {
    return this.ask((id) => ({ type: "obMembers", id, library, typeName }));
  }

  navigate(module: string, line: number, project?: string): void {
    this.transport.post({
      type: "navigate",
      module,
      line,
      column: 1,
      ...(project ? { project } : {}),
    });
  }

  close(): void {
    this.transport.post({ type: "close" });
  }

  setTitle(title: string): void {
    this.transport.post({ type: "setTitle", title });
  }

  private ask<T>(message: (id: number) => Parameters<HostTransport["post"]>[0]): Promise<T | null> {
    const id = this.nextId++;
    return new Promise((resolve) => {
      const timer = window.setTimeout(() => {
        this.pending.delete(id);
        resolve(null);
      }, 8000);
      this.pending.set(id, { resolve: resolve as (rows: unknown) => void, timer });
      this.transport.post(message(id));
    });
  }
}

/** Canned answers for opening the page in a plain browser, where there is no host. */
function demoPaletteTransport(): HostTransport {
  let deliver: ((message: never) => void) | null = null;
  const send = (message: unknown): void => {
    setTimeout(() => deliver?.(message as never), 30);
  };

  return {
    post(message) {
      if (message.type === "obLibraries") {
        send({
          type: "obLibrariesResult",
          id: message.id,
          libraries: [
            { name: "scratch.xlsm", description: "VBAProject", kind: "project" },
            { name: "Excel", description: "Microsoft Excel Object Library", kind: "library" },
            { name: "VBA", description: "Visual Basic For Applications", kind: "library" },
          ],
        });
      }
      if (message.type === "obTypes") {
        send({
          type: "obTypesResult",
          id: message.id,
          types:
            message.library === "scratch.xlsm"
              ? [
                  { name: "Module1", kind: "module" },
                  { name: "ThisWorkbook", kind: "document" },
                ]
              : [
                  { name: "Range", kind: "class" },
                  { name: "Worksheet", kind: "class" },
                  { name: "XlDirection", kind: "enum" },
                ],
        });
      }
      if (message.type === "obMembers") {
        send({
          type: "obMembersResult",
          id: message.id,
          members:
            message.library === "scratch.xlsm"
              ? [
                  {
                    name: "Greet",
                    kind: "Sub",
                    signature: "Public Sub Greet(name As String)",
                    description: "",
                    line: 3,
                  },
                  {
                    name: "Total",
                    kind: "Function",
                    signature: "Public Function Total() As Double",
                    description: "",
                    line: 9,
                  },
                ]
              : [
                  {
                    name: "Address",
                    kind: "Property",
                    signature: "Property Get Address([RowAbsolute As Variant]) As String",
                    description: "Returns the address.",
                    line: 0,
                  },
                  {
                    name: "Select",
                    kind: "Function",
                    signature: "Function Select() As Variant",
                    description: "",
                    line: 0,
                  },
                ],
        });
      }
    },
    subscribe(handler) {
      deliver = handler as (message: never) => void;
    },
  };
}

/** Boots the palette page: builds the whole document and starts asking. */
export function bootObjectBrowserPage(): void {
  const initialLang = new URLSearchParams(window.location.search).get("uiLang");
  const initialLangPromise = initialLang ? loadAndApplyUiLanguage(initialLang) : null;
  document.title = uiT("ui.vbide.objbrowser.title");
  document.body.classList.add("objbrowser-page");

  // The document is the editor's index.html; its shell skeleton belongs to the other view.
  document.getElementById("shell")?.remove();

  const host = new PaletteHost(webView2Transport() ?? demoPaletteTransport());
  host.setTitle(document.title);

  const root = document.createElement("div");
  root.id = "objbrowser-card";
  root.dataset.sf = sf("xl-objbrowser");

  const head = document.createElement("div");
  head.id = "objbrowser-head";
  head.dataset.sf = sfSlot("xl-objbrowser", "@head");

  const picker = document.createElement("select");
  picker.id = "objbrowser-library";
  picker.dataset.sf = sfSlot("xl-objbrowser", "@picker");
  picker.setAttribute("aria-label", uiT("ui.vbide.objbrowser.libraryAria"));

  const search = document.createElement("input");
  search.id = "objbrowser-search";
  search.dataset.sf = sfSlot("xl-objbrowser", "@search");
  search.type = "text";
  search.placeholder = uiT("ui.vbide.objbrowser.searchPlaceholder");
  search.setAttribute("aria-label", uiT("ui.vbide.objbrowser.searchAria"));

  // What the search reads: the left pane's groups, the selected type's members, or both.
  const scopePick = document.createElement("select");
  scopePick.id = "objbrowser-scope";
  scopePick.dataset.sf = sfSlot("xl-objbrowser", "@picker");
  scopePick.setAttribute("aria-label", uiT("ui.vbide.objbrowser.scopeAria"));
  for (const [value, key] of [
    ["group", "ui.vbide.objbrowser.scopeGroup"],
    ["object", "ui.vbide.objbrowser.scopeObject"],
    ["all", "ui.vbide.objbrowser.scopeAll"],
  ] as const) {
    const option = document.createElement("option");
    option.value = value;
    option.textContent = uiT(key);
    scopePick.appendChild(option);
  }

  head.append(picker, search, scopePick);

  const body = document.createElement("div");
  body.id = "objbrowser-body";
  body.dataset.sf = sfSlot("xl-objbrowser", "@body");

  const typesPane = document.createElement("div");
  typesPane.id = "objbrowser-modules";
  typesPane.dataset.sf = sfSlot("xl-objbrowser", "@modules");
  typesPane.setAttribute("role", "listbox");
  typesPane.setAttribute("aria-label", uiT("ui.vbide.objbrowser.typesAria"));

  const membersPane = document.createElement("div");
  membersPane.id = "objbrowser-members";
  membersPane.dataset.sf = sfSlot("xl-objbrowser", "@members");
  membersPane.setAttribute("role", "listbox");
  membersPane.setAttribute("aria-label", uiT("ui.vbide.objbrowser.membersAria"));

  body.append(typesPane, membersPane);

  // The details pane sits under both lists behind its own splitter, the way the native
  // browser stacked its member pane: signature in the code face, then where the member
  // lives, then whatever the library documents about it.
  const splitter = document.createElement("div");
  splitter.id = "objbrowser-splitter";
  splitter.dataset.sf = sf("xl-splitter", "horizontal");
  splitter.setAttribute("role", "separator");
  splitter.setAttribute("aria-orientation", "horizontal");
  splitter.setAttribute("aria-label", uiT("ui.vbide.objbrowser.resizeDetailAria"));
  splitter.tabIndex = 0;

  const detail = document.createElement("div");
  detail.id = "objbrowser-detail";
  detail.dataset.sf = sfSlot("xl-objbrowser", "@detail");
  detail.setAttribute("aria-live", "polite");

  const detailSignature = document.createElement("div");
  detailSignature.id = "objbrowser-detail-signature";
  detailSignature.dataset.sf = sfSlot("xl-objbrowser", "@signature");

  const detailContext = document.createElement("div");
  detailContext.id = "objbrowser-detail-context";
  detailContext.dataset.sf = sfSlot("xl-objbrowser", "@detail-context");

  const detailDescription = document.createElement("div");
  detailDescription.id = "objbrowser-detail-description";
  detailDescription.dataset.sf = sfSlot("xl-objbrowser", "@description");

  detail.append(detailSignature, detailContext, detailDescription);

  let activeDetailUpdater: (() => void) | null = null;
  let showingInitialLoading = true;

  const setDetail = (signature: string, context = "", description = "", prose = false): void => {
    detailSignature.textContent = signature;
    if (prose) {
      detailSignature.dataset.prose = "true";
    } else {
      delete detailSignature.dataset.prose;
    }
    detailContext.textContent = context;
    detailContext.hidden = context.length === 0;
    detailDescription.textContent = description;
    detailDescription.hidden = description.length === 0;
  };

  if (initialLangPromise && initialLang !== "en") {
    void initialLangPromise.then(() => {
      if (showingInitialLoading) {
        setDetail(uiT("ui.vbide.objbrowser.loading"), "", "", true);
      }
    });
  } else {
    setDetail(uiT("ui.vbide.objbrowser.loading"), "", "", true);
  }

  const sizeDetail = (height: number): void => {
    const clamped = Math.max(48, Math.min(Math.round(window.innerHeight * 0.6), height));
    detail.style.height = `${clamped}px`;
  };

  let dragHeight = 0;
  installSplitterDrag(splitter, {
    positionOf: (event) => event.clientY,
    onStart: () => {
      dragHeight = detail.getBoundingClientRect().height;
    },
    apply: (delta) => {
      dragHeight -= delta;
      sizeDetail(dragHeight);
    },
    settle: () => {},
  });

  splitter.addEventListener("keydown", (event) => {
    if (event.key === "ArrowUp" || event.key === "ArrowDown") {
      event.preventDefault();
      const held = detail.getBoundingClientRect().height;
      sizeDetail(held + (event.key === "ArrowUp" ? 16 : -16));
    }
  });

  root.append(head, body, splitter, detail);
  document.body.appendChild(root);
  search.focus();

  // --- state ---------------------------------------------------------------------------

  let libraries: ObLibrary[] = [];
  let scope: ObLibrary | null = null;
  let selectedType: string | null = null;
  let typesFailedFor: string | null = null;

  const typesOf = new Map<string, ObType[]>();
  const membersOf = new Map<string, ObMember[]>();
  const memberKey = (libraryName: string, typeName: string): string =>
    `${libraryName}\0${typeName}`;
  const MAX_ALL_MEMBERS = 500;
  const MAX_CONCURRENT_LOADS = 6;

  const query = (): string => search.value.trim().toLowerCase();

  document.addEventListener("keydown", (event) => {
    if (isImeComposing(event)) {
      return;
    }
    if (event.key === "Escape") {
      event.preventDefault();
      if (search.value.length > 0) {
        window.clearTimeout(searchSettled);
        cancelQueuedLoads();
        search.value = "";
        renderTypes();
        renderMembers();
        search.focus();
      } else {
        host.close();
      }
    }
  });

  // Keyboard navigation across the Types and Members lists: ArrowUp/Down/Home/End move selection,
  // ArrowRight jumps from Types to Members, ArrowLeft returns from Members to Types, Ctrl+C copies.
  const installListNav = (pane: HTMLElement, side: "types" | "members"): void => {
    pane.addEventListener("keydown", (event) => {
      const current = (event.target as HTMLElement).closest<HTMLElement>(".objbrowser-row");
      if (!current) {
        return;
      }
      if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "c") {
        const text = current.dataset.copySignature || current.dataset.copyName || "";
        if (text) {
          event.preventDefault();
          void navigator.clipboard?.writeText(text).catch(() => {});
        }
        return;
      }
      if (event.key === "ArrowRight" && side === "types") {
        const target =
          membersPane.querySelector<HTMLElement>(".objbrowser-row.selected") ??
          membersPane.querySelector<HTMLElement>(".objbrowser-row");
        if (target) {
          event.preventDefault();
          target.focus();
          target.click();
        }
        return;
      }
      if (event.key === "ArrowLeft" && side === "members") {
        const target =
          typesPane.querySelector<HTMLElement>(".objbrowser-row.selected") ??
          typesPane.querySelector<HTMLElement>(".objbrowser-row");
        if (target) {
          event.preventDefault();
          target.focus();
        }
        return;
      }
      if (
        event.key !== "ArrowDown" &&
        event.key !== "ArrowUp" &&
        event.key !== "Home" &&
        event.key !== "End"
      ) {
        return;
      }
      const rows = [...pane.querySelectorAll<HTMLElement>(".objbrowser-row")];
      const idx = rows.indexOf(current);
      if (idx < 0 || rows.length === 0) {
        return;
      }
      event.preventDefault();
      const nextIndex =
        event.key === "Home"
          ? 0
          : event.key === "End"
            ? rows.length - 1
            : Math.max(0, Math.min(rows.length - 1, idx + (event.key === "ArrowDown" ? 1 : -1)));
      const next = rows[nextIndex];
      if (next && next !== current) {
        next.focus();
        next.click();
        if (side === "types") {
          typesPane.querySelector<HTMLElement>(".objbrowser-row.selected")?.focus();
        }
      }
    });
  };
  installListNav(typesPane, "types");
  installListNav(membersPane, "members");

  const installCopyContextMenu = (pane: HTMLElement): void => {
    pane.addEventListener("contextmenu", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>(".objbrowser-row");
      if (!row) {
        return;
      }
      const copyName = row.dataset.copyName ?? "";
      const copySig = row.dataset.copySignature ?? "";
      if (!copyName && !copySig) {
        return;
      }
      event.preventDefault();
      showContextMenu(event.clientX, event.clientY, [
        {
          label: uiT("ui.vbide.objbrowser.copyName"),
          enabled: copyName.length > 0,
          run: () => {
            void navigator.clipboard?.writeText(copyName).catch(() => {});
          },
        },
        {
          label: uiT("ui.vbide.objbrowser.copySignature"),
          enabled: copySig.length > 0,
          run: () => {
            void navigator.clipboard?.writeText(copySig).catch(() => {});
          },
        },
      ]);
    });
  };
  installCopyContextMenu(typesPane);
  installCopyContextMenu(membersPane);

  search.addEventListener("keydown", (event) => {
    if (isImeComposing(event)) {
      return;
    }
    if (event.key === "ArrowDown") {
      const firstType = typesPane.querySelector<HTMLElement>(".objbrowser-row");
      const first = firstType ?? membersPane.querySelector<HTMLElement>(".objbrowser-row");
      if (first) {
        event.preventDefault();
        first.focus();
        first.click();
        if (firstType) {
          typesPane.querySelector<HTMLElement>(".objbrowser-row.selected")?.focus();
        }
      }
    }
  });

  // The window can be hidden and summoned again; coming back, put focus in the search box only
  // when the click/focus did not already target another interactive control inside the browser.
  window.addEventListener("focus", () => {
    requestAnimationFrame(() => {
      const active = document.activeElement;
      if (!active || active === document.body || !root.contains(active)) {
        search.focus();
      }
    });
  });

  // --- members pane --------------------------------------------------------------------

  const renderMembers = (): void => {
    const wanted = query();
    const mode = scopePick.value;

    // Group mode leaves this pane alone; Object mode filters the selected type's members;
    // All mode searches the members of every loaded type.
    const filterMembers = wanted.length > 0 && mode !== "group";
    const spanTypes = wanted.length > 0 && mode === "all";
    const fragment = document.createDocumentFragment();
    let shown = 0;
    let truncated = false;

    if (scope) {
      const library = scope;
      const types = typesOf.get(library.name) ?? [];
      for (const type of types) {
        if (spanTypes && shown >= MAX_ALL_MEMBERS) {
          truncated = true;
          break;
        }
        if (!spanTypes && type.name !== selectedType) {
          continue;
        }

        // In All mode a group whose own name matches brings its whole membership along,
        // loading it on first sight so the pull is not limited to types already visited.
        // Two characters before loading, or a lone letter fans out across the library.
        const pullWhole =
          spanTypes && wanted.length >= 2 && type.name.toLowerCase().includes(wanted);

        const held = membersOf.get(memberKey(library.name, type.name));
        if (!held) {
          if (pullWhole) {
            loadMembers(type.name);
          }

          continue;
        }

        // Already sorted once when cached in loadMembers so search keystrokes never re-sort.
        for (const member of held) {
          if (filterMembers && !pullWhole && !member.name.toLowerCase().includes(wanted)) {
            continue;
          }

          if (spanTypes && shown >= MAX_ALL_MEMBERS) {
            truncated = true;
            break;
          }

          shown++;
          const rowKey = `${library.name}\0${type.name}\0${member.kind}\0${member.name}`;
          const isSelected = selectedMemberKey === rowKey;
          const item = document.createElement("div");
          item.className = "objbrowser-row" + (isSelected ? " selected" : "");
          item.dataset.sf = sfSlot("xl-objbrowser", "@row");
          item.setAttribute("role", "option");
          item.setAttribute("aria-selected", String(isSelected));
          item.tabIndex = isSelected || (selectedMemberKey === null && shown === 1) ? 0 : -1;
          item.dataset.memberKey = rowKey;
          item.dataset.copyName = member.name;
          item.dataset.copySignature = member.signature || member.name;

          const glyph = document.createElement("span");
          glyph.className = `codicon codicon-${memberIcon(member.kind)}`;
          glyph.setAttribute("aria-hidden", "true");

          const label = document.createElement("span");
          label.className = "objbrowser-name";
          label.dataset.sf = sfSlot("xl-objbrowser", "@name");
          label.textContent = member.name;

          const trailing = document.createElement("span");
          trailing.className = "objbrowser-context";
          trailing.dataset.sf = sfSlot("xl-objbrowser", "@context");
          trailing.textContent = spanTypes ? type.name : member.kind;

          item.append(glyph, label, trailing);

          const describe = (): void => {
            const contextText =
              library.kind === "project" && member.line > 0
                ? uiT("ui.vbide.objbrowser.memberOfLine", {
                    library: library.name,
                    typeName: type.name,
                    line: member.line,
                  })
                : uiT("ui.vbide.objbrowser.memberOf", {
                    library: library.name,
                    typeName: type.name,
                  });
            setDetail(member.signature, contextText, member.description);
          };

          item.addEventListener("click", () => {
            selectedMemberKey = rowKey;
            showingInitialLoading = false;
            activeDetailUpdater = describe;
            describe();
            for (const other of membersPane.querySelectorAll<HTMLElement>(".objbrowser-row")) {
              const chosen = other === item;
              other.classList.toggle("selected", chosen);
              other.setAttribute("aria-selected", String(chosen));
              other.tabIndex = chosen ? 0 : -1;
            }
          });

          if (library.kind === "project" && member.line > 0) {
            const jump = (): void => host.navigate(type.name, member.line, library.name);
            item.addEventListener("dblclick", jump);
            item.addEventListener("keydown", (event) => {
              if (event.key === "Enter") {
                event.preventDefault();
                jump();
              }
            });
          }

          fragment.appendChild(item);
        }
      }
    }

    if (truncated) {
      const more = document.createElement("div");
      more.className = "objbrowser-empty";
      more.textContent = uiT("ui.vbide.objbrowser.showingFirstMembers", {
        count: MAX_ALL_MEMBERS,
      });
      fragment.appendChild(more);
    }

    if (shown === 0) {
      const empty = document.createElement("div");
      empty.className = "objbrowser-empty";
      const currentKey =
        !spanTypes && scope !== null && selectedType !== null
          ? memberKey(scope.name, selectedType)
          : null;
      const isLoading = currentKey !== null && loadingMembers.has(currentKey);
      const isFailed = currentKey !== null && failedMembers.has(currentKey);
      if (isFailed && selectedType) {
        const retryType = selectedType;
        empty.append(uiT("ui.vbide.objbrowser.failedMembers"));
        const retry = document.createElement("button");
        retry.type = "button";
        retry.className = "modal-button";
        retry.dataset.sf = sf("xl-btn");
        retry.textContent = uiT("ui.vbide.objbrowser.retry");
        retry.addEventListener("click", () => {
          failedMembers.delete(currentKey);
          loadMembers(retryType, true);
          renderMembers();
        });
        empty.appendChild(retry);
      } else {
        empty.textContent = isLoading
          ? uiT("ui.vbide.objbrowser.loading")
          : !selectedType && !spanTypes
            ? uiT("ui.vbide.objbrowser.pickType")
            : filterMembers
              ? uiT("ui.vbide.objbrowser.noMatchingMembers")
              : uiT("ui.vbide.objbrowser.noMembers");
      }
      fragment.appendChild(empty);
    }

    const hadFocus = membersPane.contains(document.activeElement);
    const focusedKey =
      hadFocus && document.activeElement instanceof HTMLElement
        ? (document.activeElement.dataset.memberKey ?? null)
        : null;
    membersPane.replaceChildren(fragment);
    if (!membersPane.querySelector('.objbrowser-row[tabindex="0"]')) {
      const first = membersPane.querySelector<HTMLElement>(".objbrowser-row");
      if (first) first.tabIndex = 0;
    }
    if (hadFocus) {
      const restore =
        (focusedKey
          ? membersPane.querySelector<HTMLElement>(
              `.objbrowser-row[data-member-key="${CSS.escape(focusedKey)}"]`,
            )
          : null) ??
        membersPane.querySelector<HTMLElement>(".objbrowser-row.selected") ??
        membersPane.querySelector<HTMLElement>(".objbrowser-row");
      restore?.focus({ preventScroll: true });
    }
  };

  // --- types pane ----------------------------------------------------------------------

  /** Requests in flight or queued, so a re-render mid-flight does not ask twice. */
  const loadingMembers = new Set<string>();
  const failedMembers = new Set<string>();
  let activeLoads = 0;
  let loadGeneration = 0;
  const pendingLoads: { library: ObLibrary; typeName: string; key: string; generation: number }[] =
    [];

  let repaintFrame = 0;
  const scheduleRepaint = (): void => {
    if (repaintFrame !== 0) {
      return;
    }
    repaintFrame = window.requestAnimationFrame(() => {
      repaintFrame = 0;
      renderTypes();
      renderMembers();
    });
  };

  const cancelQueuedLoads = (): void => {
    loadGeneration++;
    for (const queued of pendingLoads) {
      loadingMembers.delete(queued.key);
    }
    pendingLoads.length = 0;
  };

  const pumpMemberLoads = (): void => {
    while (activeLoads < MAX_CONCURRENT_LOADS && pendingLoads.length > 0) {
      const next = pendingLoads.shift()!;
      if (
        next.generation !== loadGeneration ||
        scope?.name !== next.library.name ||
        membersOf.has(next.key)
      ) {
        loadingMembers.delete(next.key);
        continue;
      }

      activeLoads++;
      void host
        .members(next.library.name, next.typeName)
        .then((rows) => {
          loadingMembers.delete(next.key);
          if (rows) {
            failedMembers.delete(next.key);
            membersOf.set(next.key, [...rows].sort(byName));
          } else {
            failedMembers.add(next.key);
          }
          if (scope?.name === next.library.name) {
            scheduleRepaint();
          }
        })
        .catch(() => {
          loadingMembers.delete(next.key);
          failedMembers.add(next.key);
          if (scope?.name === next.library.name) {
            scheduleRepaint();
          }
        })
        .finally(() => {
          activeLoads--;
          pumpMemberLoads();
        });
    }
  };

  const loadMembers = (typeName: string, priority = false): void => {
    if (!scope) {
      return;
    }

    const key = memberKey(scope.name, typeName);
    if (membersOf.has(key) || loadingMembers.has(key)) {
      return;
    }

    loadingMembers.add(key);
    const task = { library: scope, typeName, key, generation: loadGeneration };
    if (priority) {
      pendingLoads.unshift(task);
    } else {
      pendingLoads.push(task);
    }
    pumpMemberLoads();
  };

  let selectedMemberKey: string | null = null;

  const pickType = (name: string): void => {
    selectedType = name;
    selectedMemberKey = null;
    loadMembers(name, true);
    let matched = false;
    for (const row of typesPane.querySelectorAll<HTMLElement>(".objbrowser-row")) {
      const chosen = row.dataset.copyName === name;
      if (chosen) matched = true;
      row.classList.toggle("selected", chosen);
      row.setAttribute("aria-selected", String(chosen));
      row.tabIndex = chosen ? 0 : -1;
    }
    if (!matched) {
      renderTypes();
    }
    renderMembers();
  };

  let renderedTypesScopeName: string | null = null;

  const renderTypes = (): void => {
    const preserveScroll = scope !== null && scope.name === renderedTypesScopeName;
    const scrollTop = preserveScroll ? typesPane.scrollTop : 0;
    renderedTypesScopeName = scope?.name ?? null;

    const wanted = query();
    const mode = scopePick.value;

    if (!scope) {
      typesPane.replaceChildren();
      return;
    }

    const types = typesOf.get(scope.name);
    if (!types) {
      const placeholder = document.createElement("div");
      placeholder.className = "objbrowser-empty";
      if (typesFailedFor === scope.name) {
        const failedScope = scope;
        const message = document.createElement("div");
        message.textContent = uiT("ui.vbide.objbrowser.loadFailed", { name: failedScope.name });
        const retry = document.createElement("button");
        retry.type = "button";
        retry.dataset.sf = sf("xl-btn");
        retry.textContent = uiT("ui.vbide.objbrowser.retry");
        retry.addEventListener("click", () => adoptScope(failedScope));
        placeholder.append(message, retry);
      } else {
        placeholder.textContent = uiT("ui.vbide.objbrowser.loading");
      }
      typesPane.replaceChildren(placeholder);
      return;
    }

    const fragment = document.createDocumentFragment();

    // Object mode leaves this pane alone. Group mode filters it by name; All mode also
    // keeps a type whose loaded members match, so the other pane has something to show.
    // Already sorted: the list is sorted ONCE where it arrives (adoptScope), not per render -
    // per render meant per keystroke of the search box, a copy and sort of the whole library
    // for every character typed (the audit's C17, 2026-08-12).
    for (const type of types) {
      if (wanted.length > 0 && mode !== "object" && !type.name.toLowerCase().includes(wanted)) {
        if (mode === "group") {
          continue;
        }

        const held = membersOf.get(memberKey(scope.name, type.name));
        if (!held || !held.some((member) => member.name.toLowerCase().includes(wanted))) {
          continue;
        }
      }

      const isSelected = type.name === selectedType;
      const item = document.createElement("div");
      item.className = "objbrowser-row" + (isSelected ? " selected" : "");
      item.dataset.sf = sfSlot("xl-objbrowser", "@row");
      item.setAttribute("role", "option");
      item.setAttribute("aria-selected", String(isSelected));
      item.tabIndex =
        isSelected || (selectedType === null && fragment.childElementCount === 0) ? 0 : -1;
      item.dataset.copyName = type.name;
      item.dataset.copySignature = `${type.kind} ${type.name}`;

      const glyph = document.createElement("span");
      glyph.className = `codicon codicon-${TYPE_ICONS[type.kind] ?? "symbol-class"}`;
      glyph.setAttribute("aria-hidden", "true");

      const label = document.createElement("span");
      label.className = "objbrowser-name";
      label.dataset.sf = sfSlot("xl-objbrowser", "@name");
      label.textContent = type.name;

      const context = document.createElement("span");
      context.className = "objbrowser-context";
      context.dataset.sf = sfSlot("xl-objbrowser", "@context");
      context.textContent = localizeTypeKind(type.kind);

      item.append(glyph, label, context);
      item.addEventListener("click", () => pickType(type.name));
      item.addEventListener("keydown", (event) => {
        if (event.key === "Enter") {
          event.preventDefault();
          pickType(type.name);
        }
      });

      fragment.appendChild(item);
    }

    const hadFocus = typesPane.contains(document.activeElement);
    typesPane.replaceChildren(fragment);
    if (!typesPane.querySelector('.objbrowser-row[tabindex="0"]')) {
      const first = typesPane.querySelector<HTMLElement>(".objbrowser-row");
      if (first) first.tabIndex = 0;
    }
    if (scrollTop !== 0) {
      typesPane.scrollTop = scrollTop;
    }
    if (hadFocus) {
      (
        typesPane.querySelector<HTMLElement>(".objbrowser-row.selected") ??
        typesPane.querySelector<HTMLElement>(".objbrowser-row")
      )?.focus({ preventScroll: true });
    }
  };

  // --- scope switching -----------------------------------------------------------------

  const adoptScope = (next: ObLibrary): void => {
    cancelQueuedLoads();
    scope = next;
    selectedType = null;
    selectedMemberKey = null;
    typesFailedFor = null;
    setDetail(next.name, next.description);

    if (!typesOf.has(next.name)) {
      void host.types(next.name).then(
        (rows) => {
          if (scope?.name !== next.name) {
            return;
          }
          if (rows) {
            typesFailedFor = null;
            // Sorted here, once, so every render just walks it.
            typesOf.set(next.name, [...rows].sort(byName));
          } else {
            typesFailedFor = next.name;
            setDetail(
              uiT("ui.vbide.objbrowser.loadFailed", { name: next.name }),
              uiT("ui.vbide.objbrowser.clickRetry"),
            );
          }
          renderTypes();
          renderMembers();
        },
        () => {
          if (scope?.name !== next.name) {
            return;
          }
          typesFailedFor = next.name;
          setDetail(
            uiT("ui.vbide.objbrowser.loadFailed", { name: next.name }),
            uiT("ui.vbide.objbrowser.clickRetry"),
          );
          renderTypes();
          renderMembers();
        },
      );
    }

    renderTypes();
    renderMembers();
  };

  picker.addEventListener("change", () => {
    const picked = libraries[picker.selectedIndex];
    if (picked) {
      adoptScope(picked);
    }
  });

  // Settled, not per keystroke: both panes rebuild on the query, and rebuilding them for
  // every character of a word being typed is churn the reader never sees as rows - the same
  // 150ms the find widget already waits (searchwidget.ts, its refind timer).
  let searchSettled: number | undefined;
  search.addEventListener("input", () => {
    window.clearTimeout(searchSettled);
    searchSettled = window.setTimeout(() => {
      cancelQueuedLoads();
      renderTypes();
      renderMembers();
    }, 150);
  });

  scopePick.addEventListener("change", () => {
    cancelQueuedLoads();
    renderTypes();
    renderMembers();
  });

  // --- data ----------------------------------------------------------------------------

  let refreshing = true;
  void host
    .libraries()
    .then((rows) => {
      const first = rows?.[0];
      if (!rows || !first) {
        setDetail(uiT("ui.vbide.objbrowser.noLibrariesLoaded"));
        return;
      }

      listLibraries(rows);
      picker.selectedIndex = 0;
      adoptScope(first);
    })
    .finally(() => {
      refreshing = false;
    });

  function listLibraries(rows: ObLibrary[]): void {
    libraries = rows;
    const projectSuffix = uiT("ui.vbide.search.scopeProject").toLocaleLowerCase(
      getActiveUiLanguage(),
    );
    picker.replaceChildren(
      ...rows.map((library) => {
        const option = document.createElement("option");
        option.textContent =
          library.kind === "project" ? `${library.name} (${projectSuffix})` : library.name;
        option.title = library.description;
        return option;
      }),
    );
  }

  /*
   * WHAT A PROJECT HOLDS IS ASKED AGAIN ON EVERY SUMMONS.
   *
   * Closing this window hides it, and the next summons presents the same page (see
   * BrowserPalette), so everything fetched once was shown for the life of the session: a Sub
   * written since the first look was missing, an old member went to the line it used to be
   * on, and a workbook opened later was not in the picker. A referenced library does not
   * change under the developer; a project does, so only projects are asked again.
   *
   * What is on screen stays until its replacement lands, so a summons never blanks the panes.
   */
  let lastRefreshAt = 0;
  const refreshProjects = async (force = false): Promise<void> => {
    const now = Date.now();
    if (refreshing || (!force && now - lastRefreshAt < 1500)) {
      return;
    }

    refreshing = true;
    lastRefreshAt = now;
    try {
      const rows = await host.libraries();
      if (!rows || rows.length === 0) {
        return;
      }

      const kept = scope?.name ?? null;
      listLibraries(rows);

      // The projects not on screen and any closed libraries are forgotten and asked for when next chosen.
      const currentNames = new Set(rows.map((one) => one.name));
      const projects = new Set(rows.filter((one) => one.kind === "project").map((one) => one.name));
      for (const name of [...typesOf.keys()]) {
        if (name !== kept && (projects.has(name) || !currentNames.has(name))) {
          typesOf.delete(name);
        }
      }
      for (const key of [...membersOf.keys()]) {
        const sep = key.indexOf("\0");
        const owner = sep >= 0 ? key.slice(0, sep) : "";
        if (owner !== kept && (projects.has(owner) || !currentNames.has(owner))) {
          membersOf.delete(key);
        }
      }

      const again = rows.find((one) => one.name === kept);
      if (!again) {
        const first = rows[0];
        if (first) {
          picker.selectedIndex = 0;
          adoptScope(first);
        }
        return;
      }

      picker.selectedIndex = rows.indexOf(again);
      scope = again;
      if (again.kind !== "project") {
        return;
      }

      const types = await host.types(again.name);
      if (!types || scope?.name !== again.name) {
        return;
      }

      typesFailedFor = null;
      typesOf.set(again.name, [...types].sort(byName));
      if (selectedType !== null && !types.some((one) => one.name === selectedType)) {
        selectedType = null;
      }

      // Evict stale cached members for non-selected modules so they reload lazily on selection,
      // and eagerly refresh only the currently selected type.
      const prefix = `${again.name}\0`;
      const selectedKey = selectedType !== null ? memberKey(again.name, selectedType) : null;
      for (const key of [...membersOf.keys()]) {
        if (key.startsWith(prefix) && key !== selectedKey) {
          membersOf.delete(key);
        }
      }
      failedMembers.clear();

      if (selectedType !== null && selectedKey !== null) {
        const members = await host.members(again.name, selectedType);
        if (members && scope === again) {
          membersOf.set(selectedKey, [...members].sort(byName));
        }
      }

      if (scope === again) {
        renderTypes();
        renderMembers();
      }
    } finally {
      refreshing = false;
    }
  };

  window.addEventListener("focus", () => void refreshProjects(false));
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "visible") {
      void refreshProjects(true);
    }
  });

  onDidChangeUiLanguage(() => {
    document.title = uiT("ui.vbide.objbrowser.title");
    host.setTitle(document.title);
    picker.setAttribute("aria-label", uiT("ui.vbide.objbrowser.libraryAria"));
    search.placeholder = uiT("ui.vbide.objbrowser.searchPlaceholder");
    search.setAttribute("aria-label", uiT("ui.vbide.objbrowser.searchAria"));
    scopePick.setAttribute("aria-label", uiT("ui.vbide.objbrowser.scopeAria"));
    const scopeKeys: Record<string, string> = {
      group: "ui.vbide.objbrowser.scopeGroup",
      object: "ui.vbide.objbrowser.scopeObject",
      all: "ui.vbide.objbrowser.scopeAll",
    };
    for (const option of scopePick.options) {
      const key = scopeKeys[option.value];
      if (key) {
        option.textContent = uiT(key);
      }
    }
    typesPane.setAttribute("aria-label", uiT("ui.vbide.objbrowser.typesAria"));
    membersPane.setAttribute("aria-label", uiT("ui.vbide.objbrowser.membersAria"));
    splitter.setAttribute("aria-label", uiT("ui.vbide.objbrowser.resizeDetailAria"));
    if (libraries.length > 0) {
      const keptIndex = picker.selectedIndex;
      listLibraries(libraries);
      if (keptIndex >= 0 && keptIndex < picker.options.length) {
        picker.selectedIndex = keptIndex;
      }
    }
    renderTypes();
    renderMembers();
    if (activeDetailUpdater && selectedMemberKey !== null) {
      activeDetailUpdater();
    } else if (showingInitialLoading) {
      setDetail(uiT("ui.vbide.objbrowser.loading"), "", "", true);
    }
  });
}
