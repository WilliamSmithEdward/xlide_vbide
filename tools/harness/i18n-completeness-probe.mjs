// Pseudolocale DOM crawler & runtime miss audit across every visible UI surface (#438).
//
// Boots the BUILT editor bundle (ui/editor/dist) in headless Edge, enables pseudolocale mode
// (`⟪...⟫` wrapping on every `uiT(...)` and `monacoNls` return) plus runtime miss tracking,
// systematically opens every pane, toolbar dropdown, context menu, Monaco context menu,
// Monaco Command Palette, and modal dialog, and fails if any visible UI text, tooltip,
// placeholder, or aria-label escapes localization.

import { runPageProbe } from "./page-probe.mjs";

const DRIVE = String.raw`(async () => {
  try {
    const sleep = (ms) => new Promise((settle) => setTimeout(settle, ms));
    const act = (name, args) => window.xlideUi.act(name, args ?? {});
    const waitFor = async (until, limitMs = 6000) => {
      for (let waited = 0; waited < limitMs; waited += 50) {
        if (until()) return true;
        await sleep(50);
      }
      return !!until();
    };

    const checks = [];
    const check = (name, ok, detail) => checks.push({ name, ok: !!ok, detail: detail ?? null });

    await waitFor(() => !!window.xlideUi && !!window.xlideBridge && !!window.xlideI18nDebug, 10000);
    // Dismiss startup welcome modal if shown.
    act("closeDialogs");
    await sleep(80);

    // Enable pseudolocale wrapping (⟪...⟫) and runtime miss tracking.
    window.xlideI18nDebug.enableMissTracking(true);
    window.xlideI18nDebug.clearMisses();
    window.xlideI18nDebug.setPseudolocale(true);
    await sleep(120);

    // Non-translatable proper nouns, demo workspace names, code identifiers, shortcuts,
    // theme/font names, and language autonyms allowed outside ⟪...⟫.
    const SKIP_SUBTREE_SELECTOR = [
      ".view-lines",
      ".monaco-editor textarea",
      ".monaco-list-row .monaco-icon-name-container .label-description",
      "#immediate-buffer",
      "#immediate-log .immediate-line.echo",
      "#immediate-log .immediate-line.result",
      "#template-preview",
      ".theme-preview",
      "#codestyle-preview-output .cs-code-line",
      ".cs-rule-code",
      ".cs-focus-chip",
      ".cs-opt-chips .cs-chip-check",
      ".replace-diff",
      ".pq-m-editor",
      "kbd",
      ".monaco-keybinding",
      ".monaco-keybinding-key",
      "code",
      "pre",
      "style",
      "script",
      "svg",
    ].join(", ");

    const ALLOW_EXACT = new Set([
      "XLIDE",
      "VBA",
      "VBE",
      "Git",
      "git fetch",
      "git push",
      "GitHub",
      "PayPal",
      "Cash App",
      "Power Query",
      "Monaco",
      "Option Explicit",
      "UserForm",
      "ActiveX",
      "DLL",
      "COM",
      "RPC",
      "HRESULT",
      "ASCII",
      "UTF-8",
      "ANSI",
      "CRLF",
      "LF",
      "Excel",
      "Word",
      "PowerPoint",
      "Access",
      "JSON",
      "CSV",
      "Markdown",
      "Mermaid",
      "Vim",
      "Blame",
      "OK",
      "TODO",
      "FIXME",
      "HACK",
      "BUG",
      "NOTE",
      "REVIEW",
      "OPTIMIZE",
      "PERF",
      "WARN",
      "WARNING",
      "INFO",
      "XXX",
      "XFail",
      "XPass",
      "M",
      // Demo workbook / module / procedure / control / property names
      "Book1.xlsm",
      "Book2.xlsm",
      "Module1",
      "Module2",
      "SalesRow",
      "Sheet1",
      "ThisWorkbook",
      "Form1",
      "VBAProject",
      "(Declarations)",
      "(General)",
      "Double",
      "Long",
      "String",
      "Variant",
      "Boolean",
      "Integer",
      "Object",
      "Range",
      "Worksheet",
      "Workbook",
      "Collection",
      "Dictionary",
      "Debug",
      "Err",
      "Helper",
      "Runner",
      "Main",
      "Greeting",
      "Total",
      "Name",
      "Value",
      "Caption",
      "Enabled",
      "Visible",
      "Font",
      "Left",
      "Top",
      "Width",
      "Height",
      "BackColor",
      "ForeColor",
      "Text",
      "Tag",
      "TabIndex",
      "TabStop",
      "ControlTipText",
      "CommandButton1",
      "Label1",
      "TextBox1",
      "DemoQuery",
      "SalesQuery",
      "RawSales",
      "CleanSales",
      "SummaryReport",
      "Source",
      "Filtered",
      "Grouped",
      "Changed Type",
      "Dim",
      "Sub",
      "Function",
      "Property",
      "Private",
      "Public",
      "End",
      "True",
      "False",
      "Empty",
      "Null",
      "Nothing",
      // Language names / autonyms in dropdowns
      "English",
      "Deutsch",
      "Français",
      "Español",
      "Italiano",
      "Português",
      "Hausa",
      "Kiswahili",
      "Bahasa Indonesia",
      "Tiếng Việt",
      "Naijá",
      "Bengali",
      "Egyptian Arabic",
      "French",
      "German",
      "Hebrew",
      "Hindi",
      "Indonesian",
      "Italian",
      "Japanese",
      "Korean",
      "Mandarin Chinese",
      "Simplified",
      "Traditional",
      "Marathi",
      "Nigerian Pidgin",
      "Portuguese",
      "Brasil",
      "Russian",
      "Spanish",
      "Standard Arabic",
      "Swahili",
      "Telugu",
      "Urdu",
      "Vietnamese",
      // Font names & palette names (proper names)
      "Consolas",
      "Cascadia Code",
      "Cascadia Mono",
      "JetBrains Mono",
      "Fira Code",
      "Segoe UI",
      "Courier New",
      "Roboto Mono",
      "Source Code Pro",
      "IBM Plex Mono",
      "Menlo",
      "Monaco",
      "monospace",
      "sans-serif",
      "Dark+",
      "Light+",
      "Modern Dark",
      "Modern Light",
      "Classic Dark",
      "Classic Light",
      "Visual Studio Dark",
      "Visual Studio Light",
      "High Contrast Dark",
      "High Contrast Light",
      "Monokai",
      "Dracula",
      "Nord",
      "Solarized Dark",
      "Solarized Light",
      "One Dark Pro",
      "GitHub Dark",
      "GitHub Light",
      "Tokyo Night",
      "Catppuccin Mocha",
      "Catppuccin Latte",
      "Gruvbox Dark",
      "Gruvbox Light",
      "Ayu Dark",
      "Ayu Mirage",
      "Ayu Light",
      "Rosé Pine",
      "Rose Pine",
      "Everforest Dark",
      "Everforest Light",
      "Kanagawa",
      "Material Dark",
      "Material Light",
      "Night Owl",
      "Palenight",
      "SynthWave '84",
      "Tomorrow Night",
      "Cobalt2",
      "Quiet Light",
      "Red",
      "Abyss",
      "Kimbie Dark",
      "Dimmed",
      "VBE Classic",
      "Excel Green",
    ]);

    const SHORTCUT_RE =
      /^(?:(?:Ctrl|Control|Shift|Alt|Cmd|Meta|Win)\+)*(?:F\d{1,2}|[A-Z0-9]|Esc|Escape|Enter|Return|Tab|Space|Backspace|Delete|Del|Insert|Ins|Home|End|PageUp|PageDown|PgUp|PgDn|Up|Down|Left|Right|UpArrow|DownArrow|LeftArrow|RightArrow|Plus|Minus|Click|Drag|[\[\]\\;',.\/-])(?:\s*(?:,|\/|·|\bor\b|\s)\s*(?:(?:Ctrl|Control|Shift|Alt|Cmd|Meta|Win)\+)*(?:F\d{1,2}|[A-Z0-9]|Esc|Escape|Enter|Return|Tab|Space|Backspace|Delete|Del|Insert|Ins|Home|End|PageUp|PageDown|PgUp|PgDn|Up|Down|Left|Right|UpArrow|DownArrow|LeftArrow|RightArrow|Click|Drag|[\[\]\\;',.\/-]))*$/i;

    const CODE_OR_DATA_RE =
      /^(?:\?\s*\S+|[A-Za-z_][A-Za-z0-9_]*(?:\.[A-Za-z_][A-Za-z0-9_]*)+(?:\([^)]*\))?|[A-Za-z_][A-Za-z0-9_]*\([^)]*\)|[A-Z]{2,4}\d{3,4}|v?\d+(?:\.\d+)+|0x[0-9a-f]+|#[0-9a-f]{3,8}|[0-9.,:%+\-\/\s·xmsKBMBpx]+|https?:\/\/\S+|file:\/\/\S+|[\w.-]+\.(?:xlsm|xlsx|xlsb|xlam|docm|dotm|pptm|accdb|bas|cls|frm|frx|md|json|csv|txt|pq|m)|(?=[a-f0-9]*\d)[a-f0-9]{7,40}|main|master|origin\/\S+|CC \d+|LOC|\d+ LOC|\d+x)$/i;

    function isAllowedResidue(residue) {
      const trimmed = residue.trim();
      if (!trimmed) return true;
      const s = trimmed.replace(/[\s·•:()[\]{},.;!?\/|\\'"“”‘’–—\-+*=&<>@#$%^~0-9]+/g, " ").trim();
      if (!s) return true;
      if (!/[A-Za-z]{2,}/.test(s)) return true;
      if (ALLOW_EXACT.has(trimmed) || ALLOW_EXACT.has(s)) return true;
      if (SHORTCUT_RE.test(trimmed)) return true;
      if (CODE_OR_DATA_RE.test(trimmed)) return true;
      // Check if every remaining whitespace-separated token is explicitly allowlisted, a shortcut,
      // or a non-word code/data token (never bare English words!).
      const rawTokens = trimmed.split(/\s+/).filter(Boolean);
      if (
        rawTokens.every((rawTok) => {
          const clean = rawTok.replace(/^[·•:()[\]{},.;!?\/|\\'"“”‘’–—\-+*=&<>@#$%^~]+|[·•:()[\]{},.;!?\/|\\'"“”‘’–—\-+*=&<>@#$%^~]+$/g, "");
          if (!clean || !/[A-Za-z]{2,}/.test(clean)) return true;
          return (
            ALLOW_EXACT.has(rawTok) ||
            ALLOW_EXACT.has(clean) ||
            SHORTCUT_RE.test(rawTok) ||
            SHORTCUT_RE.test(clean) ||
            CODE_OR_DATA_RE.test(rawTok) ||
            CODE_OR_DATA_RE.test(clean)
          );
        })
      ) {
        return true;
      }
      return false;
    }

    function describeEl(el) {
      if (!el) return "?";
      const tag = el.tagName ? el.tagName.toLowerCase() : "?";
      const id = el.id ? "#" + el.id : "";
      const cls =
        typeof el.className === "string" && el.className.trim()
          ? "." + el.className.trim().split(/\s+/).slice(0, 2).join(".")
          : "";
      return tag + id + cls;
    }

    function isVisible(el) {
      if (!el || el.nodeType !== 1) return false;
      if (el.hidden) return false;
      const style = getComputedStyle(el);
      if (style.display === "none" || style.visibility === "hidden" || style.opacity === "0") {
        return false;
      }
      const rect = el.getBoundingClientRect();
      return rect.width > 0.5 && rect.height > 0.5;
    }

    function scanRoot(root, surfaceName, findings, seen) {
      const walker = document.createTreeWalker(root, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT);
      let node;
      while ((node = walker.nextNode())) {
        if (node.nodeType === 1) {
          const el = node;
          if (el.matches?.(SKIP_SUBTREE_SELECTOR)) continue;
          if (el.closest?.(SKIP_SUBTREE_SELECTOR)) continue;
          if (!isVisible(el)) continue;
          // Skip option lists for language/font/theme pickers (they list autonyms/proper names).
          const isProperNamePicker =
            el.closest?.("#settings-language, #settings-font, #theme-select, [data-sf~='xl-theme-picker'] [data-sf='@option']");

          for (const attr of ["title", "placeholder", "aria-label"]) {
            if (
              (attr === "title" &&
                el.matches?.(
                  ".prop-name, .prop-value.readonly, button.tree-item.tree-proc, .tree-project",
                )) ||
              (attr === "aria-label" && el.matches?.(".monaco-progress-container.quick-input-progress"))
            ) {
              continue;
            }
            const raw = el.getAttribute(attr);
            if (!raw || !raw.trim()) continue;
            // Skip Monaco internal keybinding-only labels or demo module tabs
            const residue = raw.replace(/⟪[^⟫]*⟫/g, "").trim();
            if (!isAllowedResidue(residue)) {
              const sig = surfaceName + "|" + describeEl(el) + "|@" + attr + "|" + raw;
              if (!seen.has(sig)) {
                seen.add(sig);
                findings.push({ surface: surfaceName, el: describeEl(el), kind: "@" + attr, raw, residue });
              }
            }
          }
          if (el.shadowRoot) {
            scanRoot(el.shadowRoot, surfaceName + " (shadow)", findings, seen);
          }
          if (isProperNamePicker) continue;
        } else if (node.nodeType === 3) {
          const raw = (node.textContent || "").replace(/\s+/g, " ").trim();
          if (!raw) continue;
          const parent = node.parentElement;
          if (!parent) continue;
          if (parent.closest?.(SKIP_SUBTREE_SELECTOR)) continue;
          if (parent.closest?.(".codicon")) continue;
          if (
            parent.closest?.(
              "#settings-language, #settings-font, #theme-select, [data-sf~='xl-theme-picker'] [data-sf='@option'], #menubar .menu-top, #sidebar-tree .tree-name, #sidebar-tree .tree-item-label, #sidebar-tree .tree-proc-name, #sidebar-tree .tree-folder:not([data-kind-folder='true']) .tree-folder-name, .tab-label, .prop-name, .prop-val, .prop-value.readonly, .outline-name, .scm-name, .changes-name, .refmap-node, .depgraph-node, .depgraph-search-name, #depgraph-proc-module option:not([value='']), .health-hotspot-name, .tag-text, .tag-location, .bookmark-loc, .region-row .message:not(.region-unnamed), .bp-loc, .cs-loc, .ch-loc, .prof-name, #panel-list .message, .search-toggle, .template-item-ext, .sponsor-label, .sponsor-detail",
            )
          ) {
            continue;
          }
          if (!isVisible(parent)) continue;
          // If an inline translated sentence wraps code/strong children (e.g. div.snippets-about
          // splitting ⟪...$1...$2...$0...⟫ around <code> spans), evaluate the parent's full text
          // so the balanced outer ⟪...⟫ wrapper matches cleanly.
          const parentRaw = (parent.textContent || "").replace(/\s+/g, " ").trim();
          const hasSplitSpan =
            (raw.includes("⟪") && !raw.includes("⟫")) ||
            (!raw.includes("⟪") && raw.includes("⟫")) ||
            (parentRaw.startsWith("⟪") && parentRaw.endsWith("⟫"));
          const textToCheck = hasSplitSpan && parentRaw.includes("⟪") && parentRaw.includes("⟫") ? parentRaw : raw;
          const residue = textToCheck.replace(/⟪[^⟫]*⟫/g, "").trim();
          if (!isAllowedResidue(residue)) {
            const sig = surfaceName + "|" + describeEl(parent) + "|text|" + raw;
            if (!seen.has(sig)) {
              seen.add(sig);
              findings.push({ surface: surfaceName, el: describeEl(parent), kind: "text", raw, residue });
            }
          }
        }
      }
    }

    const findings = [];
    const seen = new Set();
    const visited = {};
    const auditSurface = (name, probe) => {
      visited[name] = probe ?? true;
      scanRoot(document.body, name, findings, seen);
    };

    // 1. Main shell
    auditSurface("main-shell", { toolbarBtns: document.querySelectorAll("#toolbar button").length });

    // 2. Every dock pane
    const paneIds = [
      "explorer",
      "outline",
      "properties",
      "problems",
      "immediate",
      "locals",
      "watch",
      "tests",
      "changes",
      "scm",
      "tags",
      "bookmarks",
      "regions",
      "breakpoints",
      "callstack",
      "callhierarchy",
      "profiler",
    ];
    for (const pane of paneIds) {
      act("openPane", { name: pane });
      await sleep(70);
      const activeTab = document.querySelector('.panel-tab.active, [data-pane="' + pane + '"]');
      auditSurface("pane:" + pane, Boolean(activeTab));
    }

    // Explorer Folders view (exposes default kind folders like Documents, Forms, Modules, Class Modules)
    act("openPane", { name: "explorer" });
    await sleep(60);
    const foldersTabBtn = document.querySelector('#explorer-views button[data-view="folders"]');
    if (foldersTabBtn) {
      foldersTabBtn.click();
      await sleep(90);
      // Expand every project (including Book2.xlsm which has no '@Folder annotations -> kind fallback folders!)
      for (const proj of [...document.querySelectorAll('#sidebar-tree .tree-project[aria-expanded="false"]')]) {
        proj.click();
        await sleep(30);
      }
      for (const f of [...document.querySelectorAll('#sidebar-tree .tree-folder[aria-expanded="false"]')]) {
        f.click();
      }
      await sleep(70);
      auditSurface(
        "pane:explorer-folders",
        document.querySelectorAll('#sidebar-tree .tree-folder[data-kind-folder="true"]').length,
      );
      const typeTabBtn = document.querySelector('#explorer-views button[data-view="type"]');
      if (typeTabBtn) {
        typeTabBtn.click();
        await sleep(90);
        for (const proj of [...document.querySelectorAll('#sidebar-tree .tree-project[aria-expanded="false"]')]) {
          proj.click();
          await sleep(30);
        }
        auditSurface(
          "pane:explorer-type",
          document.querySelectorAll('#sidebar-tree [data-type-group]').length,
        );
      } else {
        visited["pane:explorer-type"] = 0;
      }
      document.querySelector('#explorer-views button[data-view="tree"]')?.click();
      await sleep(60);
    } else {
      visited["pane:explorer-folders"] = 0;
    }

    // Immediate free-edit mode + native-open banner
    act("openPane", { name: "immediate" });
    await sleep(50);
    window.xlideBridge?.shell?.setNativeImmediateOpen?.(true);
    await sleep(50);
    auditSurface("pane:immediate-native-banner", !document.getElementById("immediate-native-banner")?.hidden);
    window.xlideBridge?.shell?.setNativeImmediateOpen?.(false);
    document.getElementById("immediate-mode-toggle")?.click();
    await sleep(50);
    auditSurface("pane:immediate-free-edit", !document.getElementById("immediate-buffer")?.hidden);
    document.getElementById("immediate-mode-toggle")?.click();
    await sleep(40);

    // 3. Toolbar dropdowns + search widget + toolbar tray
    for (const group of ["find", "lines", "bookmarks", "folding", "more"]) {
      const btn = document.querySelector('#toolbar button[data-group="' + group + '"]');
      if (btn) {
        btn.click();
        await sleep(70);
        const rows = document.querySelectorAll(".menu-dropdown .menu-item").length;
        auditSurface("toolbar-group:" + group, rows);
        document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
        await sleep(50);
      } else {
        visited["toolbar-group:" + group] = 0;
      }
    }

    // Search widget
    act("toolbar", { command: "xlide.search.open" });
    await sleep(90);
    auditSurface("search-widget", Boolean(document.querySelector("#search-widget:not([hidden]), .search-widget:not([hidden])")));
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    await sleep(50);

    // Toolbar customization tray
    const trayBtn = document.getElementById("toolbar-tray-add");
    if (trayBtn) {
      trayBtn.click();
      await sleep(90);
      auditSurface("toolbar-tray", Boolean(document.getElementById("toolbar-tray-picker")));
      document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
      await sleep(50);
    } else {
      visited["toolbar-tray"] = false;
    }

    // Panes visibility menu
    document.querySelector('#toolbar button[data-command="openPanes"]')?.click();
    await sleep(80);
    auditSurface("toolbar-panes-menu", document.querySelectorAll(".menu-dropdown .menu-item").length);
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    await sleep(50);

    // 4. Context menus: Monaco editor + Command Palette + Explorer
    const activeEd = window.xlideBridge?.workspace?.activeEditor?.();
    if (activeEd) {
      activeEd.focus();
      activeEd.trigger("probe", "editor.action.showContextMenu", null);
      await sleep(180);
      let monacoMenuCount = 0;
      for (const h of document.querySelectorAll(".shadow-root-host")) {
        monacoMenuCount += h.shadowRoot?.querySelectorAll(".monaco-menu .action-label").length ?? 0;
      }
      auditSurface("monaco-context-menu", monacoMenuCount);
      document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
      await sleep(60);

      activeEd.focus();
      activeEd.trigger("probe", "editor.action.quickCommand", null);
      await sleep(180);
      const qRows = document.querySelectorAll(".quick-input-widget .monaco-list-row").length;
      auditSurface("monaco-command-palette", qRows);
      document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
      await sleep(60);
    }

    // Explorer project & module context menus
    act("openPane", { name: "explorer" });
    await sleep(60);
    const treeItems = [...document.querySelectorAll('#sidebar-tree [role="treeitem"]')];
    const projRow = treeItems[0];
    const modRow = treeItems.find((el, idx) => idx > 0 && isVisible(el));
    if (projRow) {
      const r = projRow.getBoundingClientRect();
      projRow.dispatchEvent(
        new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: r.left + 20, clientY: r.top + 8, button: 2 }),
      );
      await sleep(80);
      auditSurface("explorer-project-menu", document.querySelectorAll(".menu-dropdown .menu-item").length);
      document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
      await sleep(40);
    }
    if (modRow) {
      const r = modRow.getBoundingClientRect();
      modRow.dispatchEvent(
        new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: r.left + 20, clientY: r.top + 8, button: 2 }),
      );
      await sleep(80);
      auditSurface("explorer-module-menu", document.querySelectorAll(".menu-dropdown .menu-item").length);
      document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
      await sleep(40);
    }

    // 5. All Modal Dialogs
    const modalActions = [
      ["modal:settings", () => act("settings")],
      ["modal:codestyle", () => act("codeStyle")],
      ["modal:analysis-rules", () => act("toolbar", { command: "openAnalysisRules" })],
      ["modal:snippets", () => act("toolbar", { command: "openSnippets" })],
      ["modal:hotkeys", () => act("toolbar", { command: "openHotkeys" })],
      ["modal:themes", () => act("toolbar", { command: "openThemes" })],
      ["modal:reference-map", () => act("toolbar", { command: "openReferenceMap" })],
      ["modal:workbook-health", () => act("toolbar", { command: "openWorkbookHealth" })],
      ["modal:dep-graph", () => act("toolbar", { command: "openDepGraph" })],
      ["modal:module-templates", () => window.xlideBridge?.productivity?.openModuleTemplates?.()],
      ["modal:project-replace", () => act("toolbar", { command: "xlide.projectReplace" })],
      ["modal:power-query", () => window.xlidePowerQuery?.openModal?.()],
      ["modal:sync", () => act("toolbar", { command: "openSync" })],
      ["modal:agent-help", () => act("toolbar", { command: "openAgent" })],
      ["modal:help-about", () => act("toolbar", { command: "openHelp" })],
      ["modal:sponsor", () => act("toolbar", { command: "openSponsor" })],
      ["modal:updates", () => act("toolbar", { command: "checkUpdates" })],
    ];

    for (const [label, openFn] of modalActions) {
      try {
        openFn();
        await sleep(220);
        const openModals = [...document.querySelectorAll('[role="dialog"], [role="alertdialog"], .modal-card, [data-sf~="xl-modal-card"], #pq-modal')]
          .filter((el) => isVisible(el))
          .map((el) => el.id || el.className);
        auditSurface(label, openModals);
        // Also walk inner sub-tabs, detail disclosures, dropdowns, and nested sub-modals
        if (label === "modal:settings") {
          for (const tab of [...document.querySelectorAll("#settings-card .settings-tab")]) {
            tab.click();
            await sleep(40);
            for (const more of [
              ...document.querySelectorAll('#settings-card .settings-more[aria-expanded="false"]'),
            ]) {
              more.click();
            }
            await sleep(20);
            auditSurface("modal:settings:" + (tab.dataset.settingsCategory || "tab"), true);
          }
        } else if (label === "modal:themes") {
          const pickerBtn = document.getElementById("theme-select");
          if (pickerBtn) {
            pickerBtn.click();
            await sleep(60);
            auditSurface(
              "modal:themes:picker",
              Boolean(document.querySelector(".theme-picker-popup")),
            );
            pickerBtn.click();
            await sleep(30);
          }
          for (const tab of [...document.querySelectorAll("#theme-card [role='tab']")]) {
            tab.click();
            await sleep(40);
            auditSurface("modal:themes:" + (tab.dataset.tab || "tab"), true);
          }
        } else if (label === "modal:codestyle") {
          for (const tab of [...document.querySelectorAll("#codestyle-card [role='tab']")]) {
            tab.click();
            await sleep(50);
            auditSurface("modal:codestyle:" + (tab.id || "tab"), true);
          }
        } else if (label === "modal:hotkeys") {
          for (const tab of [...document.querySelectorAll("#hotkeys-card [role='tab']")]) {
            tab.click();
            await sleep(40);
            auditSurface("modal:hotkeys:" + (tab.dataset.category || "tab"), true);
          }
        } else if (label === "modal:power-query") {
          const dbBtn = document.querySelectorAll(".pq-modal-head-actions button")[1];
          if (dbBtn) {
            dbBtn.click();
            await sleep(90);
            auditSurface(
              "modal:power-query:db-wizard",
              Boolean(document.getElementById("pq-db-wizard-card")),
            );
            document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
            await sleep(50);
          }
        }
      } finally {
        act("closeDialogs");
        document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
        await sleep(60);
      }
    }

    // Also open Close-Confirm modal via shell confirmClose
    window.xlideBridge?.shell?.confirmClose?.("Module1", "Book1.xlsm");
    await sleep(100);
    const closeConfirmModals = [...document.querySelectorAll('[role="alertdialog"], #close-confirm-card')].filter(isVisible).map((e) => e.id || e.className);
    auditSurface("modal:close-confirm", closeConfirmModals);
    act("closeDialogs");
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    await sleep(50);

    // Collect runtime miss telemetry from monacoNls + hostmessagei18n.
    const misses = window.xlideI18nDebug.getMisses();

    const unopened = Object.entries(visited)
      .filter(([, val]) => val === false || val === 0 || (Array.isArray(val) && val.length === 0))
      .map(([k]) => k);
    check(
      "Crawler actually opened and inspected every target pane, toolbar menu, context menu, and modal",
      unopened.length === 0,
      JSON.stringify({ totalSurfaces: Object.keys(visited).length, unopened }),
    );

    check(
      "Pseudolocale DOM crawl across all panes, toolbar groups, context menus, and modals finds zero untranslated UI strings",
      findings.length === 0,
      JSON.stringify({ count: findings.length, sample: findings.slice(0, 60) }),
    );
    check(
      "Runtime hostmessagei18n miss telemetry records zero unmapped host messages during full UI crawl",
      misses.host.length === 0,
      JSON.stringify(misses.host),
    );
    check(
      "Runtime monacoNls miss telemetry records zero unmapped Monaco strings during full UI crawl",
      misses.monaco.length === 0,
      JSON.stringify({ monacoMissCount: misses.monaco.length, sample: misses.monaco.slice(0, 40) }),
    );

    window.xlideI18nDebug.setPseudolocale(false);
    return {
      pass: checks.every((c) => c.ok),
      origin: window.location.origin,
      checks,
      visited,
      findings,
      misses,
    };
  } catch (error) {
    return {
      pass: false,
      checks: [{ name: "i18n completeness crawler error", ok: false, detail: String(error?.stack || error) }],
    };
  }
})()`;

await runPageProbe({
  label: "xlide-i18n-completeness",
  path: "/index.html?pq=1",
  drive: DRIVE,
  timeoutMs: 45000,
  after: async ({ verdict, inPage, send, once, sessionId }) => {
    const origin = verdict.origin;
    if (!origin) return;
    const loaded = once("Page.loadEventFired", sessionId);
    await send("Page.navigate", { url: `${origin}/index.html?view=objbrowser` }, sessionId);
    await loaded;
    const ob = await inPage(String.raw`(async () => {
      const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
      for (let i = 0; i < 100; i++) {
        if (window.xlideI18nDebug && document.getElementById("objbrowser-library")) break;
        await sleep(50);
      }
      window.xlideI18nDebug.setPseudolocale(true);
      await sleep(120);
      const findings = [];
      const isVisible = (el) => {
        if (!el || el.nodeType !== 1 || el.hidden) return false;
        const st = getComputedStyle(el);
        if (st.display === "none" || st.visibility === "hidden") return false;
        const r = el.getBoundingClientRect();
        return r.width > 0.5 && r.height > 0.5;
      };
      const walker = document.createTreeWalker(document.body, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT);
      let node;
      while ((node = walker.nextNode())) {
        if (node.nodeType === 1) {
          const el = node;
          if (!isVisible(el)) continue;
          for (const attr of ["title", "placeholder", "aria-label"]) {
            const raw = el.getAttribute(attr);
            if (!raw || !raw.trim()) continue;
            const residue = raw.replace(/⟪[^⟫]*⟫/g, "").trim();
            if (/[A-Za-z]{2,}/.test(residue) && !/^(?:XLIDE|VBA|VBE|COM|OLE|Ctrl\+\S+|F\d+)$/i.test(residue)) {
              findings.push({ el: el.tagName.toLowerCase() + (el.id ? "#" + el.id : ""), kind: "@" + attr, raw, residue });
            }
          }
        } else if (node.nodeType === 3) {
          const raw = (node.textContent || "").replace(/\s+/g, " ").trim();
          if (!raw) continue;
          const p = node.parentElement;
          if (!p || !isVisible(p)) continue;
          // Skip library/class/member symbol names in Object Browser data panes and library dropdown options beyond All Libraries
          // (still audit .objbrowser-context kind badges, headers, placeholders, buttons, and empty states!)
          if (p.closest(".objbrowser-name, #objbrowser-members, #objbrowser-detail, .ob-detail")) continue;
          if (p.tagName === "OPTION" && p.value !== "") continue;
          const residue = raw.replace(/⟪[^⟫]*⟫/g, "").trim();
          if (/[A-Za-z]{2,}/.test(residue) && !/^(?:XLIDE|VBA|VBE|COM|OLE)$/i.test(residue)) {
            findings.push({ el: p.tagName.toLowerCase() + (p.id ? "#" + p.id : ""), kind: "text", raw, residue });
          }
        }
      }
      window.xlideI18nDebug.setPseudolocale(false);
      return { loaded: Boolean(document.getElementById("objbrowser-library")), findings };
    })()`);
    verdict.checks.push({
      name: "Standalone Object Browser (?view=objbrowser) pseudolocale crawl finds zero untranslated UI strings",
      ok: Boolean(ob && ob.loaded && ob.findings.length === 0),
      detail: JSON.stringify(ob),
    });
  },
});
