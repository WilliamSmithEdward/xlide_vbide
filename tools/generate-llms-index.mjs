#!/usr/bin/env node
/**
 * Generates (or verifies with --check) the repository-root `llms.txt` AI onboarding index
 * from the live sources of truth:
 *   - Directory.Build.props (version)
 *   - src/Xlide.Vbe.Core/Editor/ProductSettings.cs (all settings.json keys, defaults, summaries)
 *   - ui/editor/src/hotkeys.ts (all customizable commands, categories, defaults, locale keys)
 *   - ui/editor/src/i18nCatalog.ts (canonical English UI strings & settings locale keys)
 *
 * Usage:
 *   node tools/generate-llms-index.mjs          # writes llms.txt
 *   node tools/generate-llms-index.mjs --check  # exits non-zero if llms.txt is out of date
 */

import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "..");
const checkOnly = process.argv.includes("--check");
const ifChanged = process.argv.includes("--if-changed");

function readUtf8(relPath) {
  return fs.readFileSync(path.join(root, relPath), "utf8");
}

function extractVersion() {
  const props = readUtf8("Directory.Build.props");
  const match = /<Version>([^<]+)<\/Version>/.exec(props);
  return match ? match[1].trim() : "unknown";
}

function extractCanonicalMessages() {
  const src = readUtf8("ui/editor/src/i18nCatalog.ts");
  const map = new Map();
  const re = /"(ui\.vbide\.[^"]+)":\s*"((?:[^"\\]|\\.)*)"/g;
  let m;
  while ((m = re.exec(src)) !== null) {
    map.set(m[1], JSON.parse(`"${m[2]}"`));
  }
  return map;
}

function firstSentenceOf(text) {
  let inBacktick = false;
  let inDoubleQuote = false;
  let parenDepth = 0;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === "`") {
      inBacktick = !inBacktick;
    } else if (ch === '"' && !inBacktick) {
      inDoubleQuote = !inDoubleQuote;
    } else if (!inBacktick && !inDoubleQuote) {
      if (ch === "(") {
        parenDepth++;
      } else if (ch === ")" && parenDepth > 0) {
        parenDepth--;
      } else if ((ch === "." || ch === "!" || ch === "?") && parenDepth === 0) {
        const next = text[i + 1];
        if (next === undefined || /\s/.test(next)) {
          // Avoid splitting common abbreviations such as "e.g." or "i.e.".
          const tail = text.slice(Math.max(0, i - 3), i + 1).toLowerCase();
          if (tail === "e.g." || tail === "i.e.") {
            continue;
          }
          return text.slice(0, i + 1);
        }
      }
    }
  }
  return text;
}

function extractSettings() {
  const src = readUtf8("src/Xlide.Vbe.Core/Editor/ProductSettings.cs");
  const lines = src.split(/\r?\n/);

  // Only scan the top-level ProductSettings record so nested schema types (such as
  // CustomTokenStyle and CustomThemeDefinition) do not leak into the settings.json table.
  let settingsEnd = lines.length;
  let sawProductSettings = false;
  for (let i = 0; i < lines.length; i++) {
    if (/^\s*public\s+sealed\s+record\s+ProductSettings\b/.test(lines[i])) {
      sawProductSettings = true;
    } else if (sawProductSettings && /^\s*public\s+(?:sealed\s+)?(?:record|class|struct|enum)\s+/.test(lines[i])) {
      settingsEnd = i;
      break;
    }
  }

  // Collect const defaults and C# property -> JSON key mappings declared in ProductSettings
  // so `= DefaultEditorZoom` and `<see cref="UiFontSize"/>` resolve cleanly for settings.json readers.
  const consts = new Map();
  const propToKey = new Map();
  for (let i = 0; i < settingsEnd; i++) {
    const cm = /public\s+const\s+(?:int|string|bool|double)\s+(\w+)\s*=\s*([^;]+);/.exec(lines[i]);
    if (cm) {
      consts.set(cm[1], cm[2].trim());
    }
    const attr = /\[JsonPropertyName\("([^"]+)"\)\]/.exec(lines[i]);
    if (attr) {
      for (let k = i + 1; k < Math.min(i + 6, settingsEnd); k++) {
        const pm = /public\s+[\w<>?,\s]+?\s+(\w+)\s*\{\s*get;\s*set;\s*\}/.exec(lines[k]);
        if (pm) {
          propToKey.set(pm[1], attr[1]);
          break;
        }
      }
    }
  }

  const formatSeeCref = (symbol) => {
    if (propToKey.has(symbol)) return `\`${propToKey.get(symbol)}\``;
    if (consts.has(symbol)) return `\`${consts.get(symbol)}\``;
    if (symbol === "ColorThemes") return "the built-in `appearance.theme` palettes";
    if (symbol === "SupportedLanguages") return "the 24 supported language codes";
    return `\`${symbol}\``;
  };

  const conciseSummaryOf = (rawDoc) => {
    const first = firstSentenceOf(rawDoc);
    if (first.length >= rawDoc.length) return first;
    const rest = rawDoc.slice(first.length).trim();
    if (!rest) return first;
    const second = firstSentenceOf(rest);
    const combined = `${first} ${second}`;
    if (
      combined.length <= 320 &&
      /^(?:Superseded|Zero means|Empty |On by default|Off |Read only|Values are|Positive )/i.test(
        second,
      )
    ) {
      return combined;
    }
    return first;
  };

  const results = [];
  for (let i = 0; i < settingsEnd; i++) {
    const attr = /\[JsonPropertyName\("([^"]+)"\)\]/.exec(lines[i]);
    if (!attr) continue;
    const key = attr[1];

    // Walk backward for XML doc summary lines.
    const docLines = [];
    for (let j = i - 1; j >= 0; j--) {
      const trimmed = lines[j].trim();
      if (trimmed.startsWith("///")) {
        docLines.unshift(trimmed.replace(/^\/\/\/\s?/, ""));
      } else if (trimmed.startsWith("[")) {
        continue;
      } else {
        break;
      }
    }
    const rawDoc = docLines
      .join(" ")
      .replace(/<\/?summary>/g, "")
      .replace(/<see cref="([^"]+)"\s*\/>/g, (_, sym) => formatSeeCref(sym))
      .replace(/<c>([^<]+)<\/c>/g, "`$1`")
      .replace(/&lt;/g, "<")
      .replace(/&gt;/g, ">")
      .replace(/\s+/g, " ")
      .trim();
    const firstSentence = conciseSummaryOf(rawDoc);

    // Walk forward to find the property declaration.
    let type = "unknown";
    let defVal = "";
    for (let k = i + 1; k < Math.min(i + 6, settingsEnd); k++) {
      const pm =
        /public\s+([\w<>?,\s]+?)\s+(\w+)\s*\{\s*get;\s*set;\s*\}(?:\s*=\s*([^;]+);)?/.exec(
          lines[k],
        );
      if (pm) {
        type = pm[1].trim();
        let rawDef = pm[3]?.trim() ?? "";
        if (!rawDef) {
          if (type === "bool") rawDef = "false";
          else if (type === "int") rawDef = "0";
          else if (type.endsWith("?")) rawDef = "null";
          else rawDef = '""';
        } else if (rawDef === "string.Empty") {
          rawDef = '""';
        } else if (consts.has(rawDef)) {
          rawDef = consts.get(rawDef);
        }
        defVal = rawDef;
        break;
      }
    }

    results.push({ key, type, defVal, summary: firstSentence });
  }

  return results;
}

function extractHotkeys(canonical) {
  const src = readUtf8("ui/editor/src/hotkeys.ts");
  const start = src.indexOf("export const HOTKEY_CATALOG");
  const end = src.indexOf("];", start);
  const block = src.slice(start, end);
  const entries = [];
  const itemRe = /\{([^{}]+)\}/g;
  let m;
  while ((m = itemRe.exec(block)) !== null) {
    const body = m[1];
    const id = /id:\s*"([^"]+)"/.exec(body)?.[1];
    const labelKey = /labelKey:\s*"([^"]+)"/.exec(body)?.[1];
    const category = /category:\s*"([^"]+)"/.exec(body)?.[1];
    const defKey = /defaultKeys:\s*"([^"]*)"/.exec(body)?.[1] ?? "";
    if (id && labelKey && category) {
      entries.push({
        id,
        category,
        defaultKey: defKey || "(unbound)",
        labelKey,
        label: canonical.get(labelKey) ?? labelKey,
      });
    }
  }
  return entries;
}

function extractLocalePacks() {
  const localesDir = path.join(root, "locales");
  const files = fs
    .readdirSync(localesDir)
    .filter((f) => /^ui\.[a-z0-9-]+\.json$/i.test(f))
    .sort();
  return files.map((f) => f.replace(/^ui\./, "").replace(/\.json$/, ""));
}

function escapeMdCell(text) {
  return text.replace(/\\/g, "\\\\").replace(/\|/g, "\\|");
}

function generate() {
  const version = extractVersion();
  const canonical = extractCanonicalMessages();
  const settings = extractSettings();
  const hotkeys = extractHotkeys(canonical);
  const locales = extractLocalePacks();

  const lines = [
    `# XLIDE for VBIDE (xlide_vbide): AI Reference Index`,
    ``,
    `> Auto-generated from repository sources by \`tools/generate-llms-index.mjs\`.`,
    `> Current version: \`v${version}\` | Repository: https://github.com/WilliamSmithEdward/xlide_vbide`,
    ``,
    `## What XLIDE Is`,
    ``,
    `XLIDE is a native AOT Windows COM add-in that replaces the classic Office VBA Editor (VBE) document surface with Monaco (the editor behind VS Code) inside Excel, Word, PowerPoint, Access, Outlook, Visio, and Project on Microsoft 365 (64-bit Windows, 64-bit or 32-bit Office). The native VBE remains underneath as the text of record, compile target, and debugger (F5, F8, Break Mode, breakpoints).`,
    ``,
    `## Guidance for AI Assistants Helping Users`,
    ``,
    `- Answer in the user's language.`,
    `- When referring to menus, buttons, dialogs, or settings, look up the exact localized UI string in \`locales/ui.<lang>.json\` using the locale keys listed below (never guess translations). English is canonical in \`ui/editor/src/i18nCatalog.ts\`. Available translation packs (${locales.length} + \`en\`): ${locales.map((l) => `\`${l}\``).join(", ")}.`,
    `- User-facing guides to read first:`,
    `  - [README.md](README.md) ([日本語](README.ja.md)): Overview, installation, updating, and feature highlights.`,
    `  - [docs/vbe-to-xlide.md](docs/vbe-to-xlide.md): Classic VBE to XLIDE migration map and VS Code / Monaco feature catalog for VBA developers.`,
    `  - [docs/user-preferences.md](docs/user-preferences.md): Per-user settings and layout persistence (\`%LOCALAPPDATA%\\xlide_vbide\\settings.json\`).`,
    `  - [docs/vim-mode.md](docs/vim-mode.md): Vim mode keys and VBA-specific behavior.`,
    `  - [docs/attributes.md](docs/attributes.md): Rubberduck-compatible hidden attribute annotations (\`'@PredeclaredId\`, \`'@Description\`, \`'@Folder\`, etc.).`,
    `  - [docs/source-control.md](docs/source-control.md): Built-in Git Source Control pane and module sync.`,
    `- If a requested feature or behavior is not currently supported, help the user draft a concise **GitHub Issue in English** (with a reference translation in the user's own language) so they can review and file it at https://github.com/WilliamSmithEdward/xlide_vbide/issues.`,
    `- Do NOT tell users to enable \`api.enabled\` for general usage or configuration help; the local Agent API is only for external tools that inspect or edit live VBA projects.`,
    ``,
    `## Code Map (Feature to Implementing Files)`,
    ``,
    `| Surface / Feature | Key Files |`,
    `| --- | --- |`,
    `| Settings schema & defaults | \`src/Xlide.Vbe.Core/Editor/ProductSettings.cs\`, \`ui/editor/src/settings.ts\`, \`ui/editor/src/settingsdialog.ts\` |`,
    `| Keyboard shortcuts & Quick Reference (\`Alt+/\`) | \`ui/editor/src/hotkeys.ts\` |`,
    `| Themes, palettes & Custom Theme Editor | \`ui/editor/src/palettes.ts\`, \`ui/editor/src/customthemes.ts\`, \`ui/editor/src/themedialog.ts\` |`,
    `| Editor surface, Monaco providers, hover & Quick Fix | \`ui/editor/src/main.ts\`, \`ui/editor/src/bridge.ts\`, \`src/Xlide.Vbe.Shim/AddIn/AddInSession.LanguageFeatures.cs\` |`,
    `| Break-mode hover data tips, Locals/Watch, Breakpoints & Call Stack | \`src/Xlide.Vbe.Core/Editor/HoverExpression.cs\`, \`src/Xlide.Vbe.Shim/Editor/CallStackReader.cs\`, \`ui/editor/src/callstackpane.ts\`, \`ui/editor/src/breakpointspane.ts\`, \`src/Xlide.Vbe.Shim/AddIn/AddInSession.DebugPolling.cs\` |`,
    `| Immediate pane (classic & free-edit mode) | \`ui/editor/src/immediateentry.ts\`, \`src/Xlide.Vbe.Shim/AddIn/AddInSession.Immediate.cs\` |`,
    `| Project Explorer, folders, startup/personal projects & drag-drop | \`ui/editor/src/explorer.ts\`, \`src/Xlide.Vbe.Core/Editor/StartupProjectClassifier.cs\`, \`src/Xlide.Vbe.Shim/AddIn/AddInSession.Projects.cs\`, \`src/Xlide.Vbe.Shim/AddIn/AddInSession.ExternalDrag.cs\` |`,
    `| Properties, Outline, Problems & Analyzer Rules | \`ui/editor/src/shell/propertiesPanel.ts\`, \`ui/editor/src/outlinepane.ts\`, \`ui/editor/src/shell/problemsPanel.ts\`, \`ui/editor/src/analysisrulesdialog.ts\` |`,
    `| Tests, Bookmarks, Regions, Tags, Call Hierarchy & Profiler panes | \`ui/editor/src/testspane.ts\`, \`ui/editor/src/bookmarkspane.ts\`, \`ui/editor/src/regionspane.ts\`, \`ui/editor/src/tagspane.ts\`, \`ui/editor/src/callhierarchypane.ts\`, \`ui/editor/src/profilerpane.ts\` |`,
    `| Dockable panes & editor split groups | \`ui/editor/src/docktree.ts\`, \`ui/editor/src/workspace.ts\`, \`ui/editor/src/preferences.ts\` |`,
    `| Module Sync & UTF-8/ANSI encoding | \`src/Xlide.Vbe.Shim/Sync/ModuleSyncService.cs\`, \`src/Xlide.Vbe.Core/Vba/AnsiText.cs\` |`,
    `| Git Source Control & Changes pane | \`src/Xlide.Vbe.Shim/AddIn/AddInSession.Scm*.cs\`, \`ui/editor/src/scmpane.ts\`, \`ui/editor/src/changespane.ts\` |`,
    `| Project Health Audit, Dependency Graph, Reference Map, Project Replace & Snippets | \`ui/editor/src/workbookhealthdialog.ts\`, \`ui/editor/src/depgraphdialog.ts\`, \`ui/editor/src/referencemapdialog.ts\`, \`ui/editor/src/projectreplacedialog.ts\`, \`ui/editor/src/snippetsdialog.ts\` |`,
    `| Power Query M editor & lineage | \`ui/editor/src/powerquery/\`, \`src/Xlide.Vbe.Shim/AddIn/AddInSession.PowerQuery.cs\` |`,
    `| UserForm Designer (canvas + markup) | \`ui/editor/src/designer/\`, \`ui/editor/src/formmarkuplang.ts\` |`,
    `| Object Browser & References | \`ui/editor/src/objectbrowser.ts\`, \`ui/editor/src/referencesdialog.ts\` |`,
    `| About / Help dialog & AI help context copy | \`ui/editor/src/helpdialog.ts\`, \`ui/editor/src/aihelp.ts\` |`,
    `| UI localization catalog & ${locales.length} translation packs | \`ui/editor/src/i18nCatalog.ts\`, \`ui/editor/src/i18n.ts\`, \`locales/ui.<lang>.json\` |`,
    ``,
    `## Dockable Tool Panes (17)`,
    ``,
    `Explorer (\`explorer\`), Properties (\`properties\`), Outline (\`outline\`), Problems (\`problems\`), Immediate (\`immediate\`), Locals (\`locals\`), Watch (\`watch\`), Tests (\`tests\`), Changes (\`changes\`), Source Control (\`scm\`), Tags (\`tags\`), Bookmarks (\`bookmarks\`), Regions (\`regions\`), Breakpoints (\`breakpoints\`), Call Stack (\`callstack\`), Call Hierarchy (\`callhierarchy\`), and Profiler (\`profiler\`).`,
    ``,
    `## Settings Reference (\`%LOCALAPPDATA%\\xlide_vbide\\settings.json\`)`,
    ``,
    `Additional per-user UI preferences (dock layout, custom snippets, \`debugInlineValues\`, \`builtinSnippets\`, \`customModuleTemplates\`, and \`profilerTimeout\`) persist in \`%LOCALAPPDATA%\\xlide_vbide\\ui-state.json\` via \`ui/editor/src/preferences.ts\`.`,
    ``,
    `| Key | Type | Default | Description |`,
    `| --- | --- | --- | --- |`,
    ...settings.map(
      (s) => `| \`${s.key}\` | \`${s.type}\` | \`${s.defVal}\` | ${escapeMdCell(s.summary)} |`,
    ),
    ``,
    `## Commands, Default Shortcuts & Locale Keys`,
    ``,
    `Every command below can be rebound in **Keyboard Shortcuts** (stored under \`editor.keybindings\`) and looked up in \`locales/ui.<lang>.json\` via its locale key.`,
    ``,
    `| Command ID | Category | Default Key | English Label | Locale Key |`,
    `| --- | --- | --- | --- | --- |`,
    ...hotkeys.map(
      (h) =>
        `| \`${h.id}\` | ${h.category} | \`${h.defaultKey}\` | ${escapeMdCell(h.label)} | \`${h.labelKey}\` |`,
    ),
    ``,
    `## Known Intentional Differences & Limitations`,
    ``,
    `- **Native VBE remains the compiler and debugger:** VBA source is stored by VBE in the active Windows ANSI code page; characters outside the machine's ANSI code page cannot survive a write into VBE itself.`,
    `- **Native VBE toggle & Options:** Users can switch temporarily to the native VBE surface or open **Options...** / **Native VBE Options...** from the Settings gear menu, the VBA tools menu, or the Settings modal header (\`nativeVbeOptions\`).`,
    `- **Break Mode hover:** Evaluates only safe identifiers and simple dotted member chains (e.g., \`a\`, \`ws.Name\`) in the active stopped module; function calls with \`()\` and callable declarations are never executed on hover.`,
    `- **Offline & private by design:** XLIDE has no cloud telemetry, no external AI API keys, and keeps the local Agent API (\`api.enabled\`) off by default.`,
    ``,
  ];

  return lines.join("\n");
}

const targetPath = path.join(root, "llms.txt");
const generated = generate();

if (checkOnly) {
  if (!fs.existsSync(targetPath)) {
    console.error("FAIL: llms.txt does not exist. Run: node tools/generate-llms-index.mjs");
    process.exit(1);
  }
  const existing = fs.readFileSync(targetPath, "utf8").replace(/\r\n/g, "\n");
  if (existing !== generated) {
    console.error(
      "FAIL: llms.txt is out of date with ProductSettings.cs / hotkeys.ts / Directory.Build.props.\n" +
        "Run: node tools/generate-llms-index.mjs",
    );
    process.exit(1);
  }
  console.log("ok   llms.txt is up to date with source of truth");
  process.exit(0);
}

if (ifChanged && fs.existsSync(targetPath)) {
  const existing = fs.readFileSync(targetPath, "utf8").replace(/\r\n/g, "\n");
  if (existing === generated) {
    process.exit(0);
  }
}

fs.writeFileSync(targetPath, generated, "utf8");
console.log(`wrote llms.txt (${Buffer.byteLength(generated, "utf8")} bytes)`);
