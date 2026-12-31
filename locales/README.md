# XLIDE Localization (`locales/`)

XLIDE supports localization across the VBA / Power Query analyzer and the Visual Basic Editor WebView2 interface in **24 languages** (including LTR and RTL scripts), sorted alphabetically (A to Z) by English language name.

> **Note:** Non-English locale files shipped with XLIDE are initially AI generated, with community-reviewed improvements (including Japanese reviewed by [@oe-jp](https://github.com/oe-jp)). If you spot an awkward phrasing, mistranslation, or technical inaccuracy, please open an issue or pull request at [WilliamSmithEdward/xlide_vbide](https://github.com/WilliamSmithEdward/xlide_vbide/issues).

## Shipped Languages (24)

| Code | Language | Native Label | Direction | Shared Analyzer Pack | Editor UI Pack |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `bn` | Bengali | বাংলা | LTR | `locales/bn.json` | `locales/ui.bn.json` |
| `arz` | Egyptian Arabic | العربية المصرية | RTL | `locales/arz.json` | `locales/ui.arz.json` |
| `en` | English (canonical default) | English | LTR | Built into `xlide-engine` | Built into `ui/editor/src/i18nCatalog.ts` |
| `fr` | French | Français | LTR | `locales/fr.json` | `locales/ui.fr.json` |
| `de` | German | Deutsch | LTR | `locales/de.json` | `locales/ui.de.json` |
| `ha` | Hausa | Hausa | LTR | `locales/ha.json` | `locales/ui.ha.json` |
| `he` | Hebrew | עברית | RTL | `locales/he.json` | `locales/ui.he.json` |
| `hi` | Hindi | हिन्दी | LTR | `locales/hi.json` | `locales/ui.hi.json` |
| `id` | Indonesian | Bahasa Indonesia | LTR | `locales/id.json` | `locales/ui.id.json` |
| `it` | Italian | Italiano | LTR | `locales/it.json` | `locales/ui.it.json` |
| `ja` | Japanese | 日本語 | LTR | `locales/ja.json` | `locales/ui.ja.json` |
| `ko` | Korean | 한국어 | LTR | `locales/ko.json` | `locales/ui.ko.json` |
| `zh-cn` | Mandarin Chinese (Simplified) | 简体中文 | LTR | `locales/zh-cn.json` | `locales/ui.zh-cn.json` |
| `zh-tw` | Mandarin Chinese (Traditional) | 繁體中文 | LTR | `locales/zh-tw.json` | `locales/ui.zh-tw.json` |
| `mr` | Marathi | मराठी | LTR | `locales/mr.json` | `locales/ui.mr.json` |
| `pcm` | Nigerian Pidgin | Naijá | LTR | `locales/pcm.json` | `locales/ui.pcm.json` |
| `pt-br` | Portuguese | Português, Brasil | LTR | `locales/pt-br.json` | `locales/ui.pt-br.json` |
| `ru` | Russian | Русский | LTR | `locales/ru.json` | `locales/ui.ru.json` |
| `es` | Spanish | Español | LTR | `locales/es.json` | `locales/ui.es.json` |
| `ar` | Standard Arabic | العربية الفصحى | RTL | `locales/ar.json` | `locales/ui.ar.json` |
| `sw` | Swahili | Kiswahili | LTR | `locales/sw.json` | `locales/ui.sw.json` |
| `te` | Telugu | తెలుగు | LTR | `locales/te.json` | `locales/ui.te.json` |
| `ur` | Urdu | اردو | RTL | `locales/ur.json` | `locales/ui.ur.json` |
| `vi` | Vietnamese | Tiếng Việt | LTR | `locales/vi.json` | `locales/ui.vi.json` |

## File Layout

All locale catalogs live inside the top-level `locales/` folder and are bundled directly into `ui/editor/dist/locales/` during the editor build so localization works completely offline:

1. **`locales/<bcp47>.json`** (shared analyzer catalog, 2,434 keys, synchronized with `WilliamSmithEdward/xlide_vscode`):
   - Covers `vba.diag.*`, `pq.diag.*`, `vba.fix.*`, `vba.hover.*`, `vba.refactor.*`, and `rule.*.title`.
   - Loaded by `xlide-engine` when the active language changes via `workspace/setLocale`.
2. **`locales/ui.<bcp47>.json`** (Visual Basic Editor WebView2 UI and engine-synthesized quick-fix catalog, 3,674 keys):
   - Covers `ui.vbide.*`, `ui.views.*`, `ui.webviews.*`, `ui.commands.*`, and `ui.engine.*` (toolbar, dock panes, Explorer, Outline, Problems, Properties, Immediate, Locals, Watch, Search & Replace, Settings, Analyzer Rules, Snippets, References, Quick Open, CodeLens, and Object Browser).
   - Canonical English (`en`) templates live in `ui/editor/src/i18nCatalog.ts`, and startup welcome dialog copy lives in `ui/editor/src/i18n.ts`.

Any key omitted or left empty in a locale file automatically falls back to canonical English (`en`) at runtime.

## Translation Rules

1. **Preserve every `{placeholder}` name verbatim in ASCII.** Placeholders are named (for example `{name}`, `{title}`, `{line}`, `{count}`) so you can reorder clauses naturally in the target language, while keeping the exact same set of placeholder names as the canonical English template.
2. **Keep VBA and Power Query (M) syntax in English.** Keywords (`Option Explicit`, `Dim`, `Set`, `ByVal`, `ByRef`, `ParamArray`, `vbNullString`, `let`, `in`, `each`), host object/member names (`Workbook`, `Range`, `Collection`), product identifiers (`XLIDE`, `Excel`, `Word`, `PowerPoint`, `Access`, `Power Query`, `VBA`, `VBE`), and rule codes must remain untranslated. Component-type UI labels such as `UserForm` may be localized where native VBE translates them (for example `ユーザー フォーム` in Japanese, `用户窗体` in Simplified Chinese, `使用者表單` in Traditional Chinese, and `사용자 정의 폼` in Korean) or kept as `UserForm` to match the target VBE edition.
3. **Keep VBE error numbers and keyboard shortcuts intact.** Error numbers (`'9'`, `'13'`, `'91'`, `'424'`) and shortcut chords (`Ctrl+S`, `Ctrl+Shift+O`, `F5`, `Shift+F8`) must stay unchanged.
4. **No em dashes or stray control characters.** Save all files as UTF-8 without BOM.

## Adding or Improving a Locale

1. Fork and clone [WilliamSmithEdward/xlide_vbide](https://github.com/WilliamSmithEdward/xlide_vbide).
2. Create or edit `locales/<bcp47>.json` and `locales/ui.<bcp47>.json`.
3. If adding a new language, keep every enumerated list of languages sorted A to Z by the English spelling of the language name across `ui/editor/src/i18n.ts`, `engine/src/engineI18n.ts`, `src/Xlide.Vbe.Core/Editor/ProductSettings.cs`, and `locales/README.md`.
4. Run the build and localization validation tests from the repository root:

   ```powershell
   $pin = (Get-Content .github\analyzer.json -Raw | ConvertFrom-Json).commit
   $env:XLIDE_ANALYZER_ROOT = (.\tools\Pin-Analyzer.ps1 -Ref $pin)

   Push-Location ui\editor
   npm ci
   npm run build
   npm test
   Pop-Location

   Push-Location engine
   npm ci
   npm run build
   npm test
   Pop-Location

   node tools\harness\localization-page-probe.mjs
   ```

   The localization test suites automatically verify key coverage, placeholder parity, script purity, reserved technical tokens, A-to-Z language ordering, and multi-language layout rendering.
5. Open a pull request describing the language or corrections.
