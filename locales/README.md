# XLIDE Localization (`locales/`)

XLIDE supports localization across the shared VBA / Power Query analyzer, the VS Code extension UI, and the VS Code extension manifest in **24 languages** (including LTR and RTL scripts), sorted alphabetically (A to Z) by English language name.

> **Note:** Non-English locale files shipped with XLIDE are currently AI generated. If you spot an awkward phrasing, mistranslation, or technical inaccuracy, please open an issue or pull request at [WilliamSmithEdward/xlide_vscode](https://github.com/WilliamSmithEdward/xlide_vscode/issues).

## Shipped Languages (24)

| Code | Language | Native Label | Direction | Shared Analyzer Pack | VS Code UI Pack |
| :--- | :--- | :--- | :--- | :--- | :--- |
| `bn` | Bengali | বাংলা | LTR | `locales/bn.json` | `locales/ui.bn.json` |
| `arz` | Egyptian Arabic | العربية المصرية | RTL | `locales/arz.json` | `locales/ui.arz.json` |
| `en` | English (canonical default) | English | LTR | Built into `src/analyzer/` | Built into `src/uiI18n*Catalog.ts` |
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
| `pt-br` | Portuguese | Português (Brasil) | LTR | `locales/pt-br.json` | `locales/ui.pt-br.json` |
| `ru` | Russian | Русский | LTR | `locales/ru.json` | `locales/ui.ru.json` |
| `es` | Spanish | Español | LTR | `locales/es.json` | `locales/ui.es.json` |
| `ar` | Standard Arabic | العربية الفصحى | RTL | `locales/ar.json` | `locales/ui.ar.json` |
| `sw` | Swahili | Kiswahili | LTR | `locales/sw.json` | `locales/ui.sw.json` |
| `te` | Telugu | తెలుగు | LTR | `locales/te.json` | `locales/ui.te.json` |
| `ur` | Urdu | اردو | RTL | `locales/ur.json` | `locales/ui.ur.json` |
| `vi` | Vietnamese | Tiếng Việt | LTR | `locales/vi.json` | `locales/ui.vi.json` |

## File Layout

Each non-English locale consists of three flat JSON files:

1. **`locales/<bcp47>.json`** (host-agnostic shared analyzer catalog, reusable directly in `xlide_vbide`):
   - Covers `vba.diag.*`, `pq.diag.*`, `vba.fix.*`, `vba.hover.*`, `vba.refactor.*`, and `rule.*.title`.
   - Canonical English (`en`) templates live in `src/analyzer/i18nCatalog.ts`, `src/analyzer/i18nVbaDiagnosticsCatalog.ts`, and `src/analyzer/diagnostics/ruleMetadata.ts`.
2. **`locales/ui.<bcp47>.json`** (VS Code extension runtime UI catalog):
   - Covers `ui.views.*`, `ui.webviews.*`, `ui.commands.*`, and `ui.extension.*` (sidebar, webviews, Power Query Editor, Explorer/Outline trees, status bars, notifications, quick picks, dialogs, and code actions).
   - Canonical English (`en`) templates live in `src/uiI18nViewsCatalog.ts`, `src/uiI18nWebviewsCatalog.ts`, `src/uiI18nCommandsCatalog.ts`, and `src/uiI18nCatalog.ts`.
3. **`locales/nls/<bcp47>.json`** (VS Code static manifest bundle, paired with root `package.nls.json` and staged automatically to `package.nls.<bcp47>.json` inside the VSIX during packaging):
   - Covers Command Palette command titles, native VS Code Settings descriptions, custom editor display names, view titles, welcome text, and language model tool display names declared in `package.json`.

Any key omitted or left empty in a locale file automatically falls back to canonical English (`en`) at runtime.

## Translation Rules

1. **Preserve every `{placeholder}` name verbatim in ASCII.** Placeholders are named (for example `{name}`, `{type}`, `{line}`, `{count}`) so you can reorder clauses freely to sound natural in the target language, but every placeholder present in the English template must appear with the exact same ASCII name in the translated template, and no extra placeholders may be added.
2. **Keep VBA and Power Query (M) syntax in English.** Keywords (`Option Explicit`, `Dim`, `Set`, `ByVal`, `ByRef`, `ParamArray`, `vbNullString`, `let`, `in`, `each`), built-in function names, host object/member names (`Workbook`, `Range`, `Collection`), invariant brand/product identifiers (`XLIDE`, `Excel`, `Word`, `PowerPoint`, `Access`, `Power Query`, `VBA`, `VB6`, `VBE`, `UserForm`), VS Code Codicon tokens (`$(check)`, `$(database)`, `$(link-external)`), and rule codes must remain untranslated.
3. **Keep VBE error numbers intact.** Numeric error codes such as `'9'`, `'13'`, `'91'`, `'424'`, and `'3020'` should stay unchanged so users can search for them reliably.
4. **No em dashes or stray control characters.** Save files as UTF-8 without BOM.

## Adding or Improving a Locale

1. Fork and clone [WilliamSmithEdward/xlide_vscode](https://github.com/WilliamSmithEdward/xlide_vscode).
2. Create or edit `locales/<bcp47>.json`, `locales/ui.<bcp47>.json`, and `locales/nls/<bcp47>.json`.
3. If adding a new language, register its code, labels (sorted A to Z by the English language name), text direction (`ltr` or `rtl`), and popup copy in `src/localizationCore.ts` and add its code and description to `xlide.language` in `package.json`.
4. Run the localization validation suites to verify every key, placeholder, reserved keyword, manifest NLS entry, and rendered webview surface across all languages:

   ```bash
   npx vitest run tests/analyzer/i18n.test.ts tests/editor/localization.test.ts tests/editor/localizationUiUxAudit.test.ts tests/packageManifest.test.ts
   ```

   CI automatically validates every `locales/*.json`, `locales/ui.*.json`, and `locales/nls/*.json` file and fails if any key is unknown, missing, empty, or has a mismatched placeholder or reserved keyword set.
5. Open a pull request describing the language or corrections.
