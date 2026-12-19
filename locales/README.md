# XLIDE Localization (`locales/`)

XLIDE supports localization across both the shared VBA / Power Query analyzer and the VS Code extension UI.

> **Note:** Non-English locale files shipped with XLIDE are currently AI generated. If you spot an awkward phrasing, mistranslation, or technical inaccuracy, please open an issue or pull request at [WilliamSmithEdward/xlide_vscode](https://github.com/WilliamSmithEdward/xlide_vscode/issues).

## Shipped Languages

| Code | Language | Shared Analyzer Pack | VS Code UI Pack |
| :--- | :--- | :--- | :--- |
| `en` | English (canonical default) | Built into `src/analyzer/` | Built into `src/uiI18n*Catalog.ts` |
| `ja` | 日本語 (Japanese) | `locales/ja.json` | `locales/ui.ja.json` |
| `de` | Deutsch (German) | `locales/de.json` | `locales/ui.de.json` |
| `es` | Español (Spanish) | `locales/es.json` | `locales/ui.es.json` |
| `fr` | Français (French) | `locales/fr.json` | `locales/ui.fr.json` |
| `pt-br` | Português (Brasil) | `locales/pt-br.json` | `locales/ui.pt-br.json` |
| `zh-cn` | 简体中文 (Simplified Chinese) | `locales/zh-cn.json` | `locales/ui.zh-cn.json` |
| `zh-tw` | 繁體中文 (Traditional Chinese) | `locales/zh-tw.json` | `locales/ui.zh-tw.json` |
| `ko` | 한국어 (Korean) | `locales/ko.json` | `locales/ui.ko.json` |
| `it` | Italiano (Italian) | `locales/it.json` | `locales/ui.it.json` |

## File Layout

Each non-English locale consists of two flat JSON files:

1. **`locales/<bcp47>.json`** (host-agnostic shared analyzer catalog, reusable directly in `xlide_vbide`):
   - Covers `vba.diag.*`, `pq.diag.*`, `vba.fix.*`, `vba.hover.*`, `vba.refactor.*`, and `rule.*.title`.
   - Canonical English (`en`) templates live in `src/analyzer/i18nCatalog.ts`, `src/analyzer/i18nVbaDiagnosticsCatalog.ts`, and `src/analyzer/diagnostics/ruleMetadata.ts`.
2. **`locales/ui.<bcp47>.json`** (VS Code extension UI catalog):
   - Covers `ui.views.*`, `ui.webviews.*`, `ui.commands.*`, and `ui.extension.*` (sidebar, webviews, Power Query Editor, Explorer/Outline trees, status bars, notifications, quick picks, dialogs, and code actions).
   - Canonical English (`en`) templates live in `src/uiI18nViewsCatalog.ts`, `src/uiI18nWebviewsCatalog.ts`, `src/uiI18nCommandsCatalog.ts`, and `src/uiI18nCatalog.ts`.

Any key omitted or left empty in either file automatically falls back to canonical English (`en`) at runtime.

## Translation Rules

1. **Preserve every `{placeholder}` name verbatim.** Placeholders are named (for example `{name}`, `{type}`, `{line}`, `{count}`) so you can reorder clauses freely to sound natural in the target language, but every placeholder present in the English template must appear with the exact same name in the translated template, and no extra placeholders may be added.
2. **Keep VBA and Power Query (M) syntax in English.** Keywords (`Option Explicit`, `Dim`, `Set`, `ByVal`, `ByRef`, `ParamArray`, `vbNullString`, `let`, `in`, `each`), built-in function names, host object/member names (`Workbook`, `Range`, `Collection`), VS Code Codicon tokens (`$(check)`, `$(database)`, `$(link-external)`), and rule codes must remain untranslated.
3. **Keep VBE error numbers intact.** Numeric error codes such as `'9'`, `'13'`, `'91'`, `'424'`, and `'3020'` should stay unchanged so users can search for them reliably.
4. **No em dashes or stray control characters.** Save files as UTF-8 without BOM.

## Adding or Improving a Locale

1. Fork and clone [WilliamSmithEdward/xlide_vscode](https://github.com/WilliamSmithEdward/xlide_vscode).
2. Create or edit `locales/<bcp47>.json` and `locales/ui.<bcp47>.json`.
3. If adding a new language, register its code, labels, and popup copy in `src/localizationCore.ts` and add its code and description to `xlide.language` in `package.json`.
4. Run the localization validation suites to verify every key and placeholder against both canonical English catalogs:

   ```bash
   npx vitest run tests/analyzer/i18n.test.ts tests/editor/localization.test.ts
   ```

   CI automatically validates every `locales/*.json` and `locales/ui.*.json` file and fails if any key is unknown, missing, empty, or has a mismatched placeholder set.
5. Open a pull request describing the language or corrections.
