# XLIDE Localization (`locales/`)

XLIDE is actively developing localization support for VBA and Power Query analyzer messages (diagnostics, rule titles, quick fixes, hover labels, and refactorings).

> **Note:** Non-English locale files shipped with XLIDE are currently AI generated. If you spot an awkward phrasing, mistranslation, or technical inaccuracy, please open an issue or pull request at [WilliamSmithEdward/xlide_vscode](https://github.com/WilliamSmithEdward/xlide_vscode/issues).

## File Layout

Each locale lives in `locales/<bcp47>.json` (for example, `locales/ja.json`) as a flat JSON object mapping canonical message keys to localized templates:

```json
{
  "vba.diag.emptyStringLiteral": "空の文字列リテラル \"\" は BSTR を割り当てます。代わりに vbNullString を使用してください。",
  "rule.empty-string-literal.title": "空の文字列リテラル"
}
```

- Canonical English (`en`) templates are defined in TypeScript under `src/analyzer/i18nCatalog.ts`, `src/analyzer/i18nVbaDiagnosticsCatalog.ts`, and `src/analyzer/diagnostics/ruleMetadata.ts`.
- Any key omitted or left empty in a locale file automatically falls back to English at runtime, so partial translations are safe to ship and iterate on.
- Because the analyzer localization seam (`src/analyzer/i18n.ts`) has zero VS Code or Node dependencies, the same `locales/<bcp47>.json` files can be reused by both `xlide_vscode` and `xlide_vbide`.

## Translation Rules

1. **Preserve every `{placeholder}` name verbatim.** Placeholders are named (for example `{name}`, `{type}`, `{line}`) so you can reorder clauses freely to sound natural in the target language, but every placeholder present in the English template must appear with the exact same name in the translated template, and no extra placeholders may be added.
2. **Keep VBA and Power Query (M) syntax in English.** Keywords (`Option Explicit`, `Dim`, `Set`, `ByVal`, `ByRef`, `ParamArray`, `vbNullString`, `let`, `in`, `each`), built-in function names, host object/member names (`Workbook`, `Range`, `Collection`), and rule codes must remain untranslated.
3. **Keep VBE error numbers intact.** Numeric error codes such as `'9'`, `'13'`, `'91'`, `'424'`, and `'3020'` should stay unchanged so users can search for them reliably.
4. **No em dashes or stray control characters.** Save files as UTF-8 without BOM.

## Adding or Improving a Locale

1. Fork and clone [WilliamSmithEdward/xlide_vscode](https://github.com/WilliamSmithEdward/xlide_vscode).
2. Create or edit `locales/<bcp47>.json` (for example `locales/de.json`, `locales/es.json`, `locales/fr.json`, `locales/zh-cn.json`, or `locales/ja.json`).
3. If adding a new language, register its code and display label in `src/localization.ts` and the `xlide.language` enum in `package.json`.
4. Run the localization validation test suite to verify every key and placeholder against the canonical English catalog:

   ```bash
   npx vitest run tests/analyzer/i18n.test.ts
   ```

   CI automatically validates every `locales/*.json` file using `validateLocaleCatalog(...)` and fails if any key is unknown, empty, or has a mismatched placeholder set.
5. Open a pull request describing the language or corrections.
