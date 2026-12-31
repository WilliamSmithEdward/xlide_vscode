# Changelog

All notable changes to **XLIDE: VBA for VS Code** are documented here.

## [14.1.8] - 2026-12-30

Adds four-host VBE-oracle-verified compile-error diagnostics across Excel, Word, PowerPoint, and Access 16.0 for missing `As` type names, non-unary binary operators after unary `+`/`-`/`Not`, broken string continuations, invalid literal/operator statement starts, juxtaposed literals in typed `Const`/assignment/`Optional` expressions, and adjacent malformed declaration and statement syntax, synced across all 24 languages.

- **Missing `As` types, binary operators after unary `+`/`-`/`Not`, and adjacent syntax errors (#1947, #1948, #1950):**
  - Reported missing or non-type-name `As` and `As New` clauses across `Dim`, `Static`, `Private`/`Public`/`Global`, `Const`, `ReDim` (including single-line `If` branches), `Type` fields, `Sub`/`Function`/`Property`/`Declare`/`Event` parameters, and `Function`/`Property Get`/`Declare` return types, plus trailing dots in qualified `As` types (`As VBA.`) and trailing tokens after complete return/`ReDim` types (reported by `@DecimalTurn`).
  - Reported non-unary binary operators directly following `+`, `-`, or `Not` (such as `n = 1 + * 2`, `n = - * 2`, `n = Not * 2`, `Const` values, array bounds, `Optional` defaults, and `Enum` initializers), while keeping unary chains, hex/octal literals, members named `Not`/`Is`, and bracketed names quiet.
  - Added four-host VBE-oracle-verified diagnostics (`272` fixtures across Excel, Word, PowerPoint, and Access 16.0) for incomplete `New`, `TypeOf`, and `AddressOf` expressions, malformed `Sub`/`Function`/`Property`/`Declare`/`Event`/`Type`/`Enum`/`Implements` headers, empty declarations and dangling commas, incomplete `Set`/`Call`/`Erase`/`GoTo`/`GoSub`/`On Error`/`Exit`/`RaiseEvent`/`Open ... As`/`Select Case` clauses, and commas inside value-grouping parentheses (`n = (1, 2)`, `Debug.Print (1, 2)`), with active-cursor live-typing suppression.
  - Bumped `glob` override to `15.0.20` (`GHSA-c2rc-mfgr-7g6v`, `GHSA-hp5p-9wvv-f553`, `GHSA-ph72-6qx5-m2gq`).
- **Broken string continuations, bare literal/operator statements, and juxtaposed `Const` literals (#1949, #1951):**
  - Added `src/analyzer/diagnostics/rules/statementStarts.ts` to report broken string continuations, bare string/float/date literals, leading non-statement-start operators and commas (`&`, `+`, `-`, `*`, `/`, `\`, `^`, `=`, `<`, `>`, `<=`, `>=`, `<>`, `:=`, `,`), leading word operators (`And`, `Or`, `Xor`, `Eqv`, `Imp`, `Mod`, `Like`, `Is`, `Not <expr>`), bare value-only keywords (`True`, `False`, `Null`, `Nothing`, `Empty`), and non-line-start integer literals (`x = 1: &HFF`, `x = 1: 123&`, `10 20`, `If True Then 10 + 1`) inside procedures (reported downstream in `xlide_vbide#649` by `@yarecky1`).
  - Preserved VBE-valid decimal, hex, octal, and integer-suffixed line numbers at physical line start (`10`, `&HFF`, `&O7`, `123&`, `124%`), single-line `If ... Then <int>` / `Else <int>` implicit `GoTo` targets, `With`-block `.` / `!` leaders, and `#` directives across all four Office hosts (`152` verified fixtures, zero cross-host differences).
  - Guarded `vbaStructuralDiagnostics.ts` against phantom `missing-block-closer` errors on `If True Then "orphan"` and prevented `bareAssignmentTarget` from reporting value-only keywords such as `True = 1` as `undeclared-variable`.
  - Reported juxtaposed values in typed `Const` declarations (including line continuations missing `&`), value-keyword juxtapositions, non-callable literals directly followed by `(` (`"text 1 " ("text 2 ")`, `1 (2)`), single-line `If` branch assignments, and `Optional` parameter defaults.
  - Reported module-level invalid statement starts as `malformed-statement` (`Expected: line number or label or statement or end of statement` above procedures, `Syntax error` after `End Sub`) while keeping module-level integer line numbers and executable statements as `statement-outside-procedure`.
  - Synced all new diagnostic phrases across all 23 non-English catalogs in `locales/*.json`.

## [14.1.7] - 2026-12-30

Adds IntelliSense completion and hover for VBA special literals (`Empty`, `Null`, `Nothing`, `True`, `False`) and `Me`, expands type/member completion, hover, and signature help across `VBA.Collection`, library qualifiers (`VBA.`, `Strings.`, `Excel.`, `Word.`, `PowerPoint.`, `Access.`, `Office.`), conditional compilation directives (`#If`, `#ElseIf`, `#Const`), `TypeOf ... Is`, `Implements`, `As New`, single-line `If` statements, and dollar-suffixed VBA string functions across all four Office hosts and all 24 languages.

- **VBA special literals, `Me`, and expression IntelliSense (#1944, #1945):**
  - Added `Empty`, `Null`, `Nothing`, `True`, and `False` to expression, comparison, `Set`, and parenless call-argument completions (without call parentheses) and hover, while keeping them out of declaration names, member dots, bang access, and type positions (reported by `@yarecky1`).
  - Added `Me` completion and hover in class, document, and UserForm modules across Excel, Word, PowerPoint, and Access while omitting `Me` in standard modules.
  - Prioritized `Nothing` in `Set` and `Is` positions, adding immediate Space-triggered `[Nothing]` after `If obj Is ` and `[Nothing, New]` after `Set obj = ` / `If ok Then Set obj = ` while keeping `=` and ordinary property assignments quiet.
  - Added `#If`/`#ElseIf`/`#Const` compiler constant completion and hover (`VBA7`, `VBA6`, `Win64`, `Win32`, `Win16`, `Mac`, and module `#Const`), `TypeOf ... Is` and `Implements` type completion, `As New` completion on variable declarations, expression prefix/infix operators (`Not`, `TypeOf`, `AddressOf`, `New`, `Is`, `And`, `Or`, `Xor`, `Eqv`, `Imp`, `Mod`, `Like`), and single-line `If ... Then` / `Else` statement keyword completion.
- **`VBA.Collection`, library-qualifier member surfaces, host/VBA enums, and `$` string functions (#1944, #1945):**
  - Added `VBA.Collection` (`Add`, `Count`, `Item`, `Remove`) and `VBA.ErrObject` across type completion, `New`/`TypeOf`, member completion, hover, and signature help across all four Office hosts while respecting user-class shadowing and existing `Collection` diagnostics.
  - Added bare library qualifiers and cached non-exhaustive member surfaces for `VBA.`, VBA function modules (`Strings.`, `DateTime.`, `Math.`, etc.), and host/Office libraries with chaining and bare/dotted hover while keeping `vbaLibraryMembers.ts` as the sole diagnostic owner.
  - Added `VBA_LIBRARY_ENUMS`, the `VBA` type-library qualifier, and qualified host/Office enums (`Excel.XlHAlign`, `Office.MsoTriState`, `Word.WdColor`, `PowerPoint.PpSlideLayout`, `Access.AcObjectType`) in `As` completion and `resolveTypeName`.
  - Fixed glued `$` string-function suffixes (`Left$`, `Mid$`, `Trim$`, etc.) in dotted signature help (`VBA.Left$(`, `Strings.Trim$(`) and bare/dotted hover.
- **Localization, security, and CI hygiene (#1938, #1942, #1945):**
  - Replaced hardcoded English enum detail checks in `VbaMemberCompletionProvider` with structural `enumOwner` matching, localized the RGB color completion item, and synced all 30 new completion/hover strings across all 23 non-English `locales/*.json` catalogs.
  - Bumped `minimatch` to `11.0.31` (`GHSA-p9q2-3w37-w9wr`) and eliminated CI timeouts in `starfallMetrics.test.ts`.

## [14.1.6] - 2026-12-29

Adds the `unused-parameter` dead-code diagnostic rule with cross-host VBA, COM, Access, and VB6 exclusions, extends `variable-never-read` to dead assignments on `ByVal` parameters, adds Rubberduck `'@Ignore ParameterNotUsed` support across all 24 languages, and upgrades `starfallcss` to `1.8.6`.

- **Unused procedure parameter & `ByVal` dead-write diagnostics (#1934, #1935):**
  - Added `unused-parameter` (`defaultSeverity: 'information'`, `category: 'style'`, `tag: 'unnecessary'`) in `src/analyzer/diagnostics/rules/unusedParameters.ts` (registered incrementally) to report procedure parameters never referenced in their procedure body (reported by `@yarecky1`).
  - Extended `variable-never-read` to flag dead plain assignments to explicitly `ByVal` parameters (`vba.diag.parameterNeverRead`), while keeping `ByRef` and implicit-`ByRef` output writes quiet.
  - Added VBA, COM, and Office/VB6 exclusions to avoid false positives on `Declare` statements, empty or `Err.Raise`-only stubs, interface modules (`implementedInterfaces`), `Implements` members, `WithEvents` and host/form/Access/VB6/ActiveX event handlers (`designerClass`, `implicitMembers`, and `Form_`/`Report_`/`Detail_` section prefixes), `AddressOf` callbacks, `'@EntryPoint` and RibbonX callbacks (`IRibbonControl`/`IRibbonUI`), paired `Property` index parameters used by sibling accessors, and references in inactive `#If` arms.
  - Wired Rubberduck `'@Ignore ParameterNotUsed` and `'@IgnoreModule ParameterNotUsed` suppressions, synced all 23 non-English analyzer catalogs (`locales/*.json`), updated `user_guides/analysis.md` and `docs/spec/MS-VBAL.verification-map.md`, and extended `src/test/deadCode.test.ts`.
- **StarfallCSS 1.8.6 upgrade (#1936):**
  - Upgraded `starfallcss` from `1.8.4` to `1.8.6`, verified with `check:starfall`, `verify:starfall` (`16/16`), and headless browser `audit:ui -- --require-browser` (`112/112`).

## [14.1.5] - 2026-12-29

Shows localized diagnostic rule titles alongside stable rule codes in suppression Quick Fixes and closes the remaining localization gaps across hover/completion metadata, singular/plural diagnostics, Power Query stdlib docs, analysis and test progress notifications, Object Browser descriptions, and Power Query Outline categories across all 24 languages.

- **Localized rule titles in suppression Quick Fixes and `@Ignore` completions (#1931, #1932):**
  - Exported `formatDiagnosticRuleLabel(code)` (`<localized title> (<code>)` with graceful fallback to `code`) and wired it into shared analyzer suppression Quick Fixes (`suppressFileAction`, `suppressNextLineAction`), `@Ignore` comment-annotation completions (`vba.annotation.ignore.mapsToRule`), and VS Code analysis ignore status/error messages (reported by `@oe-jp`).
- **Remaining analyzer and UI localization coverage across all 23 non-English packs (#1931, #1932):**
  - Localized hover and identifier-completion member kind/access labels (`method`, `property`, `event`, `function`, `statement`, `read-only`, `read/write`, `write-only`) via `localizedMemberKind` and `localizedMemberAccess`.
  - Replaced all 6 English `'s'` plural-suffix diagnostic templates across collection, dictionary, RegExp `SubMatches`, and `RaiseEvent` rules with clean singular (`*Single`) and plural keys, eliminating suffix/parenthetical artifacts across all 23 non-English packs while preserving existing Office/VBE error wording.
  - Converted generated Power Query stdlib documentation strings in `mStdLib.ts` to lazy `t('pq.doc.*')` getters for live language hot-reload.
  - Localized project-wide analysis and VBA test execution progress notifications (`vbaProjectWideAnalysis.ts`, `vbaTestExecution.ts`), Object Browser library/project descriptions and `Statement` detail (`vbaObjectBrowserCore.ts`, language-keyed cache), Power Query Outline/Breadcrumb step categories (`vbaOutlineCore.ts`, `vbaOutlineView.ts`, `mLanguageProviders.ts`), analysis ignore scopes (`analysisCommands.ts`), and module sync export/import/layout labels (`moduleSyncCommands.ts`, `agentToolsWrite.ts`).
  - Synced all 23 non-English analyzer (`2,400` keys each) and UI (`1,996` keys each) catalogs and hardened `tests/analyzer/i18nHardcodedAudit.test.ts` and `tests/editor/i18nHardcodedAudit.test.ts` to guard against English plural-suffix ternaries, unlocalized hover/completion metadata literals, `progress.report` strings, and Object Browser `description` strings.

## [14.1.4] - 2026-12-28

Fixes the Word `Selection.MoveRight` `Unit` diagnostic message across English and all 23 non-English locale packs so its listed `WdUnits` values and constant names match the rule's permitted range.

- **Word `Selection.MoveRight` `WdUnits` diagnostic message fix (#1927, #1929):**
  - Updated `vba.phrase.hostArgumentsLimits.runsMoveRightUnit` in canonical English (`src/analyzer/i18nVbaPhrasesPart2Catalog.ts`) and all remaining non-English locale packs (`locales/*.json`) to list `1 to 3, 12 or 16: wdCharacter, wdWord, wdSentence, wdCell or wdItem`, matching the values permitted by `hostArgumentsLimits.ts` and Word's `WdUnits` enumeration (reported by `@oe-jp`).
  - Added regression checks in `tests/analyzer/diagnostics/wordPowerPointValues245.test.ts` verifying that `Selection.MoveRight Unit:=12` stays quiet and `Selection.MoveRight Unit:=99` reports `12`, `16`, `wdCell`, and `wdItem` alongside error `'4120'`.

## [14.1.3] - 2026-12-28

Refines Japanese analyzer localization across `1,078` shared VBA, VBE, DAO, Access, and Power Query diagnostic strings to match Japanese Office 16 terminology.

- **Japanese analyzer localization improvements (#1924, #1925):**
  - Updated `1,078` of `2,381` entries in `locales/ja.json` (contributed by `@oe-jp`), aligning VBA runtime errors, VBE compile errors, and ACE/DAO/Access error messages with Japanese Office 16 (`VBE7INTL.DLL`, `ACEINTL.DLL`, and `Access.Application.AccessError()`) wording and improving Japanese clarity across diagnostics, rule titles, hover labels, completions, annotations, and refactorings.

## [14.1.2] - 2026-12-27

Eliminates remaining hardcoded English strings across the VBA and Power Query analyzer, VS Code UI, Power Query Editor, and extension manifest with zero-baseline CI localization audits across all 24 languages; upgrades to **StarfallCSS 1.8.4** with smaller minified webview CSS bundles and stricter CI parity checks; and fixes Dark+ and Light+ WCAG AA contrast issues on Module Sync badges and Project Health stat cards.

- **Zero-baseline localization across analyzer, UI, Power Query, and manifest (#1908, #1909, #1910, #1911):**
  - Localized all 111 remaining analyzer diagnostic, annotation, hover, completion, and host-documentation modules across all 24 bundled languages (`2,381` shared analyzer keys, `1,961` runtime UI keys, and `199` manifest NLS keys per locale), and replaced hardcoded English indefinite-article prefixes with `formatLocalizedIndefinite(...)`.
  - Burned down all 60 legacy UI hardcoded-string baseline entries to `0`, localized the Power Query Editor UI (`pqEditor.html`, `pqEditor.js`, live preview, mutations, and virtual filesystem), localized remaining `vbaFormPreview` status-bar messages, and localized all 6 `package.json` `deprecationMessage` strings across `package.nls.json` and all 23 `locales/nls/<lang>.json` packs.
  - Wired `npm run check:i18n` into CI with TypeScript AST hardcoded-string audits for both analyzer and UI code, a 14-webview HTML pseudolocale leak audit (`tests/editor/localizationUiUxAudit.test.ts`), manifest non-NLS `contributes` guardrails (`tests/packageManifest.test.ts`), and zero-orphaned UI key plus verbatim-English-copy checks (`tests/editor/localization.test.ts`).
- **StarfallCSS 1.8.4 upgrade, bundle reductions, WCAG AA contrast fixes, and `data-*` state cleanup (#1912, #1913, #1914, #1915):**
  - Upgraded `starfallcss` from `1.8.2` to `1.8.4`, setting `augmentJsx: false`, removing redundant `--sf-color-primary: $color.focus` and `STARFALL_BROWSER` workarounds, adopting shared DRY macros (`xlide-between-row`, `xlide-center`, `xlide-pane-frame`, `xlide-scroll-pane`, `xlide-plain-btn`, `xlide-page-header`), enabling `lint.unusedCssSelectors.includeTemplateDescendants`, and adding `starfall build --check` and `starfall types --check` to CI.
  - Reduced the 15 minified per-webview CSS split bundles from `324.77 KB` to `279.70 KB` (`4.52` to `34.45 KB` per webview) and tightened master and per-entry size budgets.
  - Completed `src/webview/starfall/contrast-themes.json` for all bridged VS Code git, diff, widget, checkbox, blockquote, menu, and sash variables across Dark+, Light+, High Contrast Dark, and High Contrast Light (`42/42` WCAG AA `contrastPairs`), fixing Dark+ contrast failures on Module Sync deleted badges (`color.git-{added,modified,deleted}-text`) and Project Health high-risk stat cards (promoted to typed `xlide-stat` `@variant danger` and `@variant warn`).
  - Migrated dynamic status, tone, kind, side, source, and depth modifier classes across Sidebar, VBA Test Results, Module Sync, Module Search, and Power Query Editor to scoped `data-*` attributes, shrinking `lint.unusedCssSelectors.safelist` from 45 entries down to 2 (`["rowLibrary", "wide"]`).

## [14.1.1] - 2026-12-26

Upgrades to **StarfallCSS 1.8.2**, bridges VS Code focus-ring, scrollbar, and base-font tokens across all four built-in VS Code theme families (including High Contrast Light), trims Desktop VSIX and VS Code Web CSS payloads, and fixes Module Search button localization and webview keyboard focus indicators.

- **StarfallCSS 1.8.2 upgrade, `starfall:ui` primitives, and tree-shaken helpers:**
  - Upgraded `starfallcss` from `1.7.0` to `1.8.2`, switching `src/webview/sf.ts` to re-export tree-shaken `sfTemplate` / `sfSlot` directly from `starfallcss/helper` (`tsconfig.json` `module: "Node20"`), extending `ui-btn`, `ui-badge`, `ui-input`, `ui-textarea`, `ui-card`, and `ui-dialog`, extracting shared `xlide-sort-header` and `xlide-inspector-page` abstractions, and converting the final `@media` query (`vbaTestResults.sf.css`) to `@container`.
  - Replaced legacy `.visible`, `.hidden`, `.active`, and `.selected` state classes across Module Sync, Power Query Editor, Project Analysis, Object Browser, and Global Settings with declarative `@state` / ARIA attributes (`xlide-banner`, `xlide-menu`, `xlide-list-row`, `xlide-tooltip`, `xlide-tab`) and native HTML `hidden`.
  - Trimmed ~206 KB of unused unminified `assets/webview/xlide.starfall.css` from packaged `.vsix` builds (requiring explicit split bundles in `getStarfallCss`), removed unused `page.ts` scans and `ui-toast` slots from split entries (`core.css` `4.50 KB`, all 15 split bundles `4.50` to `38.66 KB`), and deleted 15 orphaned CSS rules across `projectAnalysis.sf.css` and `vbaTests.sf.css`.
- **Theme bridging, accessibility, localization, and CI guardrails:**
  - Bridged `color.border-strong` (`--vscode-scrollbarSlider-background`), `font.sans` (`--vscode-font-family`), and focus outlines (`--sf-color-primary: $color.focus`) so scrollbars and focus rings follow the active VS Code theme across Dark+, Light+, High Contrast Dark, and newly audited **High Contrast Light** (`112/112` headless browser checks + `8/8` `starfall verify` checks + SARIF code-scanning upload in CI).
  - Fixed `:focus` and `outline: none` overrides fighting `includeFocusReset` across Global Settings, Language Picker, Project Analysis, Sidebar, and VBA Test Results to preserve WCAG keyboard `:focus-visible` indicators.
  - Fixed `Module Search` `Search` / `Stop` localization replacement needles in `src/moduleSearchPanel.ts` and added a Vitest ratchet (`tests/editor/localizationUiUxAudit.test.ts`) verifying every static `localizedReplacements` needle matches its HTML template.

## [14.1.0] - 2026-12-26

Adds interactive **VBA Object Browser**, **Module Dependency Graph**, and **Project Health & Complexity** webviews; native **Call Hierarchy**, **CodeLens**, **Code Tags**, **Regions**, and **Inline Git Blame**; VBA code generators, multi-host templates, curated snippets, and live target-file auto-retargeting; upgrades to **StarfallCSS 1.7.0** with minified per-webview split bundles, strict UI alignment fixes, and DRY consolidation; and synchronizes all 24 languages with full CI browser UI auditing.

- **New interactive analysis and browsing webviews:**
  - **VBA Object Browser (`xlide.openObjectBrowser`):** Search and inspect project modules, classes, procedures, fields, enums, UDTs, properties, and bundled host/VBA library members with full signatures, parameter tables, copyable qualified names, and jump-to-source across Excel, Word, PowerPoint, and Access.
  - **Module Dependency Graph (`xlide.openDependencyGraph`):** Explore module dependencies with layered and circular SVG layouts, Tarjan SCC cycle alerts, caller/callee Module Inspector (with solid node backdrops, opaque hover fills, debounced click vs. double-click navigation, and refined Hub detection requiring `inDegree >= 2`), localized legend tooltips, zoom/pan/fit, and collision-free **Copy Mermaid** export.
  - **Project Health & Complexity (`xlide.openProjectHealth`):** Audit per-procedure cyclomatic complexity, max nesting depth, LOC, and parameter counts with one-click **Fix Missing Option Explicit** and Markdown/CSV export.
- **Native VBA navigation, views, code generators, and editor responsiveness:**
  - Added **VBA Call Hierarchy** (`CallHierarchyProvider`), **CodeLens** (`xlide.codeLens.enabled`, showing reference counts and one-click `Run Test` / `Run Sub` actions), **Structured Code Tags** view (`TODO`, `FIXME`, `HACK`, `NOTE`, `BUG`, `OPTIMIZE`, `REVIEW`), **Regions** view + **Surround with Region** command (`' #Region` / `' #End Region`, `'@Region` / `'@End Region`, `'#region` / `'#endregion`), and **Inline Git Blame** (`xlide.gitBlame.enabled`) for both disk files and virtual `xlide-vba://` modules.
  - Added XML doc-comment generation (`''' <summary>/<param>/<returns>`), **Wrap in Error Handler**, **Wrap in Excel Performance Guard**, **Generate Class Property (`Get`/`Let`/`Set`)**, multi-host **New Module from Template** (Excel, Word, PowerPoint, Access, VB6), programmatic VBA snippets with clean interior blank-line indentation, `xlide.editor.declareVariablePosition` (`top` vs `aboveUsage` with safe lifting above `Case`/`ElseIf`/`Else`), expanded undeclared-variable quick fixes with Unicode combining-mark support, and `#EndIf` support in Smart Enter.
  - Scoped automatic lightbulb (`CodeActionTriggerKind.Automatic`) queries in `VbaCodeActionProvider` so plain procedure-body lines (such as `Else`) no longer show intrusive lightbulbs or run redundant full-module generator scans on cursor movement, while keeping Quick Fixes, selection actions, caret-local refactors, header-line generators, and the full `Ctrl+.` menu intact.
  - Added **live target-file auto-retargeting** so switching the selected target workbook/document automatically updates open Dependency Graph, Project Health, Object Browser, Project Analysis, and VBA Unit Tests panels in place without stealing focus.
  - Rearmed **Apply** in Export/Import Preview after each apply so subsequent edits do not require closing and reopening the panel, and fixed Form Designer markup-revert error clearing plus markup-caret-to-canvas selection sync across MSForms/Access XML and VB6 headers.
- **StarfallCSS 1.7.0 split bundles, UI alignment fixes, and DRY consolidation (#1903, #1904):**
  - Upgraded to `starfallcss@1.7.0` with 15 minified, tree-shaken, zero-safelist per-webview split CSS bundles (`assets/webview/css/*.css`, `4.56` to `30.28 KB`, cutting per-webview inline CSS by 85% to 97.7% across Desktop and VS Code Web), strict typed `data-sf` helpers (`src/webview/sf.ts` + `starfall-env.d.ts`), shared VS Code-native `xlide-*` primitives (`xlide-btn`, `xlide-badge`, `xlide-input`, `xlide-select`, `xlide-empty`, `xlide-menu`, `xlide-dialog-backdrop`, `xlide-dialog` implementing `@interface xlide-dialog-contract`), native `$tokens` (`$space.*`, `$text.*`, `$z.*`, `$color.*`), `@container` layout breakpoints, `interpolate-size` transitions, RTL logical menu positioning, and 0 strict warnings across 19 `.sf.css` files and 102 WCAG AA contrast checks (Dark+, Light+, High Contrast Dark).
  - Fixed Export/Import Preview `Change` button alignment in LTR and RTL, eliminated 87 `@include` macro property clobbers, and fixed layout/alignment issues across Global Settings, Power Query Editor, Shape Editor, Project Analysis, VBA Unit Tests, Sidebar, Form Designer, and Dependency Graph (#1904).
  - Consolidated duplicated webview panel registration (`createXlideWebviewPanel`, `safePostWebviewMessage`), analyzer tables (`vbaScalarAliases.ts`, `vbaRuleTables.ts`, `tokenHelpers.ts`), OpenXML shape helpers, `errorMessage`, `disposeAll`, integration test helpers, and all 164 benchmark scripts (`scripts/benchmarks/harness.mjs`) (#1903).
- **24-language localization sync and CI guardrails:**
  - Synchronized all new UI, webview, and manifest strings across all 24 bundled languages (LTR and RTL), added a TypeScript AST hardcoded-string ratchet test (`tests/editor/i18nHardcodedAudit.test.ts`), and enabled StarfallCSS budget/z-index/markup-duplicate checks plus the 84-check headless browser UI audit (`npm run audit:ui -- --require-browser`) in CI.

## [14.0.1] - 2026-12-24

Fixes `Analyze Project` stalling when the analysis worker inherits debugger inspect flags, restores complete `VBE7.DLL` type-library coverage (`LONG_PTR` and 16 additional VBA7 types), and hardens scalar type-library alias, library enum, and VBA standard-module diagnostics across Excel, Word, PowerPoint, and Access.

- **Prevent analysis worker debugger stalls in Analyze Project (#1898, #1899):** Spawn `AnalysisWorkerClient` with clean `execArgv: []` and stripped `NODE_OPTIONS` / `VSCODE_INSPECTOR_OPTIONS` so the background analysis worker never inherits `--inspect-brk` and hangs on `"Reading VBA modules..."`, and report `"Analyzing N module(s)..."` immediately as analysis begins.
- **Full `VBE7.DLL` type-library coverage and scalar alias diagnostics (#1900, #1901):** Updated `scripts/dump-library-type-names.py` to load Office's `VBE7.DLL` (`VBA 4.2`, 46 types) instead of legacy VB6 `VBA 6.0` (29 types), eliminating false `invalid-as-type-name` errors on `LONG_PTR`, `FormShowConstants`, `VbQueryClose`, `VBEGlobal`, `VBA.Global`, and VBA's built-in `RegExp`/`Match`/`MatchCollection`/`SubMatches`; added shared scalar `TKIND_ALIAS` and library enum handling (`VBA.LONG_PTR`, 23 `stdole` scalar aliases, `Office.MsoRGBType`, `stdole` enums, and all 16 VBA enums) across `New`, `Set`, `Is`, `For Each`, `Property Set`, 64-bit `longlong-narrowing`, scalar vs. array `ByRef` calls, dynamic array assignment, Access unreferenced-`Office` checks, and class member value facts; and rejected bare and `VBA.`-qualified VBA standard modules in `As`/`New` clauses with `Automation type not supported in Visual Basic`.

## [14.0.0] - 2026-12-24

Full StarfallCSS webview architecture migration, DRY abstractions across webview controllers and client scripts, automated lint/format/dead-code CI gates, systematic monolith decomposition under 1,200 lines, and `xlide_vbide` analyzer and UX parity across all 24 languages.

- **100% StarfallCSS migration across all 11 webviews (#1896):** Replaced all 6 legacy `assets/webview/*.css` stylesheets, `src/webview/styles.ts`, and inline `<style>` blocks with 16 modular `.sf.css` files built through `starfallcss@1.4.0` (`scripts/build-starfall.mjs`), backed by a single-source-of-truth VS Code theme token bridge (`src/webview/starfall/tokens.sf.css`, 114 tokens with 0 unused), 14 reusable `@macro`s + 9 `@template`s (`src/webview/starfall/primitives.sf.css`), `prefers-reduced-motion` fallbacks, strict `localResourceRoots: []`, nonce-pinned CSS delivery, and a 66-check headless Edge multi-theme (Dark, Light, High Contrast) LTR/RTL UI audit (`scripts/audit-starfall-ui.mjs`).
- **Full DRY webview abstractions and shared client runtime (#1896):** Added `renderStarfallWebviewHtml`, `renderWebviewMessagePageHtml`, serialized `bridgeWebviewMessages`, `bindWebviewLanguageRefresh` (with hidden-tab `renderDirty` deferral), `registerOwnedPanel`, and `createFormDesignerHost`; introduced `assets/webview/common.js` (`window.xlideWebview` with `readJson`, `createI18n`, `createStateStore`, `escapeHtml`, `restoreScroll`, `positionMenu`); replaced all brittle JS string-replacement localization and mustache placeholders with `<script type="application/json">` data islands; and fixed strict-CSP nested Power Query group indentation via `data-depth` rules.
- **Automated lint, format, dead-code, and documentation CI gates (#1896):** Added ESLint 10 (enforcing the pure `src/analyzer/` boundary and linting `assets/webview/**/*.js`), Stylelint 18, Prettier 3 (`npm run format:check` in CI), Knip dead-code and unused-export sweeping (`0` unused exports), `starfall check --strict` + `starfall format --check`, `llms.txt` index generation and freshness checks (`scripts/generate-llms-index.mjs`), and a `< 1,200`-line `.ts` / `< 1,000`-line `.sf.css` architectural ceiling test; cleaned up 232 obsolete dev docs, organized 164 benchmark scripts under `scripts/benchmarks/`, added `docs/vbe-to-xlide.md` and `user_guides/{power_query,localization}.md`, and excluded root dev/tooling configs from the packaged `.vsix`.
- **Systematic monolith decomposition (#1896):** Decomposed all 36 hand-written `>= 1,200`-line TypeScript monoliths across the extension UI, container engine, and analyzer into cohesive submodules with stable barrel entrypoints (including `pqEditorWebview`, `oforms/preview`, `oforms/markup`, `projectService`, `projectExplorer`, `agentTools`, `typeInference`, `arrays`, `declarations`, `excelObjectModel`, `ruleMetadata`, `mLanguage`, `accessVbaWriter`, `xlsxShapes`, `xlsx`, and 16 core analyzer rule/parser/index modules), while preserving 100% backwards-compatible `src/analyzer/index.ts` exports.
- **`xlide_vbide` analyzer and UX parity across all 24 languages (#1896):** Added `pasted-attribute` diagnostics and single/bulk removal quick fixes; forwarded `VB_UserMemId`, `VB_VarUserMemId`, `'@DefaultMember`, and `'@Enumerator` annotations into completions and `For Each` checks; added preferred `Declare '<var>' As <Type> in this procedure` quick fixes for `For` (including `Double` for floating-point bounds/steps and contextual keywords) and `For Each` loop variables; added East-Asian-width-aware **Align `As` keywords** formatting (`xlide.alignAsKeywords`); added Explorer module-row create commands (`New Module`, `New Class Module`, `New UserForm`), Smart Enter `omitNextLoopVariable` and `autoInsertOnErrorGoTo0` options (with labeled/colon-separated closer detection), confirmed **Reset All Settings** in Global Settings, **Export Project Reference Map** (`xlide.exportReferenceMap` in Markdown, Mermaid, JSON, and CSV), non-Latin UTF-8/ANSI sync regression coverage, and synchronized all 27 new UI/manifest strings across all 23 non-English locale packs.

## [13.0.0] - 2026-12-19

Full multi-language localization across the entire XLIDE VS Code extension UI, static VS Code manifest, and shared VBA and Power Query analyzer in **24 languages** (LTR and RTL), with live open-panel hot-reload, startup language auto-detection, and multi-script UI/UX hardening.

- **24 bundled languages across analyzer, runtime UI, and VS Code manifest (#1875, #1883, #1884, #1886, #1887):** Expanded XLIDE localization to 24 languages sorted A to Z by English language name (`bn` Bengali, `arz` Egyptian Arabic, `en` English, `fr` French, `de` German, `ha` Hausa, `he` Hebrew, `hi` Hindi, `id` Indonesian, `it` Italian, `ja` Japanese, `ko` Korean, `zh-cn` Mandarin Chinese Simplified, `zh-tw` Mandarin Chinese Traditional, `mr` Marathi, `pcm` Nigerian Pidgin, `pt-br` Portuguese, `ru` Russian, `es` Spanish, `ar` Standard Arabic, `sw` Swahili, `te` Telugu, `ur` Urdu, and `vi` Vietnamese), bundling 46 runtime JSON catalogs (`1,174` shared analyzer keys + `1,375` VS Code UI keys per locale) alongside `package.nls.json` and 23 `package.nls.<lang>.json` manifest bundles (`157` manifest keys covering Command Palette titles, VS Code Settings descriptions, custom editors, views, welcome text, and Chat Tool display names).
- **Full VS Code UI localization and startup language auto-detection (#1883):** Localized all 53 VS Code UI modules across the XLIDE sidebar, Power Query Editor, UserForm and VB6 Form Designers, Shape Editor, Global Settings, Project Analysis, Module Sync, Module Search, VBA Unit Tests and Test Results, Explorer and Outline trees, status bars, notifications, quick picks, dialogs, and code actions (`src/uiI18n.ts`), and added `vscode.env.language` auto-detection (including regional and legacy tag aliases) with English fallback for the first-run language picker.
- **RTL, Indic, Cyrillic, CJK, and dropdown alignment UI/UX hardening (#1885, #1886):** Emitted `<html lang dir="ltr|rtl">` across all 11 webviews; isolated VBA/M code editors, formula bars, regexes, Excel cell ranges, file paths, diffs, and split-pane resize sashes under RTL (`ar`, `arz`, `ur`, `he`); aligned all 24 language dropdown rows cleanly along the left edge with dynamic viewport clamping and keyboard scrolling in the sidebar; added script-tuned vertical line-height headroom for Devanagari, Bengali, Telugu, Nastaliq Urdu, Arabic, and Vietnamese diacritics; widened table columns for Cyrillic labels; and verified all 264 webview surface x language combinations in CI.
- **Live open-webview hot-reload, reserved-keyword CI guardrails, and non-English responsiveness (#1887):** Added post-catalog `onDidChangeUiLanguage` notifications with in-place `postMessage` updates for Power Query Editor and Form Designers and `vscode.setState()` draft/filter/selection/scroll preservation across all remaining panels so switching `xlide.language` mid-session updates open tabs live without losing unsaved edits or live Excel previews; locked reserved VBA/M keyword, brand, extension, setting-ID, and button-quote parity checks into CI; and switched active catalog lookups to `Map` tables with coalesced single-shot broadcasts for sub-millisecond warm hover and ~4 ms warm `ThisWorkbook.Sheets(1).` completion.

## [12.1.0] - 2026-12-19

Introduces localization support across the shared VBA and Power Query analyzer, ships a complete Japanese (`ja`) language pack, and adds language selection to the XLIDE sidebar, VS Code Settings, Global Settings, and a first-run startup picker.

- **Shared VBA and Power Query analyzer localization (#1875, #1876, #1877, #1878, #1879, #1880):** Added a pure TypeScript, host-agnostic localization runtime (`src/analyzer/i18n.ts`) with named `{placeholder}` interpolation, per-key English fallback, and `validateLocaleCatalog(...)` guardrails, and wired all 1,174 analyzer user-facing strings across VBA diagnostic rules, rule titles, quick fixes, structural hover labels, refactorings, and Power Query M diagnostics.
- **Japanese (`ja`) language pack and contribution guide (#1875, #1881):** Added `locales/ja.json` covering 100% of canonical analyzer message keys (validated automatically in CI) alongside `locales/README.md` documenting how to contribute and verify translations.
- **Sidebar language selector, `xlide.language` setting, and startup picker (#1875, #1881):** Added `xlide.language` (`en`, `ja`) in VS Code Settings, Global Settings, and the XLIDE sidebar Settings section; added the `XLIDE: Select Language` command and a non-blocking first-run language picker popup (with a "Don't show this again" option, contribution link, and localized AI-translation disclaimer); and propagated active locale catalogs to off-thread analysis workers with immediate live-diagnostic refresh.

## [12.0.6] - 2026-12-17

Preserves nested Power Query subgroups across workbook writebacks and renders nested subgroup hierarchies in both the XLIDE Explorer tree and the Power Query Editor.

- **Nested Power Query subgroup preservation and rendering (#1873):** Preserved `ParentId` / `ParentGroupId` and extra `QueryGroups` JSON fields verbatim across all Power Query writebacks, renames, and group edits; reparented child subgroups on parent group deletion; nested child `pqGroup` nodes under their parent group in the XLIDE Explorer tree; and rendered indented nested subgroups with subtree counts and `Parent / Child` group picker paths in the Power Query Editor.

## [12.0.5] - 2026-12-17

Fixes class module binary headers leaking `VERSION 1.0 CLASS` into the VBE code window, self-heals previously affected workbooks on import or save, eliminates the infinite import/export header-diff loop, and automatically initializes `vbaProject.bin` when importing into a document whose VBA project was stripped by Office.

- **Clean binary class headers & automatic self-healing (#1859, #1871):** Fixed `synthesizeClassHeader` to emit the real 8-line `[MS-OVBA]` binary stream header (`VB_Name`, `VB_Base`, `VB_GlobalNameSpace`, `VB_Creatable`, `VB_PredeclaredId`, `VB_Exposed`, `VB_TemplateDerived`, `VB_Customizable`) without the exported-file `VERSION 1.0 CLASS / BEGIN ... END` preamble, and added automatic header sanitization in `writeModule` and `buildImportModuleSyncPlan` (`Will repair class header`) so workbooks previously affected by `v10.0.0` through `v12.0.4` repair themselves on the next import or save.
- **Truthful import comparison and auto-initialized `vbaProject.bin` (#1859, #1871):** Import plans now compare against the real binary module stream and normalize `VERSION 1.0 CLASS`, `VB_Base`, `VB_TemplateDerived`, and `VB_Customizable` differences so `.cls` files (with or without `VERSION 1.0 CLASS`) reach `Unchanged` immediately after import. When importing into a macro-enabled document whose `vbaProject.bin` was stripped by Office after deleting all modules, XLIDE now automatically initializes `vbaProject.bin` before importing.
- **4-host binary VBA writer hardening (#1859, #1871):** Anchored `serializeProjectStream` immediately after `ID=` for empty PowerPoint VBA projects, updated `PROJECTwm` on add/rename/delete across Excel/Word/PowerPoint, synced `REC_MODULEPRIVATE` (`0x0028`) with `VB_Exposed` across CFB and Access, emitted the exact 6-byte `dir` stream terminator, fixed case-insensitive Access `dir`/`PROJECTwm`/`PROJECT`/`DirData` handling (including `AccessFormFixture.accdb`), and handled `Object =` lines in VB6 form headers.

## [12.0.4] - 2026-12-16

Eliminates Excel COM file locks during Power Query previews, highlights AI-agent Power Query edits in XLIDE Explorer without opening dirty untitled diff tabs, polishes the Power Query Editor layout and resizing UX, and enables VS Code Marketplace OIDC Trusted Publishing.

- **Lock-free Power Query previews and Office COM coordination (#1867):** Live Power Query previews and `xlide_previewQuery` now evaluate against a temporary shadow copy instead of opening the real workbook in Excel, release the COM session when the last Power Query Editor closes, and add Windows Running Object Table (ROT) multi-instance detection with `DisplayAlerts = 0` and immediate COM release in the Office write coordinator.
- **AI-agent Power Query review highlights in XLIDE Explorer (#1867):** Agent edits to Power Queries now highlight the modified query in the XLIDE tree with Review, Keep, and Revert actions (matching VBA module edits), remove the stray untitled `"let"` diff tab, and sync user edits, renames, and deletes with pending agent reviews.
- **Power Query Editor UI/UX polish and resizable surfaces (#1868):** Added standard grip-handle sashes (with persisted layout state) for the Queries sidebar, Query Settings sidebar, Formula Bar, and Diagnostics pane; fixed Queries sidebar alignment and indentation; elevated Formula Bar prominence; made clicking an Applied Step both load it into the Formula Bar and preview it; and hid the Explorer Power Query editor glyph until hover while clearing active highlights on editor close.
- **VS Code Marketplace OIDC Trusted Publishing and CI stability (#1869, #1866):** Added the `marketplace` OIDC Trusted Publishing job to `publish.yml` and cached first-pass formatting results in `vbaFormatterCorpus.test.ts` to prevent slow-runner timeouts.

## [12.0.3] - 2026-12-16

Expands the Power Query M standard library catalog to cover the full Excel runtime surface (eliminating false-positive unknown-member warnings) and hardens VBA import/export interoperability across all four Office hosts.

- **Full Excel Power Query M stdlib catalog (#1864):** Merged 329 additional Excel Power Query runtime members (219 functions including `DateTime.AddZone`, `DateTimeZone.FromText`, `DateTimeZone.ZoneHours`, `DateTime.ToRecord`, `Table.AddRankColumn`, and `BinaryFormat.*`, plus 110 constants/types including `Compression.Brotli`, `ByteOrder.*`, and `BufferMode.*`) into the M analyzer and language providers, eliminating false-positive `pq-unknown-stdlib-member` warnings while adding hover, completion, signature help, and argument-count diagnostics for the full Excel M surface.
- **Preserve editable `Attribute VB_*` headers on import (#1862):** Importing `.cls` / `.bas` files for normal `class` and `standard` modules now preserves explicit editable module attributes (`VB_PredeclaredId`, `VB_Exposed`, `VB_Description`, `VB_GlobalNameSpace`, `VB_Creatable`) across Excel, Word, PowerPoint, and Access without modifying structural/host attributes or document/UserForm modules, while keeping `'@...` Rubberduck annotations as highest precedence.
- **VBE export/import interoperability hardening (#1863):** Stripped leading UTF-8 BOMs (`\uFEFF`) on imported `.cls`/`.bas` headers, added strict UTF-8 decoding with Windows-1252 fallback for VBE-exported ANSI files, and ignored `Attribute VB_Base` header differences when comparing normal class modules during sync plans.

## [12.0.2] - 2026-12-16

Fixes class module `.cls` export headers for VBE and third-party tool compatibility, batches Office host coordination during multi-module imports, and automatically repairs `standard` <-> `class` module-kind mismatches on import across all four Office hosts.

- **Normal class `.cls` export preamble (#1859, #1860):** Exported normal class modules (`mod.type === 'class'`) now include the VBE `VERSION 1.0 CLASS / BEGIN / MultiUse = -1  'True / END` preamble (while keeping `ThisWorkbook`, worksheet, and other document modules without it), so VBE "Import File...", Rubberduck, and other VS Code extensions import them as class modules rather than standard modules.
- **Batch host coordination on `Import Modules` (#1859, #1860):** Multi-module imports now run inside a single coordinated close/reopen cycle when `xlide.officeIntegration.coordinationMode` is set to `closeTracked` or `closeForce` (instead of coordinating once per module).
- **Automatic `standard` <-> `class` kind-mismatch repair on import (#1859, #1860):** Importing a `.cls` over a module mistakenly stored as a `standard` module (or a `.bas` over a `class` module) now flags the mismatch and replaces the module under the correct kind across Excel, Word, PowerPoint, and Access without altering document or UserForm modules. Also updated `vite` to `8.4.4` (`GHSA-p4f5-76q4-ffq7`).

## [12.0.1] - 2026-12-15

Six comprehensive rounds of memory-leak, resource-leak, and VS Code Extension Host crash/hang hardening across the analyzer, binary parsers, Power Query engine, webviews, watchers, and Office COM/PowerShell bridges.

- **Extension Host, Webview, Process & Watcher Leak Prevention (#1852, #1853, #1854, #1855, #1856, #1857):**
  - Bounded long-lived caches across the analysis worker, web primed-file store, project file-change tracker, symbol/semantic token caches, merged host object model cache, VB6 form type table, and code-page decoder cache, and ensured eviction/disposal paths release timers, listeners, and authorization entries.
  - Hardened PowerShell/COM workers (including Power Query live preview and test host modal watcher) to bind spawned `EXCEL.EXE` processes to kill-on-close Windows Job Objects, release COM objects deterministically, and clamp preview row limits.
  - Prevented unhandled rejections and disposal races across webviews (including Module Sync clipboard writes), tree/explorer commands, and file system watchers.
- **Analyzer Stack-Overflow, ReDoS, Infinite-Loop & OOM Hardening (#1852, #1853, #1854, #1855, #1856, #1857):**
  - Converted deep recursion in AST expression walks, Power Query dependency graph analysis, constant evaluation, and dataflow chains to iterative or depth-guarded traversals, and eliminated exponential blowups on cyclic UDTs and unresolved `Const` DAGs.
  - Replaced backtracking `Like` regexes (including `#If ... Like ...` conditional compilation) with linear-memory DP matching, escaped dynamic `RegExp` patterns for bracketed VBA identifiers and XML IDs, capped `Replace` and fixed-length `String * N` allocations, and fixed unclosed-parenthesis loop resets.
  - Eliminated V8 variadic argument-spread (`push(...arr)`, `splice(..., ...lines)`, `Math.max(...arr)`) stack-overflow risks on large modules, diffs, project indexes, and Access tables.
- **Binary Container & XML Parser Hardening (#1852, #1853, #1854, #1855, #1856, #1857):**
  - Capped `inflateRaw` pre-allocations and deflate bomb output sizes, rejected malformed MS-OVBA chunks, CFB DIFAT cycles, out-of-bounds Access page slots and zero-length OForms site runs, deep VB6 `.frm` nesting, out-of-range XML numeric entities, and unclosed OOXML tags, and updated `semver` to `7.8.6` (`GHSA-rfgr-cjwv-66j6`).

## [12.0.0] - 2026-12-14

Introduces full **Power Query (M)** support for Excel workbooks (Explorer tree, XLIDE Outline, modal Power Query Editor with live previews, M IntelliSense, M static analysis, database connectors, and agent tools), alongside 13 rounds of live Office 16.0 VBE Oracle-verified VBA analyzer fixes and wide-ranging stability, performance, and 4-host Office parity improvements.

- **Power Query Explorer, Modal Editor, Outline, and M Language Support (#1816, #1818, #1819, #1820, #1826, #1827, #1828):**
  - Browse Excel workbook Power Queries (including query groups/folders) directly in the XLIDE Explorer tree and inspect applied steps in **XLIDE Outline**.
  - Open any query in the modal **Power Query Editor** with an interactive Applied Steps sidebar, formula bar, Query Settings panel, rename/duplicate/delete/reorder actions, and a **Query Excel** live preview powered by a warm Excel COM worker (plus local preview and database connector wizard for SQL Server, SQLite, PostgreSQL, MySQL, Oracle, OData, and ODBC).
  - Edit raw `.pq` M code via the `xlide-pq` virtual filesystem with full Power Query M syntax highlighting, completion, hover, signature help, go-to-definition, document symbols, formatting, proactive workspace static analysis with quick fixes (such as unused step detection), and Power Query agent/MCP tools.
- **VBE Oracle-Verified VBA Analyzer Correctness (Rounds 1 through 13) (#1804, #1805, #1806, #1807, #1808, #1809, #1810, #1836, #1839, #1840, #1841, #1843, #1848, #1849, #1850):**
  - Verified dozens of compile-time and runtime edge cases directly against live Office 16.0 VBE across Excel, Word, PowerPoint, and Access: bare expression calls missing required arguments (#1803), `#If` conditional compilation, `Implements` interface member and `Property Get`/`Let`/`Set` signature validation, `With` scalar/array targets, `For` / `For Each` loop types and banker's-rounded integer bounds (#1842), `Case Is` reversed operators, `TypeOf ... Is` missing library references, `Const` and `Enum` expressions, `Null`/error/Variant coercions, locked arrays, file I/O statements, procedure labels, and dataflow/straight-line value tracking.
- **Binary Engine, Editor Providers, UI/UX, and 4-Host Parity Hardening (#1813, #1814, #1815, #1821, #1822, #1823, #1824, #1825, #1830, #1831, #1832, #1833, #1834, #1835, #1845, #1846, #1847):**
  - Ignored the outer `Size` field on `REFERENCEPROJECT` (`0x000E`) `dir` stream records when reading VBA projects so MBCS/cp932 project paths load without truncation (#1846, pyOpenVBA#716).
  - Hover tooltips now show array bounds and `()` suffixes on VBA array variables (#1829, #1831).
  - Hardened completion, hover, signature help, navigation, formatter, refactorings, quick fixes, UserForm/VB6 form and shape designers, Module Search, Outline, Status Bar, Sidebar, Git compare, PowerShell quoting, VFS/worker caching, and Excel/Word/PowerPoint/Access container parity.

## [11.6.1] - 2026-12-11

Adds verified `VBE7.DLL` parameter data types to built-in VBA runtime signatures and enables deterministic enum and runtime argument type linting.

- **Verified `VBE7.DLL` parameter types in Signature Help and Hover (#1801):** Updated built-in VBA runtime signatures (`MsgBox`, `InputBox`, `Left`/`Right`/`Mid`, `RGB`, `DateSerial`, `DateAdd`, `Sin`/`Cos`/`Tan`/`Sqr`/`Exp`/`Log`, `Round`, `Chr`, `PV`/`FV`/`Pmt`, `EOF`/`LOF`/`Seek`, `Choose`, `InStrRev`, `MonthName`, `WeekdayName`, and related runtime built-ins) with their exact COM type library parameter data types.
- **Deterministic enum and runtime argument type linting (#1801):** Known VBA runtime, host, and project `Enum` types now validate against their underlying `Long` storage type across call arguments (such as `MsgBox "hi", "not-buttons"`), assignments, and optional parameter defaults, while preserving specialized Excel COM error rules and deduplicating `Long` overflow diagnostics.

## [11.6.0] - 2026-12-10

Adds a dedicated **XLIDE Outline** view, official VS Code Codicon-matched member kind icons with color-coded padlock visibility overlays, vertically left-aligned Explorer member names, `By Visibility` sorting, parameter modifier details, deeper auto-scroll, and an `empty-string-literal` analyzer rule.

- **Dedicated XLIDE Outline view (`xlide.outline`) (#1791, #1795, #1800):** Added an **XLIDE Outline** tree view in the Explorer sidebar so active VBA modules across Excel, Word, PowerPoint, Access, VB6, and standalone `.bas`/`.cls`/`.frm` files display the exact same member-kind glyphs and color-coded visibility padlocks as the XLIDE Explorer tree (VS Code's built-in Outline `DocumentSymbol` API does not support custom SVGs or overlay badges). Includes **Sort Outline...** (`xlide.outline.sort`: `code`, `name`, `kind`, `visibility`), **Follow Cursor** (`xlide.outline.followCursor`), an opt-out auto-expand/collapse accordion on cursor follow (`xlide.outline.autoExpandCollapse`, on by default), and deeper lookahead auto-scrolling in both **XLIDE Outline** and the **XLIDE Explorer** tree.
- **Official Codicon base glyphs, color-coded visibility padlocks, left-aligned Explorer names, and visibility sorting (#1791, #1795, #1797, #1799):** Added dark and light SVG icons built on official Microsoft VS Code Codicon paths (`symbol-method` for `Sub`, italic `fx` for `Function` and `Declare Function`, `symbol-property` wrench, `symbol-constant`, `symbol-enum`, `symbol-structure`, `symbol-field`, and `symbol-event`) overlaid with color-coded visibility padlocks (`Public` green unlocked padlock, `Friend` amber padlock with heart, `Private` red closed padlock). Removed `Sub` / `Function` / `Property` / `Const` / `Enum` / `Type` prefixes from Explorer member rows so names left-align vertically (showing `Get`/`Let`/`Set` on the right for properties and full `<Visibility> <Kind> <Name> (line N)` in tooltips), and added `visibility` (`Public`, `Friend`, then `Private`) to `xlide.explorer.memberSort` and **Sort Members**.
- **Outline visibility and parameter modifier details (#1791, #1797, #1800):** Both **XLIDE Outline** and VS Code's built-in **Outline** now show effective `Public` / `Friend` / `Private` visibility on module-level declarations, plus `ByVal`, `ByRef` (explicit and implicit default), `Optional`, `ParamArray`, array `()` suffixes, and default values on parameters (and array `()` suffixes on variables and UDT fields).
- **Empty string literal rule (`empty-string-literal`) and `vbNullString` in `XlideAssert` (#1796):** Added the `empty-string-literal` static analysis rule with a quick fix to replace `""` with `vbNullString` (plus Rubberduck `'@Ignore EmptyStringLiteral` suppression support), and updated `XlideAssert` to use `vbNullString`.

## [11.5.0] - 2026-12-10

Adds editing support for linked exported VBA files with full Office IntelliSense and toggleable auto-import on save, plus an `unused-label` dead-code rule with quick fix.

- **Linked export-folder editing and auto-import on save (#1790, #1792):** Exported `.bas`, `.cls`, and `.frm` files inside a project's configured `exportFolder` now resolve directly to their owning Excel, Word, PowerPoint, or Access project without needing a `.vbp` file, providing full Office host IntelliSense, cross-module navigation, diagnostics, and canonical casing alongside native Git diffs and search. Added **XLIDE: Import Current File into Office Project** (`xlide.importCurrentFileToProject`) and an opt-in `autoImportOnSave` setting with a status bar toggle (`xlide.toggleAutoImportOnSave`), `.xlideignore` enforcement, and external-drift detection.
- **Unused line label dead-code rule (`unused-label`) (#1793):** Reports lingering named line labels (`Done:`, `L1$:`) that no `GoTo`, `GoSub`, `Resume`, `On Error GoTo`, `On Local Error GoTo`, `On ... GoTo`, or `On ... GoSub` in the same procedure targets as faded informational diagnostics (`tag: 'unnecessary'`), while leaving numeric line numbers alone for `Erl` and implicit line-number jumps and respecting `#If` branches. Includes a preferred `Remove unused label '<name>'` quick fix, Rubberduck `'@Ignore LineLabelNotUsed` / `'@IgnoreModule LineLabelNotUsed` support, and label-reference fixes for single-line `If ... On n GoTo`, `If ... On Local Error GoTo 0/-1`, and type-suffixed targets (`GoTo L1$`).

## [11.4.0] - 2026-12-10

Module export and import now honor Rubberduck `'@Folder` annotations by default, alongside faster editor responsiveness for hover, signature help, canonical casing, and completion.

- **Rubberduck `'@Folder` export and import (#1786, #1788):** Module export and import now default to `folderLayout: "folders"`, mirroring `'@Folder("Core.Util")` (and lenient forms like `'@Folder(Core)`) into nested subfolders while keeping unannotated modules flat at the root. A `Folder layout` selector (`By @Folder Annotation` / `Flat (Single Folder)`) is persisted in `<project>.xlide_settings.json` and exposed on `xlide_exportModules` and `xlide_importModules`. `trueUp` export cleans up moved files and prunes empty directories, and import detects duplicate module names across subfolders and asks whether to adjust `'@Folder` annotations when a file's disk subfolder differs from its annotation.
- **Completion and Modules panel improvements (#1784, #1785):** Background project-index warming no longer starves during continuous typing; `Public Enum` declarations on Class, Document, and UserForm modules now appear in dot-member completion with distinct `Constant`, `Enum`, and `EnumMember` icons; and module-level `Const` declarations are now listed in the Modules panel.
- **Editor hover, signature help, and canonical-case speedups (#1787):** Added a synchronous ready-context fast path for hover and signature help (including VB6 `file:` documents), an O(1) single-line hover pre-gate before full-module parsing, memoized static project projections and generation-keyed derived `EditorProjectContext`, and preserved cross-module and host context during canonical-case passes after edits.

## [11.3.0] - 2026-12-09

XLIDE now supports `.xlideignore` files (following `.gitignore` semantics) to hide files and folders from the XLIDE tree and block XLIDE agent tools from interacting with them.

- Supports comments (`#`), blank lines, wildcards (`*`, `?`, `[...]`, `**`), leading/middle `/` anchoring, trailing `/` directory-only rules, `!` negation, nested `.xlideignore` precedence, and Windows case-insensitive path matching with `..` normalization.
- Hides matching files and folders from the XLIDE Explorer tree, XLIDE Sidebar, Open Target status bar, VB6 project locator, smoke test discovery, and external `.vbref.xml` documentation metadata, refreshing automatically when any `.xlideignore` file is created, edited, or deleted.
- Refuses all XLIDE agent tools (both VS Code `languageModelTools` and XLIDE's built-in MCP server) when targeting a file or folder (including `exportFolder` and `importFolder`) matched by `.xlideignore`, and omits ignored projects from `xlide_listProjects`.

## [11.2.22] - 2026-12-08

Rubberduck annotations now have fallback hover/completion docs, hover cards, comment completion, syntax highlighting, test discovery, and a quick fix to delete unused Private procedures.

- `'@Description`, `'@VariableDescription`, and `'@ModuleDescription` provide fallback hover and completion documentation when no `'''` XML doc comment is present (#1780).
- Hovering any recognized Rubberduck annotation (`'@EntryPoint`, `'@Folder`, `'@Description`, `'@Ignore`, `'@TestMethod`, etc.) or XLIDE directive (`' @xlide-analysis-*`, `' @xlide-test*`) shows a markdown hover card; typing `'@` in a comment completes all supported annotations and directives (plus inspection names after `'@Ignore ` / `'@IgnoreModule `) (#1780).
- Single-apostrophe `'@AnnotationName` tokens are highlighted distinctly in the VBA grammar (#1780).
- `unused-procedure` now offers `Remove unused procedure '<name>'` (removing attached comments) alongside `Mark '<name>' as '@EntryPoint` (#1780).
- The VBA test runner now discovers Rubberduck's `'@TestMethod` / `'@TestMethod("Category")` and `'@IgnoreTest("Reason")` annotations, and keeps `Private` test/lifecycle procedures quiet for `unused-procedure` (#1780).

## [11.2.21] - 2026-12-08

Rubberduck's `'@EntryPoint`, host-called attribute annotations, and `'@Ignore` / `'@IgnoreModule` annotations are now honored by dead-code analysis and doc comments.

- `Private` procedures annotated with Rubberduck's `'@EntryPoint`, `'@ExcelHotkey`, `'@DefaultMember`, or `'@Enumerator` in the comment/blank lines above their header (including when stacked with `'@Description` or `'''` doc comments) no longer report `unused-procedure` (#1778, xlide_vbide#300).
- `unused-procedure` now offers a `Mark '<name>' as '@EntryPoint` quick fix (#1778).
- `'''` XML doc comments and refactoring attachment (`attachedCommentsStart`) now treat Rubberduck member annotations as transparent while keeping module annotations (`'@Folder`, `'@PredeclaredId`, etc.) as module-header boundaries (#1778).
- Rubberduck's `'@Ignore` and `'@IgnoreModule` annotations now suppress direct XLIDE equivalents (`ProcedureNotUsed`, `VariableNotUsed`, `ConstantNotUsed`, `UnreachableCode`, `OptionExplicit`) while silently ignoring unknown Rubberduck inspection names (#1778).
- Added a Rubberduck Acknowledgements section to `README.md` (#1778).

## [11.2.20] - 2026-12-07

XLIDE's bundled agent tools now work when GitHub Copilot runs through the
Copilot SDK / Agent Host.

- Expose XLIDE's bundled `xlide_*` tools through a built-in loopback
  Streamable HTTP MCP server registered via VS Code's
  `mcpServerDefinitionProviders` API (`xlide.agentTools`), authenticated
  with a per-window bearer token and Host check. Agents running outside the
  extension host in the Copilot SDK host can now invoke the same in-window
  tools — with write diffs, Keep / Revert, Office host coordination, and
  outside-workspace read confirmation — without installing anything extra.
- Keep `languageModelTools` registered alongside the MCP server provider so
  older VS Code releases (`1.95.0`–`1.100.x`) continue to work unchanged.

## [11.2.19] - 2026-12-06

An edit that adds a call to another module's procedure no longer makes the
analysis worker check every module again.

- After an edit in a procedure body that mentions a name the module did
  not mention before, such as a call to another module's function, the
  other modules keep their last answers, as they do after any other body
  edit. On a 120-module project the pass after such an edit took 0.2 s,
  where it took 8.6 s. The worker counted which modules mention each name,
  and no rule has read that count (#1771, issue #1770).

## [11.2.18] - 2026-12-06

Access forms and reports are read and written as Access writes them, a
hunt over the Access surfaces removed findings the VBE does not make, and
the analysis worker does far less work after an edit.

- A form control whose name differs only in case from its TypeInfo entry
  is the control. It was typed as a field of the record source, so every
  member access on it was refused, and passing it to a TextBox parameter
  was a type mismatch (#1760, issue #1759).
- A bound form's TypeInfo is written as Access writes it after a control
  is added, renamed or removed. The record source's fields were dropped,
  and then `Me.Amount` was refused. A field keeps the name Access stored,
  `Unit Price` with its space (#1762, #1764).
- A report's drawing methods compile as the VBE compiles them:
  `Me.Line (0, 0)-(100, 100), vbRed, BF`, `Me.Circle Step(1, 1), 5`,
  `Me.PSet (1, 1)`, `Me.Scale (0, 0)-(10, 10)` and `Me.Print "x";`, in
  every host through a late-bound Object too. The forms the VBE refuses
  are reported as its Syntax error, among them `Me.Circle (1, 1)` with no
  radius (#1762, #1764).
- A property that takes an argument is called with it:
  `ListBox.Selected(0)`, `Module.ProcStartLine(name, kind)` and 413 more
  from the Excel, Word, PowerPoint, Access, Office and DAO libraries. A
  bare `l.Selected` is Argument not optional (#1762).
- `Me("txtName").Value` in an Access form indexes its controls, and is no
  longer Method or data member not found (#1762).
- A new Access database references no Office library, so `msoTrue` and
  `Dim fd As FileDialog` are refused there, as Access refuses them, while
  `Application.FileDialog(3).Title` compiles (#1762).
- A module's findings follow an edit in another module that removes a
  Property Let, turns it into a Set or changes what it takes, writes one of
  its public variables, or changes anything else another module sees. The
  analysis worker kept the last answer until the module's own text changed
  (#1765, issue #1761).
- After an edit the analysis worker parses only the modules that changed,
  and when the edit changes nothing another module sees, such as a line
  in a procedure body, the other modules keep their last answers. On a
  240-module project a pass after such an edit took 0.2 s, where it took
  2.5 s (#1767, #1768, issues #1763 and #1766).

## [11.2.17] - 2026-12-05

Four findings the VBE does not make are gone, and type-declaration
characters on calls are checked the way the VBE checks them.

- An Access control passes to a parameter, and is set to a variable,
  declared `As Control`. A TextBox, a ComboBox or any other control class
  was reported as the wrong type there, and a Control could not go back
  into a TextBox (#1753, issue #1750).
- A procedure whose header is written in each arm of an `#If` block, with
  one body after `#End If`, is declared whichever arm is live. With the
  `#Else` or an `#ElseIf` arm live, every use of it was reported as
  undeclared. Its signature is taken from the live header (#1754,
  issue #1751).
- `n = F#(1, 2)` is a call, and no longer Argument not optional. The
  arguments of `F#(...)`, `L&(...)` and the like are counted through the
  character, and a character that names another type than the Function
  returns is reported as Type-declaration character does not match
  declared data type, as the VBE reports it (#1756, issue #1752).
- `c.Controls(0).Caption` on an Access Control is no longer reported.
  `Children.Item` is typed As Object with no class named, so the indexed
  control is late bound and Access compiles it (#1757, issue #1755).

## [11.2.16] - 2026-12-05

A bang access after an operator is read as a member access, hover shows
how each parameter is passed, and the analysis worker holds far less
memory on a large project.

- `"x" & rst!Field1`, `1 + c!Key`, `If "x" = rst!Field1` and the like are
  no longer reported. A name before or after `!` was taken as the object
  read whole when an operator came first: a DAO Recordset, a Collection,
  an Object holding a Dictionary or a Collection, and Excel's Names. The
  VBE compiles all of them (#1745, issue #1743).
- Hover on a procedure shows each parameter as its declaration wrote it,
  with `ByVal` or `ByRef`. In the declaring module it also dropped
  `Optional`, the default, `ParamArray` and an array's `()` (#1749,
  issue #1748).
- The analysis worker keeps the project options of the 16 modules it
  analyzed last and rebuilds others when asked. It kept one for every
  module, which grew with the square of the module count: after a full
  pass over 300 modules it now retains 146 MB, where it held 920 MB
  (#1746, issue #1744).

## [11.2.15] - 2026-12-04

An Access module knows the names Access gives it: every member of
Application by its bare name, and every constant of the library. Both were
reported by mindflux.

- `DLookup`, `Nz`, `CurrentDb`, `SysCmd`, `TempVars` and the rest of
  Application's 156 members are offered, described on hover, given a call
  tip and coloured when written bare in an Access module. Only nine names
  were known that way before (#1738, issue #1735).
- `acDataErrContinue`, `acDeleteOK`, `acFormatRTF`, `A_FORM` and the other
  constants of Access's Constants and OldConstants modules are names. They
  were underlined as not defined and not offered (#1740, issue #1736).
- A constant the type library hides compiles, so it is known and is not
  proposed: 133 more in Access, such as `acDataAccessPage`, and 9 in
  PowerPoint, such as `ppSaveAsHTML` (#1740).
- Excel's `xlPivotTableVersion16` to `18`, `xlStable` and `xlLatest` are
  known, and `xlDialogPivotDefaultLayout` is 1361 (#1740).
- In every host, a bare method of the application written without
  parentheses has its arguments counted, as the VBE counts them: `Echo`,
  `SetOption "a"`, `v = DLookup`, `Calculate 1`, `InchesToPoints 1, 2`
  (#1738).
- Completion no longer proposes a bare name the library hides, such as
  `Assistant` or `ActiveDialog` (#1738).
- minimatch is past a new advisory (#1739).

## [11.2.14] - 2026-12-03

An expression with a part missing is reported wherever the VBE refuses it.

- An operator with nothing after it is an error before the end of its
  statement, a colon, `)`, a comma, `Then`, `To`, `Step` or `Else`:
  `n = 1 +`, `If n > Then`, `n = Abs(1 +)`, `For i = 1 + To 3`. A trailing
  `+` or `-` was not reported before, nor was any operator on an `If`,
  `For`, `While`, `Do`, `Loop`, `Select Case` or `With` line (#1733,
  issue #1732).
- So is an operator with nothing before it, `n = (* 1)`, and a line that
  tests or names nothing: `If Then`, `With`, `Select Case`, `Case`.
- The same in a Const's value, an array's bound and an Optional's default:
  `Const K = 1 +`, `Dim a(1 To 3 *)`.
- No longer reported, as the VBE compiles them: `If n = 1 GoTo Done` with
  no `Then`, `Case = 3`, `Go To Done` in two words, and a `^` type
  character that ends a statement, `Debug.Print big^`.

## [11.2.13] - 2026-12-03

Quick fixes that leave code the VBE compiles, and more findings that say
what the VBE says.

- A name after a type where a type is named, as in `New Collection.Count` or
  `Dim x As Collection.Count`, gets the VBE's error. It was reported as a
  missing library. After a library class or Enum it is "Type mismatch",
  after a VBA module "Automation type not supported in Visual Basic", and
  after a type of the project "User-defined type not defined" (#1727, #1728,
  issue #1720).
- Quick fixes:
  - "Add Set" writes `Set` before the assignment, after `Then`, `Else`, a
    colon, a label or a line number (#1729, issue #1722);
  - the parentheses fixes close at the end of a continued argument list, and
    before an `Else` or a colon (#1729, #1730, issue #1723);
  - "Insert 'End Sub'", `End Type` and `End Enum` go where the block ends,
    not to the end of the module (#1729, issue #1724);
  - "Split declaration initializer" writes `Set` for an object (#1729,
    issue #1725);
  - "Declare ... in this procedure" stays inside a procedure written on one
    line (#1730);
  - the fix that swaps a wrong procedure closer is offered in the editor
    (#1730).
- A call that needs parentheses is reported as that inside a one-line If,
  with its fix, and in a condition such as `If Twice 3 > 2 Then` (#1730,
  issue #1726).
- `End Function` closing a Sub, or `End Sub` a Function, is an error, as the
  VBE refuses it. A Property takes any procedure closer and stays a warning
  (#1730).
- A variable declared in both arms of `#If` and never used is an unused
  variable, not one assigned and never read (#1730).
- No longer reported: `Else` after a Print list in a one-line If (#1729).
- glob, minimatch and cross-spawn are past their new advisories (#1721).

## [11.2.12] - 2026-11-28

A host running inside 32-bit Office can tell the analyzer so.

- The analysis worker takes the host's compiler constants, on `seed` and on
  an `analyze` with no project. With `{ Win64: 0 }` a Declare without
  `PtrSafe` is no longer reported, in either arm of `#If Win64`. A project
  constant named `Win64` still turns `#If Win64` off and nothing else, as it
  does in the VBE (#1713, issue #1712).
- Each release is also uploaded to Open VSX, for VSCodium and the other
  builds of VS Code that install from there (#1704).

## [11.2.11] - 2026-11-17

More compile errors reported as the VBE reports them, ActiveX controls known
in more files, and colour fixes. Sam (@swsammy) contributed nearly all of it,
and Erik Fernandes (@BlenderStick) the export path fix.

- A relative `exportFolder` in `.xlide_settings.json` is read against the
  project's folder, for export, import and preview (#1694).
- ActiveX controls are known in more files (issue #1555):
  - on a sheet of an .xls, .xla, .xlt or .xlsb workbook (#1675, #1676);
  - on a slide of a presentation saved after a VBA edit while ActiveX was
    disabled (#1677).
- An .xlsm sheet's module takes its Worksheet members bare (#1649).
- Statements the VBE refuses are now reported:
  - a block header without one of its parts (#1672);
  - End, Stop, Error and On statements in a wrong shape (#1671);
  - file statements in a wrong shape, such as `Print #f` and
    `Name "a" "b"` (#1674);
  - `DefDec`, and a Declare without `Lib` after its name (#1673);
  - wrong arguments to Beep, Randomize, Reset, Load and Unload (#1668);
  - an operand its statement refuses (#1692), a ReDim target without bounds
    (#1691) and an Erase of one element of an array (#1690).
- A call with too few arguments is "Argument not optional" (#1667), and a
  statement that calls a control gets the VBE's message (#1650).
- No longer reported, as the VBE compiles them: the Date statement under
  Option Explicit (#1664), a Collection into a Variant member or element
  (#1666), and stdole's `LoadPicture`, `SavePicture` and constants (#1665).
- Colour as the VBE does:
  - a Type field named like a keyword as a name (#1657);
  - `Static Public Sub` like `Public Static Sub` (#1660);
  - `Xor`, `Eqv`, `Imp`, `Mod` and `Like` in a directive as operators (#1658);
  - `Rem` after a number's `!` suffix or trailing dot as a comment (#1659).
- Long lines of `[`, blanks, `True(` or `CInt(` are coloured in linear time
  (#1661, #1663).

## [11.2.10] - 2026-11-07

Three more colour and indentation fixes, all measured by Sam (@swsammy).

- `Print` and `Assert` after `Debug.` are coloured as keywords, as the VBE
  shows them in every host. Other names after a dot stay members (#1645,
  issue #1642).
- The types, `New`, the operator words and dates have scopes every one of 40
  measured themes colours. `And` and `New` were plain text in Dark+ and
  Light+, and dates in 15 themes. Dates now take a number's colour (#1646,
  issue #1643).
- Enter and Reindent Lines read a line number before a block statement, as
  in `20 If x Then` and `60 End If`. Format Document already did (#1647,
  issue #1644).

## [11.2.9] - 2026-11-05

Colours that match the VBE's, referenced VBA projects checked further and
offered in completion, and two editor fixes. Sam (@swsammy) contributed or
measured all of it.

- Colour as the VBE does, in every host:
  - `Width #` and `Reset` as names (#1611, issue #1610).
  - `True`, `False`, `Nothing`, `Null` and `Empty` as keywords, in code and in
    `#If`, `#ElseIf` and `#Const` lines (#1612, #1613).
  - `End Sub`, `End Function`, `End Property`, `End Type` and `End Enum` after a
    colon as closers (#1627, issue #1614).
  - `Rem` glued to a number, as the VBE stores `b = 1 Rem n`, as a comment
    (#1628, issue #1615).
  - `Then`, `And`, `Or`, `Not` and `Is` in a directive as keywords (#1629, issue
    #1616).
  - `Me`, the `vb` and `xl` constants, and `Date`, `Object`, `String`, `Seek`
    and `Input` as values or calls as names; `As String`, `Seek #1, 1` and
    `Input #1, x` keep their keyword colours (#1630, issue #1617).
  - The conversions (`CStr`, `CLng` and the rest), `LBound`, `UBound`, `Debug`,
    and `Len` in `Open ... Len =` as keywords (#1633, issue #1618).
- A Type field named like a block word, `Next As Long`, no longer moves the
  indentation, and Smart Enter inserts no closer after one (#1631, issue
  #1619).
- The `.` Smart Enter and the With snippet put on a With body line goes when
  the line is left with nothing after it (#1632, issue #1620).
- Behind a referenced project XLIDE could not read, a bare name or call is left
  unjudged, and the project's own name is accepted before a dot (#1634, issue
  #1621).
- Completion and hover offer a referenced project's exposed class members:
  `w.`, `w.Child.` and a default instance's `Solo.` (#1635, issue #1622).
- Referenced classes are checked further (issue #1623): through a default
  member, `ws(1).Nope` (#1636); through a function, `ProbeLibrary.NewWidget().
  Nope` (#1637); a member of a referenced Enum's variable (#1638); a private
  class in brackets, a qualified default instance in a With block, and an
  `Implements` missing members (#1639, #1640).

## [11.2.8] - 2026-11-05

The XLIDE tree follows a sheet's shapes after a save from outside.

- Redraw the Sheets folder when a save from outside XLIDE changes a sheet's
  shapes. A sheet with its first shape moves out of Sheets With No Code or
  Shapes with a row that opens, a sheet's module row gets its Shapes folder,
  and a sheet that loses its last shape moves back. A save that changes only
  code still reads no shapes and redraws nothing (#1625, issue #1624).

## [11.2.7] - 2026-11-04

Referenced VBA projects checked as the VBE checks them, and names outside ASCII
read as names. Sam (@swsammy) contributed or measured all of it.

- Report a referenced project's exposed class used with New or as a value:
  `New ProbeLibrary.Widget`, `v = ProbeLibrary.Widget` and `v = Widget`, in
  block headers too. The type after `TypeOf ... Is` stays a type when the
  operand calls, indexes, uses `!` or has a member named `Is`, and on a Do
  block's closing line. A bare name follows reference order, and is left
  unjudged where an unread library before it might have it (#1606, issue #1602
  from Sam's #1599).
- Check the members of a referenced class instance: `w.Nope`, a Friend or
  Private member, an event, and chains such as `w.Child.Nope`, in With blocks
  and through a default instance. Completion and hover do not offer these
  members yet (#1607, issue #1603 from Sam's #1600).
- Recognize a referenced project's Public Enums, so `ProbeLibrary.WidgetColor`,
  `wcRed` and `ServiceKind.skOne` no longer get false errors, and a missing
  member of one is reported (#1598, contributed by Sam).
- Resolve a referenced type split by a line continuation (#1596, contributed
  by Sam), and keep the work of many references to one project bounded (#1597,
  contributed by Sam).
- Colour a name outside ASCII as one name and read it as one word: `Sub 名前()`
  colours `Sub` as a keyword, and `Ünïcödé` is one word to suggestions,
  occurrence highlighting and Expand Selection (#1605, issue #1604 from Sam's
  #1601).
- Indent after block names outside ASCII, and read a keyword joined to such a
  letter as a name, so `If ÉRem > 1 Then` indents and `Nexté = 2` stays where it
  is (#1592, contributed by Sam, and #1594).
- Leave the line after a procedure, Type or Enum closed on its own line where
  it is, such as `Public Sub Delete(): End Sub`, and indent after `Do: x = 1`,
  on Enter and on Reindent Lines (#1608, contributed by Sam).
- Colour `Rem` after a statement, label or line number as a comment, and end a
  directive's colour at its own colon, as in `#Else: Rem note` (#1591,
  contributed by Sam).
- Offer no general list after a finished bracketed type name, such as
  `Dim t As [Long] ` (#1595, contributed by Sam).

## [11.2.6] - 2026-11-02

Faster typing in modules with nested If blocks, class module handlers in
completion, and indentation and colouring that read a line as code. Sam
(@swsammy) contributed all of it.

- Keep typing inside a procedure fast in a module with nested If blocks. Each
  level of nesting doubled the work of the parse after a keystroke. In a
  4,376-line class, the first suggestion row was ready about 62 ms after a
  key, down from about 200 ms (#1586, contributed by Sam).
- Offer `Class_Initialize` and `Class_Terminate` at module level in a class
  module, beside the keywords and identifiers, in every host. A handler the
  class already has is not offered (#1587, contributed by Sam).
- Read only code in the indentation rules, on Enter and on Reindent Lines. A
  `Then` in a comment or a string no longer indents the next line, and neither
  does a line that closes the block it opens, such as `Else: End If` or
  `For Each ws In Worksheets: Next` (#1588, contributed by Sam).
- Colour `Line Input #`, `Width #`, `Name ... As` and `Reset` as keywords where
  a statement can start. A bare call to your own `Reset` is coloured as the
  statement too (#1589, contributed by Sam).

## [11.2.5] - 2026-11-02

Folding that follows VBA's blocks, colouring by where a word stands, and
indentation that holds on Reindent Lines. Sam (@swsammy) contributed or
measured all of it.

- Fold If, loop, With, Select Case and #If blocks from their header to their
  closer, however the code is indented, and read `Next j, i` and a block
  opened after other statements. ElseIf, Else, Case, #ElseIf and #Else arms
  fold up to the next arm. Indented lines that are no block still fold. Under
  `editor.foldingStrategy` `indentation`, VS Code ignores this (#1583, issue
  #1576 from Sam).
- Colour every name after a dot or `!` as a member, whatever it is spelled
  like: `rng.End`, `wb.Close`, `Debug.Print`, `rs!Date` and `re.Replace`.
  `VBA.Len` and `Excel.xlUp` are members too (#1581, issue #1574 from Sam).
- Colour a word that is a keyword only in its statement by where it stands:
  `Output` in `Open p For Output As #1` and `Text` in `Option Compare Text`
  are keywords, and a variable named `Step` or a label named `Error` is a
  name (#1584, issue #1575 from Sam).
- Colour `Sub`, `Function` and `Property` in an Exit statement as keywords
  (#1578, contributed by Sam).
- Indent after Else, ElseIf and Case on Reindent Lines and when pasting, as
  Enter does, and after an arm with a statement on its line, such as
  `Else x = 1` (#1579, contributed by Sam).
- Find no word inside a number, so typing `1.5e3` or `&HFF` opens no
  suggestions, and word-based suggestions no longer offer `e3` or `HFF`
  (#1582, issue #1577 from Sam).
- VBE oracle tests: give two PowerShell checks more time on a slow runner
  (#1580). Update the YARA pins (#1573).

## [11.2.4] - 2026-11-01

Completion, indentation, folding and colouring that follow what the VBE
reads, and five analyzer fixes. Most of this release was contributed by Sam
(@swsammy), and each analyzer change was measured through the VBE oracle in
Excel, Word, PowerPoint and Access.

- Complete names after a finished word. Ctrl+Space after `Call `, `If `,
  `MsgBox ` or `x = total ` lists the names, where it offered only those
  starting with that word. A typed space after a word no longer opens a
  menu of names (#1547, contributed by Sam).
- Offer no test directive on a row that continues a statement, and read a
  continued row exactly as the lexer does (#1552, contributed by Sam;
  #1567).
- Stop the Sub and Function snippets between their parentheses, so Tab
  reaches the parameters before the body (#1556, contributed by Sam).
- Offer event-handler stubs only where a procedure can start, never inside
  a procedure, Type or Enum, or on a continued row (#1557, contributed by
  Sam).
- Indent inserted blocks, Smart Enter and event-handler stubs with the
  editor's own indentation settings (#1558, contributed by Sam; #1568).
- Indent after a Type, Enum or Property header with modifiers, and after
  `#Else` and `#ElseIf ... Then` (#1569, contributed by Sam in #1563).
- Fold a Property declared Static from its header to its End Property
  (#1561, contributed by Sam).
- Keep Enter responsive after a very long line, which stalled the editor
  for a third of a second at 16,000 characters (#1562, contributed by Sam).
- Colour dates, strings and numbers where the VBE ends them: the `#` of a
  file number is no longer a date, an unclosed string ends at its line, and
  type suffixes and exponents are part of the number (#1559, contributed by
  Sam).
- Keep the 64-bit rules on under a project argument `Win64 = 0`, as 64-bit
  Office does (#1551, contributed by Sam).
- Accept an event handler that takes LongLong for an event's LongPtr, and
  the reverse (#1554, contributed by Sam).
- Report a Const As a standard module once, as the VBE does. Inside a
  procedure, a Const As a type VBA does not own is now "Syntax error", the
  VBE's message there (#1553, reported by Sam; #1570).
- Keep the runtime value checks running after an empty argument such as
  `Mid(s, ) = "z"`, which stopped them for the rest of the module (#1564;
  #1571).
- VBE oracle: add a project reference without raising Office's Security
  Notice, and refuse a referenced project whose code could run when it
  loads (#1566, with measurements from Sam). The live preview check holds
  its own window in front (#1549, contributed by Sam).
- Take the fixed glob and minimatch for the development tools, and move
  the ClamAV and Semgrep image pins with their own updater (#1548, #1546).

## [11.2.3] - 2026-10-30

Completion across line breaks, legacy PowerPoint files, two declarations
the VBE refuses, and a referenced project moved with its consumer. Every
fix here started from an issue Sam (@swsammy) filed, and each was measured
in Excel, Word, PowerPoint and Access.

- Read only the caret's logical line for type and identifier completion.
  The empty row below `Dim t As` gets the statement-start list, not the
  type list, `Dim t As Long ` no longer reopens `Long`, and `As _` on the
  line above still completes a type (#1527).
- Treat PowerPoint 97-2003 templates and shows (`.pot`, `.pps`) as
  PowerPoint files. They were read as Excel files. Creating a project in
  `.pot`, `.pps` or `.ppsx` is refused instead of writing an Excel
  workbook under that name (#1533).
- Report `WithEvents` of a UserForm or document module that declares no
  Event ("Object does not source automation events"), and a standard
  module's name used as a type ("A module is not a valid type") (#1530).
- Say why F5 ran nothing in an Access database Access does not trust, and
  name a file marked as downloaded when a run fails in Excel, Word or
  PowerPoint. XLIDE changes no Trust Center setting and answers no prompt
  (#1531).
- Find a referenced VBA project moved together with the file that
  references it, in Word, PowerPoint and Access, by looking beside that
  file for the recorded file name. A network or device path is never
  looked for (#1532).
- VBE oracle: decline Office's macro Security Notice when adding a project
  reference and stop the run, instead of hanging until the case times out
  (#1529). New cases pin the 64-bit rules under a module `#Const Win64 = 0`
  (#1528).
- Move the Semgrep image and the GitHub Actions pins (#1534, #1536, #1537).

## [11.2.2] - 2026-10-28

Names reached through a referenced VBA project, ActiveX controls on Word
documents and PowerPoint slides, and block shapes the formatter misread.
Every fix here started from an issue Sam (@swsammy) filed, and each was
measured through the VBE oracle in Excel, Word, PowerPoint and Access.

- Read a referenced VBA project, such as an add-in, and judge a name
  reached through it by what that project offers:
  `ProbeLibrary.Service.Value()`, `Service.Value()` and `Value()` are
  accepted, and a Private procedure, an `Option Private Module` module or
  a class the project does not expose is reported. XLIDE reads the
  referenced file only from a local disk, at the path the reference
  records or beside your file, and never opens a network path (#1503).
- Accept a referenced library's name before a dot: `stdole.Checked`,
  `Scripting.BinaryCompare` and `DAO.dbOpenDynaset` were reported as
  "Variable not defined" (#1495).
- Know the ActiveX controls on a Word document and a PowerPoint slide.
  `CommandButton1`, `Me.CommandButton1` and `ThisDocument.CommandButton1`
  were reported, and a slide's `Me.Nope` was not (#1481).
- Type a document module named bare as its module, so `Set wb = Sheet1`
  into a Workbook and an Access form into a Report are reported, as they
  raise 13. Extract Variable on `Sheet1` now writes `Dim sheet As Sheet1`
  and `Set sheet = Sheet1` (#1494).
- Check an untyped event parameter by its module's DefType, so DefLng
  against DefStr is refused. A project class named Collection that
  declares an Event can be listened to WithEvents, and
  `WithEvents x As VBA.Collection` is reported (#1493).
- Read block structure the way the VBE does in Format Document, Smart
  Enter and the analyzer: a procedure header in each arm of a #If, Type
  members named For or Next, a With or loop in a one-line If's tail, a
  line number before an If, `d.Then` as a member, and `Static Public Sub`
  (#1496).
- Spell VBA's compiler constants and a project's #Const names as the VBE
  does when formatting: `#If vba7 Then` becomes `#If VBA7 Then` (#1497).
- VBE oracle: `--changed` measures only the fixtures a branch adds or
  changes, and a case can put ActiveX controls on a document or
  reference another VBA project (#1498, #1481, #1503).
- Update qs to 6.17.0 for GHSA-6pq8-jhm2-2vcw, and move the CodeQL,
  Semgrep and YARA pins (#1506, #1492, #1510, #1491).

## [11.2.1] - 2026-10-24

Outlook as a project reference, a missing reference reported for any
library, and references that are really written into an Access database.

- Add Outlook's object library as a project reference. A workbook,
  document, presentation or database that references it gets Outlook's
  types, members, constants and bare globals such as `Session` and
  `CreateItem` in completion, hover and diagnostics, and the
  missing-reference quick fix can add the reference. A referenced Office
  host's global object binds bare too: Excel's `ActiveWorkbook` in a Word
  project that references Excel (#1475).
- Report a type qualified by a library the project does not reference,
  such as `Dim c As ADODB.Connection` without ActiveX Data Objects, after
  As, New and Implements and in a Declare. The project's own references,
  name and modules decide it, measured in all four hosts (#1477, #1413).
- Write a reference added to an Access database. Adding one reported
  success and changed nothing, so the quick fix and Add Project Reference
  did nothing there, and removing one did nothing either (#1476, #1474).
- Check a workbook or document module reached from another module
  against its host class: `Dim w As ThisWorkbook` then `w.UsedRange` is
  reported, as the VBE refuses it (#1478, contributed by Sam, @swsammy).
- Keep a renamed workbook or document module's host type: `Me` in a
  module renamed `BookCode` is still the Workbook, and a variable of its
  type takes the active workbook (#1457, contributed by Sam, @swsammy).
- Report a Dim bound a Long cannot hold as `array-bound-overflow`, and
  read ReDim and Dim bounds folded from Doubles and Consts, rounded half to
  even (#1471, #1450, #1459, #1412).
- Fix diagnostics measured against the VBE from cases Sam (@swsammy)
  supplied in #1404 to #1406: names and DefType ranges a variable takes
  (#1448, #1449, #1411), ReDim element types compared by identity (#1450),
  which error a call gets (#1451, #1414), declaration errors the analyzer
  missed (#1452), expression shapes in every statement (#1453, #1415), For
  bounds and subscripted Next counters (#1454, #1417), Is and TypeOf on
  VBA's own function results (#1455, #1416), and designer controls and
  module attributes (#1458, #1419).
- Keep the other modules' project facts across an edit, so analysis does
  not rebuild them per keystroke (#1456, #1418).
- Ask before an agent tool reads a file outside the workspace folders
  (#1446).
- VBE oracle: one run at a time per Windows user, a run ends only the
  Office instances it started, options and fixtures are checked before
  Office starts, and a case can reference type libraries and rename a
  document module (#1460, #1464, #1461, #1472, #1478, #1438, #1439,
  #1440).
- Organize the unit tests into feature folders with a tests guide, move
  the performance notes to docs, and make the parser and completion work
  guards count real work (#1465 to #1470, #1462, #1463, #1441, #1442,
  #1443).
- Update @azure/msal-node under @vscode/vsce to 7.1.1 and
  serialize-javascript to 7.1.4 for published advisories, and refresh the
  zizmor pin (#1473, #1447).

## [11.2.0] - 2026-10-21

Find and replace across modules and projects directly from the XLIDE tree.

- Add **Find / Replace in XLIDE** for Excel, Word, PowerPoint, Access and VB6
  projects, including unopened modules and unsaved editor text. Search a module,
  a project or the whole tree with case, whole-word and regular-expression
  options, and navigate to results grouped by project and module (#1436).
- Preview individual, selected or all replacements with labeled Before and
  After rows and highlighted deletions/additions. Refuse stale previews and
  incomplete Replace All operations; respect normal Save / Auto Save and Undo.
  Keep the query, results and preview when following a result link and returning
  to the panel. Ctrl+F / Ctrl+H open the panel while the tree has focus (#1436).
- Correct the Word-specific receivers in 36 PowerPoint chart reference examples
  and state the required slide/shape setup (#1437).
- Keep promoted VBE oracle fixtures escaped to ASCII, preserve ambiguous
  invocation outcomes as unpromotable, and expand coordinator/promotion
  regressions (#1398, contributed by Sam, @swsammy; #1401, #1402, #1408).
- Improve temporary-directory cleanup in storage tests and continue cleanup
  after individual deletion failures (#1403, contributed by Sam, @swsammy;
  #1410).
- Update pinned build tooling to Node 24 while retaining Node 20 compatibility
  checks; refresh action, Vite, Vitest and YARA rules pins (#1409, #1420, #1434,
  #1407, #1436, #1437).

## [11.1.23] - 2026-10-18

Clean new template defaults and make VBE oracle runs safer and more reliable.

- Remove leftover test-harness modules from the blank macro-enabled Excel
  template used for new `.xltm` files (#1391, contributed by Sam, @swsammy).
- Silence the account's four message-box sounds during oracle runs and restore
  them afterward. Validate recovery data before writing settings, quarantine
  malformed backups intact, and execute recovery regressions in Windows CI
  (#1392, contributed by Sam, @swsammy, with recovery validation hardened during
  review).
- Remove registry, midnight, sheet-count and drive assumptions from selected
  oracle fixtures (#1393, contributed by Sam, @swsammy).
- End an oracle-owned host after recording a run-case error dialog rather than
  waiting for a slow or crashing Run return; preserve compile-case behavior
  across Excel, Word, PowerPoint and Access (#1394, contributed by Sam, @swsammy).

## [11.1.22] - 2026-10-16

Ask for a protected project's password once, not on every test run.

- Stop asking again for the password of a project already unlocked in this
  session when its VBA tests run, from the sidebar or from an agent's
  `xlide_runVbaTests`. Each run works on a copy of the file, which was
  treated as a second locked file. Opening a protected form in the designer
  asked twice for the same reason. A copy XLIDE makes now shares the
  original's unlock, and only while its protection records still match
  (#1388, #1389).

## [11.1.21] - 2026-10-16

Start the VBE oracle faster. The extension itself is unchanged.

- Read a host's COM registration and its build in one PowerShell process
  when the run needs the build, as with `--checkpoint` or a fixture that
  lists `crashesHostBuilds`. A run of four checkpointed fixtures, one per
  Office host, now starts in 0.85 s instead of 1.54 s (#1386, contributed
  by Sam, @swsammy).

## [11.1.20] - 2026-10-16

Stop reporting a class default member that returns an object, read into a
Variant.

- Allow `v = c` and `Main = c` where `c` is a class whose parameterless
  default member returns a Collection: VBA reads the default member once
  and the Variant holds the Collection, as measured in Excel, Word,
  PowerPoint and Access. `object-default-value` reported Run-time error 450
  for it (#1380, #1381, contributed by Sam, @swsammy).
- Make the VBE oracle and its test sweeps faster, run three fixtures that
  call `Module1` against a module of that name, and skip fixtures that
  crash a known Office build (#1376 to #1379, #1382, #1383, contributed by
  Sam, @swsammy).

## [11.1.19] - 2026-10-16

Report two compile errors in every Office host.

- Report a declaration that takes a name its module's host class already
  has, such as `Public Function Words()` in ThisDocument, `Private Sub
  Requery()` in an Access form, or `Public Sub Show()` in a UserForm, with
  the new rule `member-exists-in-base-class`. It covers ThisWorkbook and
  sheet modules, ThisDocument, Access form and report modules, and
  UserForms, as the VBE does (#1375).
- Report a type none of an Access database's references holds, such as
  `Dim w As Worksheet`, now that the analyzer knows the DAO library's
  names. Word is still not judged, since a document references its Normal
  template (#1375).

## [11.1.18] - 2026-10-16

Run the VBE oracle in every Office host XLIDE supports. The extension itself
is unchanged.

- Run a VBE oracle fixture in Word, PowerPoint or Access when it names that
  `host`, with the same safeguards as Excel, and refuse to drive a Word or
  PowerPoint that is already open. The first measured fixtures cover all
  three hosts, and the no-false-positive sweep reads each one as its host
  (#1373).
- Key `--checkpoint` verdicts to the build of the host that produced them,
  so an Office update runs every case again (#1372, contributed by Sam,
  @swsammy).

## [11.1.17] - 2026-10-16

Make the live Office test suite skip what it cannot run, and start fewer
processes. The extension itself is unchanged.

- Skip a password-protection check whose Office application is not
  installed or is already running, instead of failing it, and wait for an
  instance the check started to exit before the next one (#1369,
  contributed by Sam, @swsammy).
- Count running Office applications with one tasklist call instead of a
  PowerShell per question, and wait for the dialog watcher to be ready
  instead of a fixed pause (#1370, contributed by Sam, @swsammy).

## [11.1.16] - 2026-10-16

Let an Excel oracle run survive source the VBE will not take, and resume
where it stopped. The extension itself is unchanged.

- Record source the VBE refuses to insert, such as a line with too many
  continuations, as a compile rejection instead of a harness failure, and
  add `--checkpoint`, which skips the cases a stopped run already finished
  (#1363, contributed by Sam, @swsammy).
- Give the fixture for a character outside the Basic Multilingual Plane
  the emoji it was meant to hold (#1367, contributed by Sam, @swsammy).

## [11.1.15] - 2026-10-15

Run the Excel oracle that the analyzer is checked against faster and more
reliably. The extension itself is unchanged.

- Serve many oracle cases from one PowerShell worker and one Excel, and end
  a run case at its compile error instead of waiting out the timeout
  (#1361, #1362, contributed by Sam, @swsammy).
- Read fixtures with non-ASCII source as UTF-8, and accept a run whose
  returned Date .NET cannot hold, so these fixtures give their measured
  verdicts (#1364, #1365, contributed by Sam, @swsammy).

## [11.1.14] - 2026-10-15

Stop reporting code that Excel compiles or runs.

- Allow a Type passed to a function inside `Debug.Print`, as in
  `Debug.Print Len(t)`; printing the Type itself is still a Type mismatch.
- Allow any constant default on an Optional object parameter, such as
  `Optional c As Collection = 5`. A default that is not a constant is
  still reported.
- Read `Dim v As Range` as the project's own Type or Enum when the project
  declares one named Range, and let a variable As ThisWorkbook or As
  Sheet1 hold that document's host object.
- Accept `Dim Shared`, `Erase a()`, labels with a type character such as
  `L1$:`, `Resume 0`, `Err.Nope`, `Me = 1` in an object module, `Now(1)`,
  `Str(Null)`, `Static Public Sub`, `Module1.Take (v)`, `LSet s = 2`, and
  `^` or `Not` on an array or a Type.
- Report a few neighbouring forms Excel refuses: `Set Me = ...`,
  `Static Global Sub`, `-a` on an array, `Oct$(Null)`, `Time$(1)`,
  `Command$(1)`, and a LongLong passed as a copy, qualified or by name to
  a Long parameter (#1356, contributed by Sam, @swsammy).

## [11.1.13] - 2026-10-12

Report Null and Nothing `#If` conditions wherever Excel refuses them.

- Report a Null `#If` or `#ElseIf` condition in an arm the VBE skips and
  after a taken arm, as Excel does, not only where the line is compiled; a
  Null that `Or True` or `And False` decides is still allowed.
- Report a condition that is the literal `Nothing`, or `Not Nothing`, as
  the compile error Invalid use of object, with the new rule
  `nothing-directive-condition`. A constant set to Nothing is not reported
  (#1351, #1352, contributed by Sam, @swsammy).

## [11.1.12] - 2026-10-12

Let a module `#Const` replace a built-in when its value reads an unknown
name.

- Read `#If Win64` after `#Const Win64 = UNDEFINED_X` as depending on the
  project's arguments, not as the built-in Win64, so the Outline and the
  analysis keep its `#Else` arm, which Excel compiles. The same holds for
  `VBA7` and any other built-in (#1347, #1348, contributed by Sam,
  @swsammy).

## [11.1.11] - 2026-10-12

Keep a module folded in the tree when the cursor is in it.

- Leave a module, or a folder on the way to it, folded when you fold it by
  hand while the cursor is in one of its procedures. It sprang back open,
  every time after a change of member order. The tree follows the cursor
  again when it moves (#1344).

## [11.1.10] - 2026-10-12

Read string `#If` conditions as the VBE does, and list Enums and Types in the
module tree.

- Read a string `#If` or `#ElseIf` condition as VBA converts a string to
  True or False, so `#If "0"`, `#If "False"` and `#If 0 & 0` take the arm
  the VBE compiles, and report a string it cannot convert (`#If "abc"`,
  `#If Not "abc"`, `#Const A = "abc" + 1`) as the compile error Type
  mismatch, even in a skipped arm (#1339, #1340, contributed by Sam,
  @swsammy).
- List a module's Enums and Types in the module tree, each with its own
  icon, and sort a module's members as in code, by name, or by kind from
  the new Sort Members button above the tree. A property's Get, Let and Set
  stay together in every order (#1341).

## [11.1.9] - 2026-10-12

Pair compiler directives by the logical line they start.

- Read no directive from a line that starts with a colon, `: #If True Then`,
  and find a `Rem` or colon directive line after a bare ` _` line, when
  pairing `#If` blocks, as the VBE does (#1331, #1336, contributed by Sam,
  @swsammy).

## [11.1.8] - 2026-10-12

Read a compiler directive only where it starts its line.

- Treat a `#If`, `#ElseIf`, `#Else`, `#End If` or `#Const` after a
  statement's or a label's colon, another directive's colon, or a line
  number as no directive, as the VBE does: it chooses no arm, defines no
  constant, and is reported where it is compiled (#1331, #1332).

## [11.1.7] - 2026-10-12

Open password-protected files in Office without the password.

- Open a password-protected file with Open in Office Application, or its
  read-only form, and run its macros, without the VBA project password.
  Neither shows code, and the Office application keeps its own project
  protection. Viewing and editing source, exports, analysis, designers, VBA
  tests and Access designs still require it (#1327, reported by @batGnat).
- Treat a `#Const` line holding `Rem` as defining nothing, even in a skipped
  arm, as the VBE does (#1330, contributed by Sam, @swsammy).

## [11.1.6] - 2026-10-11

Read conditional compilation as the VBE does.

- Seed live diagnostics and Analyze Project with the project's conditional
  compilation arguments, so `#If MY_FLAG Then` takes the arm the workbook
  compiles (#1319, #1320, contributed by Sam, @swsammy).
- Treat an `#If`, `#ElseIf`, `#Else` or `#End If` line holding `Rem` as no
  directive, as the VBE does, and report it where it is compiled. Report a
  reserved word as a `#Const` name, including the attribute names (#1321,
  #1322 contributed by Sam, @swsammy, and #1324).
- Treat a directive line a colon follows, such as `#If True Then:` or
  `#Else: ' note`, as no directive: it chooses no arm and defines no
  constant, and is reported where it is compiled (#1323, #1325).

## [11.1.5] - 2026-10-11

Correct block closers written in each arm of an `#If`.

- Accept a block closer written in every arm of an `#If` chain whose first
  arm is skipped, such as `End If` under `#If FLAG Then` with `FLAG = 0`.
  Retain the diagnostic for a closer written only in the skipped arm
  (#1315, #1316, contributed by Sam, @swsammy).
- Accept `End Sub`, `End Function` or `End Property` written in both arms of
  an `#If` without reporting the second as a statement outside a procedure
  (#1317).

## [11.1.4] - 2026-10-08

Accept Type members named `As` or `Implements`.

- Accept `As As Long` and `Implements As Long` as Type members, which the VBE
  compiles. Their type is read after the member's own name, and neither line
  is taken for an Implements statement (#1312, contributed by Sam, @swsammy).
- Keep an interface whose name starts with `As` and a letter beyond ASCII,
  such as an accented one, in the class hierarchy and type references
  (#1313).

## [11.1.3] - 2026-10-08

Keep project completions available after a module's editor closes.

- Keep the cached project when a module's editor closes, folding back only
  that module's saved code. A closed editor no longer leaves the next `=`
  value menu empty, and the next completion no longer reloads the whole
  project (#1310, contributed by Sam, @swsammy).

## [11.1.2] - 2026-10-07

Correct diagnostics for reserved-word fields in user-defined VBA types.

- Accept reserved-word Type fields with an As clause naming a type, such as
  `Next As Long` and `With As New Collection`, without treating them as block
  keywords. Retain diagnostics for invalid array, suffixed, incomplete, and
  `Me` declarations (#1308, contributed by Sam, @swsammy).

## [11.1.1] - 2026-10-07

Correct assignment diagnostics and colon-separated one-line If branches.

- Accept a valid `Else` after the colon of a one-line `If`, including inside
  a block If; retain diagnostics for duplicate Else and invalid ElseIf tails
  (#1305, contributed by Sam, @swsammy).

- Detect unqualified `Err.LastDllError` read-only assignments, retaining the
  VBA compile error classification (#1303).
- Detect whole-array assignments to a known host scalar setter reached through
  `ThisWorkbook.Worksheets(...)`, retaining runtime error 13 and allowing scalar
  array elements (#1304).

## [11.1.0] - 2026-10-06

Require the existing VBA project password before accessing protected Office files.

- **Password-protected VBA projects** (#1298). A masked password prompt now
  gates viewing and editing source, UserForm designers, analysis, imports,
  exports, worksheet and shape tools, Office launch commands, VBA tests, and
  agent tools. Modern hashed passwords and legacy password records are
  verified using the project's code page; malformed or unreadable protection
  refuses access.
- **Unlock once per session**. A successful unlock is shared across repeated
  editor, sidebar, designer, and agent actions for the same file. Code edits
  preserve authorization; changed protection records and window reloads
  require verification again. Passwords are not saved, and writes preserve
  the Office protection records. VBA project protection remains an access
  restriction and does not encrypt module source.
- **Protected-file icons**. Office files with protected VBA projects show a
  closed padlock until authorized, then an open padlock for the current session.
  Protection metadata does not prompt for a password, and the badge updates
  after an unlock without requiring a tree refresh.
- **Live diagnostics and editor responsiveness** (#1300). Cancel superseded
  analysis work and reuse procedure, symbol, and value facts during incremental
  diagnostics. Project reference changes now clear stale findings even when
  the open document's text has not changed.
- **VBA colors** (#1300). Add color completions and editor swatches, with
  insertion that respects shadowed names.
- **Scripting Runtime references** (#1300). Add Microsoft Scripting Runtime
  through project reference actions and quick fixes for Dictionary and
  FileSystemObject declarations.
- **Runtime diagnostic accuracy** (#1300). Avoid inferring mutable Office
  state from designer metadata, shared fields, or handled failed assignments;
  preserve definite type checks and intrinsic file-number errors in both
  single-line If branches.
- **Protection regression coverage**. Add a permanent protected workbook
  fixture, browser and multi-format password checks, and VS Code integration
  tests for cancelled access, incorrect-password retry, editor saves, the
  UserForm designer, agent tools, and repeated sidebar actions after one
  unlock.

## [11.0.3] - 2026-10-06

Correct Optional argument checks and improve analyzer source compatibility.

- **Quoted Optional defaults** (#1244, contributed by Sam, @swsammy).
  Commas, quotes and brackets inside default strings now count as part of one
  parameter. Shared quote-aware readers prevent false argument errors and
  restore late-bound argument checks, while preserving genuine missing,
  excess and misnamed argument diagnostics. Array parameter parentheses are
  matched correctly.
- **Newer TypeScript library compatibility** (#1243, contributed by Sam,
  @swsammy). Callable shadow scopes now expose the membership-only contract
  their callers use. Removing unused set enumeration methods allows the
  analyzer source to compile under ES2025 and ESNext while preserving module
  and procedure shadowing.

## [11.0.2] - 2026-10-05

Resolve Scripting Runtime constants and RegExp IntelliSense in referenced projects.

- **Scripting and RegExp references** (#1240, reported by @batGnat).
  Projects referencing Microsoft Scripting Runtime now resolve constants such
  as `ForAppending`, and FileSystemObject and RegExp completion offers the
  receiver's own members. Hover and file-stream receiver chains use verified
  pyVBAReference metadata. Libraries are loaded only when referenced, retaining
  reference order and the project's host; genuine undeclared names remain errors.
- **Build dependency security.** Update the transitive `source-map-js`
  dependency to 1.2.2 to address GHSA-68fv-2mgg-jv7q. Release scanning also uses
  the refreshed YARA Forge 20261004 rules.

## [11.0.1] - 2026-10-04

Correct implicit VBA argument types and reduce repeated worksheet reads.

- **DefType caller bindings** (#1235). An implicit local, parameter, array
  element or Function/Property Get result now uses its module's default
  type during argument checks. Valid `DefLng` calls no longer report false
  ByRef type or array-shape errors. Explicit types, type suffixes,
  ParamArray elements and declarations from other modules retain their
  existing types. Regressions cover LF, CRLF and CR source.
- **Read large worksheet parts once when listing shapes and modules**
  (#1236, contributed by Sam, @swsammy). Drawing references and controls
  share the same decoded worksheet text; code-name lookup first reads a
  bounded ZIP prefix and falls back to the whole part when needed.
  No cache is added, and shape and module outputs remain unchanged.

## [11.0.0] - 2026-10-04

A substantial update to VBA analysis, large-project editing and the workbook
explorer, incorporating the correctness and performance work since 10.14.6.

- **More accurate VBA diagnostics.** Analysis follows values and object,
  array and collection state through assignments, branches and jumps. It
  checks more declaration and statement forms, event signatures, conditional
  compilation, default members, argument conversions and runtime error
  conditions. Office property and argument checks use measured host behavior.
- **Less repeated analyzer work.** Procedure snapshots, symbol and member
  indexes, type queries and diagnostic facts are reused where their inputs
  remain unchanged. Large-module parse and token caches survive bursts of
  small helper lookups. Many repeated whole-module scans and token copies
  have been removed, and deep expression checks are bounded.
- **Smoother completion, typing and hover in large modules.** Cursor checks
  operate on the relevant logical line, completion filters candidates before
  formatting them, and editor projections share immutable analysis facts.
  Completion updates no longer wait for unrelated project loading.
- **Reliable Backspace completion recovery.** Deleting a character from an
  incomplete member name can restore suggestions even when the native caret
  update is delayed. Pending recovery is cancelled when edits, navigation or
  editor changes make it obsolete.
- **Workbook tree and tab lifecycle fixes.** Closing a module tab collapses
  its tree row correctly, switching unchanged tabs reuses procedure ranges,
  and folding a project cancels pending editor-follow work. Obsolete loads
  cannot restore stale rows. Sheet and shape identities remain stable,
  including across case-only renames and unsaved code changes.
- **Safer refactoring.** Extract Method preserves parameter, local, array,
  reference and function-result bindings, including primitive inputs mutated
  by the extracted code. Introduce Parameter preserves Optional and
  ParamArray behavior. Refactoring handles continued declarations, escaped
  names and line endings while preserving neighboring statements.
- **Additional editor support.** Procedure names inside strings have
  completion and hover support. Analysis has a rerun button and a last-run
  timestamp. Smart Enter retains intervening navigation.
- **File handling repairs.** Compound-file and ZIP readers handle damaged
  inputs more carefully, version 4 compound files use the correct sectors,
  and VB6 files respect the configured or system ANSI code page.
- **Validation and packaging.** Expanded regression, differential and native
  editor coverage accompanies the changes. Release packages continue to be
  built and scanned in CI, with signed provenance and security reports.

## [10.14.6] - 2026-09-30

Find All References and Rename are fast again in large projects.

- **Each reference is resolved without rebuilding the project's symbol
  list** (#179, contributed). Find References and Rename resolve every
  occurrence of a name, and each one rebuilt the list of every module's
  visible symbols and its index, so their time grew with occurrences times
  project size. The list is now kept for the module being searched until
  the next edit. In a project of 150 modules, resolving 15,001 references
  went from 20.4 s to 0.24 s, with the same answers on 230,908 lookups
  across the differential corpus.
- **Each module is stripped of comments and strings once**, not twice a
  query. That was then half of what was left: 30 queries on the largest
  corpus project went from 1,585 to 801 ms, with identical references
  found.

## [10.14.5] - 2026-09-29

Analysis now says when it could not check everything, and a module where it
could not appears in XLIDE's output with the reason.

- **A failure inside the analyser is no longer silent** (#178). Analysis
  never throws, so a rule that failed returned fewer problems, or none, and
  a module it could not fully check looked clean. Each such failure is now
  written to the XLIDE output channel once per module, with what went
  unchecked and the stack, so a report can carry it. `analyzeModule` takes
  an `onInternalError` callback for the same purpose. A walk visitor that
  throws now stops only its own rule, where it used to stop every
  walk-based rule for the rest of the module. None of the 5,470 modules in
  the differential corpus reports a failure.
- **A module the project index could not read** is named in the output
  too. Every other module lost its declarations with no word said.
- **Project context comes whole or not at all.** When the index failed
  partway through a module's project context, the answers before the
  failure were kept and the rest dropped. Now all are dropped together,
  and the failure is reported.
- **Faster re-analysis while typing** in a large module: an edit no longer
  builds every rule's visitor for the procedures it skips. A one-line edit
  in a 981 KB module of 1,565 procedures went from 418 to 398 ms, with
  results equal to a full analysis on every corpus module.
- **Security workflows:** ClamAV and YARA-X run in their own Malware scan
  workflow, daily as well as on every change, with its own report on each
  release. The YARA Forge rules are pinned to a release and its SHA-256,
  and a weekly workflow proposes the next release in a pull request. Each
  workflow ends in one gate that branch protection requires, actions must
  be pinned to full commit SHAs, and Semgrep's findings go to code scanning.

## [10.14.4] - 2026-09-29

Malware scans on every change and every release, and everything the build
runs on pinned. No change to how XLIDE behaves.

- **ClamAV and YARA-X** join the Security workflow. Both scan every file in
  the repository, every dependency as npm installs it with no install
  script run, and the extension package, as the vsix and unpacked. ClamAV
  scans with the current signatures, and YARA-X with the current YARA Forge
  core rules. Each fails on any detection not reviewed in
  `.github/scans/reviewed.json`.
- **Every release carries its vsix**, the file published to the
  Marketplace. The release's scans cover that exact file, and its security
  report gives the file's SHA-256.
- **A scan has to show it worked.** Each run writes the EICAR test file,
  and a scan that does not detect it fails, as does a YARA-X run that loads
  fewer than 90% of its rules.
- **Pinned:** npm packages to exact versions in `package.json`, as the
  lockfile has them; Semgrep to an image digest, in place of a pip install
  whose dependencies floated; runners to ubuntu-24.04 and windows-2025; and
  Node to 20.20.2. `@types/vscode` is now 1.95.0, the oldest VS Code XLIDE
  supports, and the extension type-checks against it, so it uses no API
  that version lacks.

## [10.14.3] - 2026-09-29

An agent writing in two files no longer sends the editor back and forth
between them, and analysis of a large project holds far less memory.

- **Agent review diffs during a burst of writes** (#172). Each review that
  opened took the active editor, so an agent writing modules in two files
  at once sent the editor, the status bar and the tree back and forth
  between them, once per write. The first write of a burst now opens its
  review at once, and the latest write opens its review when the writes
  pause for 750 ms. Every write stays badged in the tree for Keep or
  Revert. A module the agent renames during the burst keeps its review
  under the new name, and one it deletes opens nothing. Measured in VS
  Code: ten writes alternating between two workbooks moved the editor ten
  times before, and move it twice now.
- **Visibility queries** (#173, contributed in #174). Each module's part of
  a project visibility query is worked out once per edit, not once for
  every module that asks. In the issue's benchmark, the queries for all 200
  modules after an edit took 2.2 s in 10.14.2 and take 0.55 s now.
- **The memory those queries held.** They also kept each module's whole
  answer, every name the project exports, once per module: 425 MB for 200
  modules of 100 procedures, growing with the square of the module count.
  An answer is now built from the kept parts on each call, which costs what
  copying a kept answer out did. The queries now hold 18 MB for the same
  project, and 37 MB at 400 modules. Findings are unchanged on all 21
  differential corpus sets.
- **Implements with an Optional parameter** (#171). An implementing member
  with an Optional parameter was reported as a signature mismatch, `Date`
  against `date]`: the check took the bracket that marks the parameter
  optional as part of its type.
- **Signature help with a `)` in a default value.** A procedure with a
  default such as `Optional closer As String = ")"` showed only the
  parameters before it, and the highlight stopped there. Signature help now
  reads a parameter list as the analyzer does, where a `)` inside quotes
  closes nothing.

## [10.14.2] - 2026-09-29

Security checks on every change and every release. No change to how XLIDE
behaves.

- **A Security workflow** runs CodeQL (security-extended), Semgrep and
  `npm audit` on every push and pull request to `main`, weekly, and on each
  release, and fails on any finding not reviewed. Every GitHub release from
  this one on carries `security-report.md` and the raw SARIF.
- **Fixed from the first scan**: the webview nonce took a random byte modulo
  an alphabet, which biases it (now 128 random bits); two OOXML helpers
  escaped only some regular-expression characters in a name or part path
  (now one complete escape); and the web build checked a file and then read
  it. The other results were reviewed as not vulnerabilities and are
  recorded with their reasons in `.github/codeql/reviewed.json`.
- **Dependencies**: every open Dependabot alert is cleared, and `npm audit`
  reports nothing, production or development. TypeScript 7 and vsce 4 build
  and package the extension; the vsix is unchanged. Workflow actions are
  pinned to commit SHAs, and Dependabot proposes grouped weekly updates
  after a 7-day cooldown.
- **SECURITY.md** gives the private reporting route and says what XLIDE
  touches and how it is checked. The README has a security badge and
  section.

## [10.14.1] - 2026-09-28

Four issues, each re-measured before the change: #152 in Excel 16.0, and
#149, #150 and #151 against Office's own output and Access 16.0 driven over
COM.

- **A Variant Property Get beside an Object Property Set** (#152) is no
  longer reported as property-accessor-signature-mismatch. Measured in
  Excel: a Set's value type is never compared with the Get's return type,
  so Variant, Object, Collection and even Long Gets beside an Object or
  Collection Set all compile. A Let must still match its Get exactly, as
  #124 found. ROneCOne's Item property had this shape.
- **Compression writes Office's bytes** (#149). The compressor now picks
  its matches as Office does, the LZNT1 engine in ntdll: two remembered
  positions per three-byte bucket, only where a token starts, and an empty
  flag byte after a chunk's full last group. All 160 dir and module streams
  Office wrote in this repository's fixtures, from Excel, Word and
  PowerPoint, .xls, .xlsb, .doc and .ppt included, compress back byte for
  byte, where the previous search matched 22.
- **Access containers** (#150). A module's storage folder is the lowest free
  decimal number from 0, so the folder after `9` is `10`, not `:` (which
  was written as folder 0). A new object takes the highest catalog id plus
  one, never a freed one. The container's `\x03DirData` is kept in the
  order Access keeps it, its hash map's, on add, delete and rename, and a
  new module writes no PropData line, which Access adds itself the next
  time it opens the database. Measured in Access 16.0 over COM: a delete,
  an add and a rename applied to Access's own twelve-module database give
  its folders, ids and list exactly, and Access lists every module the
  writer added, the ones in folders 12 and 13 included.
- **New forms, reports and controls in the database's theme** (#151). A
  new design and its control defaults are drawn in the theme the database
  keeps in MSysResources: fonts from each record's theme font, colours
  worked out again from the slot, tint and shade beside them, and the
  design's own face, family byte and Background 2. The colour arithmetic
  reproduces all 4,848 colours Access answered for both Office themes at
  every whole tint and shade. The issue's premise did not hold here:
  XLIDE's templates were captured on Office's 2023 theme, not 2007, and a
  new form in a database with no theme already matched the one Access
  makes. So this changes only a database on another theme; on the 2023
  theme the templates come back byte for byte. Aptos and Aptos Display
  now carry their family byte of 0, as Access writes it, wherever a font
  is set.

## [10.14.0] - 2026-09-27

Nine analyzer issues (#140 to #148), each re-measured in Excel 16.0 (build
20326) through pyVBAharness before the change; the project tree's Sheets
folder; and a third round of analysis speed.

- **A variable named `constructor`** (#148) no longer throws in the parser.
  The keyword table was a plain object, so the lookup found
  Object.prototype.constructor; it has no prototype now.
- **Collection state follows `Set o = c`** (#147): the two names share one
  collection, so an Add through either is seen by both, and a key added
  twice through the two names reports 457. A Set into a holder the rule does
  not track ends tracking of the value.
- **File statements** (#146): Reset and a bare Close mark every open file
  closed, so a Print after either reports 52; a label or a call to a
  procedure clears what is known, an error handler's Print included; hex and
  octal file numbers key by value, so `#&H1` is `#1`.
- **Overflow folding** (#145) uses VBA's operator precedence, highest first:
  `^`, unary minus, `*` and `/`, `\`, `Mod`, `+` and `-`. So
  `32000 \ 2 * 4` folds as `32000 \ 8` and `1 Mod 200 * 200` is reported. A
  For whose body can leave through Exit For, Exit Sub, GoTo or End is not
  reported as a counter overflow.
- **Implements** (#144): a string default such as `", "` or `")"` is one
  parameter in the interface member's signature, and a read-write interface
  property (a Public variable, or a Get with a Let or Set) needs both
  accessors, as Excel demands.
- **Print lists after Then, Else or a line number** (#143) are no longer
  reported as stray semicolons.
- **Err.Raise takes any negative Long** (#142): `vbObjectError + 513`,
  `-1000` and an HRESULT Const run; 0 and 65536 still report. The Error
  statement keeps 1 to 65535. `On Error GoTo -1` installs no handler, so the
  Resume Next after it reports 20.
- **Hex literals are signed by their width** (#141): `&H8000` is -32768 and
  `&H80000000` is -2147483648 at the one shared reader, so Win32 flag Enums
  and hex Optional defaults no longer report Overflow.
- **One-line If tails** (#140): `If c Is Nothing Then Set c = New Collection`
  and `If r Is Nothing Then Set r = ws.Range("A1:P36")` are judged as a
  condition plus a branch statement, `Set cols(1) = c` is an assignment, and
  a name after AddressOf is not a value.
- **Sheets With No Code or Shapes**: the folder at the end of a workbook's
  Sheets now takes a sheet whose module is empty as well as one with no
  module. Every sheet has a module once the VBA project exists, nearly all
  of them empty, so the folder never appeared; the row there is still the
  module, and opens it.
- **Speed**: a procedure's type environment, declaration shapes, constant
  table and name scope are layered over the module's instead of copied for
  every procedure, and the late-bound member rule asks about a Set target
  instead of walking the whole environment. The 41-module benchmark set
  went from 2.4 s to 2.1 s with identical findings.

## [10.13.0] - 2026-09-26

Analysis of real projects is about 40 times faster than 10.12.0 and about
twice as fast as 10.7.1 (#139). Measured on the pyVBAanalysis differential
corpus: a 3 MB, 41-module set went from 99 s to 2.4 s, with identical
findings on all 20 parts of the corpus, module by module.

- **The regression** (#139). Five rules sent an expression string the
  parser had carried on its own (an If condition, a For Each source, an
  Enum member value, a parameter default, a Const value) through the
  cached statement lexer. That cache is keyed by source string and holds
  two, so each such string evicted the module and the next ordinary
  statement re-lexed the whole module: once per procedure, quadratic in
  module size. Those strings are lexed uncached now, and a test fails if
  one analysis pass ever lexes a module twice.
- **Extra full lexes removed**: the parser now takes the module's cached
  token stream instead of lexing it again, the missing-library-reference
  rule reads that stream instead of lexing the module a third time, and
  the project index collects string-literal words per module at index
  time instead of re-tokenizing every module of the project.
- **Per-lookup scans indexed**: bare-identifier resolution over the
  project-visible symbols, the module's procedure bindings for
  receiver-chain roots, the unused-procedure rule's symbol lookup, and the
  overflow rule's constant table, which folded every project and module
  Const again for every procedure and now folds that layer once.
- **Member surfaces**: a type's merged member list is built once per pass
  and indexed by name, and the two member-not-found rules test the one
  name they need instead of building a completion row for every member of
  the type.
- **Cheap guards**: the Call-statement helper checks the cached stream
  before its raw lex, and the RaiseEvent rule skips modules whose text
  never mentions RaiseEvent.

## [10.12.0] - 2026-09-26

The forms engine now authors controls the way the MSForms designer does
(#138, carried over from pyOpenVBA issue #31). Every point was measured
first: a form was authored through Word's VBE designer with each property
set, saved, and read back with the engine.

- **A new control takes the font of the surface it lands on**, the Frame's
  when it has one and the form's otherwise, with the size in twips. It used
  to get Tahoma 8.25 whatever the form said.
- **New-control defaults**: a Label site is written without TabStop (0x32),
  a new Frame carries the etched border (SpecialEffect 3), and a new page
  sits 1.5pt in and below the tab strip, sized to its MultiPage, when no
  page exists to copy.
- **Two properties the dialect could not spell**: `TakeFocusOnClick="False"`
  on a CommandButton (PropMask bit 9, no data) and `TripleState="True"` on
  a CheckBox, OptionButton or ToggleButton (stored in the MultiSelect
  field). A form's `ScrollBars` is now spelled as VBA does, 0 to 3, with
  `KeepScrollBarsVisible` beside it (the stored byte is bars plus keep
  times four); a value above 3 still reads as the stored byte.
- **What the designer writes alongside a property**: `Enabled="False"` sets
  the font's disabled and auto-colour bits (not on a ListBox) and zeroes a
  ScrollBar's or SpinButton's arrow enables; any font style sets auto
  colour; a `BorderStyle` clears `SpecialEffect` and a `SpecialEffect`
  clears `BorderStyle` on TextBox, ComboBox, ListBox and Image; and a `Min`
  above `Position` pulls `Position` up.

Two of pyOpenVBA's observations did not hold in this measurement: Word
clears BorderStyle and SpecialEffect against each other on an Image in both
orders, and a Form or Frame font size set through the designer comes back on
0.75-point steps (10.125 reads 10.5, 7.875 reads 8.25), not 0.375.

## [10.11.0] - 2026-09-26

Two compound-file writer fixes carried over from pyOpenVBA issue #31.

- **Containers past 7 MB** (#136). The writer used to stop at the 109 FAT
  sectors the header names and refuse anything larger. It now continues the
  DIFAT in sectors of 127 entries, as [MS-CFB] 2.5 describes, so a
  vbaProject.bin or .frx of any size the reader accepts can be written back.
  A 9 MB container round-trips byte for byte.
- **Timestamps on new storages** (#137). A storage the engine creates (a new
  form's storage, for one) carried all-zero creation and modification
  FILETIMEs; Word needs them set. Both are now stamped with the current
  time. Streams keep zero, which the specification allows and Office writes.

## [10.10.0] - 2026-09-26

Eight more analyzer issues (#128 to #135), each re-measured in Excel 16.0
(build 20326) through pyVBAharness before the change.

- **A block inside a one-line If** (#128). `If a Then With c: .Add 1: End
  With`, and the same with For, Do, While, Select Case or an Else tail,
  opens and closes on that line in both the parser and the structural pass,
  so no unmatched-closer, member-access-outside-with or case-outside-select
  report.
- **`Else:`** (#129) is the Else of its If, not a label, so two of them in one
  procedure no longer report duplicate-label.
- **A block opener or closer written in both arms of an `#If`** (#130) is
  counted once, in the parser and in the structural pass: `End If`, `End
  With` or a `Select Case` header restated in the `#Else` arm no longer
  closes or opens a second block. A `#Const` defined twice reports "Duplicate
  definition", and code after the colon on a directive line is reported.
- **Line numbers ahead of statements** (#131) no longer hide a block keyword
  from the structural pass, and a numbered one-line If with an `=`
  condition is no longer read as an assignment.
- **Characters VBA does not use** (#132): a trailing `;`, a backtick, braces,
  a lone `@`, `~` or `|`, and a non-breaking space pasted from a web page
  are reported as the Syntax error they are. A run of them is one finding,
  and a type-declaration character on a name is left alone.
- **Refused literals** (#133): `2147483648&` where the `&` cannot be
  concatenation, `&H10000%`, `&H100000000&`, `3.5E+38!`,
  `922337203685477.5808@`, `9223372036854775808^`, `1E3%`, `&H` with no
  digits, and date literals with a year past 9999, an impossible day or
  hour, or nothing between the hashes. A physical line of 1024 characters
  is reported; 1023 compile.
- **Long With blocks and member chains** (#134, #135) are no longer
  quadratic: the diagnostics pass keeps the With-scan index and the
  receiver-chain results for the pass. A 2,000-line With block went from
  1,779 ms to 347 ms and a 4,000-member chain from 2,386 ms to 505 ms on the
  same machine, with identical findings.

## [10.9.0] - 2026-09-26

Thirty-two analyzer issues (#96 to #127), every one re-measured in Excel,
Word and PowerPoint 16.0 (build 20326) through pyVBAharness, with Access
read from its type libraries, before anything was changed. Twenty false
positives on code the VBE accepts are gone, and twelve kinds of error the
VBE raises or refuses are now reported.

**False positives removed (#96 to #115)**

- `Choose` and `Switch` take any number of arguments (#96), `Open path` and
  `Open path Len = 4` are reported for the missing `As`, not the missing
  `For` (#97), `On Local Error` is grammar and `Local` is reserved (#98), a
  ReDim declares its array (#99), `total&+1` is a suffix and `a &b` a
  concatenation (#100), a library qualifier such as `Excel.` or `VBAProject.`
  is not an undeclared variable (#101), a `#Const` never defined reads as 0
  and an inactive branch's parentheses are not counted (#102), DAO's
  constants are known in Access (#103), `Left`/`Right`/`Mid` take a Variant
  and the `$` forms refuse Null (#104), a Byte array target skips the string
  checks (#105), a division the code guards or that `On Error Resume Next`
  covers is not reported and `0 / d` is an Overflow (#106), the Let and Set
  accessor pairings of a property are checked the way the VBE checks them
  (#107), a GoSub or an early-exit For Each stops the Nothing tracking
  (#108), two project types that can share an instance are compatible
  (#109), a Public Enum in a class is visible bare (#110), a Variant passed
  ByRef to a typed parameter is the mismatch the VBE reports, not the reverse
  (#111), `Len`, `Abs`, `CInt` and the other folded intrinsics are constant
  in Enum and Optional defaults (#112), an Option statement is refused only
  after a procedure or, for Option Base, after an array (#113), `ActiveSheet`
  and a `Worksheets(1)` item are late bound (#114), and a For counter or a
  ReDim target assigns the function's return (#115).

**New reports (#116 to #127)**

- **Overflow** (#116). Integer arithmetic on two Integer literals
  (`60 * 60 * 24`), a Const or Enum member the type cannot hold, an Optional
  default past its parameter's range, a For counter whose last increment
  passes its type, an assignment that rounds past the target's range, and
  `CInt`, `CByte`, `CLng`, `CSng`, `Hex`, `Abs` and unary minus on a value
  outside the result's range.
- **Handler flow** (#117): a procedure that falls into its error handler, a
  `Resume` with no error, a `Return` with no GoSub, a property that calls
  itself.
- **Runtime argument values** (#118): `Asc("")`, `Sqr(-1)`, `Log(0)`,
  `MonthName(13)`, `Round(1, -1)`, `DateSerial` past its range, `Split` with
  a limit of 0, `InStrRev` with a start of 0, `DateAdd` with an unknown
  interval, an invalid `Like` pattern, `Err.Raise 0`, a `Mid` statement past
  a known length, and the conversions that cannot produce a number, Boolean
  or Date.
- **String arithmetic** (#119): `"abc" + 1`, `"abc" * 2`, `-"abc"` and the
  other operators that coerce a string the runtime cannot read as a number.
- **Array bounds** (#120): an index outside an array whose bounds the code
  makes plain, from `Dim`, `Array(...)`, `Split` on literals, a Range
  literal's `Value` or the last pass of a For, and `ReDim a(-1)` under
  Option Base 0.
- **Collection and Variant misuse** (#121): an index or key no element has,
  a key added twice, a Variant holding a number or string used as an object
  or an array, an array Variant beside a scalar operator, `For Each` over an
  unset collection (424), and a member neither `Application` nor its
  worksheet functions have, or a `New Collection` behind an Object variable
  has not got (438).
- **Host arguments** (#122): index 0 into any 1-based Office collection in
  Excel, Word or PowerPoint, `Cells(0, 1)`, `Range("A0")`, an `Offset` or
  `Resize` off the sheet, a sheet name Excel refuses, a multi-cell address
  literal read as a scalar, `Document.Range(-1, 0)` and `Slides.Add 0`.
- **File statements** (#123): file number 0, a number used after `Close`, a
  read on a file opened For Output or a write on one opened For Input, a
  number opened twice, and record 0.
- **Declaration errors** (#124): a Property Let whose value type differs from
  the Get, a local named after its Function, a variable sharing a procedure's
  name, WithEvents on Object or Collection, Option Private Module in a class,
  a ByVal or Optional array parameter, a second Deftype for a letter, and a
  bracketed variable name.
- **Statement errors** (#125): `Next i, j` against the wrong loops, a
  non-Variant control variable over an array, an Implements member left out
  or implemented with another signature, a Collection beside an operator, a
  Sub read as a value, a module name called as a procedure, `Set v = 5`,
  `1.5%`, `1E400` and `Rem` after `Then`.
- **Line continuations** (#126): the 25th in one line, one followed by an
  empty line, any inside an Enum body, and one between a Declare's Lib string
  and its parameter list.
- **Closed interfaces in every host** (#127): Word, PowerPoint and Access
  types now carry their hidden members and prove a member absent where the
  registered type library marks the interface NONEXTENSIBLE, so
  `r.SomeCustomMacro` on a Word Range is the compile error the VBE gives,
  while Document, Form, Report and Control stay open. The shared Office
  types never prove absence.

## [10.8.0] - 2026-09-25

- **Parts of a module, read and edited in one call** (#95). `xlide_readModule`
  takes `ranges` (line ranges) and `procedures` (names) and returns each part
  under a line naming its lines. The new `xlide_editModule` replaces line
  ranges, replaces whole procedures by name and inserts after a line, any
  number of edits in one call, each numbered as the read showed the module. It
  requires that read's contentToken and refuses edits that touch the same
  lines. The result names the lines each edit now occupies and the module's
  new token. A chat-driven edit gets the same before/after diff and Keep /
  Revert as a write. A procedure's lines are its comment lines, header and
  End line; the blank lines between procedures are left alone.

- **`xlide_importModules`** (#92). Agents can apply a folder of `.bas`, `.cls`
  and `.frm` files to a file, as Import Modules from Folder does: standard
  and class modules updated or created, document and form modules updated
  when the file has them, the rest skipped and said so. The confirmation
  says what the folder would update, create, delete and skip. `modules`
  limits the import to named files, and the folder defaults to the one the
  last export recorded. A chat-driven import shows a diff and Keep / Revert
  for each module it wrote.

- **Keep All and Revert All** (#94), above the XLIDE tree while any agent
  edit awaits a decision. Revert All asks first and leaves alone a module
  changed again since the agent wrote it.

- **The agent instructions name `.mcp.json`** (#93). In VS Code the MCP
  server's block goes in `.mcp.json` at the top of the workspace folder,
  which VS Code reads natively (so GitHub Copilot in Agent mode gets the
  server's tools) and Claude Code reads for the project. The instructions
  also name `.vscode/mcp.json`, the new tools and the tree's Keep All and
  Revert All, and no longer say Access databases cannot be imported: a
  module written into an Access database takes effect when Access next
  opens it.

- The Import Modules from Folder preview and the new tool apply an import
  through one path, so an agent's import leaves the same audit entries and
  reloads the same editors as yours.

- **A workbook's sheets are a Sheets folder in the tree**, in tab order. A
  sheet's module is named the way the VBA editor names it, `Sheet1 (Budget)`.
  A sheet with shapes and no module is a row of its own, and the sheets with
  neither sit last in Sheets With No Modules or Shapes. A sheet's Shapes
  folder appears only when it has one or more shapes. The sheet list comes
  from the workbook itself, for `.xls`, `.xlt`, `.xla` and `.xlsb` too, which
  keep it in binary records XLIDE now reads: those formats list their sheets
  and modules the same way, and only their shapes stay unread. Chart sheets
  are listed. The old Sheets With No Module folder depended on the shapes
  listing, so it came late, only for the OOXML formats, and not at all when
  a drawing could not be parsed. A shape added or removed through XLIDE
  moves its sheet between the folder's rows at once; one added in Excel
  shows there on the next refresh.

- **A folder the tree had let go of folds again.** Switching tabs leaves no
  editor active for a moment, which folds every folder in the folder layout;
  a reveal still under way then opened the previous module's folders again,
  and the tree, believing nothing open, left them so on the next move. The
  tree now folds from what VS Code reports open.

## [10.7.2] - 2026-09-24

- **The xlide-mcp server's edits show in the XLIDE tree** (#91). The MCP
  server writes the file in its own process, so XLIDE saw its edits only as a
  file that changed on disk: no diff, no Revert. From xlide_mcp 1.1.0 the
  server tells XLIDE what each tool call changed. Each module it writes gets
  the before/after diff and the Review, Keep and Revert actions in the tree,
  as a write through XLIDE's own tools does. Open modules reload at once. A
  rename carries the review to the module's new name, and a delete ends it.
  The server's first write to a file the tree only lists now refreshes the
  tree as well; that write used to go unnoticed. A window acts only for a
  file it shows, in its tree or with a module of it open, so a window on
  another folder opens no diff.

- **Mirror MCP server edits**, a toggle in the Agent Instructions dialog, and
  the setting `xlide.agent.mirrorMcpEdits`, on by default. While it is on,
  the window listens on 127.0.0.1 behind a random token, recorded in a file
  only you can read, and turning it off closes the port. The diff and the
  Keep and Revert actions also follow `xlide.agent.showWriteDiffs`. Desktop
  only: a browser has no port to listen on.

- **The agent instructions cover mirroring.** The text the Agent Instructions
  dialog copies tells an agent on the MCP server what the toggle does, and
  how to read the `xlide_vscode` field of the server's results. An agent
  whose edits reached no XLIDE window can then tell you to turn the toggle
  on.

- **A module the tree opened after you left it folds again.** With auto
  expand and collapse on, a module whose tab closed while the tree was still
  revealing it stayed open with no tab, beside the module being edited. A
  quick switch away could leave one open the same way. The module in front
  keeps its row open and its procedure marked through the reloads a mirrored
  edit causes.

## [10.7.1] - 2026-09-23

- **What a one-line If runs after a colon belongs to the If.** In
  `If conn Is Nothing Then ACCT = CVErr(xlErrNA): Exit Function`, the
  `Exit Function` runs only when `conn` is Nothing. XLIDE split the line at
  the colon, reported the next line as unreachable and offered to delete it.
  Every statement to the end of the line is now part of the If's Then or
  Else. A `Set x = Nothing` or an `Erase` there no longer makes the next line
  report an unset object or an unallocated array, and a `Set` inside a
  one-line If no longer leaves the object reported as Nothing after it.

- **A comment ending in ` _` runs on to the next line** (#82). The VBE takes
  that line as comment text, so an `End Sub` or `Debug.Print` on it no longer
  reports as code, Format Document leaves it exactly as written, and it is
  colored as a comment. The same holds for `Rem` and for a comment on an
  `#If` line.

- **A line continuation with spaces after the `_` is a continuation** (#83).
  The VBE reads it as one and drops the spaces, and so does Format Document.
  The next line no longer reports a missing `Then` or a call to a variable.

- **`If x Then:` is a one-line If** (#84). Format Document no longer indents
  the lines after it as its body.

- **`Needs, 2` is a call** (#85). A comma right after the name opens the
  argument list with or without a space, so a missing required argument is
  reported there too.

- **Variables named `text`, `binary` or `output` keep their spelling** (#86).
  `Text`, `Binary`, `Output`, `Step`, `Error`, `Lib` and the other words that
  are keywords only inside their own statement are now keywords only there.
  `Option Compare Text` is still capitalized, and a variable called `text` is
  not. A member written `.text` is left as written, as `.value` is.

- **`1.`, `&17`, `=>`, `=<` and `><` are read as the VBE reads them** (#87):
  as `1#`, `&O17`, `>=`, `<=` and `<>`, and `a < > b` with a space inside as
  `<>`. Checked against Excel, the VBE also reads `&1` after a value as an
  octal number, so `s = "a" &1` does not compile and is now reported, while
  `s = "a" &9` is still a concatenation.

- **A block If closed with the one-word `EndIf` is closed** (#88). The lines
  after it no longer report as unreachable, and Format Document, Smart Enter
  and the editor's outdent all take `EndIf` as `End If`.

- **`Err.LastDllError` is spelled the way the VBE writes it** (#89).

- **`Shape.Duplicate` returns a Shape and `SparklineGroup.SeriesColor` a
  FormatColor** (#90), as Excel's type library declares them. A `Charts` or
  `Worksheets` collection can be assigned to a `Sheets` variable, which is
  what those properties return.

## [10.7.0] - 2026-09-23

- **Shapes are in the tree.** A worksheet's shapes sit in a Shapes folder
  under its module, above its procedures. A Word document's are under
  ThisDocument, with a row for the body and for each header or footer that
  holds one, and a presentation's slides are a folder under the project, each
  slide with its shapes under it. Excel gives a sheet its module only once the
  VBA editor is opened after the sheet was added, so a workbook can carry
  sheets with no module; those have a folder of their own, Sheets With No
  Module. A save from the application refreshes the rows, and a file whose
  shapes are not on screen is not read again for them.

- **Every property of a shape in one editor.** Clicking a shape opens it in
  an editor tab: its name, alt text and visibility, where it sits and how big
  it is, its rotation, text and font, its fill and outline, where it stacks,
  the Sub a click runs, and a form control's cell link and input range. Save
  writes only what you changed, as one edit that goes through the same
  coordination with Office as a module save, and closes the tab. A change
  XLIDE cannot make keeps the tab open with the reason. Each shape shows only
  what its kind takes in its application, from the same table the writer
  checks. Add Shape, on a Shapes folder, a slide or a story, opens the same
  form for a new one, and a shape's menu deletes it.

- **Link a shape to a Sub, unlink it, or go to it.** Link to Sub offers the
  Subs a click can run, under the rule the applications use: Public, with no
  required parameter, named with its module when two standard modules share
  the name or the Sub lives in a sheet's module. The editor lists the same
  Subs. Word runs no macro from a shape, so a Word shape offers no link and
  the editor says why.

- **Shape looks are read and written in all three applications.** Fill,
  outline, rotation, font, visibility and stacking order, in Excel, Word and
  PowerPoint. A look a shape takes from its style and the theme is read too,
  so the editor shows the color the application shows. Text that sets no font
  of its own is followed the way each application does it, measured by having
  the application report files whose layers disagreed: PowerPoint takes the
  presentation's default text style (a placeholder, its layout and master),
  and Word the paragraph's style and the document's defaults before the
  shape's white theme text. The writes were compared with files each
  application saved after making the same changes, and Excel, Word and
  PowerPoint each opened files XLIDE had formatted, with nothing to repair,
  and reported every look as written. Excel's turned cell anchor for a shape
  rotated 45 to 135 degrees, Word's VML copy of a top-level shape and Word's
  stacking heights are kept as each application keeps them.

- **The agent tools take the same properties.** `xlide_editShape` sets
  `hidden`, `rotation`, `zOrder`, `fill`, `line` and `font`, on an add as well
  as a change, and `xlide_listShapes` reports them, with each worksheet's code
  name.

- **Text given to a new slide shape is the slide's size.** It came out at 11
  points, Excel's default, where PowerPoint's own new shapes show 18, and it
  sat left in an AutoShape that PowerPoint centers. Text typed into an empty
  slide shape takes the format of its paragraph mark, as it does in
  PowerPoint.

- **A shape added to a Word document lands on top.** It was given the same
  stacking height every time, so it could sit under shapes already there. It
  now takes the highest height plus 1024, the step Word itself uses.

- **Moving a Word drawing canvas keeps the shapes inside it.** The move
  rewrote the fallback (VML) copy of every shape in the canvas to the
  canvas's own size and position. Only the canvas's own copy moves now.

- **For contributors:** `npm run test:office` has the shape look checks, and
  a form designer test that timed out under the full suite's load has room of
  its own.

## [10.6.0] - 2026-09-22

- **A macro-enabled file with no VBA in it can be given a project.** 10.5.0
  stopped calling such a file a load failure. Its "No VBA in this file yet"
  row now offers Add VBA Project, as its click and as an inline button, and
  the command palette has it too. XLIDE writes the project the way the
  application would, with a document module for the workbook and for each
  sheet under the code name Excel would give it. The applications checked the
  result themselves: Excel opened .xlsm and .xlsb files, one with a chart
  sheet and one with a dialog sheet and a macro sheet, with nothing to repair,
  ran code added to the new project and saved them. Word did the same with a
  .docm and PowerPoint with a .pptm. It works on the macro-enabled Office Open
  XML formats: .xlsm, .xlsb, .docm, .pptm and their templates and add-ins. A
  legacy .xls, .doc or .ppt still gets its first macro in its application.
  Excel keeps a project only while it holds code, so a workbook saved in Excel
  before any is written loses it again. An agent that cannot write the first
  module is told to ask for the project to be added.

- **A save refused because the file is held names what holds it.** XLIDE
  saves by renaming a temp file over the container, and Windows refuses that
  while anything has the file open. The message named the file's application,
  a guess that was wrong for Word holding a read-only copy, a second Excel,
  OneDrive syncing or a backup agent. XLIDE now asks Windows' Restart Manager,
  the API behind Explorer's "the file is open in ...", and names the processes
  that hold the file: "Microsoft Word (WINWORD.EXE, process 4242)". The lookup
  lists processes and asks nothing of them, takes about 300 ms, and falls back
  to the application's name where it cannot answer. The agent tools pass the
  message on.

- **The read-only copy XLIDE reopens after a save comes back where you were,
  and Excel's is on by default.** A workbook open read-only in Excel does not
  lock the file, so a save goes through and Excel keeps showing the old copy.
  `xlide.officeIntegration.reopenReadOnlyAfterSave`, now on by default,
  reopens it after each save, in the background, with the sheet, selection
  and scroll you had and without running Workbook_Open again, so a read-only
  window follows your edits. Word and PowerPoint lock the file even when it is
  open read-only, so XLIDE closes and reopens the copy there around every
  save. That now includes a copy you opened yourself, and it comes back with
  your selection in Word and on your slide in PowerPoint. A read-only copy you
  have typed into is never closed.

- **An editor follows a module renamed in the VBE.** Renaming a module there
  and saving, with its editor open in XLIDE, refreshed the tree and left the
  editor on the old name, marked deleted, showing a module the project no
  longer had. The editor now moves to the new name at the same place. One with
  unsaved edits stays where it is, as it does for XLIDE's own rename, and a
  deleted module is never taken for another that holds the same code.

- **Ctrl+Alt+O opens the file in its application, and the status bar says
  which file.** Ctrl+Alt+Shift+O opens it read-only. With no tree row to go
  on, the key works out the file you mean: the one picked in the XLIDE
  sidebar, the one whose module is in front, the one you last had a module
  open from, or the only one in the workspace. With several files and none of
  those, it does nothing rather than guess, and the status bar says
  "ambiguous".

- **The tree keeps up when the editor moves quickly.** Switching tabs faster
  than the tree could reveal left it on the wrong module. Each switch started
  its own reveal, a late one expanded a module the editor had already left,
  and VS Code reports that expansion exactly as it reports a click, so the
  tree then followed the stale module. Switching now settles into one reveal
  of the last module. The tree also catches up when it is shown again after
  the editor moved behind it, and reveals a module of a project it has not
  loaded yet. It keeps the project open and the caret's procedure marked
  across a refresh or a save: a refresh used to hand rows ids VS Code still
  held folded, and a save moved every procedure's row. A module whose
  `@Folder` changes while you edit it takes its open folders along.

- **A comparison with a read-only property is not an assignment to it**
  (#78). An `ElseIf` header, a single-line `If`'s condition, a `Case` header
  or a call given a comparison, such as `Debug.Print w.Part = "a"`, was
  reported as assigning to the property. Found in ReDim's ReDimUI, which
  compiles and runs. A target is now one receiver chain ending in the member.
  A real assignment, in a `With` block, after `Let` or in a single-line
  `If`'s branch, is still reported.

- **`Worksheets.NoSuchMember` is reported** (#79). The VBE refuses it: the
  type library returns `Sheets`, which is closed, from every `Worksheets`
  property, while XLIDE took the library's open `Worksheets` interface and
  let any name through. The two list the same members, so XLIDE treats
  `Worksheets` as closed too, and `Worksheets(1)` stays a Worksheet.

- **A `Mid$` or `MidB$` statement modifies its target** (#80). The lexer
  gives the type character a token of its own, so the target of
  `Mid$(s, 1, 1) = "x"` read as only read. Extract Method, the refactorings
  and the reference highlights saw `s` as never modified.

- **A procedure closed with the wrong End keyword ends there** (#81). The VBE
  accepts `End Function` as the closer of a `Property Get`, and XLIDE warns
  about the mismatch. The analyzer's parser waited for `End Property` and read
  every module-level line after it as part of the procedure, so a declaration
  there was reported as inside a procedure. It is now reported for coming
  after one.

- **Members the type library hides are known.** The models came from the
  reference documentation, which leaves out what the library marks hidden, so
  a closed type refused them: `ThisWorkbook.Title` in ReDim's HostProbe was
  "member not found" in code that compiles. Read from the libraries
  themselves, Excel's Workbook lacked 28, Worksheet 10 and Chart 52, Word
  lacked 332 and PowerPoint 200, and no visible member was missing. They now
  resolve and hover, marked hidden, and are never offered. A hidden global
  called bare, such as Word's Office Assistant, no longer reads as "Variable
  not defined". A bare `Save` in Excel, hidden on Application and absent from
  Global, is still not accepted.

- **A call to a function that returns an array counts its arguments
  right.** `Bridge.EmptyBytes()`, against a function declared
  `EmptyBytes() As Byte()`, was reported as "expected 1 argument" in
  vbaSQLBridge's tests, which run. The parameter list was read to the last
  `)` of the signature, which belongs to the return type. A `)` inside a
  quoted default value no longer unbalances the list either.

- **PowerShell that XLIDE runs for Office arrives as it was written.** Scripts
  went to PowerShell joined onto one line with "; ", which turns a `}` before
  an `else` into `}; else`: it parses, then fails when it runs. They now go as
  -EncodedCommand with their own line breaks and are parsed whole, like a
  script file.

- **For contributors: `npm run test:office`** runs the checks only real
  Office can answer, against Excel, Word, PowerPoint and Access on Windows,
  on scratch copies of the fixtures. Excel runs in instances the suite starts.
  Word, PowerPoint and Access are skipped while you have them open, and
  nothing already running is attached to.

## [10.5.0] - 2026-09-22

- **A file with no VBA in it is no longer a load failure.** A workbook saved
  as .xlsm before the first macro is written carries no VBA project at all -
  Excel writes no `vbaProject.bin` part into it - and XLIDE showed
  "Load failed - click to retry" over a file it had read perfectly well. The
  tree now says "No VBA in this file yet", with no warning and nothing to
  retry, and the same for a .docm, a .doc, an .xls and a .ppt that have never
  held a macro.

- **Listing what such a file holds answers "nothing", and succeeds.** Modules,
  references, protection, project info and Validate Project all report the
  empty truth instead of raising. Its sheets, cells and shapes were always
  readable and writable, and still are. Asking for a module by name, or
  writing one, still refuses - XLIDE cannot put the first macro into a file
  that has none - but it now names the file, says what it is, and says to
  write one macro in the host application and save.

- **The agent tools say which state a file is in.** An empty `[]` could not be
  told from a read that went wrong, so `xlide_listModules` and
  `xlide_getProjectInfo` now add one line when they find no code: whether the
  project exists and will take a new module, or whether the file holds no
  project at all. A new `hasVbaProject` engine call answers the same question
  directly.

- **The tree follows a change made outside XLIDE with nothing of the file
  open.** Renaming a module in the VBE and saving, or writing one through the
  MCP server in its own process, left the tree listing what the file held when
  it was last read. XLIDE armed a file watch only for projects with a module
  document open, which is not the state of a project you are only looking at.
  A save that replaces the file through a rename reports a change rather than
  a create - measured in VS Code 1.138 on Windows - and nothing was listening
  for it.

- **A module's own `Private Type` no longer reads as an ambiguous name.** Two
  libraries in one workbook can each define a type of the same name, one of
  them privately: ROneCOne keeps `JsonTextBuilder` private to a class while
  ModernJsonInVBA exports one. VBA compiles that and the private type wins
  inside the class; XLIDE called the name ambiguous in the module that had
  settled it. A name two *other* modules both export is still reported, which
  is the "Ambiguous name detected" the VBE gives. Both measured against the
  VBE.

## [10.4.3] - 2026-09-21

- **A class name two applications share now reads as the right one.** `Range`
  is Word's and Excel's both. Hovering `Dim rng As Word.Range` in a workbook
  that references Word said "Excel host type" over Word's own description of
  the type: the label came from the bare name's alias, which the host wins,
  rather than from the qualifier written in the source.

- **The bare name is offered as the host's type.** A merged model lists the
  referenced library's types first, so `Range` in the declared-type list was
  the referenced application's while the analyzer resolved the same word to
  the host's - pick it from the list and what you wrote was then checked
  against the other application. Both now follow VBA's own rule: the
  reference list with the host at the top, and `Excel.Range` to reach the
  other one.

## [10.4.2] - 2026-09-21

- **`Application.Match` is no longer reported as a missing member.** It is a
  worksheet function called straight off `Application`, it sits on no
  interface in Excel's type library at all, and it compiles and runs - Excel
  resolves it when the code runs. XLIDE underlined it in red. So did every
  other one: `VLookup`, `Sum`, `CountA`, `Index`, `Transpose`.

- **The rule now follows the type library, not just the member list.** A COM
  interface marked NONEXTENSIBLE can gain no members at run time, so the VBE
  refuses a name that is not on it; without that flag VBA compiles the call
  and asks for the name when it runs. Only four of the 35 Excel types XLIDE
  had complete member lists for are closed - `Worksheet`, `Chart`, `Sheets`
  and `Workbooks` - and those still report. `Application`, `Range`,
  `Workbook`, `Font` and the rest no longer do. Measured with the type
  library's own flags and confirmed against the VBE on seven receivers, which
  agreed every time.

- The cost, stated plainly: a typo on an extensible type is now caught when
  the code runs rather than while it is written. `Me.asdf` in a ThisWorkbook
  module goes with it, since the analyzer reaches it through `Workbook`.
  Underlining code that works was the worse of the two.

- **A referenced application's members are labelled with their own
  application.** In a workbook that references Word, hovering `wd.Visible`
  said "Excel host property" because a merged model carries one host name -
  the project's own. It now says Word, and completion offers a Word type as a
  "Word type" rather than an "Excel type" (#77).

## [10.4.1] - 2026-09-21

- **A module folds back up when its last editor tab closes.** The tree
  followed the editor into a module and expanded it, but only focus moving
  elsewhere took it back - and focus moves to the Output panel, a terminal or
  a webview while the module is still open, so that could not be the signal.
  Tab closure is now its own: the module collapses, the folders go back to
  their resting shape, and a module still open in another tab group is left
  alone.

## [10.4.0] - 2026-09-20

- **A reference can be taken away again.** **Remove Project Reference** on a
  project in the tree lists what the project declares and cuts the one you
  pick, the way unchecking it in `Tools > References` does. A reference is a
  run of records rather than one - the name in two encodings, the libid, and
  for a control reference four more - and the whole run goes, leaving every
  other byte of the project as it was.

- **It says what will break first.** Removing a library your code still names
  early bound stops the whole project compiling. XLIDE names the modules that
  would break and asks before it does it, which the VBE's own dialog never
  does. Microsoft Forms is refused outright while the project still has a
  UserForm, since that reference is what makes a form instantiable.

- **`xlide_removeReference`** does the same for an agent, after the usual
  confirmation. Removing one the project does not have changes nothing.

- The round trip was measured against both hosts: a workbook XLIDE added a
  reference to and then removed opens in Excel with its modules and its
  original reference list, and a document XLIDE cut Excel out of opens in
  Word with the project-kind reference beside it intact.

## [10.3.0] - 2026-09-20

- **Naming an application the project does not reference is now an error, with
  the fix attached.** `Dim doc As Word.Document` in a workbook with no
  reference to Word does not compile - the VBE says "User-defined type not
  defined" and stops compiling the whole project - and XLIDE reports it as
  `missing-library-reference`, once per library per module. The quick fix
  writes the reference into the project, and **Add Project Reference** on a
  project in the tree does the same without waiting for an error. Excel, Word,
  PowerPoint and Access can be added.

- **Late binding is left alone.** `Dim xl As Object` with
  `CreateObject("Excel.Application")` names nothing from the library and needs
  no reference, so it is never reported. Both halves were measured against the
  VBE: the early-bound declaration is rejected, the late-bound one compiles.

- **Live diagnostics and Analyze Project read the project's references.**
  10.2.0 taught the analyzer to resolve another application's types, but only
  completion, hover, formatting and Analyze Current Module were given the
  reference list. The editor's squiggles and the project-wide pass still
  analyzed against the host alone, so cross-application code was underlined in
  one place and clean in another. Both now carry the list, through the
  analysis worker as well.

- **`xlide_addReference`** lets an agent add a reference it has diagnosed,
  after the usual confirmation. Adding one the project already has changes
  nothing.

- **A reference now counts as a change to the project.** Office runs the
  compiled project rather than the reference records, so a reference written
  beside an untouched compiled cache was invisible to the host: Word ignored
  one added on its own, and noticed the same one only when a module happened
  to be written with it.

## [10.2.0] - 2026-09-20

- **Cross-application VBA is understood.** A project that references another
  Office application's type library can name its types, and XLIDE now reads
  that reference and analyzes the module against both object models. In a
  Word document that references Excel, `Dim xl As Excel.Application` resolves,
  `xl.Workbooks.Add` is checked against Excel's model, `xlOpenXMLWorkbook`
  is a known constant, completion after `xl.` offers Excel's members, and
  canonical casing knows Excel's spellings. A typo like `wb.SaveAsx` is now
  caught; before, nothing in the module was checked at all. Excel, Word,
  PowerPoint and Access are covered in every combination, including one
  application driving another instance of itself.

- **A reference XLIDE has no model for stays silent.** stdole, the shared
  Office library and any third-party DLL resolve to no host, and silence is
  the answer for them rather than a guess - the same rule the analyzer
  already applied to an unmodelled host. A project that references nothing
  is analyzed exactly as it was.

- **The project's own host wins an ambiguous name**, which is how VBA
  resolves one: by the order of the reference list, with the host at the top.
  In a Word document that references Excel, `Dim r As Range` is still Word's
  Range.

- **`xlide_listReferences`** reports the type libraries a project declares,
  as `Tools > References` lists them: the name, whether it is a registered
  library, another VBA project or a control, and the libid carrying the
  library's GUID and version. It says which applications a project drives
  before an agent reads code that names one.

## [10.1.0] - 2026-09-20

- **Shapes are no longer an Excel-only feature.** `xlide_listShapes` and
  `xlide_editShape` now read and write shapes on a PowerPoint slide and on a
  Word surface as well as on a worksheet, and link a slide shape to the Sub
  a click runs. The `sheet` parameter is now `surface` - a worksheet name, a
  slide (`Slide 2`, or its name), or a Word story (`Document`, `Header`,
  `First Page Footer`) - and `sheet` is still accepted. Excel keeps placing
  a shape by the cells it covers; Word and PowerPoint use `left`, `top`,
  `width` and `height` in points, which is what their object models use.

- **PowerPoint shapes.** Add, move, resize, rename, retype, describe and
  delete AutoShapes and text boxes on any slide, and set or clear the macro
  a click runs. Slides are addressed in presentation order rather than by
  their part numbering, which does not renumber when slides are reordered.
  A macro is checked against the project before it is written, because
  PowerPoint itself finds a missing one only when someone clicks the shape.

- **Word shapes, on every surface a document has.** The body, each header
  and each footer are listed and edited separately, found through the
  section references rather than the file names - Word writes the even-page
  header as `header1.xml` and the one every other page uses as
  `header2.xml`, so a tool that guessed would edit the wrong one. A shape
  written twice, as modern DrawingML and as a VML twin for Word 2007, is
  kept consistent in both copies when it is renamed, moved, resized or
  retyped. Drawing canvases and the groups inside them are listed with their
  members.

- **Word shapes cannot run macros, and the tool says so.** A Word `Shape`
  has neither `OnAction` nor `ActionSettings` - read from the live type
  library, hidden members included - and the file format has nowhere to keep
  a macro link. Asking for one is refused with that explanation and a
  pointer to `FormField.EntryMacro`, rather than silently writing an
  attribute no host would read.

- **A slide placeholder now reports where it sits.** A title or body
  placeholder almost never carries a transform of its own: PowerPoint
  reports the box it inherits from the slide layout, and behind that the
  master. XLIDE read only the slide part and so reported no position at all
  for the title of every deck that is not blank-layout. Measured against
  PowerPoint on a two-layout deck, every number now matches.

- **Eighteen more AutoShapes can be added**, bringing the set to
  twenty-one: parallelogram, trapezoid, diamond, octagon, triangle, right
  triangle, hexagon, cross, pentagon, cylinder, cube, bevel, folded corner,
  smiley face, donut, the "not allowed" symbol, block arc and a five-point
  star alongside the rectangle, rounded rectangle and oval. Each one's
  geometry and the name the host gives it were read from a file holding one
  of each that Excel, Word and PowerPoint saved, because neither is
  derivable: `msoShapeCross` writes `plus`, `msoShapeRegularPentagon` writes
  `pentagon`, and `cross` and `star5` are real preset names belonging to
  other shapes.

- **A new shape is named as the file names it, not as the object model does.**
  All three hosts write the same labels, but Excel's and PowerPoint's
  `Shape.Name` reports a legacy name for eight of the twenty-one: it says
  "Rounded Rectangle", "Can", "Donut" and "5-Point Star" where the file it
  saves says "Rectangle: Rounded Corners", "Cylinder", "Circle: Hollow" and
  "Star: 5 Points". Word's object model reports the written names. XLIDE
  writes the file, so a shape it adds is named the way the host would have
  named it.

- **A connector is now reported as `line`**, the word the object model uses
  (`msoLine`), where the shape tools previously answered `connector`. This
  is the only renamed value; a shape's own name, such as `Straight Connector
  5`, is unchanged.

- **The agent instructions recommend the xlide-mcp MCP server.** An agent
  that cannot call XLIDE's tools was pointed at three Python libraries; the
  copied text now names one MCP server instead, and leads with the `uvx`
  configuration that installs nothing at all - uv fetches the server on its
  first run and brings its own Python, so a machine with neither can still
  run it. `pip install` stays as the alternative. The text also gives what
  `--root` refuses, to call `xlide_doctor` first, and the tools it offers
  for VBA, UserForms, Power Query, sheets and shapes. Nothing is added
  without the user's word, as before.

## [10.0.0] - 2026-09-19

- **XLIDE runs in the browser.** Press `.` on a GitHub repository that holds
  an `.xlsm`, `.docm`, `.pptm` or `.accdb` and its VBA opens in github.dev
  with nothing installed: the project tree, the module editor with syntax
  highlighting and live diagnostics, analysis and the refactorings. Nothing
  about the desktop build changes. The whole container engine already needed
  no Office and no COM, so what stood in the way was Node itself - the
  compression, the filesystem, `Buffer`, `path` and `crypto`. Each now sits
  behind one module with a desktop half and a browser half, and the browser
  half is written out rather than depended on: XLIDE still ships with no
  runtime dependencies. Every one of those is held byte-identical to Node's
  own answer by its tests.

- **What the browser cannot do, it says so.** Running VBA unit tests,
  opening the file in Excel, Word, PowerPoint or Access, the git change
  marks, creating a new macro-enabled file, and VB6 projects all need a
  desktop, and none of them are offered in a browser rather than failing
  when used. Saving a PowerPoint presentation and creating an Access form or
  report refuse with a message naming the desktop editor. The marketplace
  listing declares the same limits.

- **The tree no longer collapses the workbook you are working in.** Opening
  a module, clicking its editor tab from a non-XLIDE tab, or switching
  between the Tree and Folders layouts each collapsed the workbook row, and
  the module row with it. The tree identified a project by a path string
  compared as text, so one workbook reached it under two spellings and it
  could not recognize its own active project. Every row, cache and timer in
  the tree now keys on the project's identity instead.

- **Reading an Access database in a browser no longer fails.** The numeric
  accessors an `.accdb` needs - doubles, floats, variable-width and 64-bit
  integers - were missing from the browser's `Buffer`, so opening one landed
  on "undefined is not a function". The shim now carries every accessor the
  engine uses, and a test reads that list out of the source so one added
  later cannot go missing.

- **Changes made outside XLIDE are seen again in a virtual workspace, and
  the sidebar's file settings open there.** Both built a `file:` path for a
  workspace that has none, so the watcher watched nothing and the settings
  file would not open.

- The unused-code checks are on. `noUnusedLocals` and `noUnusedParameters`
  now run with every type-check, which is what catches an import left behind
  by a refactor - including one that would have pulled `child_process` into
  the browser build.

### Internal

- One `activate()` serves both builds. Everything that differs - the change
  marks, the analysis worker, the designers, the language model tools, the
  commands that launch Office, the temp-directory sweep - is reached through
  `src/platformFeatures.ts`, whose browser half declines. There is no second
  entry point, so the two platforms cannot drift.
- `src/util/webBuffer.ts`, `webPath.ts`, `webCrypto.ts` and
  `src/vba/inflate.ts` replace `Buffer`, `path`, `crypto` and zlib's inflate
  for the browser. Node is the oracle for all four, and two of them also
  assert they implement every member the codebase calls.
- `tests/webBundle.test.ts` bundles the extension for a browser, runs it
  with `Buffer`, `process`, `require`, `__dirname` and `__filename`
  unavailable, and reads and writes a real workbook through a stand-in
  `workspace.fs`.
- `commands/miscCommands.ts` keeps the commands every build has; the ones
  that launch an Office application moved to `commands/officeAppCommands.ts`.
  `util/powershell.ts` keeps quoting and the option types; the spawner moved
  to `util/powershellNode.ts`.

## [9.0.0] - 2026-09-19

- **Formulas work as typed in Excel 365.** `=XLOOKUP(...)`, and every other
  function added since Excel 2007, showed #NAME?, because the file needs a
  prefix the formula bar hides. `=SEQUENCE(3)` and `=A2:A10*2` did not spill:
  Excel read them as `=@SEQUENCE(3)` and showed one value. Formulas are now
  stored as Excel stores one you type, with the spill (`A1#`) and trim-range
  (`A1:.A10`) operators, eta lambdas such as `GROUPBY(..., SUM)`, and table
  references such as `Table1[@Price]`. `xlide_readFormulas` returns them in
  the same form.

- **Writing cells no longer leaves a workbook Excel will not open.**
  `xlide_writeCells` reported success for writes that made the file
  unreadable: a cell written after a formatted empty cell repeated the cell
  beside it; overwriting a formula cell left Excel's calculation chain naming
  it; overwriting the first cell of a filled-down formula left the rest of the
  column pointing at nothing; and a formula Excel's parser rejects was written
  as given - a missing parenthesis, `SUM()`, a `;` between arguments,
  `=LET(x,2,x*3)`, or a function Excel does not have, such as Google Sheets'
  `SPLIT`. Each is fixed. A formula Excel would reject now stops the write,
  and the error names the cell and what Excel objects to.

- **Agents can see and change a sheet's shapes, and link them to macros.**
  `xlide_listShapes` lists the shapes on a sheet: AutoShapes, text boxes,
  lines, pictures, charts, groups, form controls and ActiveX controls, with
  the cells each covers, the macro a click runs, its text, and a form
  control's cell link and input range. `xlide_editShape` adds a rectangle,
  rounded rectangle, oval, text box or form-control button. It moves,
  resizes, relabels and renames any shape, sets or removes the macro it
  runs, a form control's cell link and a drop-down's input range, and
  deletes shapes, taking a picture's image and a chart's parts with it. A
  macro must be a Public Sub with no required parameters that the project
  has, which is what Excel's Assign Macro offers; Excel itself reports a
  missing one only when someone clicks. ActiveX controls are listed but not
  changed, since their code is event procedures in the sheet's module. Every
  kind of edit was checked by having Excel open the file.

- **The sidebar has an Agentic AI section.** Its Agent Instructions button
  opens the instructions an AI agent needs to work with XLIDE, with a Copy
  button and steps for where to paste them: `.github/copilot-instructions.md`
  for GitHub Copilot, `CLAUDE.md` for Claude Code, `AGENTS.md` for ChatGPT
  (Codex) and most other agents. They cover each way an agent reaches a
  file's VBA. Copilot calls XLIDE's tools. For any other agent the
  instructions recommend Python with pyOpenVBA, pyvbaanalysis and
  pyvbaharness, which read, check and run the VBA in the file itself, and
  describe how to use each; the agent is told to ask you before it installs
  anything. Failing that it edits the module documents in the editor, or
  asks you to export and import. A module has no path on disk, so the
  instructions say that before an agent tries the path, and forbid it
  reporting a module as changed because it wrote an exported copy.

- **Renaming a UserForm no longer breaks the workbook.** Rename Module
  renamed the form's code but left its designer under the old name. XLIDE
  could not read the form afterwards, and Excel opened the workbook without
  the form or any other code module, so saving it there lost them. The
  designer is now renamed with the form, as the VBE renames it: its storage,
  and the name on its `Begin` line. Checked in Excel: the renamed form keeps
  every control, and the rest of the project loads.

- **Adding a UserForm to an .xls or .doc no longer loses the project's
  code.** New UserForm created the form's designer at the top of the file
  instead of beside the project. Excel then opened the workbook without the
  form or any other code module, and Word could not open the document's
  macros at all. The designer now goes where the project is, so the form
  opens in both, and its markup and designer open in XLIDE, which before
  reported "Module has no designer storage" for any form in these files.

- **An agent can no longer rename or delete a sheet's or a workbook's
  module.** `xlide_renameModule` renamed `Sheet1` in the project only; Excel
  then kept the sheet's code in a module no sheet owned and gave the sheet an
  empty one, so its event handlers stopped running. `xlide_deleteModule`
  emptied it. Both are refused now, as the tree and the VBE refuse them.

- **A predeclared, exposed class is a class.** XLIDE took any module with
  both `VB_PredeclaredId` and `VB_Exposed` set for a sheet's or workbook's
  module: a factory class in a library, or one given `'@PredeclaredId` and
  `'@Exposed` in XLIDE itself. It was listed as a document module, the tree
  would not delete it, and it could not be renamed. stdVBA's `stdCOM` and
  `stdWebSocket` were two, and their own `Set Create = New stdCOM` was
  reported as an error, since New cannot make a document module. Such a
  class is now listed, analyzed and handled as a class; the sheet and
  workbook modules are unchanged.

- **Renaming an Access form without its prefix follows it.** Renaming
  `Form_Orders` to `Customers` makes `Form_Customers`, but the editors on
  the form and a pending agent review went to a `Customers` that does not
  exist, and `xlide_renameModule` reported that name. They follow the module
  the rename made now.

- **Module names are checked however they arrive.** The tree asks for a name
  the VBE would accept, but an agent's `xlide_writeModule` or
  `xlide_renameModule` and a folder import did not, and could write a module
  named `Bad Name`, `Sub` or `1Leading`, which no code can call. They are
  refused now with the same explanation. Access databases keep their own
  naming rules.

- **Renaming a module to a change of case works.** `Module1` to `MODULE1`
  failed with "Module already exists".

- **A new form can take a name an earlier version left behind.** A form
  deleted by an earlier version left its designer in the file, and New
  UserForm then refused the name.

- **Delete Module works on a UserForm, and removes its designer.** The tree
  offered no Delete for a form, and a delete elsewhere left the form's
  designer in the file, so a new form could not take the name ("A designer
  storage named ... already exists"). The tree offers it now, and the
  designer goes with the form, as do the editors on its markup and designer.

- **Rename Module works on a UserForm.** The tree offered no Rename for a
  form. It does now, and like a class rename it updates the code that uses
  the form: `Dim f As UserForm1`, `New UserForm1`, `TypeOf x Is UserForm1`,
  and every use of its default instance - `UserForm1.Show`,
  `Unload UserForm1`, `With UserForm1`, `Set UserForm1 = Nothing`, in any
  module and in the form's own code. A member of something else
  (`x.UserForm1`), a named argument, and a name a local declaration shadows
  are left alone. The updated modules are left unsaved for review, as with a
  class rename.

- **A form's markup and designer follow it.** Renaming a form moved only its
  code editor; the markup and the designer stayed on a form that no longer
  existed. They now move to the new name, and deleting a form closes them.

- **Open Form Markup shows XML.** XLIDE switched every document of a project
  to VBA the moment it showed, the markup included, so it lost its XML
  highlighting and VBA completion and formatting ran on it.

- **A module stops reporting "not defined" as soon as an agent creates what
  it calls.** When an agent wrote a module calling `HelperMod.Greet` and then
  created HelperMod, or added the procedure to another module, the first
  module kept its "Variable not defined" or "Sub or Function not defined"
  until something touched its own editor. Two things kept it stale. A module
  was analyzed again only when its own text changed or its editor took focus,
  never when another module was written. And the analysis worker keeps its
  own copy of the project, which it refreshes only when a counter moves; a
  rebuild of the project started that counter from zero again, so the worker
  could go on analyzing against the modules as they were before the write.
  Now every other open module of the project is analyzed again 300 ms after a
  module is written, created, renamed, removed or saved, and the worker
  always takes the new copy. In a real VS Code, driving the agent's own write
  tool, the error clears about 0.4 s after the second write; before, it was
  still there after 8 s.

- **An agent's write to a module you have open no longer leaves it dirty.**
  VS Code reloads the open document from the workbook, and XLIDE's canonical
  casing took the reload for typing: 200 ms later it recased the reloaded
  lines, so the agent's `debug.print 1` became `Debug.Print 1` in the editor
  only, and the module showed unsaved changes nobody made. A reload leaves the
  document matching its file, and XLIDE now recases only lines of a document
  that differs from its file. The same went for a restore from git or a revert
  of an open module. Recasing the text you type is unchanged.

- **Casing goes into the save.** Saving within a moment of typing - a quick
  Ctrl+S, or auto-save with a short delay - saved the line uncased, and XLIDE
  then recased the saved module, leaving it dirty again. The casing is now
  written with the save.

- **Closing an editor while a recase is pending no longer logs an error.** The
  recase ran from a timer against the editor it started with, and editing a
  closed editor failed with an unhandled "TextEditor#edit not possible on
  closed editors". It now uses any editor still showing the document, or does
  nothing; a failure for any other reason is still reported.

- **An agent's review diff closes once the change it shows is gone.** An agent
  often tests with throwaway work: a scratch module it creates and deletes, a
  temporary edit it undoes. Each write opened a review diff, and the diff
  stayed open afterwards, titled for a module that no longer existed or
  showing no difference at all. It now closes when the module is deleted,
  when the module's text is back to what it was, or when you revert. Keep
  leaves it open, since the change still stands, and a diff you have typed
  into is left alone.

- **Agents are told to write VBA through `xlide_writeModule`, even into a module
  you have open.** An edit an agent makes to an open `xlide-vba://` document is
  saved into the file like any other, and nothing in VS Code tells XLIDE it
  was the agent's rather than your own typing, so it got no diff and no tree
  badge. The tool's description offered that as an equal path; it now says
  why not to take it, and to edit such a document directly only when you ask.

- **Open modules follow changes saved outside XLIDE.** When the VBE saved the
  workbook, or a git checkout replaced it, an open module went on showing the
  old code, and analysis went on using it: a call into a procedure the VBE had
  just added stayed "Method or data member not found" until the window was
  reloaded. XLIDE now watches the file of every project with a module open.
  A module the change reached reloads, and the modules calling into it are
  analyzed again; in a real VS Code, 0.4 s after the change. Saving unsaved
  edits over a change to the same module stops at VS Code's "file is newer"
  prompt. Unsaved edits to a module the change did not reach save as usual.
  Before, they failed with the same prompt, since every open module of the
  file was taken for changed. A save that changes no VBA - Excel saving
  cells, AutoSave, Access writing a database it has open - refreshes nothing.

- **Saving no longer overwrites an agent's change without asking.** When an
  agent wrote a module you had open with unsaved edits, saving the editor
  replaced the agent's change, with no prompt. XLIDE moved the module's
  timestamp but not its size, and VS Code raises its "file is newer" prompt
  only when both differ. The same went for a refactoring or a sync import
  that wrote an open module. Now such a save stops at the prompt.

- **A module deleted outside XLIDE no longer comes back on save.** If you
  deleted a module in the VBE while it was open in XLIDE with unsaved edits,
  saving the editor wrote it back into the workbook without a prompt. A
  change that kept the module's length, such as renaming `i` to `j`, was
  missed the same way. Both now stop at the prompt.

- **An open module follows its rename.** Renaming a module that was open -
  from the tree or by an agent - left its editor on the old name, showing a
  module that no longer existed. Its text also kept the old module alive for
  analysis, so a call still made to the old name was not reported. The
  editor now moves to the new name, and so does an open review diff. An
  editor with unsaved edits stays put, and its save stops at the "file is
  newer" prompt. Analysis also leaves out any editor on a module the project
  no longer has, so an editor still open on a deleted module no longer hides
  calls to it either.

- **VBA's own enums and modules work as qualifiers.** `VbMsgBoxResult.vbYes`,
  `ColorConstants.vbRed` and `Strings.Left(...)` are ordinary VBA, and Option
  Explicit reported each qualifier as "Variable not defined", where host
  enums such as `XlAxisType.xlCategory` already worked. They now read as the
  VBE reads them: the constants are offered after the dot, and a member the
  enum does not have is reported. `Constants.vbCrLf` in an Excel project is
  VBA's module, as in the VBE, not Excel's Constants enum.

- **The VBA constants match VBA's type library.** `vbFormMDIForm`, `vb3DFace`,
  `vb3DShadow`, `vbMsgBox` and `vbMsgBoxText` were missing, and reported as
  undeclared; `vbModal` and `vbModeless` are now `FormShowConstants`.
  `vbUseCompareOption`, which Microsoft's reference lists but VBA does not
  define, is now reported under Option Explicit, as the VBE does.

- **Doc comments are checked against the procedure they document.** Once a
  Sub, Function, Property, Declare or Event has a `'''` doc comment written in
  XML, XLIDE reports a parameter with no `<param>`, a `<param>` naming a
  parameter the procedure does not have, a Function with no `<returns>`, a
  `<returns>` on something that returns nothing, a tag given twice, and a tag
  left open. Each is a warning with its own code, from `doc-param-missing` to
  `doc-tag-unclosed`, and most have a quick fix: add the missing tags, rename
  a stale `<param>` to the parameter nothing describes, or remove what does
  not belong. A property's summary describes its value, so a Property Get
  needs no `<returns>`, and a Property Let or Set needs no `<param>` for the
  value it receives. A plain-text `'''` note is not XML and is not checked.
  `@xlide-analysis-disable-next-member` now covers the member's doc comment.

- **Renaming a parameter renames it in the doc comment too.** Rename Symbol
  (F2) left `<param name="item">` behind, so the comment went on describing a
  parameter the procedure no longer had.

- **Move to Module takes a procedure's doc comment with it.** The `'''` block
  and XLIDE's directive lines above the procedure stayed in the module it
  left, where they documented whichever procedure came next.

- **Encapsulate Field puts the doc comment on the property.** It stayed above
  the declaration, which became the Private backing field, and the property
  callers read lost its description.

- **Removing an unused module variable removes its doc comment.** The quick
  fix deleted the declaration and left its `'''` block to document the next
  declaration.

- **Suppressing a finding on a continued line no longer breaks the
  statement.** For a finding on the second line of a statement continued with
  ` _`, the "Suppress on next line" fix wrote its comment between the two
  lines, which VBA rejects. The directive now goes above the statement, and
  `disable-next-line` and `disable-line` cover every line of it. Before, they
  missed a finding on any other line of such a statement.

- **Importing a form's designer reaches its open markup document.** An import
  from a folder announced the form's code document, which a designer write
  does not change, and not the markup document it does change. An open markup
  document kept the old designer and could write it back on save.

- **An XLIDE write no longer hides a change saved just before it.** If the VBE
  saved the workbook and an agent then wrote a module before XLIDE looked,
  the write's own timestamp was taken as the only change, and a later save of
  the module the VBE had changed could overwrite that change without a
  prompt. Each XLIDE write now records the file as it was before the write,
  and a change it did not make is still reported.

- **Writing cells respects the Office coordination setting.** An agent's
  `xlide_writeCells` went to the file directly, so with the workbook open in
  Excel it failed on the lock whatever
  `xlide.officeIntegration.coordinationMode` said. It now closes and reopens
  the workbook the way a module write does.

- **Refactorings that change other modules write them the way everything else
  does.** Move to Module and Introduce Parameter wrote the other modules
  straight to the file: no Office coordination, and an open copy of those
  modules, the symbol index and the tree kept the old text. They now take the
  shared write path, and the project is refreshed once at the end.

- **Commands that need a tree row are gone from the Command Palette.** Open
  Module, Find References, New Module, New Class Module, the three new
  designer commands, Open Form Markup, Delete Module, Rename Module, and
  Review, Keep and Revert Agent Change did nothing when picked there. Open in
  Office Application (both), Export Modules to Folder and Import Modules from
  Folder use the open module, and now show only while one is open.

- **A module row in the tree no longer has an Open Module button.** Clicking
  the row opens the module, so the button did the same thing.

- **Clicking a module row opens the row, whatever is in the editor.** The tree
  opened a module's row when the editor moved to that module, so clicking a
  module already in front changed nothing: a row you had folded by hand stayed
  folded. The click now opens the row itself, under the same
  `xlide.explorer.autoExpandCollapse` setting.

- **A row with an agent change has a Review button.** Hovering it shows
  Review, Keep and Revert; Review opens the before/after diff, which before
  was only in the row's right-click menu.

- The automation guide no longer says Access files refuse writes. They have
  been writable since 8.0.

- **`xlide_writeModule` makes a class module when asked.** Its description
  offered `kind: 'class'`, but the tool took no such input and made a
  standard module whatever an agent passed. It takes `kind` now, and refuses
  one that contradicts a module that already exists.

- **Formulas that depend on written cells show their new results.** Excel
  trusts the results a file keeps, so after a write a total over the written
  cells showed the old total until a full recalculation. A write now asks
  Excel to recalculate the workbook when it next opens it.

- **Written cells keep their formatting.** A value written over a date,
  currency or filled cell lost the format, and a new cell ignored its row's
  and column's, so 12.5 in a currency column showed as 12.5. Both now behave
  as typing in Excel does.

- **Arrays and spills behave as in Excel.** Writing one cell of an array
  formula left Excel showing the written value as the array's result, and
  writing its first cell made the file unreadable; such a write is now
  refused, as Excel refuses it. A value written into a spill range now blocks
  the spill (#SPILL!), and a value written over the formula that spills
  clears the spill instead of leaving its old values behind as constants.

- **Cell references past XFD1048576 are refused.** `A0`, `XFE1` and a block
  running past the last row were written into the file anyway.

- **Filled-down formulas read back correctly.** `xlide_readFormulas` rebuilt
  each cell of a filled-down formula from its first, and turned `LOG10(` into
  `LOG11(` a row down and `DEC2BIN(` into `DEC3BIN(`, since they look like
  cell references. It also left whole-row and whole-column references where
  they were, so `SUM(3:3)` read the same all the way down the column.

- **Dates in 1904 workbooks read correctly.** In a workbook using the 1904
  date system, as older Mac workbooks do, dates read four years and a day
  early.

- **A module deleted or renamed away reads as a missing file.** VS Code keeps a
  document for a while after its tab closes, and reads it again when the
  module changes. XLIDE answered with the engine's own "Module not found",
  which VS Code logged as the extension failing, with a stack trace. It now
  answers that the file is gone, which VS Code expects.

- **Reading a huge range no longer runs out of memory.** `A1:XFD1048576` built
  a grid of 17 billion cells before reading any; it is now cut to the cells
  the sheet has.

### Internal

- `VbaProjectIndexService.onDidChangeProject` fires once the service serves
  a project's new content, and `crossModuleGeneration` never repeats across
  a rebuild of the same project.
- An integration suite, `src/test/crossModuleDiagnostics.test.ts`, writes
  through `xlide_writeModule` and watches the calling module's diagnostics.
  `src/test/canonicalCasing.test.ts` holds an agent's write to an open module,
  and an open module moved through, to their exact text and a clean state.
- The two unhandled rejections the integration log printed came from the
  git-compare suite, not from the suite that showed them: VS Code reports an
  unhandled rejection only if the host is still running a second later, and a
  longer run kept it alive.
- `src/projectFileChanges.ts` tells a change XLIDE made from one it did not:
  `runWriteWithHostCoordination` records the file's stamp around every write,
  and `onDidChangeProjectFile` fires for any other stamp.
  `XlideFileSystemProvider.stat` is now async and settles such a change first.
- `src/test/outsideChanges.test.ts` writes to the workbook behind the
  extension's back and checks the reload, the re-analysis, and which saves
  conflict. The "File Modified Since" line every integration run printed from
  the formatting suite is gone; it was this bug.
- `.github/copilot-instructions.md` lists all 22 agent tools, and a test keeps
  it that way.
- The file system provider's sweep of closed documents leaves alone an entry
  made or read in the last second: VS Code lists a document as open only
  after reading it, and the sweep could drop the record of a module being
  opened, so a change elsewhere in the file stopped its save at a conflict.
  The outside-changes suite caught it, 2 ms apart.
- `src/agentInstructions.ts` holds the Agent Instructions text. A test keeps
  it naming every tool in `package.json`, and no tool, chat reference,
  command or button that does not exist. The sponsor card and the new dialog
  share one dialog mechanism in the sidebar webview.
- `src/vba/xlsxShapes.ts` reads and edits a sheet's drawing layer. Two
  workbooks Excel saved, `ShapesFixture.xlsm` and
  `ShapesPictureChartFixture.xlsm`, joined `tests/fixtures/binaries` for its
  tests. No ActiveX control could be made for a fixture, so its test sheet
  follows the documented layout.
- `src/vba/xlsxFormula.ts` parses a formula as Excel's parser does and
  translates between the typed and stored forms; `src/vba/xlsxFunctionNames.ts`
  holds its tables. Every table came from Excel 16 itself: the names it stores
  with a prefix, the argument counts and reference-only arguments of 533
  functions, the 526 it takes as eta lambdas, the 13 whose result can end a
  range, and the names it will not call, found by calling every function name
  in EXCEL.EXE.
- `tests/fixtures/excelFormulaVerdicts.json` holds 1,462 formulas with
  Excel's accept or reject, and a test keeps XLIDE from accepting any Excel
  rejected. `excelStoredFormulas.json` holds 757 formulas with the text Excel
  stored and the text it showed. Five workbooks Excel saved joined
  `tests/fixtures/binaries` for the cell writer's tests.
- `ZipArchive.delete` removes a part.

## [8.3.4] - 2026-09-17

- **No change in behaviour.** Two patterns held raw characters where escapes
  were meant, and the packaged extension carried them as raw bytes: the one
  that turns an Access control's name into its VBA identifier (U+0080 and
  U+FFFF, since 8.3.1), and the one Format Document trims trailing space
  with (U+3000, the ideographic space, since 8.3.0). Each matched the same
  characters as its escape does, so nothing ran differently. They are
  escapes now.

### Internal

- Two test files and `scripts/build-access-code-page-fixture.py` held literal
  accented and Cyrillic characters where escapes were meant. They are
  escapes now, and the names they spell are the same.

## [8.3.3] - 2026-09-17

- **A design edit no longer adds a member named `???` to an Access form.** A
  form's member list is written in a code page, and VBA can only reach a
  control whose name that page holds. Access leaves a control out of the list
  when it cannot: one named in Cyrillic on a machine whose page is 1252, for
  one. XLIDE listed it anyway, with a `?` for each character, so any edit to
  such a form, even a width change, put a member `???` on the form's class.
  XLIDE now leaves the name out as Access does, and spends no ordinal on it.
  No best fit is accepted, because Access accepts none: a name with an
  A-macron is left out, not listed as `A`. Renaming a control out of the page
  drops it from the list, and renaming one into the page adds it. For each of
  those, the list XLIDE writes is byte for byte the one Access 16.0 writes,
  and the code behind the form compiles in Access afterwards.

- **`Me.` no longer offers a control Access left out of the member list.**
  Code cannot reach that control through `Me`, so completion does not suggest
  it.

- **Member names are read in the page they were written in.** The project's
  code page is tried first, as before. Where the list's own bytes fit cp1252
  better, which a project last saved on a machine with another page can
  cause, they are read and written as cp1252, and those members are no longer
  dropped and written again with `?` in them. A member that is kept is
  written back byte for byte.

### Internal

- Measured on Access 16.0, on a machine whose ANSI page is 1252: the names
  are single bytes in that page, and neither the database's collation nor
  PROJECTCODEPAGE changes it. With PROJECTCODEPAGE patched to 1251, VBA went
  on reading the project as cp1252 and Access wrote 1252 back on its next
  save. What a machine with another page writes could not be measured here;
  that it writes its own page is inferred, and nothing assumes 1252.
- `tests/fixtures/binaries/AccessCodePageFixture.accdb` is Access's own,
  built by `scripts/build-access-code-page-fixture.py`. `codePageHolds` in
  `src/vba/codePages.ts` says whether a page holds a name exactly.

## [8.3.2] - 2026-09-17

- **Editing an Access form no longer breaks the code behind it when a control
  is not named as VBA would name it.** The form wizard names a control after
  its field, so `Order Date` is an ordinary name, and VBA reaches it as
  `Me.Order_Date`. Access keeps both names in the design's member list, the
  identifier first, and XLIDE read each entry as a single name. On some forms
  that made every design edit fail with "This TypeInfo stream ends inside a
  name." On others the edit went through and listed `Order Date` itself as
  the member, a name no code can reach, so `Me.Order_Date` stopped compiling
  after any edit XLIDE made to the form.

  Both names are read and written now, for controls, sections and ActiveX
  controls, on forms and reports. For an added control and for a renamed one,
  the member list XLIDE writes is byte for byte the one Access 16.0 writes
  for the same edit, and the code behind the form compiles in Access
  afterwards. A member list that an earlier version damaged is put right by
  the next design edit of that form.

- **A control name VBA could not tell from another's is refused.**
  `Order_Date` beside `Order Date` would give the form two members that VBA
  knows by one name. Access refuses the second name as already in use, and
  XLIDE now does too, before anything is written.

### Internal

- `tests/fixtures/binaries/AccessControlNamesFixture.accdb` is Access's own:
  text boxes named `Order Date`, `Qty-1`, `2ndBox`, `Tax (VAT)` and `Plain`,
  an ActiveX control, a renamed form header and a report, with code that
  reaches each through `Me`. `scripts/build-access-control-names-fixture.py`
  builds it. Every member list in the Access fixtures rebuilds byte for byte,
  and `accessVbaIdentifier` is held to every pair of names Access stored.
- A design edit works out the member list before it writes anything, so an
  edit that is refused leaves the database as it was.

## [8.3.1] - 2026-09-16

- **Saving while the file is open in its application works, in every
  application.** XLIDE saves by renaming a temp file over the container, and
  Windows refuses that rename with `EPERM` while Excel, Word, PowerPoint or
  Access has the file open. XLIDE's lock detection did not recognize `EPERM`,
  so the "appears to be open in ..." notice never showed (a raw rename error
  did) and the coordination modes never started, for any application. It is
  recognized now, and coordination is no longer Excel's alone: Close Tracked
  and Close Force close the file in Word, PowerPoint or Access, retry the
  save, and reopen the file the way it was. Measured on Office 16.0 against
  all four.

- **A save after F5 works in Word and PowerPoint under the default mode.** F5
  leaves the file open read-only. Excel does not lock a read-only workbook,
  but Word and PowerPoint do lock a read-only document or presentation, so
  the next save failed until the file was closed by hand. A read-only copy
  XLIDE itself opened holds nothing to lose, and F5 already closes and
  reopens one on every run, so XLIDE now does the same around a save under
  every mode. A copy open for editing is never closed under Block.

- **F5 honors the coordination mode in Word, PowerPoint and Access**, tracks
  the file it leaves open, and no longer runs the old code when the save
  failed.

- **F5 on a form shows the form in Word, PowerPoint and Access.** Word and
  PowerPoint host UserForms exactly as Excel does, so they get the same
  launcher macro. An Access form or report is opened by name instead, which
  writes nothing into the database.

- **F5 in Access failed whenever you had started Access yourself.** An Access
  the user controls refuses any write to `Visible`, and the script set it.
  And an Access that XLIDE started quit as soon as the script ended, so the
  database did not stay open the way a workbook or document does. Both fixed.

- **Open in Office Application, and a read-only variant, for every
  application.** They replace Open Workbook in Excel and its read-only twin,
  whose command ids stay registered so existing keybindings keep working.
  Access has no read-only open. The sidebar names the application.

- **The Excel Integration settings are Office Integration settings.**
  `xlide.excelIntegration.*` and `xlide.attachToRunningExcel` are now
  `xlide.officeIntegration.*` (`attachToRunning`, `coordinationMode`,
  `trackOpenedFiles`, `reopenAfterClose`, `reopenMode`,
  `reopenReadOnlyAfterSave`). A value stored under an old name still applies
  until the new name is given one, and the old names stay in the Settings
  editor marked deprecated. Attach To Running now covers Word and Access too.

- **New Macro-Enabled File offers Access.** The engine has created Access
  databases since 8.0.1; the dialog had no filter for them.

- **A database is tested in Access even when Excel is not installed.** The
  Tests panel probed Excel's COM registration for an Access file.

- **The test runner names the application it is running in.** Its messages
  said Excel for a Word, PowerPoint or Access run. The host events in
  `host-trace.json` say `host-created`, `file-opened`, `file-closed`,
  `host-quit` and `host-killed` (were `excel-created`, `workbook-opened` and
  so on), and carry `hostId` (was `excelId`). `status_for_ci.json` gains
  `host.application`; `host.excel` stays, with the same numbers, so an
  existing CI script keeps reading. The agent tool's blocked reason is
  `office-com` (was `excel-com`).

- **Agent tool descriptions no longer say Access is read-only.** They told
  agents that Access files cannot be written, created or tested. All three
  have worked since 8.0.x.

- **`Me` in an Access form or report is the Access form.** The code behind a
  design got no host type at all: `Me.` offered nothing, and a bare `Requery`
  was reported as "Sub or Function not defined". `Me` is now an `Access.Form`
  or `Access.Report`, the design's sections and controls are members of it
  with their own types, so `Me.Lines.AddItem` and a bare `Qty.SetFocus`
  complete, hover and colour, and another module reaching `Form_Orders.`
  gets Access's members rather than a UserForm's `Show` and `Hide`. A bound
  form also has a member for every field of its record source, which only the
  running database knows, so nothing there is ever reported as undeclared or
  missing.

- **A form's controls no longer disappear once its code is open.** Folding an
  open editor into the shared project index passed the text alone, and the
  index forgot what the designer declares: the controls and the
  default-instance flag. True of a UserForm and a VB6 form as well as an
  Access one.

- **Event handler stubs in an Access form or report.** At module level the
  code behind a design is offered its own handlers: `Form_Load`,
  `Form_Current` and the rest under `Form_` (or `Report_`) whatever the
  design is called, each section's (`Detail_Click`), and each control's under
  the control's name (`AddLine_Click`, `Qty_AfterUpdate`). It used to be
  offered a UserForm's `UserForm_Initialize`, which Access never raises. A
  handler the module already has is not offered again.

  The parameter lists are the ones Access writes, `ByVal` included, because
  VBA compiles a handler against its event: `Form_MouseWheel(ByVal Page As
  Boolean, ByVal Count As Long)` and `Form_Unload(Cancel As Integer)` are both
  right, and either one declared the other way is a compile error. Access 16.0
  was asked to write every handler of a form, a report, each kind of section
  and 26 kinds of control, 722 in all, and every stub matches its line
  character for character. A report's sections get `Format`, `Print` and
  `Retreat`, which a form's do not have, and a page header has no `Retreat`.

- **A control whose name is not an identifier is reached the way VBA reaches
  it.** A control named `Order Date` is `Me.Order_Date` in code, and its
  handler is `Order_Date_Click`. Access turns every ASCII character that is
  not a letter, a digit or an underscore into an underscore, and puts `Ctl` in
  front of a name that would start with a digit or an underscore (`2ndBox` is
  `Ctl2ndBox`). Completion and the stubs use those names.

- Two diagnostics named Excel in a Word or Access project ("is not where
  Excel wires that event", "an Excel object-model type"); both are
  host-neutral now. README, user guides and the architecture doc say "file"
  where they said "workbook", and no longer claim macros run only in Excel.

### Internal

- One table describes the Office applications (`src/officeHostApps.ts`); the
  launcher, the coordinator, the COM probe and the test host read it, where
  three copies existed. `excelLauncher`, `excelWorkbookCoordinator`,
  `excelComAvailability`, `vbaTestExcelHost` and `workbookTestSettings` are
  `officeHostLauncher`, `officeWriteCoordinator`, `officeComAvailability`,
  `vbaTestOfficeHost` and `projectTestSettings`, and about sixty identifiers
  named for Excel or workbooks were renamed, so an Excel name left in the
  source means the code is Excel's alone.
- A coordinated close matches the open file by full path first, and never
  falls back onto a different local file that shares the name.
- A lock that clears on its own no longer causes XLIDE to open a file that
  was not open.
- The Access model carries each class's events, read from the type library
  by `scripts/dump-event-sources.py`. The reference dumps say nothing about
  `ByVal`, and had lost TextBox, CheckBox and ComboBox to a file-name clash
  with their own interfaces. `scripts/measure-access-event-handlers.py`
  records what Access writes, and the result is a test fixture, so CI holds
  the model to Access without needing Access.
- `generate-host-object-model.mjs` no longer adds a module's constants to an
  Office host. Regenerating Access would have brought in 479 names that no
  enumeration owns, which `tests/vbaHostConstantRoundTrip` forbids.

## [8.3.0] - 2026-09-16

- **Format Document, Format Selection and Format All Modules.** Shift+Alt+F
  re-indents a module by its block structure, gives every keyword its
  canonical casing, cases identifiers the way they are declared, and inserts
  the spaces the VBE inserts around `=`, after commas and around operators. It
  never removes a space between two tokens, so aligned comments and aligned
  `Const` blocks stay as they are, and it never touches a string, a comment or
  an `Attribute` line. The formatter lexes its own output and refuses to
  return it unless the tokens are the ones it was given, so it cannot change
  what a module means.

  Format Selection does the same for the selected lines. Pasted code is
  formatted as it lands, because `editor.formatOnPaste` is now on for VBA
  modules; turn it off for the `[xlide-vba]` language if you would rather
  paste verbatim. **Format All Modules**, on a file in the XLIDE tree, counts
  the modules that would change and asks before it writes. A module with
  unsaved edits is formatted in its editor and left for you to save.

- **Dead-code findings.** Four rules point at code a module does not need.
  They report as Information, and the editor fades the range instead of
  underlining it.

  | Code | Reports |
  | --- | --- |
  | `unused-variable` | A local, or a module-level `Private`/`Dim` variable or constant, that nothing in its scope names. |
  | `variable-never-read` | A variable whose every mention assigns to it. |
  | `unused-procedure` | A `Private` Sub, Function or Property that nothing in its module calls and no string in the project names. |
  | `unreachable-code` | Statements after `Exit Sub`, `Exit Do`, `GoTo`, `Resume`, `End` or `Return` in the same block. |

  Public procedures are never reported: a button, a shape, the ribbon, a
  hotkey, `OnTime` or `Application.Run` in another file can call one, and
  XLIDE cannot see any of them. Event handlers, interface members, `Auto_Open`
  and its kin, and anything carrying an attribute are left alone too, and
  every string literal in the project is searched before a Private procedure
  is called unused. A `For` counter, an array written by element, a `ReDim
  Preserve`, a `Mid` target and a variable passed to a procedure count as
  reads. Code after a label, a line number, a `Case` arm or a `#If` is
  reachable, since control has somewhere to land. `unused-variable` has a
  quick fix that removes the declaration and `unreachable-code` one that
  removes the lines.

- **Compare modules with git, without exporting.** A workbook is one binary
  file to git, so Source Control can only say that it changed. XLIDE reads the
  committed file the way it reads the one on disk:

  - **Compare Module with Git HEAD** diffs a module as last committed against
    the module as it is now, unsaved edits included, and **Compare Module with
    Git Revision...** does it against a commit you pick.
  - **Compare File with Git HEAD** lists every module that was modified, added
    or removed since the last commit.
  - **Show Module History** lists the commits that changed one module. Git's
    log names every commit that touched the file; XLIDE reads the module out
    of the last fifty and keeps the ones where its text moved.
  - **Restore Module from Git HEAD** puts one module back to its committed text
    and leaves the rest of the file alone. It is applied as an edit, so Undo
    brings the current text back.

  The tree shows the comparison without being asked: a module that differs
  from the last commit carries an `M`, one the last commit does not have an
  `A`, and the file row counts them, in the Explorer's own colours. Agents get
  the same view through the new `xlide_gitChanges` tool, which returns one
  unified diff per changed module. All of it needs `git` on the PATH, or the
  `git.path` setting VS Code's own git support uses. A VB6 project's modules
  are files, so each is compared with its own history.

- **Files the XLIDE tree does not list are no longer analyzed.** Live
  diagnostics cover the modules inside a workbook, document, presentation or
  database, and the files a VB6 project names. A `.bas`, `.cls` or `.frm` on
  disk that no project claims is usually an exported copy of a module the
  tree already analyzes, and analyzing it too showed every finding twice in
  the Problems panel. Completion, hover and navigation still work in those
  files. To analyze them as standalone modules again, turn off
  `xlide.analysis.ignoreFilesOutsideTree`, shown as **Ignore Files Outside The
  XLIDE Tree** in Global Settings.

- **An agent's unreviewed edit is easier to find in the tree.** The module an
  agent wrote is coloured and badged, the folders above it are marked, and the
  project row counts the modules waiting, until the edit is kept or reverted.
  A collapsed project no longer hides that something in it is waiting. The
  colour is `xlide.agentEdit.foreground`.

- **Rename Module from the tree coordinates with Excel.** It called the engine
  directly and skipped the coordination every other write goes through, so
  with the workbook open in Excel it could only fail on the lock, whatever the
  coordination setting said. It now goes through the same operation the agent
  tool uses, which also carries a pending agent review over to the module's
  new name.

- **Importing a Word document module plans it as one.** The import planner
  carried its own copy of the module classifier, and the copy had fallen
  behind the engine's: a `ThisDocument.cls` exported from Word was planned as
  a new class module. There is one classifier now.

### Internal

- An integration suite drives a real VS Code: `npm run test:integration`
  loads the extension in development mode against a copy of the fixture
  workbook and exercises formatting, the dead-code findings and the git
  commands through the commands the editor itself calls.
- Two passes for dead and duplicated code removed what nothing called and
  folded the private copies of small helpers (line arithmetic, token words,
  module lookups, cache eviction) into shared ones. One regular expression
  held a raw backspace where `\b` was meant, left by a shell escape; sources
  are now free of raw control characters.

## [8.2.1] - 2026-09-14

- **Add Option Explicit leaves a blank line under the statement** (#75). It
  inserted the statement and one end-of-line, so it landed directly on top of
  the first procedure. A declarations section reads with a gap under it, and it
  now gets one.

  The blank line is only added where one is wanted: a module whose first line is
  already blank keeps the blank line it has, and so does an exported module,
  whose attribute header already ends in one. The line ending is the source's
  own, so a module saved with CRLF gets a CRLF blank line.

## [8.2.0] - 2026-09-13

- **A malformed Option statement is reported** (#74). The parser kept whatever
  followed `Option` without reading it, so `Option Explicit()` analyzed clean
  while the module would not compile: an editor showing code VBA rejects, and a
  Problems pane with nothing in it. An Option statement now has to name one of
  the four directives VBA has, take that directive's argument, and end there.

  Each case was compiled in a live VBE and the error dialog read, so the rule
  reports exactly where VBA refuses and nothing else:

  | Written | VBE says |
  | --- | --- |
  | `Option` | Expected: Base or Compare or Explicit or Private |
  | `Option Nonsense` | Expected: Base or Compare or Explicit or Private |
  | `Option Explicit()` | Expected: end of statement |
  | `Option Explicit Foo` | Expected: end of statement |
  | `Option Base` | Expected: 0 or 1 |
  | `Option Base 2` | Expected: 0 or 1 |
  | `Option Base 1 Extra` | Expected: end of statement |
  | `Option Compare Sideways` | Expected: Text or Binary |
  | `Option Private` | Expected: Module |

  The finding sits on the offending token, so `Option Explicit()` marks the
  parenthesis rather than the line. `Option Base 1`, `Option Compare Text` and
  `Option Private Module` were compiled as accepted controls and stay quiet, as
  does a trailing comment, a line continuation inside the statement, and an
  Option in a conditional arm that is not compiled.

- **`Option Compare Database` follows the host.** Access writes it into every
  module it creates, and Excel refuses it with the same "Text or Binary" as any
  other unknown argument. It is accepted in an Access project, reported in one
  whose host is Excel, Word or PowerPoint, and left alone for a file no project
  claims, which names no host. This was on the won't-implement list from before
  Access support existed, when there was no way to tell the directive from a
  typo.

## [8.1.5] - 2026-09-08

- **A loose `.cls` file is a class again, not a standard module** (#73). A
  module inside a project is described by the project, which is why the same
  file opened from the XLIDE tree was always quiet. A file no project claims
  was analyzed as a standard module, so `Me` drew "'Me' is only valid in a
  class, document, or UserForm module" in every class on disk, and an exported
  `Sheet1.cls` drew that plus one finding per `Worksheet_` handler saying a
  standard module is not where Excel wires the event.

  A loose file now says what it is, out of the extension the VBE exported it
  under and the `Attribute VB_*` header at the top of it: `.bas` standard
  whatever it is named, `.frm` a form, `.ctl`, `.pag` and `.dsr` their own
  designer kinds, and `.cls` a class unless its header or name makes it a
  document module, the same upgrade the import planner already applied.
  `Sheet1.cls` and `ThisWorkbook.cls` are read as the worksheet and workbook
  modules they are, so their handlers are at home and `Me` is theirs to use.
  A standard module that really does hold a `Worksheet_Change` still reports.

## [8.1.4] - 2026-09-06

- **The Folders button no longer fails with an error about an unregistered
  setting** (#71). Pressing Tree or Folders wrote `xlide.explorer.view` and
  did nothing else, so when VS Code refused the write the view did not change
  and the failure surfaced as "Error running command
  xlide.explorer.showFolders". VS Code refuses it when the key is missing from
  its configuration registry, which is the state a window is left in when the
  extension updates underneath it: the new command is there to run, the old
  contribution is gone. XLIDE ships the declaration and has since 6.2.0, so
  only a live window ever sees this, and only until it is reloaded.

  The button now switches the view first and remembers it second. A window
  that cannot save the choice still switches, says so once with a Reload
  Window action, and notes it in the output channel. The Tree and Folders
  buttons also read XLIDE's own context key rather than the setting, so which
  button shows always matches what the tree is doing.

## [8.1.3] - 2026-09-05

- **The sponsor dialog is back in the sidebar, fitted to it.** 8.1.2 moved
  it to a quick pick; the modal under the heart-and-Support button is the
  right shape after all, and it now fits the column it opens in. The card
  takes the sidebar's full width behind a slim margin instead of a fixed
  460px, each row's detail wraps instead of being cut off with an ellipsis,
  and Copy is an icon that turns into a check mark once pressed, so the rows
  keep their width. The Support XLIDE palette command from 8.1.2 is gone.

## [8.1.2] - 2026-09-05

- **The sponsor dialog floats over the window instead of the sidebar.** A
  modal drawn inside the sidebar webview can only be as wide as the sidebar,
  and 8.1.1's looked cramped there. The heart-and-Support button now runs a
  Support XLIDE command that opens VS Code's own quick pick, centered at full
  width: the blurb, the three rows with a codicon and their details, a copy
  button on each row, and the thanks line. Selecting a row opens its address.
  The command is in the palette too.

## [8.1.1] - 2026-09-05

- **The sponsor section is a button and a modal now.** 8.1.0 put a boxed
  Support XLIDE section at the bottom of the sidebar. It is one quiet
  heart-and-Support button under the last section instead, and pressing it
  opens the same dialog the VBA editor add-in's heart button opens: the
  blurb, the three rows with their Copy buttons, and the thanks line. Escape
  closes it, Tab stays inside it, a press on the backdrop closes it, and
  focus goes back to the button.

## [8.1.0] - 2026-09-05

- **A Support XLIDE section at the bottom of the sidebar.** The same three
  addresses and wording as the VBA editor add-in's Support dialog: GitHub
  Sponsors, PayPal and Cash App. Each row opens in the browser, and each has a
  Copy button for a machine where the browser is slow to come up. The host
  opens only the addresses in the sidebar model's own list.

- **`unallocated-dynamic-array-access` follows an array through a call** (#70).
  VBA passes arrays by reference, so a callee that `ReDim`s its parameter
  allocates the caller's array. The rule counted only a bare call statement,
  `Fill items`, as passing the array. `n = Fill(items)`, `If Fill(items) Then`,
  `Debug.Print Fill(items)`, `loader.Fill items`, `.Fill items` inside a With
  block and `Fill target:=items` all left it marked unallocated, and every
  later index was reported as a definite Run-time error 9. Any whole-array
  mention in an argument position now makes the array possibly allocated.
  Within one statement the order counts: `If Load(a) Then Debug.Print a(0)` is
  quiet, `Load(a(0))` still reports. `LBound`, `UBound` and `IsArray`
  arguments are left out, since they allocate nothing.

- **`object-variable-not-set` had the same blind spot.** A callee that `Set`s
  a `ByRef` parameter sets the caller's variable, and the rule saw only a bare
  call statement do it. `If TryGet(obj) Then obj.Name`, and `n = Load(obj)`
  followed by `obj.Name`, reported Run-time error 91 on code that runs. A pass
  inside an If arm now survives the branch merge too. The operand of `Is` and
  the argument of `TypeName`, `VarType`, `IsObject`, `IsNull`, `IsEmpty`,
  `IsMissing` and `ObjPtr` still count as reads, so `If obj Is Nothing` no
  longer hides the access after it, which it did before.

## [8.0.3] - 2026-09-05

- **The README names every host the test runner drives.** Five places said
  tests need Excel, or stopped at PowerPoint. The runner drives the file's own
  application, and 8.0.1 added Access, so all four are named now.

- **The Hosts badge links to a heading that exists.** It pointed at a heading
  from an older README, so clicking it did nothing. It opens Why Use XLIDE
  now.

## [8.0.2] - 2026-09-05

- **The blank Access templates ship in the package.** The `*.accdb` and
  `*.mdb` rules that keep test databases out of the vsix were also catching
  the two templates New Macro-Enabled File seeds from, so creating an Access
  database would have failed for every user of 8.0.1. The templates are
  listed as exceptions now.

- **The README describes the current XLIDE.** It last kept pace at 4.1.7. It
  now covers writable Access databases, the UserForm and Access designers,
  Visual Basic 6 projects, the seven refactorings, the Folders view, the
  attribute annotations and conditional compilation, with the analyze command
  under its 6.0.0 name and the new limits listed.

## [8.0.1] - 2026-09-05

8.0.0 made Access databases writable and left the parts of XLIDE that had
been built around them being read-only saying so. Everything below was
measured against Access 16.0.

- **F5 runs a procedure in Access.** It used to refuse, on the ground that
  Access files are read-only in XLIDE. They are not, and Access runs a
  procedure exactly as Word and PowerPoint do: XLIDE saves, opens the
  database in a visible Access, and calls it. Access takes the bare
  procedure name and refuses a qualified one, holds one database at a time,
  and recompiles what XLIDE wrote on the way in, so a compile error anywhere
  in the project is reported rather than swallowed.

- **VBA tests run against an Access database.** The runner stages a copy,
  writes `XlideAssert`, the dispatcher and the generated runner into it, and
  drives an Access instance it owns and quits. A staged run reports a pass
  and an assertion failure with XLIDE's own message, the same events the
  Excel, Word and PowerPoint hosts emit.

- **New Macro-Enabled File creates an Access database.** `.accdb`, `.accda`,
  `.mdb` and `.mda` seed from a blank database captured from Access with an
  empty VBA project, the way every other format seeds from a blank file its
  own application wrote. The `.mdb` is the Access 2002 format, the oldest one
  that keeps its VBA in `MSysAccessStorage`.

- **The first module in an empty Access project went in unlisted.** Adding a
  module updated the container's listing where one existed and skipped it
  where none did, which is the state a database whose last module was deleted
  is in. Access ran the module and the VBE showed it, while `AllModules` was
  empty and the navigation pane showed nothing. The listing is created now,
  as it already was for a form or report, and a module's catalog row takes
  the security descriptor from any row when no module has one to copy.

- **`PROJECT` had no place to put the first module.** The module list is
  written beside the modules already there, and a project with none has
  nothing to write beside. It anchors on the project's own `ID` line, which
  is where Access puts the first one.

## [8.0.0] - 2026-09-05

- **Access databases are writable** (#65). They used to open read-only: Access
  runs a compiled copy of the project, so writing the source alone changed
  nothing it would run. XLIDE now writes the source and marks that copy stale,
  so Access recompiles on the next open - the same thing its `/decompile`
  switch does. A module's source can be replaced, and a module can be added,
  renamed or deleted, standard or class.

  An Access database has no compound file inside it. Its VBA is one
  `MSysAccessStorage` row per stream under a tree of folders, and one module
  costs rows in five of those folders plus rows in three catalog tables. All of
  them have to agree: Access shows a module that is listed in one place and
  missing from another, then refuses to open it.

  Writing a single row means writing the page it lands on, the long-value pages
  its value lands on, the B-tree pages of every index over the table, the
  definition's counters, and the usage maps that say which pages the table owns
  and which have room. All of that is implemented here: data pages, long
  values, inline and reference usage maps, page allocation, B-tree insert and
  delete with page splits, and the collation table Access orders text keys by.

  Every layer was checked byte for byte against pyOpenVBA, which was measured
  against Access itself, and then against Access 16.0 directly: a database
  XLIDE wrote opens, compiles, lists its modules through
  `CurrentProject.AllModules`, and runs the code written into it.

- **Access forms and reports are writable** (#67). They can be read, edited,
  created and deleted. A design is a stream of property records, and a record's
  id is the property's slot in its own type's schema - write a property at the
  wrong id and Access reads it as a different property. The slot tables cover
  26 object types, and the records Access writes for a new control cover 23 of
  them. Adding a control also brings that type's control-defaults object, which
  Access reads a themed control against, and adds the control to the `TypeInfo`
  stream, without which `Me.MyControl` does not compile and `MyControl_Click`
  never binds.

  A new form or report starts from a blank one captured from Access, with a
  GUID of its own written into the design and into the catalog row that repeats
  it. Verified in Access: a form XLIDE created from nothing opens, shows the
  caption and controls it was given, and its code reaches them through `Me`.

- **Access forms and reports open in the designer.** They appear in the project
  tree as forms and reports, each with a **Designer** beneath it, and the
  markup editor, the canvas and the property pane all work on them as they do
  on a UserForm. Every gesture the UserForm designer makes works here: drag,
  resize, drop a control, delete one, set a property, move a control between
  sections, bring one to the front, and rewrite a section's tab order. Each
  lands as a single edit of the markup, so `Ctrl+Z` undoes it. A design is
  listed even when Access has never opened its code window, which is when it
  has no module at all.

  The property pane reads the same way as every other host's. It lists the
  control type's whole property sheet - 79 rows for a command button, 73 for a
  text box - so two controls of the same type get the same rows in the same
  order rather than whatever each one happens to have saved. A design stores a
  property only where it differs from what the control would have anyway, so
  three layers fill the values: the control's own record, the design's
  control-defaults object for its type, and the value Access gives a control it
  has just created, measured by `scripts/measure-access-control-defaults.py`.
  A property none of the three has is shown empty rather than guessed at, and
  what the Office theme decides is left to the design, where it is the theme
  that database actually uses.

  A colour is a swatch and a picker, `FontName` is the font list, a Yes/No is
  True/False, and a property whose settings Access publishes is a dropdown of
  them - Border Style as Transparent through Dash dot dot, Special Effect as
  Flat through Chiseled, Text Align as General through Distribute.
  Measurements are in points, the unit the canvas and the gestures use; Access
  stores twips and the twentyfold never reaches the pane. A property Access
  publishes no settings for stays a plain field rather than a dropdown that
  could not offer every value.

- **An Access database was still marked read-only in the editor.** Its modules
  opened with the lock on, and the tree hid every menu that writes: no Add
  Module, no rename, no delete. That was right until this release and wrong
  the moment the writer landed, so the whole Access write surface was
  unreachable from the UI even though the engine underneath it worked. No
  container is read-only now, and the rule and its plumbing are gone.

- **Access forms and reports can be renamed, created and deleted from the
  tree.** A design's name lives in four places - the container's listing, the
  catalog row, the navigation pane's row, and the module Access binds its code
  to - and a rename moves all four. **Add Form** and **Add Report** create one
  from the blank design Access itself writes; deleting one takes the module
  behind it, because a project naming a `DocClass` whose design is gone is a
  project Access reports as corrupt on the next open.

- **Names and source outside the project's code page.** Everything on the
  Access side now goes through the project's declared `PROJECTCODEPAGE` instead
  of latin-1. A module named in Cyrillic or Japanese keeps its real name in the
  unicode dir record, with the ANSI record beside it holding the `?`-folded
  spelling, which is what the VBE writes; Access lists the module by its real
  name and runs its code. The em dash, the curly quotes and the euro sign that
  live in cp1252's 0x80-0x9F round-trip exactly.

- **An Access row that outgrew its page was invisible.** When a row no longer
  fits, the engine moves it to another page and leaves a four-byte pointer in
  its home slot. The reader skipped the pointer and the moved copy both, losing
  the row and whatever stream it held. It now follows the pointer.

- **An Access design's name was read by pattern, not by lookup.** The container
  lists each design against the storage folder that holds it. The reader
  scanned that listing for runs of letters instead, so framing bytes that
  happened to decode as a letter came back glued to the front of the name: a
  form Access calls `Form1` was listed as `คForm1`.

- **`RECORD_OFFSET_MASK` is thirteen bits, not twelve.** A deleted slot records
  the boundary the rows below it start at, and that boundary can be the page
  end, 4096. Masking with 0x0FFF turned such a slot's offset into 0, and the
  row above it was skipped.

## [7.0.0] - 2026-09-05

- **Annotations write a module's hidden attributes on save.** A VBA module
  carries attributes the code pane never shows and the editor gives no way to
  set: `VB_PredeclaredId`, `VB_Description`, `VB_UserMemId`,
  `VB_ProcData.VB_Invoke_Func`, `VB_VarDescription`. Write the annotation in
  the code, where it can be read and reviewed, and XLIDE writes the attribute:

  ```vba
  '@PredeclaredId
  Option Explicit

  '@Description("Totals the rows")
  Public Function Total() As Long
  ```

  becomes `Attribute VB_PredeclaredId = True` and
  `Attribute Total.VB_Description = "Totals the rows"`. The eight kinds are
  `'@ModuleDescription`, `'@PredeclaredId`, `'@Exposed`, `'@Description`,
  `'@DefaultMember`, `'@Enumerator`, `'@ExcelHotkey` and
  `'@VariableDescription`, Rubberduck's convention throughout. Placement is
  what binds one: a module annotation in the declarations section, a member
  annotation in the comment run directly above a procedure. Anywhere else is
  reported with its line rather than guessed at, and other people's
  annotations - `'@Folder`, `'@Ignore`, `'@TestMethod` - are left alone.

  It runs wherever a module is written, so an editor save, an agent write and
  an import all get it, and it is inert without an annotation: no annotation,
  no change, byte for byte.

- **Access VBA projects are read through the catalog** (#65, first slice).
  XLIDE found the project by scanning pages and decompressing candidates to see
  what they turned out to be, then kept "the last match in page order" for a
  module, because Access leaves shadow copies of edited modules behind. It now
  reads `MSysObjects`, then the table definition, then the rows, so
  `MSysAccessStorage` gives every stream by name with its page and slot and
  there is nothing to guess. Verified equivalent on all five Access fixtures,
  the edited one with its shadowed module included, and measured 4-10x faster.

  Writing an Access VBA project still needs the rest of the storage engine, so
  Access files remain read-only.

- **A streamlined README**, about half its former length, with the folder
  layout, the refactorings and the annotations in it.

## [6.2.0] - 2026-09-05

- **Seven refactorings beyond rename** (#69). Extract Method, Extract Variable,
  Inline Variable, Encapsulate Field, Implement Interface, Move to Module and
  Introduce Parameter, on the lightbulb where they apply and in the command
  palette. Each one either does the work or declines with a reason, and the
  reasons are the point - VBA gives them teeth that other languages do not:

  - **Inline Variable** refuses a compound value outright rather than
    bracketing it to keep precedence. In VBA `Foo (x)` passes x by value where
    `Foo x` passes it by reference, so there is no bracket that is safe to add.
  - **Extract Method** requires `Option Explicit`. Without it an undeclared
    name is created on first use with procedure lifetime, so moving statements
    into a new procedure would silently give it a second, separate variable.
    It reads its signature from the analyzer's reference kinds: what the
    selection reads before writing becomes a parameter, what it writes and the
    caller reads afterwards becomes the result, and what nobody reads
    afterwards takes its `Dim` across. A `Static` local is refused, because it
    keeps its value between calls of the procedure it is declared in.
  - **Implement Interface** copies signatures from the interface's own text
    rather than rebuilding them - VBA compares them letter for letter, and a
    lost `Optional` or a `ByRef` turned `ByVal` will not compile. The stubs
    raise rather than returning quietly.
  - **Move to Module** repoints qualified call sites and leaves unqualified
    ones alone, since VBA resolves a bare call project-wide. It names the
    Private member that would be stranded rather than just declining.
  - **Introduce Parameter** refuses an initialiser naming a local, a
    parameter, or anything Private to the module, because the expression has
    to mean the same thing at a call site as it did inside the procedure.
  - **Encapsulate Field** keeps the property's name, so no call site is
    rewritten, and writes `Property Set` for an object type.
  - **Extract Variable** takes its declared type, and whether the assignment
    needs `Set`, from the same resolver the declare-variable quick fix uses.

- **A class member named after an Excel global keeps its own name** (#68).
  `Rows` is an Excel global, so a class declaring
  `Public Property Get rows() As Widget` had `rows.Where(p)` measured against
  `Excel.Range` and reported `member-not-found` on legal code. The receiver
  lookup found the module's own variables but never its procedures, so a
  `Public rows As Widget` won the name while a `Property Get` or `Function` of
  the same name lost it. Module procedures now win it too, and the receiver
  takes their return type: `rows.Where` resolves against `Widget`. A `Sub` of
  the name shadows the global as well - it has no value to offer, but the
  module owns the name either way. Affects every module kind, and the names
  that collide are the ones every workbook uses: rows, columns, cells,
  selection, names, sheets, application.

- **A folder layout for the explorer, from `@Folder` annotations** (#66). Put
  `'@Folder("Accounts.Ledger")` in a module's declarations - the Rubberduck
  convention - and the **Folders** button above the XLIDE explorer groups the
  project by it. The annotation is read leniently: `'@Folder Accounts.Ledger`,
  `'@Folder(Accounts.Ledger)` and `'@folder("accounts.ledger")` all say the
  same thing, folder names that differ only in case are one folder, and a
  module with no annotation sits at the project's root. Folders come first at
  every level, sorted by name; inside one, modules keep the flat tree's order.
  The **Tree** button switches back, and `xlide.explorer.view` is the same
  choice in settings.

  A module moves as you edit its annotation, without waiting for a save: the
  open editor's text is what the layout reads, and the container is the truth
  again once that editor closes. A module an agent or a command rewrites moves
  the same way.

  The folders follow the editor under the existing
  `xlide.explorer.autoExpandCollapse` setting, the way the module accordion
  already does: the folders on the way to the module you are editing open, the
  rest fold when you move to a different folder, a folder you open or shut
  yourself stays that way until you really do move, and closing the last
  editor folds them all. With the setting off, folders do nothing on their own.

- **The explorer and the status bar both say which procedure you are in.** The
  status bar read `Book.xlsm | Module1`; it now reads
  `Book.xlsm | Module1 | Sub Recalculate`, and `(Declarations)` above the first
  procedure - the VBE's own wording. The tree selects that procedure's row at
  the same time, so the explorer marks where the cursor is the way the VBE's
  own does; it follows `xlide.explorer.autoExpandCollapse` along with
  everything else the tree does automatically.

  The rule matches `CodeModule.ProcOfLine`, including the part that trips
  people up: the comment and blank lines above a header belong to the procedure
  below them, not the one above.

## [6.1.2] - 2026-09-03

- **The analysis worker can be told a project's `#If` constants** (#63). 6.1.0
  taught the analyzer to decide `#If MY_FLAG` from a project's own conditional
  compilation arguments, but only through the VS Code path. A consumer using
  the shared worker had no way to supply them, so the same analyzer gave two
  answers for one file: both arms analyzed on one surface, the compiled arm on
  the other. The seed now takes them, raw as the VBE property holds them.

- **A whole-number literal is a Long everywhere** (#64). `resolveExpressionType`
  widened one to `Double` while the declare-variable quick fix carried its own
  rule calling it `Long`, so extracting `10` to a variable declared it `As
  Double`. Every caller of that function is about to write the type into a
  declaration, so the case moved there, and it now reads the parse rather than
  the source text - `10&`, `&H10`, `(10)` and `-10` all agree.

## [6.1.1] - 2026-09-03

- **Analysis is no longer quadratic in module size** (#62). 6.1.0's new
  `undeclared-variable` quick fix typed the right-hand side of every
  assignment before asking whether the target was undeclared, and typing one
  costs a bind of the whole module. A module whose variables are all declared -
  most modules - paid that for no findings, and the total grew with the square
  of the module: a 21,602-line module went from half a second to 37 seconds.
  The type is now computed once per finding rather than once per assignment,
  and the resolver memoises its parse and symbol build. On 1,600 procedures
  that is 5,700 ms down to 93 ms.

## [6.1.0] - 2026-09-03

- **XLIDE reads your project's conditional compilation arguments.** The VBE
  keeps them in a project property, and XLIDE never read it, so every
  `#If MY_FLAG Then` was undecidable and both arms had to be analyzed at once.
  It is read now, from the project file, and both the symbol table and the
  rules are built under it. A project that sets `MY_FLAG = 1` gets the arm it
  actually compiles, and the arms it does not are dropped the way `#If VBA7`
  arms always were.

- **Fourteen rules read conditional arms correctly** (#58). 6.0.3 fixed the
  duplicate declarations the report named; the same fault ran through every
  rule that scans a module asking "have I seen this already". Six were
  reporting errors on legal code:

  - a block opener that differs between arms - `With Sheet1` in one and
    `With Sheet2` in the other, or `If x > 0` against `If x >= 0` - got a
    phantom "Missing 'End With'", and a mismatched pair added an unmatched
    closer on top;
  - a `GoTo` whose label sat in another arm, a declaration after a procedure in
    another arm, an `Option` after a declaration in another arm, an
    `Implements` after a procedure in another arm, an `Else` before an `ElseIf`
    from another arm, and a `For i` paired against a `Next j` from another
    chain.

  Six more were going quiet inside an arm, missing errors that are really
  there: a repeated `Enum` member, `Type` field, `Option` or `Case Else` within
  a single arm, a call matching no arm's version of a procedure, and two
  same-name procedure headers inside one arm.

- **An interface's own members are not unfinished functions** (#60). A class
  that another module declares with `Implements` states its members for the
  implementer to fill in, so every one of them is empty on purpose.
  `missing-return-assignment` reported all of them. The carve-out for this
  existed but asked the parsed module kind, which only says `class` when the
  source carries `Attribute VB_Exposed` - and module text read out of a project
  carries no attribute lines, so it never fired. An ordinary class with a
  forgotten empty body still reports.

- **`undeclared-variable` offers to declare the variable** (#59). The most
  common finding in any `Option Explicit` project had nothing on the lightbulb
  but the generic suppression. The fix inserts a `Dim` at the top of the
  procedure, under any declarations already there, typed from the assignment:
  `Set` means an object, a whole number means `Long`, and `Variant` where
  nothing narrows it. Offered only for an assignment, since a bare read gives
  nothing to infer from.

- **`Collection` requires `Set`.** It is VBA's own creatable class, belonging
  to no host model and no project, so `Dim c As Collection` followed by
  `c = New Collection` was reported clean while refusing to compile.

- **New for extensions: `resolveExpressionType`** (#61). Given a span, it
  answers the expression's declared type, whether assigning it needs `Set`, and
  whether the span holds a whole expression at all. Extract Variable needs all
  three, and `Set` is not optional detail: VBA has no assignment form that
  works for both objects and values.

## [6.0.3] - 2026-09-03

- **The arms of one `#If` chain are alternatives, not repeats** (#58). A name
  declared once in each arm of a `#If` / `#ElseIf` / `#Else` chain was reported
  as a duplicate declaration, an ambiguous procedure name, or a duplicate
  module member, depending on what it declared. Only one arm is ever compiled,
  so the name is declared once in whatever build the compiler makes.

  Where XLIDE can evaluate the conditions this was already quiet, because the
  losing arms are dropped as inactive - `#If VBA7` and `#If Win64` never
  reported. The errors came from chains XLIDE cannot decide, such as one
  turning on a project compilation argument, where every arm has to be
  analyzed. Two declarations now count as a repeat only when some build
  compiles them both, so a name repeated inside one arm, declared
  unconditionally and again inside an arm, or shared by two separate `#If`
  chains still reports.

- **A line label placed once per arm is placed once** (#58). The same fault
  reached `duplicate-label`, where an `On Error GoTo Fail` with a per-build
  `Fail:` handler in each arm was reported as a label defined twice. Named
  labels and numeric line labels both. A label repeated inside one arm, placed
  before the chain and again inside it, or shared by two separate `#If` chains
  still reports.

## [6.0.2] - 2026-09-02

- **The F5 launcher module declares Option Explicit.** `XlideRun` is code
  XLIDE puts in your project, and it was the one generated module that did
  not declare what XLIDE's own analysis asks of every module. It does now,
  above the launcher subs. A module XLIDE wrote and nobody has edited gains
  the declaration the next time F5 adds a launcher to it; a module with any
  hand-written code in it is left exactly as it is, because adding the
  declaration to code written without it turns a working macro into a
  compile error.

## [6.0.1] - 2026-09-02

- **A new form brings the library it needs.** Adding the first UserForm to
  a project wrote the form, its designer storage and its registration, but
  not the Microsoft Forms reference the project needs to instantiate it.
  The file still read perfectly in XLIDE while the host could neither show
  the form nor compile the project. None of the blank templates carries
  that reference, so every project that gained its first form through
  XLIDE was affected, in Word and PowerPoint as much as Excel. The
  reference is now written with the form, once, and its record shapes are
  pinned against a workbook Excel itself wrote: a test rebuilds that
  workbook's own reference block byte for byte.

- **Validation names a form with no library.** A project holding a form
  whose Microsoft Forms reference is missing now reports it, naming the
  forms and how to add it. Previously nothing anywhere said so, because
  every module and designer storage reads correctly without it.

## [6.0.0] - 2026-09-02

- **BREAKING: project, not workbook.** The thing in the XLIDE tree is a project: an
  Excel, Word, PowerPoint or Access file, or a VB6 `.vbp`. Every name that
  called it a workbook now calls it a project. This is a breaking rename for
  agents and keybindings, kept without aliases: the language-model tools
  `xlide_listWorkbooks`, `xlide_getWorkbookInfo`, `xlide_validateWorkbook`,
  `xlide_analyzeWorkbook` and `xlide_createWorkbook` are now
  `xlide_listProjects`, `xlide_getProjectInfo`, `xlide_validateProject`,
  `xlide_analyzeProject` and `xlide_createProject`; the commands
  `xlide.analyzeWorkbook`, `xlide.validateWorkbook`, `xlide.newWorkbook` and
  `xlide.openWorkbookSettings` are `xlide.analyzeProject`,
  `xlide.validateProject`, `xlide.newProject` and `xlide.openProjectSettings`;
  the sidebar's File Actions are Project Actions, and the tree's root node
  kind is `project`. Excel's own vocabulary is untouched: `ThisWorkbook`,
  `Excel.Workbook`, the open-in-Excel commands, the Excel coordination
  settings, and the VBA test runner, which only ever runs in Excel.

- **A VB6 project in the tree.** A `.vbp` shows in the explorer like any
  other project: its `.bas`, `.cls` and `.frm` files listed from the manifest
  with their kinds, each named by its own `VB_Name` attribute, procedures
  beneath, and a click opening the file itself - the file is the module.
  UserControls, PropertyPages and Designers are listed too, with their
  code-behind readable and their designers left alone. The engine answers
  the project questions for a `.vbp` (list, read, procedures, validate,
  rewrite an existing module with its header, line endings and code page
  kept), refuses the ones that have no meaning for files, and analysis
  requests from a project carry a `vb6` host that asserts nothing yet. The
  manifest prints back byte for byte, unknown keys included. Fixtures are
  two MIT-licensed projects authored in Visual Basic 6 itself, vendored
  with their licenses. First slice of `docs/roadmap_vb6_support.md`.

- **A VB6 module's file gets its project's language services.** Opening a
  `.bas`, `.cls` or `.frm` that a discovered `.vbp` names now analyzes it
  as a member of that project - the other modules' procedures and types
  in scope, its own name from `VB_Name`, its kind from the manifest, the
  `vb6` host - instead of as a lone buffer. A form file's designer block
  is blanked in place before the parser sees it, so a real VB6 `.frm` no
  longer paints every header line as a statement outside a procedure, and
  every line number is the file's own. Go to definition and references
  land in the project's files. A VB6 form's `Me` stays untyped until the
  `vb6` model exists; silence beats `MSForms.UserForm`.

- **VB6 forms are readable.** The designer header a `.frm`, `.ctl`, `.pag`
  or `.dsr` opens with is parsed into a model - controls nested in their
  containers, property groups such as a Font or an ImageList's images, OCX
  references, menus, control arrays - and printed back two ways: as read,
  and regenerated from the model in the designer's own layout, which on
  every fixture (and on 34 forms from five open-source projects) is the
  same bytes. The `.frx` sidecar's records are read at the offsets the
  header names: long and short strings, pictures, and ComboBox rows, each
  shape measured rather than assumed. A VB6 form's controls now reach the
  analyzer as members typed by prog id (`VB.TextBox`), so code touching
  them is not called undeclared.

- **A VB6 project has a host model.** `App.`, `Screen.`, `Printer.`,
  `Clipboard.`, `Me.` in a form and every intrinsic control type complete,
  hover and offer call tips, and `vbKeyReturn` and its 590 siblings resolve
  with their values. `VBRUN` is read from the type library inside
  `msvbvm60.dll`; the `VB` library (App, Screen, Printer, Clipboard, Global,
  Form, MDIForm, the controls) is transcribed from twinBASIC's documentation
  because VB6's own `VB.OLB` is not available, filtered to VB6's real surface
  by the pages' own compatibility notes and a cross-read against Microsoft's
  archived VB6 reference, with everything left out listed in
  `docs/vb6_reference_exclusions.md`. A member twinBASIC marks reserved keeps
  a note saying so. A VB6 form
  offers its own event-handler stubs - `Form_Load`, `Form_QueryUnload(Cancel
  As Integer, UnloadMode As Integer)`, `Command1_Click(Index As Integer)` for
  a control array, `MDIForm_*` for an MDI form - from those events, not from
  the UserForm table. The model offers and describes and never produces a
  red on its own.

- **twinBASIC is the VB6 oracle, in two roles.** Its VB compatibility
  package ships as MIT-licensed twinBASIC source, and reading that export
  marks every `VB` member in the model with the oracle's own word:
  implemented, declared for VB6 compatibility but not run, or unknown to it
  (`docs/vb6_reference_surface.md` is the record, disagreements with the
  documentation included). And `syntax_corpus/oracle/twinbasic/` builds
  VBA/VB6 snippets headlessly through twinBASIC's compiler, three instances
  at a time with controls before and after every batch, reading accepted or
  rejected from what the IDE does - it prints nothing and stalls on errors
  by design, so the harness says what it cannot say too. The 418
  VBE-verified corpus cases run through it agree 356 times (85.2%,
  `docs/vb6_twinbasic_parity.md`): a twinBASIC rejection matches a VBE
  rejection in 95 of 98 cases, a twinBASIC acceptance matches in 261 of 320,
  because twinBASIC accepts 59 constructs the VBE refuses. Developer-only,
  never in `npm test`, nothing bundled.

- **VB6 forms have a designer.** A `.frm` (and a `.ctl` or `.pag`) opens in
  the form designer from its project's Designer row or through Open With:
  the same canvas, properties pane, toolbox and gestures the UserForm
  designer has, drawn from the form's own header - twips to points, OLE
  colors, Font groups, a menu bar from its menus, a Line between its points,
  a Shape in its shape, a Timer as its icon, an OCX control at its bounds
  under its name with its children on its surface, and the strings and
  pictures the `.frx` sidecar holds. The file is the document: every gesture
  rewrites the header block in the designer's own layout and leaves the code
  below it alone, so Ctrl+Z is text undo, save is the file's own save, a
  form the designer never touched saves byte for byte, and a real gesture
  changes header lines only - pinned on every fixture. Add, move, resize,
  remove, reparent, z-order, tab order, copy and paste, rename, control
  arrays through Index, and a properties pane that lists what the header
  states and the properties the designer writes for that kind, with VB6's own
  constants in the dropdowns (`vbFixedDialog`, `vbGrayed`) and every value
  spelled as VB6 spells it (`-1  'True`, `3  'Fixed Dialog`, `&H00FF0000&`,
  a Font group in its fixed order). A multi-line Text goes to the sidecar as
  a new record when the form saves; nothing else
  in the sidecar is written. Double-click opens the handler in the code below
  (`Form_Load`, `Timer1_Timer`, `Command1_Click(Index As Integer)` for an
  array), and the event it opens is one the control actually raises: a
  scroll bar and a drive list get their Change, a Data control its
  Reposition, and a Line or Shape, which raise nothing, are refused rather
  than given a Click handler VB6 would never call. Fifth slice of
  `docs/roadmap_vb6_support.md`.

- **Every intrinsic VB6 control draws.** The drive, directory and file
  lists, the Data control with its record navigator and caption, and the
  OLE container are drawn as themselves rather than as unnamed boxes, and
  the toolbox adds all twenty kinds. Each kind is described once - canvas
  look, toolbox name and default size, caption, container, default event
  and the properties the pane offers - and the pane's vocabulary for a kind
  no fixture uses is taken from the `VB` model and marked as such.

- **F5 opens a VB6 project in Visual Basic.** From a VB6 form's designer or
  its module document, F5 saves every dirty file the project claims, which
  is also what writes the form's pending `.frx` records, and hands the
  `.vbp` to whatever the shell has registered for it, which is Visual Basic
  6 where it is installed. This is the same thing F5 already does for a Word
  or PowerPoint project. Where nothing is registered the shell fails with a
  bare "Application not found", so F5 reads the association first and says
  what happened instead: the files are saved, there is nothing to launch,
  and these are the applications Windows offers under Open With. XLIDE does
  not build or run VB6 projects: that is Slice 6 of
  `docs/roadmap_vb6_support.md`, still deferred.

- **A scroll bar sits where the form puts it.** In both designers a
  ScrollBar was laid out in normal flow rather than at its own position,
  because its style re-declared `position` and overrode the rule that
  places every control. Measured on the canvas's own layout check, which
  had been reporting it as a misplaced control.

## [5.0.2] - 2026-08-31

- **A container's children were already members; now they are pinned.** #57
  reported that a Frame's and a MultiPage's controls are invisible to the
  analyzer, because the two-buffer designer reader can only see the form's
  own `f` stream. Measured against a nested form: they are visible - the
  member surface is read by the package walker, which recurses into every
  child storage, and code touching `PickAir` inside a Frame or `Agree` on a
  Page analyzes clean. The flat reader is now only the fallback for a form
  the walker cannot parse, and says so. What the check DID find is that a
  container was listed twice, once with its own record and again in the
  sweep that catches a container carrying no record; completion deduped it
  downstream, so nothing showed, but the member list was wrong and is fixed.
  The fixture the old tests used has no containers at all, so nesting was
  never exercised: it is now, against an Excel-authored nested form.

## [5.0.1] - 2026-08-31

- **A multi-selection is one thing.** Ctrl-click, Shift-click, or drag a band
  across the form to pick several controls; whatever they then do, they do
  together. Ctrl+C and Ctrl+V copy the selection - a container brings its
  children, renamed and still at their own offsets - Delete removes all of
  it, and dragging or arrow-nudging any member carries the rest with their
  spacing intact, clamped as a group at the form's edge. Each is ONE write
  and ONE undo step. Copy holds NAMES rather than bytes, so pasting after
  the source is gone fails out loud instead of pasting a ghost.

- **Align and Make Same Size, on a multi-selection.** Ctrl-click or
  Shift-click adds controls to the selection; the one picked FIRST stays the
  anchor - it keeps the handles, it never moves, and it is the ruler the
  others are measured against. Align lefts, centers, rights, tops, middles
  or bottoms, and make the selection the anchor's width, height or both.
  However many controls move, it is ONE write and ONE undo step: the canvas
  computes the target geometry in points and hands the engine a single
  batch, which refuses outright if any name in it is unknown rather than
  half-applying an align.

- **Opening a form in the VBE does not reorder it.** The depth work raised
  the question of whether a VBE visit rewrites what XLIDE wrote. Measured:
  a form opened in the VBE designer, dirtied and saved comes back with its
  site order byte-identical. The reshuffle seen earlier belongs to Excel's
  own ZOrder call recomputing depth, not to opening a form.

- **Tab order and depth, the two orders geometry does not show.** The
  designer gains the VBE's Tab Order dialog - the whole surface listed in
  tab sequence, Move Up and Move Down, applied as ONE gesture so it is one
  undo step and one write - and Front / Back buttons that set a control's
  depth. Depth is real, not cosmetic: MSForms stores it as the sibling
  order in the saved form, last site on top. That was established by
  letting Excel do it (calling ZOrder on a control in the live designer and
  reading back what it wrote), and then checked in both directions - XLIDE
  writes a control to the front natively, Excel opens the form, sends a
  different one to the front, and its result extends ours under the same
  rule. Tab order and depth are independent: reordering depth leaves every
  TabIndex untouched, which is exactly what MSForms does.

## [5.0.0] - 2026-08-30

**The UserForm designer.** XLIDE edits forms now, not just the code behind
them: a canvas with the VBE's own gestures, a full properties pane, and the
form's markup - all in ONE editor over one document, with a real dirty dot,
text undo, and a save that is the only write to your workbook. The engine
underneath reads and writes MS-OFORMS designer storages natively, so none of
it needs Excel running. F5 shows the form the way the VBE does.

- **Hunt eleven: the day's new code holds.** Everything that landed today
  got its own adversarial pass and came back clean. The read/write
  classifier ran over 43,474 identifier occurrences in four real workbooks
  against an independently written oracle - zero disagreements, nothing
  thrown, 5 ms on the largest module - plus a sixty-shape matrix covering
  what the corpus oracle cannot judge: comparisons in While / Do / Until /
  Case Is that must not read as assignments, With and Me and property
  chains resolving to their terminal name, Set chains, multi-statement
  colon lines, line labels, file I/O statements, signatures, and
  bracketed FOREIGN-NAME targets. The document-highlight provider, which
  now runs on every caret move, measures 0.1 ms on the 165 KB corpus
  module. And live Excel compiled a two-form XlideRun and resolved both
  launcher subs by name, which is the first proof that the accumulating
  module is valid VBA. The shape matrix is now in the suite.

- **F5 runs what you see: the designer saves first.** The designer holds
  its gestures and markup edits as pending document changes, so pressing F5
  with a dirty form showed the LAST SAVED version in Excel - the change
  looked like it had failed. F5 now persists the form's document (and the
  focused XLIDE document) before launching, exactly as the Run-Macro
  command has always done for a dirty code module, and it does so inside
  the reopen suppression so the save cannot race the macro host. If the
  save is refused - markup mid-edit that will not parse - the launch stops
  and says so rather than quietly running the previous form.

- **F5 asks once per form, then never again.** The launcher is now one sub
  per form (XlideShow_EntryForm, XlideShow_OrderForm, ...) inside module
  XlideRun, instead of a single sub rewritten for whichever form ran last -
  so running a second form ADDS its launcher beside the first rather than
  taking the first one away, and any hand edits to the module survive. Once
  a form has its sub, F5 stops asking: there is nothing new to put in the
  workbook, so it just runs it - and skips the write entirely, meaning a
  repeat F5 no longer touches the file at all. An explicit Never still
  means never.

- **F5 on a form opens ONE Excel.** The launch writes the launcher module
  and then runs it, and the write's own Excel coordination reopens the
  workbook after a save or a close - so the workbook was opened twice for
  one keypress, once by the save's reopen and once by the macro host. The
  Run-Macro command has always held XLIDE's reopen suppressed across both
  halves for exactly this reason; the form launch now does the same, and
  additionally adopts that command's locked-workbook handling (close and
  retry under the coordination policy instead of asking you to close Excel
  by hand) and its tracking of the workbook the macro host reopened.

- **The markup pane has its colors back, and F5 asks once.** Folding the
  markup into the designer traded a real editor for a bare textarea, and
  the syntax coloring went with it. The pane now paints the dialect again -
  tags, attribute names, quoted values, punctuation, comments - on a layer
  under a transparent-text textarea, so the caret, selection, IME, and
  native undo all stay exactly as they were while the colors sit under the
  glyphs (both layers share one font, padding, and line-height rule;
  measured aligned to the pixel, with a very large document falling back to
  plain text so a giant paste cannot make typing crawl). And F5 in the
  designer raised its consent dialog TWICE: the canvas posted the launch
  and the workbench keybinding ran the same command. The keybinding is the
  single source now, with a one-at-a-time guard on the command so no second
  press can ever stack another modal.

- **Every reference now says whether it reads or writes.** Issue #55's ask:
  find-all-references answered positions but not what each one DOES, and
  the vbide's Extract Method needs exactly that. Each reference span now
  carries a kind - read, write, or readwrite - decided by the logical
  statement it sits in: the assignment family writes its target's terminal
  name (x =, x(i) =, a.b.c =, With's .field =, Set, Let, LSet, RSet, a
  Function's return assignment), declarations write the names they
  introduce (Dim, Const, parameters, the procedure name), For and For Each
  write their loop variables, ReDim writes and ReDim Preserve read-writes,
  Erase writes, Mid(s, ...) = read-writes its target, and Line Input /
  Input # / Get # write the variables they fill. Inline If classifies the
  statements after Then and Else on their own. The one gray zone stays
  honest: a variable passed where a ByRef parameter might write it remains
  a read, because claiming otherwise would need call-site signature
  resolution and be wrong for every ByVal. VS Code gets the first consumer
  in the same change: read/write occurrence shading when the caret sits on
  an identifier, writes shaded as writes.

- **Hunt ten found nothing to fix - and that is the finding.** The two
  territories no hunt had visited both came back sound. The VBA analyzer
  took a pathological sweep - 3000-deep parentheses, 2000-deep If nests, a
  one-megabyte line, ten thousand line continuations, keyword soup, null
  bytes, three hundred seeded mutants, and a scaling ladder - and stayed
  bounded everywhere (worst case 466ms, near-linear growth, the corpus's
  giant module analyzed in 119ms). And the TabStrip's tab structure,
  written through the document (a caption rename plus an added tab, five
  parallel arrays and the flags tail behind it), loaded in live Excel
  exactly as authored: three tabs, Overview / Tab2 / Extra. After ten
  hunts, every layer of the designer and the paths around it has had a
  dedicated adversarial pass.

- **A renamed page keeps its contents through the save.** Hunt nine went
  after the one identity the reconciliation had excluded: MultiPage pages.
  A page rename still saved as remove-plus-add, so the renamed page came
  back rebuilt from text alone - a picture on it died while the reprint
  stayed equal, the oracle-blind loss shape again. Pages pair FIRST of all
  now (before control moves, so a control dragged onto a renamed page
  resolves against its new name): the unambiguous single rename at the
  same position with the SAME caption - the caption is the discriminator,
  since a rename keeps it and a genuinely fresh page brings its own -
  renames the site in place; anything else falls back honestly. Live Excel
  read the save output back: two pages, the renamed one keyed by its new
  name with both children and the picture alive. Also learned from the
  bytes: the tab-strip TabNames array is internal bookkeeping (Tab3/Tab4
  in the fixture), not page identity, so a site rename needs no array
  sync. The chain fuzz now rolls page renames and captions too - 40 seeds
  green.

- **Exported forms import into the VBE now - containers, classes, pictures,
  the lot.** Hunt eight pointed the live oracle at the one output no probe
  had ever consumed: our .frm/.frx export pair. The VBE refused it -
  "Property OleObjectBlob could not be set" - and the diff against the
  VBE's own export of the same form told the whole story: a real .frx
  embeds the form's ENTIRE designer storage tree (a Frame's and a
  MultiPage's container storages, each tagged with its class CLSID, plus a
  Forms.Form CLSID on the root that OLE binds by), while ours packed only
  the flat top-level streams - containers were silently absent, and the
  in-workbook CompObj variant it copied zeroes the very CLSID the sidecar
  needs. Export now deep-copies the whole classed tree, composes the
  sidecar's own CompObj, and stamps the root CLSID and the real outer
  dimensions; import plants the tree back the same way (it too used to
  drop every container's contents). The VBE now imports our export whole:
  17 controls, frame children in place, both pictures alive. Also this
  round: a 40-seed random-chain fuzz over structural op sequences caught
  markup additions dropping their site-level say (a fresh control lost its
  Tag and had its document-spelled TabIndex reassigned) and sibling order
  diverging when a move and an add interleave - additions apply the full
  element now, and each container re-syncs its sibling order to the
  document after the diff.

- **A created control must carry a name VBA can wire.** Hunt seven noticed
  the fuzz had been ACCEPTING mutated names: markup could add a control
  named "Bad Name!" or "2Start" - names no event handler can ever exist
  for, wired into the workbook where the VBE itself would refuse them. A
  creation (an addition or a rename, from the markup pane or the
  properties pane) now demands what VBA demands: a letter first - any
  script, Japanese and accented names are legal VBA and stay legal here -
  then letters, digits, or underscores; a control an existing workbook
  already carries is matched as-is. Also verified this round: the vbide
  reads our new form attributes safely by construction (its apply resolves
  names against the live VBE dispatch, which knows ShowModal and friends
  natively), and the canvas math is exact under a form's own stored Zoom
  and under grid snap - drags, placements, and snapping all measured to
  the point in the browser harness.

- **A pasted megabyte caption can no longer corrupt the workbook.** Hunt six
  fuzzed the markup pane's new freedom - 2,015 adversarial documents (tag
  soup, truncations, null bytes, 2000-deep nesting, megabyte attributes) -
  against three contracts: throw cleanly or apply, never touch the file on
  a refusal, and stay fast. Two finds. The bad one: a 1MB caption was
  ACCEPTED, silently wrapped the format's 16-bit record length, and wrote a
  corrupt workbook the engine then refused to re-read; both the record and
  site writers now refuse oversized text with a clear message before a
  single byte lands, from the markup pane and the properties pane alike
  (large-but-legal text still works). The slow one: a 4000-control paste
  cost 4.7 seconds - the identity reconciliation rebuilt its whole index
  per document line; it maintains the index incrementally now, and the same
  paste costs 0.34s with near-linear scaling. The full fuzz closes at 2,015
  cases, zero failures, worst case 500ms.

- **The whole authored surface survives Excel's own resave - verified.**
  Hunt five put the harshest oracle available over the engine: a workbook
  carrying everything the designer can author (every form and control
  property family, the reconciled renames and reparents, fresh-added
  controls, pictures) was opened in the VBE's own DESIGNER, dirtied
  through it, and re-saved by Excel - then re-read here. Nothing was
  lost: every property, both pictures, every identity survived Excel's
  re-serialization, with three understood normalizations on Excel's side
  (font sizes snap to the raster grid, 10 becomes 9.75, exactly as the
  VBE's grid does it; a value stored at its kind default may drop to
  implicit; sibling order can shuffle under VBE edits - which the
  name-keyed diff is immune to by design). For future probes: setting a
  design property via VBComponents.Properties fails under automation
  with a focus error on ANY workbook, Excel-authored ones included -
  dirty through the designer surface (DesignerWindow plus a temp control
  add/remove) instead.

- **A renamed or reparented control no longer loses its picture on save.**
  The markup diff is keyed by name, so a rename or a move read as
  remove-plus-add - and the rebuilt control kept only what the dialect can
  spell. Its picture, its mouse icon, an ActiveX payload: silently gone
  from the SAVED workbook while the canvas still showed them (the fuzz
  oracle was provably blind to the reparent case - reprints matched while
  the bytes lost the image). A reconciliation pass now runs before the
  diff, in document order: the same name under a new container is executed
  as a real in-place MOVE, a document-only name that matches exactly one
  missing control - by kind and printed geometry in the same container, or
  by kind, size, and caption anywhere - is executed as a real RENAME, and
  anything ambiguous honestly falls back to remove-plus-add (a genuine
  delete-plus-add never inherits a dead control's picture). Frame renames
  keep their children; a child moved out of a deleted frame survives it.
  Live Excel vouches for the save output: the renamed image and the moved
  button both load pictured, inside the right parent.

- **Drag-to-reparent and form resizing actually work again - a browser
  harness now drives the real canvas.** Hunt three shimmed the webview API
  into a rendered page and replayed every gesture with synthetic pointers,
  asserting each posted message against hand-computed points. Two kills:
  the drop hit test ran AFTER the carried control lost its
  pointer-transparency, so it caught its own drop and every cross-container
  drag silently became a same-container move (the frame even highlighted,
  then nothing) - the hit test now runs first; and a local client shadow
  put the form-resize commit in its temporal dead zone, so every form
  resize THREW instead of posting - the shadow is gone and a suite pin
  keeps both orderings. Everything else measured exact: move, resize from
  every edge, nudges, click-to-place and drag-to-place, zoom-scaled drags
  (points stay true at 150%), the markup draft lifecycle, the Ctrl+Z/Y/S
  and F5 keys, and both popovers.

- **A fuzz oracle now guards the document model - and its first sweep found
  a real one.** Every property the pane offers, on every control and the
  form, is machine-checked against the two invariants the one-document
  designer stands on: the printed document reproduces the state on a fresh
  baseline, and applying a state's own print to itself changes nothing.
  The sweep (492 writes, plus revert-to-default and same-field batch
  passes) caught the empty-string asymmetry: a caption or value cleared to
  empty printed as Caption="", which no apply could re-create - and a
  frame's cleared legend quietly resurrected on save. Empty strings are
  unspoken in the dialect now, and a whole-document apply reads absence as
  empty, so cleared text stays cleared through save and undo. A trimmed
  oracle runs in the suite permanently.

- **Hunt findings in the one-unit designer, fixed the same day.** Typing in
  the markup pane dirtied the document but never repainted the canvas: the
  edit's own echo suppression swallowed the very change event that applies
  it. Gestures keep suppressing their echo; markup edits no longer do.
  Keystrokes typed in the race between a flush and the re-render could die
  with the replaced textarea; an unflushed draft now rides the webview state
  and is restored - caret, scroll, and debounce re-armed - when the new page
  arrives. Opening a clean designer no longer runs a whole parse-and-diff to
  prove the document says what the workbook says, and a typing debounce that
  fires right after a gesture no longer repeats the identical render. The
  engine loop was measured on the corpus workbooks while hunting: a gesture
  costs 11-26 ms and an undo/typing rebuild 5-6 ms, fixture through the
  2.25 MB giant-module profile - the model needs no engine-side tuning.

- **The designer and its markup are ONE editor now.** Opening a form lands
  in a single tab: the canvas and properties pane above, the markup text
  below the vbide grip - no second tab strip, no editor-group acrobatics.
  The tab carries a real dirty dot: gestures and markup edits are pending
  document changes, Ctrl+Z is ordinary text undo (from the canvas too), and
  Ctrl+S is the ONLY write to your workbook. Under the hood the canvas
  renders from a scratch copy holding the document's state applied, so what
  you see is always real bytes without your file being touched; the grip's
  arrows and drag work as before, now purely inside the editor, and typing
  in the markup pane repaints the canvas after a pause, with parse errors on
  a strip instead of a broken canvas.

- **The document now carries the WHOLE form.** The markup dialect gains the
  form-level surface the pane could already edit - BorderStyle, ScrollBars,
  Cycle, Zoom, MousePointer, the form's StdFont, and the VBFrame trio
  (ShowModal, StartUpPosition, WhatsThisButton) - printed quiet at their
  defaults and applied back, with the VBFrame twips echo kept in step on
  form resizes. And within the dialect's vocabulary the document is total
  on apply: a property edited back to its default (a re-enabled control, an
  unbolded font, a cleared ControlSource) stays that way through save and
  undo instead of silently reverting. A live-Excel probe vouches for the
  whole save path: Zoom 150, MousePointer 11, Segoe UI bold, StartUpPosition
  2, and both defaults-restorations read back exactly.

- **The form's font styles truly paint, and the picker shows real fonts.**
  Form-level Font.Bold and Font.Italic were written to the bytes but never
  drawn; the client area now wears the StdFont's weight, slant, underline,
  and strikethrough - Underline and Strikethrough join the form pane as
  editable rows, and any single style edit carries the other three instead
  of erasing them. The bytes follow the spec while they are at it: StdFont's
  fBold flag MUST be zero, so bold rides the weight (700), as Excel writes
  it. Font.Name trades its datalist - which filtered to whatever was already
  typed, showing only Tahoma - for a proper dropdown of the Windows faces
  the renderer can resolve, each previewed in its own face, with the current
  one highlighted; typing any other name still works.

- **F5 can truly RUN the form.** Excel can only run a macro, so with your
  consent XLIDE injects a small launcher module (XlideRun, safe to delete)
  and runs it - the form opens immediately, the way F5 in the VBE does. A
  modal asks the first time: Yes runs it once, Always remembers the choice,
  No just opens the workbook. The memory lives in the new
  xlide.formRun.injectShowMacro setting (ask / always / never), on the
  settings page beside the other Excel integration choices.

- **The property surface is complete, form and controls both.** The form
  pane gains BorderStyle, ScrollBars, Cycle, Zoom, MousePointer, its Font
  (Name, Size, Bold, Italic through the StdFont composer), and the VBFrame
  trio - ShowModal, StartUpPosition, WhatsThisButton - replacing the line or
  inserting it before End, spelled 0 and -1 as VB does. Controls gain
  ControlSource and RowSource, HelpContextID, MousePointer, and Alignment
  (the caption side of a CheckBox or OptionButton). One live-Excel probe
  answers for all of it: Zoom 150, ScrollBars 3, Cycle 2, StartUpPosition 2,
  Segoe UI 10, MousePointer 11, a bound ControlSource, Alignment left.

- **A form-font write could crash Excel; it cannot now.** The StdFont
  composer - never before exercised, since no fixture form stores a font -
  wrote the FontGUID's Data2 and Data3 big-endian where MS-DTYP stores them
  little-endian, and Excel answered the malformed component GUID by dying at
  form load. Found by clean-room bisection down to the single Font write;
  the GUID bytes are pinned in a test, and the fresh Font marker seeds its
  mandated 0xFFFF.

- **The Properties pane speaks each property's language** - the xlide vbide
  shapes: True/False dropdowns for the booleans, named dropdowns for the
  enums (SpecialEffect, BorderStyle, MultiSelect, ListStyle, Style,
  PictureSizeMode, PictureAlignment, Orientation, ScrollBars, TextAlign), a
  color popover with vbide's palette ramp plus the SYSTEM color names (the
  OS dialog only speaks #rrggbb, and half of a form's colors are names), a
  font-face list that stays free-text, and a numeric size field.

- **The split grip earned its keep the hard way.** Its drag is layout-tree
  pixel math now (vscode.get/setEditorLayout on this group and its column
  sibling): continuous, direction-true, and unable to move anything outside
  the designer+markup column. Applies coalesce to the latest delta - the
  earlier command-based mechanisms maximized across the whole window,
  stepped coarsely, could grab the wrong group (the direction inversion),
  flickered, and stuttered. Pointer capture keeps a drag alive across the
  iframe edge, and pointer loss (Alt+Tab) always ends it. The collapse
  arrows push the same math to its clamp.

- **The canvas renders like the native form, in a webview.** VS Code
  injects default styles into every webview; un-colored canvas text was
  inheriting the workbench foreground (gray in a dark theme), and injected
  img rules fought the caption-picture layout - both armored now. A control
  whose BackStyle is opaque wears the default ButtonFace when it stores no
  BackColor, which is what MSForms paints and what keeps the grid dots OUT
  of controls; a Frame's own BackColor finally lands on its surface.
  Buttons carry a soft raised face, edits a sunken whisper, frames the
  etched line. The Properties pane floats on the designer's gray as a
  carded panel with a resize sash and a collapse button.

- **The designer sits under its form in the tree.** Expanding a userform
  module shows a Designer row first - above the procedures, the xlide vbide
  arrangement - and clicking it opens the canvas. The markup projection also
  lost its banner comment: the document now starts at `<Form>`.

- **Designer sessions undo.** Ctrl+Z / Ctrl+Y (and Ctrl+Shift+Z) while the
  designer is focused walk a per-form history of byte-true designer
  snapshots - up to 50 gestures - restoring exactly what a gesture changed,
  structure included; the markup face follows every step. The engine grew
  the snapshot/restore pair, pinned by tests that put a moved control and
  an added control back to the exact prior bytes.

- **The designer restores after a window reload.** A webview serializer
  brings the canvas back onto its form (the markup below always restored
  natively; now both do).

- **F5 launches the host.** From the designer or the markup document, F5
  opens the workbook in its application - Excel for Excel containers, the
  owning app otherwise.

- **Form resize handles actually drag now.** The east/south/southeast
  handles seeded from an inline style the client never had, so every frame
  was a silent no-op; the seed measures the box, and the commit posts the
  tracked size (a no-move click posts nothing). Verified by driving the
  handles in the rendered page.

- **Caption pictures render the way MSForms draws them** - the rules xlide
  vbide measured off the running form: the top-left pixel is a color key
  (exact matches go transparent, the anti-aliased halo stays), an oversized
  picture stretches over the whole face with the caption underneath, one
  that fits keeps its natural size beside the caption where
  fmPicturePosition says, and position 12 stays a background. Surface
  pictures (Image, the form) still draw solid and letterbox. The titlebar
  also matches the native form now: flat white, regular Segoe UI.

- **Designer shell ergonomics.** The toolbox highlights on rollover instead
  of latching blue on click. The splitter strip at the bottom edge carries
  vbide's chrome: collapse arrows either side of the grip dots, the dots
  drag the split with the resize cursor they promise, double-click
  collapses or restores the markup below. The Properties pane gained a
  left-edge sash (width persists), a collapse button in its header, and a
  guard so clicking inside it never clears the canvas selection. Zoom: a
  preset picker plus Ctrl+wheel on a smooth exponential curve (25%-400%),
  with every pointer-to-points conversion dividing the factor back out.

- **The canvas paints real pictures.** A stored picture - on an Image
  control, on a button or label, or as the form's own background - renders
  from its actual bytes when the browser can decode the format (BMP, PNG,
  JPEG, GIF, ICO), honoring PictureSizeMode (clip, stretch, zoom) and
  PictureAlignment on Image controls. WMF and EMF have no browser decoder,
  so those keep the honest hatched placeholder rather than a guess.
  Measured in the rendered page: the fixture's 196KB BMP decodes at its
  real 256x256, zoom maps to contain, and the button wears its picture
  under its caption.

- **TextAlign, the list behaviors, ComboBox Style, and the last two font
  effects joined the dialect and the pane.** TextAlign speaks words - Left,
  Center, Right - because the stored PARAFORMAT_Alignment and VBA's
  TextAlign enum number the same three positions differently, and a bare
  number would mean two things; it applies to the kinds whose VBA surface
  has the property (a CommandButton stores an alignment but exposes none, so
  the dialect stays silent there). MultiSelect, ColumnCount, and ListStyle
  print for list and combo boxes as stored numerics; ComboBox Style="2" is
  the drop-down list (DisplayStyle 7), quiet when it is the plain combo; and
  Font.Underline / Font.Strikethrough round out the effects. Verified in
  live Excel: a centered label, a right-aligned underlined text box, a
  multi-select two-column list, and a drop-list combo all answer with the
  exact VBA enum values. The canvas draws what these set: alignment,
  underline and strikethrough, and the GrayText a disabled control wears
  over any custom color, the way the VBE paints it.

- **The everyday booleans joined the dialect: Enabled, Locked, MultiLine,
  WordWrap, AutoSize, Visible, TabStop, Default, and Cancel.** They live in
  two bitfields - the control record's VariousPropertyBits and the site's
  BitFlags - which most Office-authored controls do not store at all, so
  every write composes from the kind's file-format default straight out of
  [MS-OFORMS] 2.5.96 and 2.5.4 (measured: only text and combo boxes carry
  the record field; buttons, labels, and checks sit on defaults). The markup
  prints a flag only when it differs from that default, so quiet forms stay
  quiet and every pinned fixture projection is unchanged; the Properties
  pane always shows the effective True/False. Kind rules enforced: MultiLine
  is a TextBox property, Default and Cancel belong to CommandButton, a Label
  has no TabStop, and a Page's visibility bit is the current-page marker the
  dialect never spells. Verified in live Excel: a disabled default button, a
  locked multiline text box, an unwrapped label, and a hidden checkbox all
  load and answer with the written values.

- **Pages reorder through the markup.** List the `<Page>` elements in the
  order you want and the apply permutes everything a page's position touches
  as one move: the page sites, each page's position-tracking TabIndex, the
  tab strip's per-tab arrays with their flags, the selected-tab index
  (remapped so the same PAGE stays current), and the x bookkeeping's rows
  and PageIDs - so the page a tab names, the storage it binds, and the
  caption it wears travel together. Reorder composes with recaptions and
  additions in the same apply. This closes the last "not supported yet" in
  the page grammar; verified in live Excel, where the swapped form loads
  with both pages in the new order, their own captions, and their contents
  still bound.

- **Double-click opens the event handler.** The VBE's signature gesture:
  double-click a control on the canvas and the code face opens at its
  DEFAULT event handler - Click for buttons and labels, Change for inputs -
  creating the `Private Sub Name_Event()` stub at the end of the module when
  none exists, cursor inside. The empty face is the form itself
  (`UserForm_Click`), and a page's empty area belongs to its MultiPage. The
  stub is a document edit you save like any typed code, not a silent
  workbook write.

- **A `'''` doc block now attaches to its member through xlide's own
  directives** (#53). The doc scan was the strict one of the three comment
  grammars: any line between the block and its declaration silently detached
  the docs - including a `' @xlide-analysis-*` suppression or `' @xlide-test*`
  marker, the product's own two grammars, whose scanners were already
  tolerant in every stacking order. Directive lines are now transparent to
  the backward scan, so every order works and hover keeps the summary; a
  blank line or an ordinary comment still ends the block, as documented. A
  top-of-module block a directive separates from the first declaration now
  belongs to that declaration, never double-claimed as module docs.

- **The designer has a Properties pane.** A panel on the canvas's right edge
  follows the selection the way the VBE's Properties window does - click a
  control for its rows, the empty face (or nothing) for the form's own. The
  rows are the markup dialect's vocabulary, drawn from the same record and
  site fields the document prints - one answer behind both faces - with a
  blank meaning a property at its default. Editing a row commits ONE
  property write on Enter or blur; Escape reverts the row and keeps the
  selection; typing in the pane never nudges or deletes the selected
  control. Renaming is a row like any other: the pane follows the control to
  its new name (code that mentioned the old name is yours to update, as in
  the VBE). Verified in live Excel: a renamed button, a recolored text box,
  a recaptioned page, and the form's own caption all load and answer with
  their new values.

- **The markup document opens beneath the designer** - the xlide vbide
  arrangement, canvas above and document below - whenever Open Designer runs
  and no editor group already shows it. The two faces still track each other
  both ways.

- **Controls drag between containers.** Carry a control over a different
  surface - the form face, a Frame, a Page - and the prospective home
  outlines; the drop moves it there, the VBE's own gesture. The site, its
  record bytes, and (for a Frame or MultiPage) its entire nested storage move
  intact, so every property and child survives; position maps into the new
  surface, tab order joins the end of the target's, and group membership
  stays behind with the old container. Pages keep their MultiPage, a
  container never lands inside itself, and an ActiveX control - whose class
  entry lives in its container - stays put. Verified in live Excel: a form
  with a button moved into a frame, and that frame (button aboard) moved
  onto a page, instantiates with every parent correct and the control count
  identical to the untouched fixture's.

- **The form itself is selectable and resizable.** Click the empty face to
  activate the form: a dashed outline, and resize handles on the east, south,
  and southeast edges - the ones a form can grow by, since position is not a
  form property. Dragging resizes live and commits one write through the same
  size primitive the markup uses, so the VBFrame's twips client box stays in
  step. Escape clears any selection.

- **The snap toggles behave.** Grid and neighbor snapping are exclusive now -
  checking either clears the other, both may be off, and grid is the default;
  the two pulled the same drag toward different lines when combined. The
  choices also survive gestures: every canvas edit re-renders the page, and
  the toggles used to reset to their defaults with it. And while grid snap is
  on, every design surface paints the 6pt lattice as dots, the VBE's dotted
  face, each dot exactly where a snapped edge lands.

- **The markup document is no longer analyzed as VBA** - opening a `.form`
  painted every element as "statement outside a procedure" and offered VBA
  completion inside XML. Two gates were at fault: the VBA-document check
  claimed everything on the xlide scheme, and the language-provider selector
  carried a bare scheme match. Both now serve only the code face, and `.form`
  documents get XML colorization by extension.

- **The toolbox drags.** Press a kind and carry it: a ghost at the control's
  real default size follows the pointer onto whichever surface is underneath
  - the form, a Frame, a Page - at the grid-snapped point the drop will use,
  so what you see is what you get. A plain click still arms click-to-place.

- **"Preview Form" is now "Open Designer"**, listed above Open Form Markup -
  the canvas edits, so the old name undersold it.

- **The canvas carries the vbide designer's hover ergonomics.** The control a
  click would select outlines on hover, and only the DEEPEST hovered one does
  - a Frame never lights up under its own children. Cursors follow the rule
  the vbide settled: the hand across the whole face because every inch
  responds to a press, the four-way move only on the control a press would
  actually pick up, resize cursors only on handles, and a drag in flight
  paints the canvas with its gesture's cursor. A control being carried lifts
  above its siblings, slightly transparent, and invisible to the pointer.

- **The canvas paints with the real Windows palette, not CSS keywords.**
  Frame, page-group, and tab-group borders had vanished: modern Chromium
  computes the deprecated `ButtonShadow` CSS keyword as the same near-white
  as `ButtonFace`, so a keyword-colored border on a keyword-colored surface
  is invisible by definition - measured in the rendered page's computed
  styles. Every structural color, and every OLE system color a control
  carries, now resolves to the explicit Windows default palette value MSForms
  actually paints with.

- **The form designer has a canvas.** Right-click a UserForm for **Preview
  Form**: the designer model renders in a webview - real bounds, captions,
  colors and fonts from the binary, Frames and MultiPage pages nested, honest
  hatched placeholders where fidelity runs out (pictures, foreign controls).
  And it is not only a picture: the canvas carries the VBE designer's
  ergonomics - drag to move, eight resize handles, a toolbox that places new
  controls where you click, a 6pt grid, snapping to neighbor edges and
  centers with alignment guides, arrow-key nudges (Shift for grid steps), and
  Delete. Every gesture is one write through the same primitives the markup
  diff uses, on the authoring path live Excel verified; the canvas re-renders
  from the workbook after each, so it always shows what the bytes say. The
  markup document and the canvas track each other in both directions.

  Apply verification now covers all three hosts: a Word form and a PowerPoint
  form mutated by the engine each compiled and instantiated in their live
  application (`ok:native word edit`, `ok:native ppt edit`), closing the
  Excel-only caveat.

- **Every control on a form is a member of the form, however deeply it
  nests.** The designer-declared member surface used to carry only top-level
  controls, so `Me.PickAir` - a control inside a Frame - was reported
  undeclared in its own code-behind. The surface now walks the whole
  container tree: controls in Frames, on Pages, and the containers themselves.

- **MultiPage Pages and TabStrip tabs are editable through markup** - the one
  structural refusal worth lifting is lifted. A `<Page>` present only in the
  document is created (its nested storage, its site, its tab entry, and the
  `x` bookkeeping move together), one present only in the designer is removed,
  and page captions, tab captions, and every control ON a page edit as before.
  Tabs have no names, so their diff is positional: append, truncate, recaption.
  Reordering surviving pages stays refused by name until it is proven.

  Verified in live Excel end to end: a form whose MultiPage gained a page
  carrying a TextBox, lost another page, and whose TabStrip gained a third tab
  answered `Pages.Count = 3`, the new page's caption, its control's name, and
  the new tab's caption under `Application.Run` - alongside re-verification of
  every previously proven flow, combined in one workbook.

  Getting there surfaced four authorship rules the spec alone does not teach,
  each found by live Excel refusing a form and pinned as a test:
  control IDs are allocated from ONE counter across the whole form tree (the
  fixture's ID gaps at the root are exactly its nested controls); a fresh
  MorphData needs its reserved mask bit plus the `VariousPropertyBits` and
  populated `TextProps` Excel always writes; a fresh form must carry the empty
  class-table count word, without which its FIRST control makes fm20 parse
  garbage as class info (an empty form survives by coincidence - both misread
  values are zero); and a container's `ShapeCookie` is set only where none
  exists, never bumped, because rewriting an existing one broke a form that
  loaded fine before. A container's CompObj also names its kind: a Page
  authored with its parent MultiPage's CompObj loads and silently drops out
  of `Pages`.

- **The UserForm designer is native.** XLIDE now reads and WRITES a form's
  [MS-OFORMS] designer storage itself - no Office application in the loop.
  Right-click a workbook for **Add UserForm** and a form module for **Open
  Form Markup**: the form opens as an editable text projection in the dialect
  xlide_vbide defined (XAML-shaped elements, quoted values, `Font.Size`
  dotting, colors as `#rrggbb` or system names like `ButtonFace`), and saving
  the document applies it back as a name-keyed diff. A control present only in
  the document is added, one present only in the designer is removed, and an
  unspoken property is never touched. A parse error applies nothing.

  The engine's contract is BYTE IDENTITY, pinned across four Office-authored
  fixtures (Excel, Word, PowerPoint, and a 19-control form with fonts,
  multi-hundred-KB pictures, a Frame, and a MultiPage with nested Pages):
  parse then serialize reproduces every stream of every designer storage
  exactly, undefined padding included. Editing writes only what changed.

  New forms are authored from nothing - module, `BaseClass` registration,
  attribute header, VBFrame, minimal FormControl, Forms 2.0 CompObj - and the
  result flows straight into the existing pipeline: the module classifies as
  `userform`, carries `predeclaredId`, and its designer-declared controls
  reach completion and diagnostics.

  Verified against live Excel (verification only, per the no-COM-in-engine
  rule): a workbook whose form this engine recaptioned, moved a button in,
  and added a Label to - and a second form authored entirely from scratch -
  compiled and instantiated under `Application.Run`. That verification also
  caught a real defect the fixtures alone would not have: Excel's own
  NextAvailableID can EQUAL the highest live control ID, so a fresh ID is now
  chosen above both.

  Not in this slice, each refused with a named error rather than silently:
  creating ActiveX controls (needs class-table authoring), adding or removing
  MultiPage Pages and TabStrip tabs (captions and contents edit fine), and a
  visual canvas renderer - the markup document is the design surface, as the
  vbide plan intended.

## [4.1.7] - 2026-08-27

- **The suppression quick fix writes a directive that can reach the rule**
  (#52). It offered `disable-next-line` whatever the rule's scope, and for a
  module-scoped rule that directive cannot work: `option-explicit-missing`
  anchors its finding at the module top, so inserting a line directive above
  line 1 re-anchored the finding onto the directive itself, which
  `disable-next-line` never covers - it covers the line below. The comment
  suppressed nothing and applying the fix again stacked another one.

  The action is now chosen from the rule's own `suppressionScopes`. A rule with
  no positional scope offers `Suppress '<code>' in this file`, writing
  `disable-file` after the `Attribute` header where the directive is legal.
  Everything else keeps the next-line action unchanged.

## [4.1.6] - 2026-08-27

- **A named argument no longer breaks the block an `If` opens** (#51). A `:`
  separates statements in VBA and the scanner split on every one of them, so
  `If Range(Cell1:="a1") Is Nothing Then` was torn into `If Range(Cell1` and
  `="a1") Is Nothing Then`. Neither opens a block, so the matching `End If` was
  reported as unmatched. The colon in `:=` is the named-argument operator and is
  never a separator.

  The same root cause reached a second case the report did not name: the colons
  inside a **date literal**. `If Now > #12:30:00 PM# Then` produced the
  identical error, and `t = #12:30:00 PM#` was being split into three
  statements. The literal match is deliberately narrow - a leading digit and
  date punctuation only - so `Print #1, "a": Close #1`, where `#` opens a file
  number rather than a literal, keeps its separator.

## [4.1.5] - 2026-08-23

- **The host contract is documented and tested** (#50).
  `docs/host_contract.md` states which facts a host must supply, what each one
  costs when absent, and which of them have three states rather than two.
  `tests/hostContract.test.ts` asserts every claim in it, so the document cannot
  quietly stop being true.

- **The default-instance field is `predeclaredId`** (#50), renamed from
  `predeclared` before anything depends on it, so it mirrors the attribute a
  host reads (`Attribute VB_PredeclaredId`) rather than paraphrasing it. The
  accessor is `ProjectIndex.modulePredeclaredId`.

- **`ModuleInput` is exported** (#50). `ProjectIndex` was public but the shape
  its `setModule` accepts was not, so a host outside this repo could call the
  method without being able to import the contract it writes against - including
  `predeclared` and `implicitMembers`, the two facts a VBE `CodeModule`'s text
  cannot carry.


## [4.1.4] - 2026-08-23

- **`rs!CustomerName` is member access, not an undeclared variable.** `!` is
  VBA's default-member accessor, so a name after it belongs to the receiver
  exactly as a name after `.` does. The scanner skipped one and not the other,
  so every field read through an ADO or DAO recordset, and every Access form
  reference, was reported as undefined. The Single type suffix (`Dim x!`,
  `a! + 2`) is unaffected: a suffix is only ever followed by an operator or the
  end of the statement, never by a name.

- **`[A1]` is an Excel lookup, not an undeclared variable.** The square brackets
  are shorthand for `Application.Evaluate`, so `[A1]`, `[TaxRate]` and
  `[A1].Value` compile with nothing declared. Word has no such feature -
  measured in the VBE, `v = [foo]` with nothing declaring `foo` is a compile
  error there - so Word and PowerPoint keep the report. An absent host model is
  Excel's by default (#28) and a model that knows nothing asserts nothing, so
  both of those stay silent rather than guess.

  Across the workbook corpus this removes 10 findings and adds none, all of them
  the bracketed reserved names the torture test annotates as compiling.

- **A variable whose name spells a contextual keyword is read as a name.**
  MS-VBAL 3.3.5.2 does not reserve `Text`, `Error`, `Object`, `Read`, `Step`,
  `Base` and the rest of that set, so `Dim Text As String` is legal VBA - but
  the reference scanner accepted only `identifier` tokens. The result was
  incoherent: `Text = 1` reported `Variable not defined`, and `Debug.Print Text`
  on the very next line reported nothing. Fourteen of the sixteen words were
  affected. Same family as the keyword-named assignment target in #46.

  Each of these words also has a position where it IS syntax, and those are now
  guarded: `On Error GoTo`, the bare `Error` statement wherever a statement
  starts, `Exit Property` and the `End Property` footer, `For ... Step`, and the
  `Open` mode, access, and lock clauses. Across the workbook corpus the change
  is finding-for-finding identical - 41 before, 41 after.

- **`Error` and `Error$` are known runtime functions.** `Error[$]([errornumber])`
  reads the message text for a code, defaulting to the current `Err.Number`. The
  table had excluded it as an MS-VBAL reserved name, which it is not.

- **A class module's name used as if it were an instance is reported** (#47).
  `Ticket.ChangeTest`, where `Ticket` is a plain class, is `Variable not
  defined` - the VBE refuses to compile it - and the analyzer said nothing,
  because the bare-qualifier check accepted any project member surface as a
  legal receiver. What actually makes a module's name usable as a value is a
  DEFAULT INSTANCE: standard modules are namespaces, documents and UserForms
  always have one, and a class has one only with `Attribute VB_PredeclaredId =
  True`. That bit is now carried from the workbook reader to the analyzer, and
  parsed from the module's own header for a standalone `.cls` export.

  It has three states and only a vouched-for **false** reports. A host that
  never read the attribute leaves it unknown, and unknown stays silent:
  measured across the workbook corpus, 44 class modules answer the question and
  12 of them (the stdVBA library in `fullBuild.xlsm`) are predeclared, so a
  guess would have turned working code red. The same bit fixes the mirror
  defect - a predeclared class read bare, `Set x = stdArray`, was being called
  undefined when it names a real value.

- **A boolean module attribute is no longer read as empty**. The `Attribute VB_*`
  reader accepted only a QUOTED value, and the VBE quotes strings while leaving
  booleans bare, so `VB_PredeclaredId = True` and `VB_Exposed = True` both
  answered the empty string. That silently disabled the document-module fallback
  in `classifyModuleType`, whose entire job is to recognise a host module by
  those two being True - the branch could never fire. Module classification is
  unchanged across the test workbooks; the fallback simply works now.

- **An unreadable form designer no longer turns its own code-behind red** (#48).
  A UserForm's controls are declared by its designer, not its text, so the host
  seeds them - and that seed has three states, not two: a list, a vouched-for
  EMPTY list, and no answer because the designer could not be read.
  `undeclared-variable` read the third as the second, so every control the form's
  own code named was reported undeclared. The VBE stops handing out a form's
  designer once the form has been shown, which means running your own form
  turned its code red against source that had compiled a minute earlier. A form
  vouched for as empty still reports, which is the case worth keeping; the member
  rule already drew this line and now both do.

- **A Function with a declared return type that never assigns it is reported**
  (#46). The rule skipped any declared return, so a `Function ... As Double`
  that never names itself - returning 0 to every caller, compiling cleanly, and
  found later by a wrong number rather than an error - said nothing, while the
  catalogue advertised exactly that check. Widening it was measured over 67
  modules of third-party code: 40 findings, almost all false, so it ships with
  the three things that made them false. A return whose FIELDS are assigned
  counts as assigned (`MakePoint.X = 1`), a class's empty body is an interface
  member it declares and does not implement, and a body whose work is to raise
  owes no return. That leaves 2 findings on the same corpus.

- **Three more rules read the statements a single-line `If` executes** (#46).
  A single-line `If` is one leaf statement, so every rule that reads a statement
  structurally saw only `If`: `argument-count`, `const-assignment` and
  `assignment-object-type-mismatch` all missed the defect when it was written
  `If ok Then ...`. Each now reads the branches after `Then` and after `Else`.
  Deliberately opt-in rather than folded into the shared walk: a rule that scans
  statement text already sees inside a single-line If, and visiting the branches
  globally made `array-subscript-out-of-bounds` report the same defect twice,
  while visiting the CONDITION as a statement read `If MAX = 10 Then` as an
  assignment to a constant. Both are pinned.

- **A return assigned under a keyword-spelled name counts** (#46). The lexer
  classifies `Text`, `Read` and `Type` as keywords, and the assignment reader
  demanded an identifier, so an assignment to a variable or Function named one
  of them was invisible: `Function text()` assigning `text = 1` reported that it
  never assigns its own return. A name that spells a keyword is still a name -
  the bare `=` after it is what settles the statement, and `Set`/`Let` are
  handled before it. This sits in the shared assignment reader, so every rule
  built on it stops being blind to those names.

- **A return assigned inside a single-line `If` counts** (#46). A single-line
  `If` is one leaf statement, so the statement walk never reached the assignment
  after `Then`, and an untyped `Function` whose only assignment was
  `If ok Then F = 1` reported that it never assigns its own name. The rule now
  reads the branches after `Then` and after `Else` too. The same blind spot is
  in the shared statement walk, so other assignment-seeking rules have it; that
  is left alone here because it touches every rule at once.

- **Six agent tools said Excel when they serve every host**. `xlide_listModules`
  described itself as reading "the live Excel workbook", and `exportModules`,
  `configureExportMode`, `validateWorkbook`, `analyzeWorkbook` and
  `searchModules` all spoke of a workbook, while each takes a file path and
  works on Word, PowerPoint and Access too - `xlide_readModule` sitting beside
  them said so correctly, and the two disagreed. An agent reading the narrower
  wording would conclude it could not enumerate the modules of a `.docm` and
  reach for something else. Wording only; no behaviour changed, and the
  genuinely Excel-only tools (`listSheets`, `readCells`, `readFormulas`,
  `writeCells`) keep theirs.

## [4.1.3] - 2026-08-21

- **A repeat analysis no longer costs multiples of the first** (#45). Four
  analyzer memos find their entry by comparing a whole source string. Within one
  pass that is free: the caller hands back the very instance the entry was
  stored under and the comparison settles on the pointer. Across passes it is
  not, because a host that re-materialises module text - a worker boundary, a
  pipe, a re-read - produces a NEW string with the same content, so every lookup
  compared the whole module. `statementTokensCached` is asked hundreds of
  thousands of times per pass, which made every analysis after the first
  quadratic in module size: a 64,802-line module took 0.9s cold and 15.8s every
  time after. Each memo now adopts the caller's instance on a content hit, so
  the first lookup of a pass pays one comparison and the rest settle on the
  pointer. Measured on an 18,002-line module, a repeat analysis went from
  2,666 ms to 492 ms and the curve is linear again; findings are identical.

## [4.1.2] - 2026-08-21

- **`If cond Then: stmt` no longer owes an `End If`**. Statements were split on
  every colon, so a colon straight after `Then` left a bare `If ... Then`
  segment, which reads as a block opener. It consumed the real `End If` and the
  ENCLOSING block reported the missing one, pointing at a line that was fine.
  Tim Hall's VBA-JSON uses the idiom twice and reported two errors on code that
  compiles. A colon after `Then` now stays inside the single-line If.

- **A named argument may be named after a keyword**. `:=` has exactly one
  meaning in VBA, so the word before it is a parameter name - but the check
  demanded an identifier token, and `Type` lexes as a keyword. So
  `ThisWorkbook.BreakLink Name:="test", Type:=xlLinkTypeExcelLinks` reported a
  positional argument following a named one. The Office libraries name 385
  parameters across 370 members that way, `Type` alone on 197, with `Text`,
  `Variant`, `To` and `String` behind it.

- **An argument that takes an enumeration offers its values**. At `Type:=` the
  model knows the parameter is an `XlLinkType` and that the enumeration has
  exactly two members, but the caret got the general identifier list instead -
  every global and constant in the library, in no useful order. The accepted
  values now sort to the top, matched by NAME for a named argument and by
  position otherwise, in both the bare and `Call ...(...)` forms. 390 Excel
  parameters declare a modelled enumeration. The general list stays underneath,
  because `Type:=someVariable` is legal too.

## [4.1.1] - 2026-08-21

- **A code name paints beside `Me` again** (#44). In a document module,
  `Sheet1.Calculate` stopped being colored while `Me.Calculate` beside it kept
  its token, which is exactly the inconsistency #31 exists to prevent - a
  module's code name and `Me` are the same object. 4.1.0 rewrote the collector
  to resolve a member the way hover does, and two details of that went wrong: a
  document module's code name resolves to a combined project-and-host receiver
  whose surface is owned by the PROJECT name, so the host-member check read it
  as "not a host type"; and the collector flattened every visible project type
  to a class, so the module's own name claimed itself as one. The check now
  looks at the host half of a combined or union receiver, and the project type's
  real kind is carried through.

## [4.1.0] - 2026-08-21

- **A blank line keeps the indent the editor gave it** (#43). VS Code trims
  whitespace it inserted itself as soon as the caret leaves the line, so
  pressing Enter twice and arrowing back up landed the caret at column 1. The
  VBE does not do that, and the spaces it keeps are in the code store rather
  than a rendering artefact, so the two editors disagreed on a gesture people
  use constantly. `editor.trimAutoWhitespace` is now off for XLIDE's VBA
  modules. Backspace on a blank indented line clears the whole indent in one
  press,
  so keeping the indent does not make an unwanted blank line cost a press per
  tab stop.

- **Enumerations joined the model**. `Dim k As XlAxisType` is ordinary VBA and
  the name resolved to nothing at all: no completion, no hover, no coloring,
  across 1,744 enumerations. They now complete in a declaration type position,
  hover with the reference's description, color as enums, and answer as a
  qualifier - `XlAxisType.` offers exactly its three constants, and Option
  Explicit no longer calls the qualifier an undeclared variable. All 19,816
  enum constants carry a description: the reference's own where it has one,
  and their enumeration's where it does not.

- **A shared reference page no longer names the wrong application**. Microsoft
  publishes one page per shared object under every host namespace without
  substituting the application name, so a PowerPoint developer hovering
  `Axis.ReversePlotOrder` read "True if Microsoft Word plots data points from
  last to first". A mention is rewritten only when the whole sentence appears
  verbatim in the named application's own library, which is what proves it was
  cross-published; a sentence genuinely about another application - a chart's
  data really does live in "an external Microsoft Excel workbook" - is left
  exactly as written. 16 descriptions repaired, every cross-application
  reference kept.

- **Dropping into a `With` block opens the completion list**. Typing a dot
  opens it because `.` is a trigger character, but the dot Smart Enter inserts
  is not typed, so the caret landed after a dot with no list and backspacing
  over it and retyping the same character was the only way to get one.

- **The object models describe themselves, everywhere**. The type
  libraries state a type for every property and Microsoft's reference
  describes most members, but almost none of that reached a tooltip: a
  property hovered as a bare `Range.Value` with no type and no read/write
  contract, an enum member showed its value and nothing else, and a type
  name in a `Dim` hovered with no prose at all. Across Excel, Word,
  PowerPoint and Access, all 34,241 members now carry a declared type or a
  call signature, 21,249 carry the reference's own description and the rest
  a note composed from the declaration and marked as derived, 15,570 of
  19,816 enum constants carry their documented meaning, and 1,470 types
  carry theirs. Parameter descriptions reach signature help in the
  generated hosts, which used to drop them.

- **A member chain no longer dies where the type library says `Object`**
  An accessor that hands back a real object is declared `As Object`
  in COM, so `.Chart.Axes(xlCategory).HasTitle` resolved in Excel - whose
  model had the return types transcribed by hand - and nowhere else. The
  repair is now derived from the reference corpus by rules shared across
  every generator, validated against all 85 return types Excel had
  transcribed, plus a small table for the facts no page states. 6,881
  members now name a type a chain can follow. The shared Office library
  binds to its host, so `Shape.Application` reaches Excel's Application in
  Excel and Word's in Word.

- **Host members are colored, at any depth and inside `With`**.
  Coloring reached a method on a chain root and stopped: `.HasChart` inside
  a `With` block, and every property anywhere, stayed plain. A member is now
  colored exactly when hover can describe it, methods and properties told
  apart, with the same refusal to guess - an unresolved hop ends the chain
  and everything after it stays plain.

- **Removed 28 members Excel does not have**. Hand-written entries had
  been copied onto the wrong type: `TextFrame.HasText` belongs to
  TextFrame2, `WebOptions.AlwaysSaveInDefaultEncoding` to DefaultWebOptions,
  `PivotTable.PivotFilters` to PivotField, `Application.IconSets` to
  Workbook. `TimelineState.SetFilterDateRange2` existed nowhere at all.
  Completion offered every one of them. Each removal was checked against the
  installed Excel type library and the published reference, and a test now
  holds the model to what the type library actually carries.

- **Painting a module of `With` blocks got 95x faster**. Resolving a
  leading-dot member re-lexed the whole enclosing procedure, so cost grew
  with the square of the procedure's length: 546 ms to paint 400 `With`
  blocks, against 3 ms for the same code written any other way. The scan now
  reuses the module's token stream and is indexed once per procedure - the
  same file paints in 5.7 ms, and a 15,000-line module in 63 ms.

## [4.0.7] - 2026-08-20

- **Installing the test support module no longer re-cases your project**
  (#38). VBA cases identifiers project-wide to the latest declaration it
  sees, and XlideAssert declared `ByVal value`, `message`, `condition` and
  `macroName` - so installing it re-spelled every `Err.Number`, `.Value`
  and `Message` in the workbook to lower case, permanently. Every name the
  injected modules declare now carries the canonical casing of the host or
  runtime name it shadows, measured against the object models rather than
  a hand-kept list, and a test enforces the rule mechanically. The runner
  and dispatcher modules got the same treatment (their JSON wire keys are
  unchanged).

- **A module someone else re-cased no longer reads as outdated** (#38).
  The version gate compared case-sensitively, so a project whose own
  declarations re-cased XlideAssert reported a freshly installed module as
  needing an update. Identifier case now folds in that comparison - VBA
  owns it - while string literals and comments still compare verbatim, so
  a real edit still shows. The module carries a revision stamp, so a
  future fix that changes only casing still reaches installed copies.

- **A Private test Sub is reported, not compiled into a broken run**
  (#39). Discovery accepted any zero-argument Sub, but the generated
  runner calls tests as `Call Module.Proc`, which cannot compile against a
  Private or Friend target - so one `' @xlide-test` over a Private Sub
  failed the whole generated module and with it every test in the run.
  Discovery now skips them, matching the dispatcher's existing filter, and
  the directive gets a diagnostic saying the Sub must be Public.

## [4.0.6] - 2026-08-19

- **A real VBE export reads unchanged too** (#37). The VBE's Export writes
  the module text plus one trailing CRLF the live module never carries, so
  after #36 a form off a real export still read "Will update" by one
  phantom blank line. The preview strip now trims the trailing blank-line
  run the way it always trimmed the leading one - status, diff, and the
  form compare all see the same text - and interior blank lines stay
  untouched.

## [4.0.5] - 2026-08-19

- **A form can read unchanged in the sync plan** (#36). The compare held
  the `.frm` file - designer header and all - against live module text,
  which reads equal only when the engine can compose the full form export;
  any form whose designer cannot be read (and any `.frm` the VBE itself
  exported) compared unequal forever, a "Will update" that never cleared.
  Forms now compare on the half their module text can say - the same
  header-stripped text the plan's default diff already shows, so the
  status and the diff always agree - in both the import and export plans.
  Standard and class modules keep the raw comparison: their headers
  round-trip, so an attribute edit stays a real pending change. A
  designer-only repo edit reads unchanged by this rule (the designer still
  travels whenever the row is applied); a deeper designer compare remains
  open by choice.

## [4.0.4] - 2026-08-19

- **Host constants paint in one tier** (#35). The grammar could only carry
  a curated nineteen Excel names, so `xlUp` wore constant blue while
  `xlLandscape` sat plain on the same line - in every host. Resolved host
  constants now take a semantic `enumMember` token from the module's own
  model (`wdAlignParagraphCenter` and `msoTrue` in Word, `ac*` in Access),
  under the same shadow and position gates as the injected globals; the
  grammar's static list stays as the offline fallback.

- **A declared local with a host type paints its method calls** (#33).
  `Dim rng As Range` then `rng.InsertParagraphAfter` hovered "Word host
  method" while painting plain - declared names were only ever shadows to
  the paint. The collector now types declared locals and parameters from
  their `As` clauses: a name typed the same everywhere in the module
  paints its resolved host methods, a name that is untyped, ambiguous
  across procedures, or shadowed by a project type stays plain.

- **The host Global interface resolves everywhere** (#34). Word's
  `InchesToPoints`, Excel's `Union` and their siblings - the members VBA
  calls bare - answered nothing on any surface. Each model now names its
  hidden Global interface (Excel's newly promoted from the reference
  corpus) and every surface consults it: hover and completion answer with
  the verified signature and documentation, the call tip works inside a
  bare call, the undeclared and unknown-call rules know the names, member
  access chains through typed returns (`Union(a, b).Select`), and the
  paint shows a bare Global method as a call and a Global property as a
  host value. The VBA runtime's own names keep winning bare resolution
  first, exactly as VBA binds them.

## [4.0.3] - 2026-08-19

- **Member access follows a control member into the object it returns**
  (#32). `Views.SelectedItem` always hovered `As Tab`, but completion and
  hover refused the second hop into the returned object - the one receiver
  shape that dead-ended while host chains resolved. The chain now steps
  through a control member's returned MSForms type exactly when the forms
  metadata carries that surface, and the metadata now includes the
  returned-object types the library defines as interfaces - Tab, Tabs,
  Pages, Controls, Font - pulled in by reachability from the control
  members that return them. `Views.SelectedItem.Caption` completes and
  hovers as `Tab.Caption As String`, `ViewNote.Font.Bold` chains the same
  way, and a primitive return still ends the chain instead of guessing.

## [4.0.2] - 2026-08-19

- **The paint's shadow rule reaches the receiver too** (#30). A form control
  named exactly like a host global no longer wears the global's tint inside
  its own form: the global collector now takes the designer-declared
  controls the member collector already honors, so both halves of the name
  agree that the control wins the binding.

- **`Me.` paints like its code name** (#31). In a document module,
  `Me.Calculate` and `Sheet1.Calculate` are the same call, and hover,
  completion, and signature help already said so - only the paint
  disagreed. The host method collector now takes the module's `Me` host
  type (Excel.Worksheet/Workbook/Chart, Word.Document) and paints
  Me-qualified resolved methods under the same conservative gates;
  form `Me` stays with the MSForms collector, and longer chains and
  With-block members stay out of scope.

- **The shared Office constants reach every host.** Every Office VBA project
  auto-references the Office object library, but only Excel's model merged
  its enum constants - so in a Word, PowerPoint, or Access module `msoTrue`
  was invisible to hover and completion and, under Option Explicit, flagged
  as an undeclared variable. All three generated models now lay their own
  library's constants over the shared Office table (same-name chart enums
  keep their identical values), and a new round-trip suite walks every
  repo-local reference dump to prove each model resolves every constant
  with the dumped value and enum type and carries nothing invented. The
  corpus is deliberately uncommitted, so those checks run exactly where
  regeneration can happen and skip in CI and fresh clones.

- **An agent review survives the agent's second change.** The Keep/Revert
  review froze its after-image at the write that opened it, so when a second
  agent change arrived through another surface - Copilot editing the open
  module document, an editor save, a sidebar write - Revert refused with the
  drift warning and nothing captured the new state. Every XLIDE write path
  now keeps a pending review tracking the live content: Revert stays offered
  and still restores the pre-agent original the diff shows it discarding, a
  write that lands back on that original resolves the review outright, and
  the drift refusal remains only for content changed outside XLIDE entirely.

## [4.0.1] - 2026-08-19

- **Origin labels name the module's host, not Excel** (#28). Since 4.0.0
  the resolvers answer from the module's own host model, but every origin
  label stayed a literal: Word's `ActiveDocument.FitToPages` hovered as
  "Excel host method" over Word-correct data. The host model now carries
  its application name and the labels build from it - "Word host global",
  "Word host type", "Word type" in type completion, "Word/Office constant"
  with matching documentation, and a code name's completion detail names
  its real document type ("Document object" for ThisDocument, and
  "Workbook object" for ThisWorkbook instead of the old blanket
  "Worksheet object"). Excel wording is byte-for-byte unchanged.

- **A resolved host method call paints as a call** (#29). Issue #20's
  convention - a resolved method paints `function`, a property or an
  unresolved member stays untouched - covered a form's designer-declared
  controls but never host receivers, so `RegionPick.AddItem` painted while
  `ActiveSheet.Calculate`, `Application.Quit`, and Word's
  `ActiveDocument.FitToPages` sat in property blue. A host-receiver
  collector now paints them under the same conservative gates: the
  receiver is a host global or document code name at the chain root,
  shadowed by nothing in the module (designer-declared controls included),
  and the member resolves to a method on the receiver's host type. Longer
  chains and With-block members stay out of scope, exactly as they do for
  controls.

- **.xlsb answers like the other hosts instead of erroring raw.** The
  binary workbook passed the Excel gate but keeps its workbook part as
  binary `xl/workbook.bin`, so the sheet and cell tools surfaced a raw
  "Entry not found: xl/workbook.xml" and file info threw outright instead
  of answering the modules. Sheet reads and writes now refuse with the
  honest reason (save as .xlsm to use the sheet tools; VBA editing is
  unaffected), and file info answers modules and protection facts the way
  Word, PowerPoint, and legacy .xls always did. The file-locked notice
  also stopped offering Retry on failed writes - it reverted whichever
  editor was active, which could discard unrelated unsaved edits.

- **A member a form does not have is a finding now** (#26). The VBE refuses
  `EntryForm.NoSuchControl` at compile time, and so does the analyzer: a
  form's surface - code-behind, designer controls, and the MSForms
  UserForm base - proves absence exactly when its control list is
  authoritative, meaning a designer-reading host supplied it (an empty
  list included) or the source spells the controls out in its header. A
  form whose binary designer nobody has read stays out of absence claims,
  and a real `.frm` export header that defers to its `.frx` blob proves
  nothing, by measurement. `Me` inside the form follows the same rule.
  Verified against live Excel on a real four-control form: a battery of
  twenty-five early-bound member references compiled in the VBE and
  resolved in the analyzer - including `PrintForm`, which the member list
  had knowingly omitted and which this change adds.

- **F5 runs the macro in Word and PowerPoint, not just Excel.** Run Macro
  at Cursor was Excel COM end to end, so F5 in a Word module handed the
  document to Excel with workbook-language notifications. It now has full
  parity per host: the module saves, the file reopens read-only in its own
  visible application, and the macro runs through that application's COM -
  Word through its measured plain `Module.Proc` form, PowerPoint through
  its single instance with the presentation-qualified reflection call. A
  file open for editing is refused with a clear close-and-retry message,
  Access refuses with the engine's stated p-code reason, non-Windows
  platforms open the file with run guidance, and the Excel flow is
  unchanged. Live-verified in real Word and PowerPoint: the macro executed
  in both, and a missing macro surfaced as a typed run failure.

- **New Macro-Enabled File defaults and filters fit every host.** The save
  dialog's default name was NewWorkbook.xlsm, and the dialog keeps the base
  name when the type filter changes - so a Word document was born as
  NewWorkbook.docm. The default is host-neutral (NewFile), and every file
  kind now has its own labeled filter: the dialog auto-appends only a
  filter's first extension, so the bundled Word and PowerPoint filters
  could never produce a .dotm or .potm without typing the extension by
  hand.

## [4.0.0] - 2026-08-18

XLIDE opens the workspace to VBA everywhere Office puts it. Until now the
extension read one container family; 4.0.0 reads eight and writes six, each
decided from file content rather than the extension, and each verified by
its own Office application.

### Added

- **Word, PowerPoint, and Access files open natively.** `.docm`/`.dotm`,
  `.pptm`/`.potm`/`.ppsm`, and read-only `.accdb`/`.mdb` join the Excel
  formats in the explorer, the sidebar, the editor, and the agent tools -
  and so do the template and add-in variants: `.xltm`, `.xlt`, `.xla`,
  `.dot`, `.ppam`, `.ppa` (a bare VBA-project compound file), and `.mda`.
  Legacy binary containers are read too: `.doc` and `.xls` are compound
  files whose VBA storage the parser already understood, and `.ppt` holds
  its project as a zlib-compressed storage inside the `PowerPoint Document`
  stream, located through the persist chain. Access databases are read by
  a native Jet/ACE page reader that reassembles the project's streams from
  LVAL rows and chains; no Office install is involved anywhere.

- **Writes cover every container whose write path is sound.** Word and
  PowerPoint documents save the way workbooks do: OOXML packages splice the
  vbaProject part, `.doc`/`.xls` re-serialize the compound file, and `.ppt`
  rebuilds its embedded record and shifts the persist directories, the
  user-edit chain, and the CurrentUserAtom. Every write path was certified
  live: the real application opened the written file, compiled its project,
  and exported the injected module back out. Access stays read-only for a
  stated reason - Access executes compiled p-code, so source edits there
  cannot take effect - and its explorer nodes drop the write menus while
  its modules open with the editor's read-only lock.

- **The analyzer knows which host it is in.** Word (364 types, 5,808
  members), PowerPoint (201 types, 2,658 members), and Access (188 types,
  6,526 members) object models are generated from the COM type libraries
  with Microsoft Learn documentation, and the container's host token rides
  every analysis surface: live diagnostics, file analysis, the worker
  protocol, completion, hover, and signature help. `Me` in `ThisDocument`
  is `Word.Document`. `wdMainTextStory` folds as a constant in a Word
  module and stays an unknown name in a workbook; `xlLandscape` the
  reverse. `ThisDocument` offers Word's `Document_*` event stubs, and
  Excel's `Workbook_*` stubs never appear outside Excel.

- **Unit tests run in Word and PowerPoint.** The owned read-only test host
  is parameterized per application, with each host's measured quirks
  handled: Word resolves `Module.Proc` run references and requires `[ref]`
  argument marshaling, PowerPoint cannot hide its window and opens the
  presentation windowless instead, and both keep the modal watcher,
  ownership proof, and kill-on-close job the Excel host already had.
  Because Word surfaces a run target's unhandled error as a VBE modal
  instead of propagating it, `XlideAssert.Throws`/`DoesNotThrow` now run
  targets through a staged direct-call dispatcher that reports outcomes as
  values, which behaves identically in all three hosts.

- **UserForms beyond Excel.** A form in a Word document is classified,
  its designer-declared controls feed completion, it exports as a
  `.frm`/`.frx` pair, and the designer writes back - all through the same
  native MS-OFORMS machinery, proven against a form authored by Word's own
  VBE.

- **Agent writes are reviewable.** Copilot's own keep/reject cannot see a
  change made through a tool, so XLIDE supplies the contract itself: every
  chat-driven `xlide_writeModule` write opens a native before/after diff
  beside the chat, and the XLIDE tree badges the module with inline Keep
  and Revert actions until the decision is made - no notification popups.
  Revert restores the before-image through the audited write path, removes
  a module the write created, and refuses if the module changed again in
  the meantime; a rename carries the pending review to the new name.
  Controlled by `xlide.agent.showWriteDiffs`.

- **Module names beyond the project's code page work, and no longer lose
  code.** Renaming a module to a name its project's ANSI code page cannot
  store (Cyrillic in a cp1252 workbook) used to be '?'-folded on save,
  detaching the module from its source stream - the code was gone on the
  next open. Such names are now first-class: the unicode dir records and
  the CFB stream carry the real name, the ANSI records and PROJECT stream
  hold the folded projection Office itself writes, and the explorer, the
  editor, and the agent tools all speak the real name. Cross-locale
  projects authored elsewhere (and files damaged by the old behavior) read
  correctly again. Verified against live Excel: the VBE lists the unicode
  name, runs the module, and re-saves a file the engine reads back intact.
  The one refusal left is real: two names whose folded projections collide
  would duplicate a PROJECT declaration, which Excel treats as corruption.

- **Renaming a standard module no longer touches names that only look like
  it.** The cross-module reference rewrite skipped nothing: `rs.Fields.Item`
  and a With block's `.Fields.Item` had their `Fields` rewritten whenever a
  module of that name exposed a matching member, and locals, parameters, or
  module-level variables shadowing the module name had their uses rewritten
  too. The scan now respects receiver position (dot and bang access) and
  declaration shadowing, and Find References sheds the same false positives.

- **The analyzer got measurably faster on large modules.** Profiling
  against the real-workbook corpus found the editor surfaces re-lexing text
  the caches already held: the semantic-token pass dropped from 72 ms to
  15 ms per edit on a 947 KB class module, and a full diagnostics pass on
  the same module dropped from 684 ms to 390 ms. One statement-token cache
  now serves every analyzer surface, its lookups use integer keys instead
  of allocating a string per call, and identifier-shadow checks layer each
  procedure's locals over one shared module-plus-project name set instead
  of rebuilding the union per procedure. Completion stopped re-lexing the
  cursor prefix on every keystroke too: the cursor context derives its
  tokens from the cached module stream (proven equivalent at every offset,
  line continuations included), taking the per-keystroke cost on the same
  module from 22 ms to under 2 ms.

- **Every surface speaks its file's language.** The sidebar, the module
  sync and analysis GUIs, and the command notifications said "workbook" and
  offered Excel-only actions no matter which host the selected file
  belonged to. The sidebar's File Actions now name the owning application
  (a Word document gets Open in Word through the OS association instead of
  the Excel launcher pair), diff panes title their right side "File:", and
  workbook stays only where the surface really is Excel - the launcher,
  sheets, and Excel coordination settings.

- **The test host works for names and paths beyond ASCII.** The generated
  host script is now written with a byte-order mark - Windows PowerShell
  reads a BOM-less script in the system ANSI code page, which mangled the
  staged workbook path for any Windows user name with non-ASCII characters
  before a single test could run. The staged Throws dispatcher also matches
  target names under VBA's own case rule (`Option Compare Text` with
  original-case keys) instead of mixing a JavaScript lowercase with VBA's
  `LCase$`, whose mappings disagree for names like Turkish dotted I -
  verified live: differently-cased target names dispatch in real Excel and
  unknown targets still refuse.

- **One VBA test run at a time.** The Tests panel, the command palette, and
  the agent tool share one run pipeline, and nothing serialized them:
  reopening the Tests panel mid-run reset its buttons, so a second
  overlapping run could start against a host that cannot serve two
  automation owners. A run now refuses to start while another executes,
  naming the file whose run is in flight.

- **New file creation** for Word documents/templates and PowerPoint
  presentations/templates, seeded from blanks authored by their own
  applications. Formats that cannot hold the requested content refuse with
  the reason: legacy formats, `.ppsm` slideshows, non-macro formats, and
  Access databases.

### Changed

- Commands and messages that now cover more than workbooks say "file":
  Analyze File, Open File Settings, discovery and lock messages name the
  application that actually holds the file. Excel-specific surfaces keep
  their workbook wording.
- The `.frm`/`.frx` export pair produced natively in 3.7.0 is now accepted
  by Excel itself: the VBE imports the composed pair with all controls
  live in the designer, compiles, and round-trips it back out.

## [3.8.0] - 2026-08-13

### Added

- **A method call on a form's control is colored like a method.**
  `RegionPick.AddItem` now paints the way `Len` does, instead of reading as
  a plain identifier. Only a call that actually resolves is colored: a
  property such as `Taxable.Value` is left alone, so is a member the control
  does not have, and so is a name in a module that has no such control. A
  `With` block's leading dot is a member of the block's own receiver and is
  never colored as the control on the line above.

- **A control offers the members every control has.** `SetFocus`, `Move`,
  `ZOrder`, `Left`, `Top`, `Width`, `Height`, `Visible`, `Name` and `Tag` are
  declared once on the Microsoft Forms base class rather than repeated on each
  control type, so completion, hover and the call tip had none of them:
  `NameBox.` offered `Text` but not `SetFocus`. They are all offered now.

### Fixed

- **Completion on a control no longer offers Microsoft Forms' internal
  plumbing.** Fourteen `_`-prefixed dispatch entries (`_GetGridX`,
  `_SetLeft`) were being offered on a form and its controls. VBA's own editor
  hides them, and so does XLIDE now: the member table drops from 1,014 entries
  to 904.

## [3.7.0] - 2026-08-13

### Added

- **`Me.` in a form offers what a form actually has.** It offered nothing at
  all. It now lists the controls the designer declared, the form's own
  procedures and fields, and the surface every form carries: `Caption`,
  `Controls`, `Repaint`, and the members VBA adds on top of Microsoft Forms -
  `Show`, `Hide`, `Move`, `Name`, `Tag`, `Left`, `Top`, `Width`, `Height`,
  `Visible`. Those last ones are in no type library, so they were verified by
  asking a real form in Excel which members it answers to. `Me.RegionPick.`
  chains into that control's own members, and the form's name reaches the same
  surface as `Me` does, since that is how a form's predeclared instance is
  addressed.

- **Hover and the call tip answer on a form's controls.** Hovering a control
  gives `RegionPick As MSForms.ComboBox` and says which form it belongs to.
  Hovering one of its members gives the member's real call signature -
  `ComboBox.AddItem([pvargItem As Variant], [pvargIndex As Variant])` - and
  typing that call now shows a parameter tip, where before there was no
  signature to show at all.

- **The analysis worker accepts a form's controls from its host.** XLIDE's
  analyzer also runs inside other editors, and one that reads the VBA
  designer directly knows a form's controls when nothing in the module text
  does. Both the project seed and each analysis request now carry them, and a
  changed control list re-analyzes rather than reusing the previous answer.

### Fixed

- **Correction to what 3.6.0 said about reading a form's controls.** It
  claimed XLIDE reads the control list out of the form's own header. Checked
  against a real Excel workbook, that does not hold: a UserForm exported from
  Excel stores its control tree in a binary `.frx` blob rather than in the
  text of the `.frm`, and the copy inside a workbook carries no designer
  header at all. The header format 3.6.0 reads is Visual Basic 6's. Reading
  the binary designer is separate work; until then a form's controls are known
  when a host supplies them, and code-behind in a workbook-backed form can
  still report a control as an undeclared variable.

## [3.6.0] - 2026-08-13

### Added

- **A UserForm's controls are understood as members of the form.** A form's
  controls are declared by the designer, not by any line of code, so
  code-behind saying `RegionPick.AddItem "North"` is correct VBA - but every
  such reference was reported as an undeclared variable, five findings on a
  small real form. XLIDE now reads the control list out of the form's own
  header, so those references resolve, and `RegionPick.` offers that control's
  members: a ComboBox offers `AddItem` and `ListIndex`, a TextBox offers
  `Text`. A name in a form that is not a control is still reported.

### Fixed

- **No more false "object variable is Nothing" on a `Dim x As New` variable.**
  VBA creates such a variable the moment anything touches it - including after
  `Set x = Nothing` - so the error it was warning about cannot happen. The
  warning it exists for still appears on a variable that was never `Set`.

- **Completion, go to definition and signature help work on names that are not
  written in Latin script.** Four more places measured the cursor's word with
  an A-Z-only pattern: completion had no word to filter on, go to definition
  did not see a module qualifier like `Модуль.Метод`, event-handler completion
  missed the name, and signature help could not read a parameter named in
  another script.

  This closes a family of problems that also produced fixes in 3.1.5, 3.2.1,
  3.3.0 and 3.5.0. Each earlier fix stopped at the layer where the problem was
  found; the language test matrix now covers storage, analysis and the editor
  together, on Linux and Windows.

## [3.5.0] - 2026-08-09

### Added

- **Undo Rename.** Renaming a symbol edits every module that refers to it, but
  an editor's undo is per file: undoing in the file you are looking at puts
  that file back and leaves the rest renamed. A rename that spans modules now
  offers **Undo Rename**, which restores all of them together, and it is
  available from the command palette. Only the most recent rename can be put
  back, and only until something else writes to the workbook - after that the
  saved text no longer describes the file and restoring it would discard that
  change.

### Fixed

- **Expanding a large module in the explorer is much faster.** Listing a
  module's procedures worked out each one's line number by re-reading the
  module from the top, so the work grew with the square of the module size.
  Expanding a workbook containing a 26,000-line class took about 400 ms and
  now takes about 5 ms. Every workbook benefits; the large ones benefit most.

- **Pressing Enter after a `For` loop closes it when the loop variable is not
  written in Latin script.** `For Each товар In Items` closed nothing at all,
  because the check for a finished loop header only recognised A-Z names, so a
  complete header looked unfinished.

## [3.4.0] - 2026-08-09

### Fixed

- **Hiding headers now hides the whole header (issue #14).** The toggle removed
  `Attribute VB_*` lines, which is the entire header of a standard module but
  only the tail of a class or UserForm header. A class opens with a
  `VERSION 1.0 CLASS / BEGIN / ... / END` block and a UserForm with a designer
  block that nests once per control, so on a `.cls` the toggle appeared to do
  nothing and on a `.frm` it left the whole control list on screen.

- **Renaming an interface carries its member prefix (issue #9).** Renaming
  `IShape` rewrote `Implements IShape` and `Dim s As IShape` but left
  `Private Sub IShape_Draw()` behind, and a class whose prefix no longer matches
  silently stops implementing anything. Only classes that actually declare
  `Implements` for that interface are touched, and only their declarations - a
  variable elsewhere that merely starts with the same word is left alone.

- **Renaming a module name from code explains what to do.** A module's name
  lives on the component rather than in any module's text, so renaming from a
  position where only a module can stand - before a dot, or after `As`, `New`
  or `Implements` - now names the operation that does the job instead of
  reporting that the name is not renameable.

- **A rename says what it left alone.** When an unqualified call could refer to
  the symbol being renamed or to a same-named export in another module, nothing
  can prove which was meant, so it is left untouched - and now reported, with
  the module and line, because that is a decision only the developer can make.

### Added

- **Agent tools can read part of a module, search across modules, analyze one
  module, and write safely (issue #13).**

  - `xlide_readModule` accepts `startLine` / `endLine`, so an assistant working
    on a 26,000-line class no longer has to read all of it to change one line.
  - `xlide_searchModules` finds a name across every module in a workbook,
    instead of reading each one in turn. Results are capped, and the reply says
    when it stopped.
  - `xlide_analyzeWorkbook` accepts a `moduleName`, so checking the module just
    edited does not mean reading back every finding in the workbook.
  - `xlide_readModule` reports a `contentToken`, and `xlide_writeModule`
    accepts `expectedContentToken`. Because a write replaces the whole module,
    a change made by Excel or a user after the assistant's read was previously
    overwritten with no sign anything had happened. With the token, that write
    is refused instead.

## [3.3.0] - 2026-08-09

### Fixed

- **Go to definition, find references and rename now work on names that are
  not Latin.** VS Code picks the word under your cursor with a pattern that
  accepted only A-Z, so on a Cyrillic, Greek, Thai, Japanese or Chinese
  identifier it selected nothing and those commands silently did nothing at
  all. The same check rejected an `@xlide-test` procedure in a module named in
  one of those scripts before it could run.

- **Non-Latin type and interface names resolve.** `Implements` written with a
  Cyrillic interface name left the class hierarchy empty, and a variable
  declared as a class whose name is not Latin offered no members at all - not
  even the ASCII ones declared beside them. Identifier completion also dropped
  any candidate whose name was not Latin.

  This is the same family as the 3.1.5 encoding fix and the 3.2.1
  combining-mark fix, which both stopped at the analyzer. These are the
  editor-facing surfaces one layer out, and the language test matrix now
  covers them on Linux and Windows so they stay covered.

- **A rename is checked before anything is written (issue #9).** Renaming to a
  reserved word like `Sub` or `End`, or to a name already declared where the
  old one is, produced a project that no longer compiles and reported success.
  Both are refused now, with a message naming the clash. A local may still
  take a name the module declares, because VBA allows that.

- **A malformed procedure header no longer reports a second, invented problem
  (issue #10).** `Public Sub 1Bad()` reported both the bad name and an
  "'End Sub' has no matching 'Sub'" on a line where nothing is wrong. Only the
  real problem is reported; a genuinely orphaned `End Sub` still is.

- **A user-defined Type is no longer shadowed by a same-named class from a
  referenced library (issue #11).** Declaring your own `Point` offered 37
  members of Excel's chart Point instead of your fields. Your project's
  declarations are resolved first, as VBA does. Enum names also reach their
  constants now, so `Corner.TopLeft` completes.

### Added

- **Unqualified calls VBA refuses to compile are now reported (issue #12).**
  When two modules export the same public procedure name, a call to it from a
  module declaring neither is an "Ambiguous name detected" compile error - and
  read as clean. It is reported at the call site, since exporting a name twice
  and qualifying the calls is ordinary VBA. Verified against the VBE in both
  directions.

## [3.2.1] - 2026-08-03

### Fixed

- **Identifiers written with combining marks are no longer split in half
  (issue #8).** Thai writes a letter as a base plus a tone mark, and
  Devanagari as a base plus a matra. Those marks are not letters, and every
  identifier pattern stopped at the first one - so a variable you had
  declared was read as two names and reported as undefined ("Variable not
  defined: 'า'"), and a procedure with such a name never appeared in the
  explorer tree. The VBE compiles and runs these identifiers, so each of
  these was a false error on valid code. Marks now continue a name wherever
  identifiers are recognised, while still being rejected at the start of one.

  This is the same family as the 3.1.5 encoding fix, one step further along:
  that release taught these patterns about non-Latin letters, which covered
  Cyrillic and Greek but not scripts that build a letter from more than one
  character. The language test matrix now carries Thai and Devanagari
  procedure names end to end, which is what would have caught this.

## [3.2.0] - 2026-08-03

### Added

- **Create Excel add-ins and true .xlsb workbooks (issue #5).** The New
  Macro-Enabled File command (formerly New Macro-Enabled Workbook) now offers
  Excel Add-In (.xlam) alongside .xlsm and .xlsb, and the format follows the
  extension you choose. An .xlam is a genuine add-in that Excel loads as one
  (ThisWorkbook.IsAddin is True), not a renamed workbook: what decides that is
  the workbook part's content type, which only an add-in template carries. The
  same applies to the agent tool xlide_createWorkbook, whose filePath extension
  now selects the format.

### Fixed

- **Choosing .xlsb in the new-file dialog produced an .xlsm.** The dialog has
  always offered .xlsb, but creation copied the .xlsm template whatever the
  extension, so the result was an .xlsm-format file under an .xlsb name, which
  Excel rejects or repairs on open. Each extension now has its own template.

### Performance

- **The Export and Import Preview no longer lag on huge modules.** Clicking a
  module in the preview rebuilt the whole diff pane; for a 26,000-line class
  that meant building 132,000 DOM elements on every click, and the rebuild ran
  even for clicks that could not change what was shown - so ticking the
  checkbox on the row already displayed cost as much as switching modules. The
  pane now keeps only the rows in view in the DOM, and skips rebuilds that
  cannot change the display. Activating that module went from about 1.6
  seconds to 4 ms, and ticking its checkbox from about 2.2 seconds to nothing
  measurable.

## [3.1.6] - 2026-08-02

### Fixed

- **Vietnamese (cp1258) text encodes correctly.** The code page stores
  accented vowels as a precomposed base plus a combining tone byte, which is
  not the character's canonical decomposition, so saving `Tiếng Việt` wrote
  `Ti?ng Vi?t`. The encoder now folds each combining mark back into the base
  until a mapped combination appears.
- **UTF-8 (cp65001) projects encode correctly.** The reverse-table encoder
  cannot express multibyte sequences, so non-ASCII text in a UTF-8 project
  was replaced with `?` on save. UTF-8 projects now encode directly.

### Added

- **A CI language matrix guards every supported code page.** One
  native-language sample per page - Thai, Japanese, Simplified and
  Traditional Chinese, Korean, Cyrillic, Greek, Turkish, Hebrew, Arabic,
  Vietnamese, Baltic, KOI8-R/U, Mac Roman, ISO-8859, and UTF-8 - each run
  through the real engine end to end (write, read, list, validate) on both
  Linux and Windows, with native-language module names exercised for
  Cyrillic, Japanese, and Chinese, and a full-ICU guard so degraded text
  decoding can never silently pass CI. Writing this matrix is what caught
  the two fixes above.

## [3.1.5] - 2026-08-02

### Fixed

- **Non-English text is no longer corrupted (issue #6).** The 3.x native
  engine decoded and encoded every VBA project as Windows-1252, so a Russian
  (cp1251) project read 'Модуль' back as 'Ìîäóëü' - and text saved while
  displayed that way was written to the workbook corrupted. Text now converts
  in the project's actual code page in both directions, covering Cyrillic,
  Central European, Greek, Turkish, Hebrew, Arabic, Baltic, Vietnamese, Thai,
  KOI8, and the double-byte Japanese, Chinese, and Korean pages - each pinned
  by round-trip tests, plus an end-to-end cp1251 workbook fixture verified
  down to the stored bytes and opened in real Excel.

  If you saved a module through 3.0.0-3.1.3 while its text displayed
  corrupted, the corruption was written into the workbook and cannot be
  reconstructed - restore those modules from a pre-3.x copy. Modules that
  were only opened and read were never modified.

- **Procedures with non-ASCII names appear in the explorer tree.** `Sub
  Проверка()` was invisible to the procedure list, which matched identifiers
  with an ASCII-only pattern.

- **No more false errors on non-ASCII procedure names.** The structural
  analyzer could not see a Cyrillic-named Sub as a block opener, so its `End
  Sub` reported "no matching 'Sub'" on perfectly valid code. Clean Cyrillic
  and Greek modules now analyze with zero diagnostics.

### Also in this release

- A class or UserForm named directly as a receiver (factory-style
  `VB_PredeclaredId` classes) offers its members in completion, and hover
  works on any object-module surface used as a bare receiver.
- The evidence corpus is plain ASCII again, with a test keeping smart
  punctuation out of the audit and oracle files that downstream ports vendor
  verbatim and checksum.

## [3.1.3] - 2026-08-02

### Fixed

- **Re-running Analyze Workbook on an unchanged workbook is now instant, and
  runs no longer intermittently stall part-way.** Each completed analysis
  caused the explorer to fire tree updates a couple of seconds later
  (protection probes), the results panel treated those as a reason to
  re-analyze in the background, and the next explicit run then queued on the
  analysis worker behind that redundant work - stalling at the largest module,
  sometimes for several seconds. Two changes: analysis results are now cached
  per workbook against a content fingerprint (open-editor edits included) plus
  the severity settings, so an unchanged workbook answers in milliseconds with
  "Analysis up to date" instead of re-analyzing; and the results panel no
  longer re-analyzes on tree events at all, since protection badges do not
  change analysis inputs. Editing any module or changing severity settings
  still re-analyzes, incrementally.

## [3.1.2] - 2026-08-01

### Fixed

- **Analyze Workbook's progress notification counts up instead of appearing
  stuck.** Since 3.1.1 moved per-module analysis onto the worker thread, every
  per-module progress report fired within the first few milliseconds and the
  100ms display throttle dropped them all - so the toast sat on "Reading VBA
  modules..." for the whole run, which read as a hang even though the analysis
  itself is as fast as before (and roughly twice as fast on unchanged re-runs).
  Progress now reports each module's completion - "Analyzed <name> (n/N)" - so
  the counter climbs while a large module is still being analyzed.

## [3.1.1] - 2026-08-01

### Performance

- **Analyze Workbook no longer hitches the editor while it runs.** The command
  analyzed each module on the extension host - on a workbook containing a very
  large module, that meant sub-second UI stalls mid-command. Per-module
  analysis now runs on the analysis worker thread (the same path live
  diagnostics took in 3.1.0), with an identical in-host fallback if the worker
  is unavailable. Re-running the command on a workbook you have been editing is
  also faster now: the worker keeps per-module incremental state, so an
  unchanged module is not re-analyzed from scratch, and an unchanged workbook
  skips the module-source transfer entirely.

## [3.1.0] - 2026-08-01

### Performance

- **Typing in very large modules no longer lags.** The "local" diagnostics
  pass ran a full module analysis on the extension host - about 700-945 ms on
  a real 24,000-line class - 90 ms after every pause in typing, so keystrokes
  could jam behind it. Both diagnostic passes now run on the analysis worker
  thread when it is healthy: the host runs no analysis at all while you type,
  and the worker's incremental state means the follow-up pass re-analyzes only
  what changed. This also removes a similar freeze on first open of a large
  module. If the worker is unavailable, the in-host pass is paced well behind
  the typing burst instead of fired into every pause.

- **Repeated workbook reads are now nearly free.** XLIDE keeps one parsed
  workbook per file (validated against the file's timestamp and size on every
  call, so Excel, git, or another window writing the file is always seen).
  Expanding a 42-module workbook in the explorer went from paying a full parse
  on every one of its 44 internal reads to paying exactly one; warm reads
  dropped from ~4 ms to ~0.02 ms. Saves invalidate the cache atomically, and
  mutating operations never share the cached parse.

### Removed

- **Live Share integration.** Guest browsing was never functional: it required
  a shared-service API that Microsoft restricts to approved extensions, so the
  guest side always came up empty. The integration, its remote tree nodes and
  URI routing, the guest status bar item, and the `vsls` dependency are gone,
  along with the engine fallback path that existed only to serve it.

### Internal

- Retired the last bridge-era names and dead code: `BridgeError` is now
  `WorkbookEngineError`, the unused child-process watchdog option is gone, a
  full unused-export audit removed the final two dead functions, and the
  remaining Python-era test fixtures were updated. The import graph is fully
  connected and the engine's only Node dependencies are `fs`, `path`, and
  `zlib`.

## [3.0.0] - 2026-08-01

### Changed

- **XLIDE no longer needs Python. It reads and writes workbooks itself.**
  Every workbook operation used to run through a long-lived Python child
  process, which meant every install began with a setup gate: find an
  interpreter, install two libraries, and recover when either went missing.
  That whole layer is gone. XLIDE now implements the container formats
  directly - the [MS-CFB] compound file, [MS-OVBA] compression, the VBA
  project's dir/PROJECT/module streams, and the OOXML package and worksheet
  surface - in the extension itself.

  For you that means: nothing to install beyond the extension, no Setup
  section, no interpreter to configure, no backend to restart, and the
  workbook tree available the moment XLIDE loads.

  The engine was validated against the previous implementation before the
  swap: 77 modules across 4 real workbooks parse identically, compression is
  byte-identical for every module source, container round-trips are lossless
  and idempotent, and workbooks mutated through every write path open cleanly
  in real Excel with their VBA readable through the VBE.

### Performance

- **Reads are about twice as fast, and saves nearly twice as fast.** Opening a
  VBA project used to decompress every module even when the caller only wanted
  names, types, or one module out of forty - about three quarters of the cost
  of every read. Module source is now decompressed on first use, and module
  classification reads only the header. Saving re-deflates the rebuilt VBA
  project at a compression level tuned for the write path, which costs about
  half the time for a workbook well under a percent larger.

  On a 2.4 MB workbook with 42 modules: listing modules 8.1 ms -> 4.0 ms,
  reading a module 8.5 ms -> 4.0 ms, saving an edited module 34.5 ms -> 17.0 ms,
  creating one 61.5 ms -> 37.2 ms.

### Added

- **New analysis rule: Friend members reached through a late-bound receiver.**
  Friend members are not on a class's dispatch interface, so reaching one
  through a `Variant` or `Object` receiver - including a `Collection` element,
  since `Collection.Item` returns Variant - raises run-time error 438. VBA
  compiles it without complaint, so the failure only appears on the first
  execution that reaches the call, which is how this survives in shipped code.

  The rule reports only names that resolve exclusively to Friend members of
  project classes, and stays silent when the same name is Public anywhere, is
  part of the Excel object model, or belongs to a VBA runtime object - the
  runtime type inside a Variant is unknowable, so anything less certain would
  be a guess. Backed by three Excel/VBE oracle cases, including the control
  proving that the same read through a typed local runs clean.

  Scanning five real workbooks with it turned up three genuine instances of
  the bug in one function.

### Fixed

- **The VBA test host now proves it owns its Excel instance.** It quits that
  instance when a run ends and kills it on a hang, so attaching to an Excel you
  already had open would put your unsaved work at risk. It now snapshots the
  running Excel processes before creating its own and refuses the run rather
  than touching one of yours. The owned instance is also tied to the host
  process, so a crashed run cannot leave a hidden Excel holding your workbook
  open.

- **Fewer ways for a test run to wedge on a dialog.** Macro security is
  suppressed for the host's own instance (that prompt is Excel-owned and cannot
  be dismissed by anything), alert suppression is re-asserted before closing and
  quitting in case test code turned it back on, and the modal watcher now covers
  opening and teardown instead of only macro execution.

### Removed

- The `xlide.pythonPath` and `xlide.checkPythonLibraryUpdates` settings, the
  Setup section of the sidebar, the Python setup commands, and the
  `xlide_runOpenpyxl` agent tool. Sheet and cell operations are covered by
  `xlide_readCells`, `xlide_readFormulas`, and `xlide_writeCells`.

### Notes for AI agent users

- Tool descriptions now state plainly that VBA lives in the workbook, reachable
  either through the XLIDE tools or the `xlide-vba://` virtual file system where
  saving a module writes straight into the workbook - and that exported
  `.bas`/`.cls`/`.frm` files in a project are one-way artifacts that no workbook
  reads back, so editing one changes nothing. Agents should leave them alone
  unless you explicitly ask about the export artifacts.

## [2.6.1] - 2026-07-25

### Fixed

- **Workbook protection/signature detection works with pyOpenVBA 3.1.0.**
  pyOpenVBA 3.1.0 removed an import alias XLIDE relied on, so the signed/locked
  workbook badges and the `getProtectionInfo` agent tool failed for fresh
  installs (and for anyone using the new sidebar Update button). XLIDE now
  imports from the API's canonical home, verified against both pyOpenVBA 3.0.1
  and 3.1.0.

## [2.6.0] - 2026-07-25

### Performance

- **Very large modules are now fast - roughly 100x less editor-thread work.**
  A real-world 24,000-line class module used to cost ~10 seconds of analysis on
  the editor thread per pass, re-running after every change; typing, completion,
  and hover all contended with it. Three layers of work landed:
  - The analyzer itself is ~9x faster: several quadratic hot paths (conditional-
    compilation activity, doc-comment extraction, per-statement re-lexing,
    symbol and type-name lookups) were replaced with one-pass indexes and
    shared-token derivation - verified byte-identical diagnostics across three
    real-world codebases at every step.
  - Editing only a procedure body now re-analyzes just that procedure and
    splices the cached results for the rest of the module, with automatic
    full-pass fallback on any declaration/signature/directive change.
  - Full analysis passes run on a background worker thread, so even the first
    full pass of a huge module never blocks typing. If the worker cannot start,
    analysis transparently falls back in-process.

### Added

- **The sidebar offers a one-click Update when the required Python libraries
  are outdated.** Once per session (opt-out: `xlide.checkPythonLibraryUpdates`)
  XLIDE compares the installed pyOpenVBA/openpyxl versions against PyPI; when
  one is behind, the Required Python Libraries row shows a yellow Update
  Available state whose button upgrades both and restarts the backend.
  Outdated-but-installed libraries never block any feature.

### Fixed

- **Opening a large class module no longer flashes hundreds of bogus "'Me' is
  only valid in a class..." errors.** Passes that ran before the workbook
  reported the module's kind analyzed it as a standard module; they now wait
  and retry instead of publishing wrong-kind errors, and the fast per-keystroke
  pass reuses the last known module kind.

### Changed

- **Fewer popup notifications.** Success summaries whose outcome is already
  visible elsewhere (analysis results, validation passed, export/import
  success, "copied to clipboard") now show as a transient status-bar message
  instead of a bottom-right toast. Failures and actionable prompts are
  unchanged.

## [2.5.13] - 2026-07-09

### Fixed

- **The workbook tree recovers after a transient read failure instead of
  staying broken until a window reload.** If a tree expansion failed - most
  commonly because Excel briefly holds an exclusive lock on the workbook while
  opening or saving it - the workbook node was left permanently empty, and even
  closing Excel did not bring it back. A failed module or procedure listing now
  shows an in-tree "Load failed - click to retry" item whose tooltip carries the
  actual error (plus a hint about Excel locks); clicking it retries just that
  listing without collapsing the rest of the tree.

_Note: v2.5.12 was tagged but never published; its fixes ship with this release._

## [2.5.12] - 2026-07-08

### Fixed

- **Two analyzer false positives on legal VBA.**
  - A `Case Is > 5` comparison clause (MS-VBAL 5.4.2.10) is no longer reported
    as an invalid operator sequence: `Is` in a Case clause is grammar, not the
    object-identity operator. Operator runs inside a Case body still flag.
  - `s = 3000000000&"x"` is no longer reported as juxtaposed values: the VBE
    reads the glued `&` as concatenation because the digits overflow Long
    (oracle-verified accepted), so a `&`-suffixed integer literal never
    provably ends a value. The in-range form (`n = 5& 1`) is deliberately
    under-reported rather than risking the false positive; other suffixes
    (`n = 5% 1`) still flag.

### Added

- **A corpus-wide no-false-positive sweep over the accepted oracle cases.**
  Every VBE-verified accepted case in the corpus is analyzed with its full
  cross-module project context; any compile-error diagnostic (or runtime-error
  diagnostic on a runtime-verified case) firing on one now fails the test
  suite. This is the gate the juxtaposition false positive slipped past.

## [2.5.11] - 2026-07-08

### Fixed

- **Five analyzer false positives found by analyzing a real-world JSON library.**
  Valid VBA that the VBE compiles is no longer flagged as an error:
  - `Open path For Binary Access Read As #f` no longer reports the `Access`
    keyword as an undefined variable.
  - Assigning a Byte array to a String (`s = bytes`, or a `Function ... As
    String` returning its Byte-array buffer) - VBA's documented encoding
    conversion - is no longer reported as an array-to-scalar error.
  - `If n > 0 Then ReDim a(1 To n)` no longer reports the ReDim's own target as
    an unallocated-array access (single-line `If` Then/Else arms are now
    recognized as allocation sites).
  - `ReDim rows(1 To n) As Collection` no longer reports the type name in the
    `As` clause as an undefined variable.
  - A parenless call whose first argument is parenthesized - `AssertTrue
    (cond), "message"` - now counts all its arguments instead of reporting a
    wrong argument count.
  In every family the neighboring genuine errors still flag (e.g. `x = Access`,
  a Long array assigned to a String, real unallocated accesses, undeclared
  ReDim bounds, and truly missing arguments).

- **macOS Python setup now offers Download and detects an install
  automatically.** On a Mac without Python, macOS's built-in `python3` stub made
  the setup failure unrecognizable, so the sidebar offered only "Set Path" and
  never noticed a subsequent install. The stub is now classified correctly: the
  sidebar shows a Download button (python.org) with a plain-English explanation,
  re-checks every few seconds so a new install is picked up without a window
  reload, and well-known install locations (Homebrew, python.org) are probed
  directly - Homebrew's directory is often not on VS Code's PATH. An explicit
  `xlide.pythonPath` and a workspace `.venv` still take precedence; Windows and
  Linux behavior is unchanged.

## [2.5.10] - 2026-06-30

### Fixed

- **Indexed collection access no longer reports a false type mismatch.** Assigning
  a single element pulled from a collection - `Set ws = ThisWorkbook.Sheets("x")`,
  `Set c = ws.ChartObjects(1)`, `Set pf = pt.PivotFields(1)`, `Set s = ch.SeriesCollection(1)`,
  and the rest of the `Collection(Index)` family - resolved to the *collection*
  type instead of the element and was wrongly flagged `assignment-object-type-mismatch`.
  These now resolve to the element type (and member completion / chaining works
  through them, e.g. `ws.ChartObjects(1).Chart`), while a genuine mismatch such as
  assigning a `Range` to a `Worksheet` still fires.
- **Upgrading the extension no longer floods the Problems panel with settings
  errors.** New settings added in a release, an older workbook `.xlide_settings.json`,
  or an analysis rule code you set under a previous version that has since been
  renamed no longer blast a wall of "setting not set correctly" errors. Unset or
  defaulted values are never validated, stale workbook settings and rule codes are
  tolerated silently, and a value you genuinely set to something invalid is now a
  single gentle warning instead of a hard error on every open module.

## [2.5.9] - 2026-06-28

### Added

- **Juxtaposed expressions in an assignment are now flagged as syntax errors.**
  A statement like `n = 1 n 1` (two value expressions with nothing between them)
  no longer slips through silently - it is reported as "expected end of
  statement", matching what the VBA compiler rejects. The check is narrowly
  scoped to an assignment right-hand side, so it never fires on valid code such
  as a call written with a space (`Foo (x)`), jagged-array access (`arr(1)(2)`),
  or a type-declaration suffix (`Count&`).

### Changed

- **AI-assistant tool descriptions now keep agents on the live XLIDE module
  tree.** The VBA read/write/rename/delete language-model tools spell out that
  the workbook is a binary container, so VBA changes must go through XLIDE rather
  than editing the `.xlsm`/`.xlsb` file or its exported `.bas`/`.cls` artifacts
  directly.

### Fixed

- **Smart Tab no longer indents the whole line when you press Tab at the end of
  a line.** Tab now inserts a tab character when the cursor is at or past the
  line's content; it still indents the line when the cursor is in the leading
  whitespace, on a blank line, or when a multi-line selection is active.
- **The XLIDE Tests panel refreshes when you save a module.** Editing and saving
  a VBA module of the workbook now updates the discovered-tests view instead of
  waiting for a manual refresh.
- **A range of robustness fixes from two full-codebase adversarial review
  passes** - covering module export/sync edge cases, the Python bridge restart
  path, output-log path redaction, atomic-save file permissions, and several
  smaller correctness issues.

## [2.5.8] - 2026-06-28

### Changed

- **Live diagnostics hold "still-typing" syntax errors on the current line.** A
  syntax error on the line your cursor is on is suppressed until you leave the
  line, matching the VBE which validates a line only once you move off it - so a
  half-typed `If` no longer flashes a red squiggle while you are still writing
  it.

### Fixed

- **Member completion after a leading dot in expression position.** Inside a
  `With` block, typing a leading `.` where an expression is expected (e.g.
  `For Each wb In .`) now offers the With-target's members.
- **Resolved deferred findings from the adversarial code review.**

### Performance

- **Less redundant work on the per-keystroke analyzer and diagnostics hot
  paths**, reducing latency while typing in large modules.

## [2.5.7] - 2026-06-27

### Added

- **A setting to turn the explorer's auto expand/collapse on or off**
  (`xlide.explorer.autoExpandCollapse`, on by default). When on, the XLIDE
  explorer reveals the active module and collapses the others as you switch
  editor tabs. Turn it off to keep the tree exactly as you arrange it - switching
  tabs and expanding nodes never auto-collapses anything.

### Fixed

- **Opening a module could intermittently fail with "command not found"** (most
  often with several workbooks open) and stay broken until the window was
  reloaded. Command and virtual-filesystem registration are now resilient to a
  partial or stale re-activation, so one failed registration no longer strands
  the rest.
- **Switching between two workbooks' tabs now reliably collapses the workbook you
  left** - a strict one-workbook-at-a-time accordion. Previously the workbook you
  switched away from could stay expanded.

## [2.5.6] - 2026-06-27

### Added

- **Excel Integration settings (`xlide.excelIntegration.*`).** A new settings
  group controls what XLIDE does when a module save, add/rename/delete, F5, or
  Open Workbook needs to write a workbook that Excel holds open: a coordination
  mode (`block`, the default and safest; `closeTracked`; `closeForce`),
  `trackOpenedWorkbooks`, `reopenAfterClose`, `reopenMode`
  (`lastState`/`readOnly`/`readWrite`), and `reopenReadOnlyAfterSave`. XLIDE can
  now gracefully close and reopen a workbook in Excel to complete a write, and
  refresh Excel's stale read-only view after a save.
- **Comment continuation on Enter.** Pressing Enter on a VBA comment line starts
  the new line with an apostrophe to continue the comment. Controlled by
  `xlide.editor.continueCommentOnNewline` (default on) and
  `xlide.editor.mirrorCommentSpacing` (default on), which lines the continuation
  up with the previous comment's text.
- **New compile-error diagnostic `if-reserved-keyword-in-condition`**
  (VBE-oracle-verified): flags a reserved keyword in a block-If condition, such
  as `If If True Then` or `If True Then Then`.
- **New compile-error diagnostic for a standalone multi-argument parenthesized
  call** used as a statement (for example `mySub("a", "b")`).
- **Python availability pulse:** after you install Python, XLIDE detects it
  without a manual reload.

### Changed

- **F2 Rename now updates call sites across modules**, not only within the
  current module.
- **Inline (ghost-text) suggestions are turned off for VBA modules** so they no
  longer take priority over XLIDE's completion list.
- **The explorer tree only auto-collapses a workbook when focus moves to a tab in
  a different workbook**, not on transient focus loss.
- **A single, clear notification on a locked save or open**, instead of stacking
  XLIDE's own warning on top of VS Code's native one.

### Fixed

- **F5 on a procedure with required parameters now explains the problem** (it
  names the required parameters and how to run it) instead of failing with an
  opaque COM error.
- **F5 rides out a busy Excel** (`RPC_E_CALL_REJECTED`), such as a `MsgBox` left
  open from a previous run, and reports a clear "Excel is busy" message if it
  persists.
- **Saving a module while the workbook is open read-only in Excel** no longer
  surfaces a raw error, and F5 on a read-only workbook no longer races its own
  background refresh.
- **Transient file-lock failures while reading now retry** (Excel briefly locks
  the file while it saves) instead of a spurious "cannot read" error.
- **Race-condition hardening** across the Excel coordination paths, the explorer
  cache, dirty-module backups, and module export/import (per-folder
  serialization).

## [2.5.5] - 2026-06-20

### Changed

- **A procedure closed with the wrong `End` keyword is now a warning, not an
  error.** VBE accepts `End Sub`/`End Function`/`End Property` interchangeably as
  procedure closers (oracle-verified: `Property Get ... End Function` compiles), so
  this is a style mismatch rather than a missing-closer compile error. The new
  `mismatched-end-keyword` warning fires on the opening line, the procedure is
  still treated as closed, and the existing quick-fix swaps the keyword to match
  (e.g. `End Function` → `End Property`). Genuinely unclosed procedures and stray
  closers remain errors (`missing-block-closer` / `unmatched-block-closer`).

## [2.5.4] - 2026-06-20

A conditional-compilation accuracy patch for the modern cross-compiler idiom that
guards twinBASIC-only intrinsics behind `#If TWINBASIC Then ...`. fastjson's
LibJSON drops from 2 reported errors to 0.

### Fixed

- **`TWINBASIC` now defaults to `False`.** It is a compiler auto-constant defined
  only by the twinBASIC compiler; in Excel VBA it is undefined (False), so its
  `#If TWINBASIC Then` branches are inactive. Those branches use twinBASIC-only
  intrinsics (e.g. `PutMemPtr`/`GetMemPtr`) that are genuinely undefined in VBA,
  so analyzing the dead branch produced spurious `unknown-call` errors. Unlike a
  genuine unprovable host flag (which stays `unknown`), `TWINBASIC`'s value in
  VBA is known.
- **A boolean `#Const` now compares equal to its VBA numeric value** (`False = 0`,
  `True = -1`). Conditions such as `#Const Windows = (Mac = 0)` and
  `#If Windows And (TWINBASIC = 0)` previously mis-evaluated (a boolean was never
  equal to `0`), which could deactivate a live branch and hide its declarations -
  surfacing as a false `unknown-call` for a procedure defined inside it. Both are
  VBE-oracle verified.

## [2.5.3] - 2026-06-20

A diagnostics accuracy patch that clears a large class of false positives on
pointer/memory-heavy VBA (e.g. fastjson's LibJSON dropped from 61 reported
errors to 2), all VBE-oracle verified.

### Fixed

- **Hidden VBA built-ins are no longer reported as undeclared.** The runtime
  catalog gained the pointer functions `VarPtr`/`StrPtr`/`ObjPtr`, the
  byte-string family `LenB`/`LeftB`/`RightB`/`MidB`/`InStrB`/`AscB`/`ChrB` (and
  their `$` variants), and the `vbLongLong` `VbVarType` constant - all real,
  always-available built-ins that VBE compiles under `Option Explicit`.
- **`scalar-redim` no longer flags a member-array ReDim.** `ReDim x.arr(...)`
  (or `x!arr(...)`) resizes the dynamic-array *member*, not the container `x`;
  the rule mistook the qualifier for the array being resized. Qualified ReDim
  targets are now skipped.

### Internal

- Added four VBE-oracle fixtures (the pointer functions, the byte-string family,
  the `vbLongLong` constant, and the UDT member-array ReDim) and wired them into
  the `undeclared-variable` and `scalar-redim` audit entries.

## [2.5.2] - 2026-06-20

A diagnostics accuracy patch driven by three false-positive-shaped findings on
real stdVBA modules, each adjudicated against the Excel/VBE oracle.

### Fixed

- **`required-param-after-optional` no longer flags a Property Let/Set value
  parameter.** The mandatory value parameter of a `Property Let`/`Property Set`
  may legally follow an `Optional` index parameter (e.g.
  `Property Let X(Optional ByVal i As Long, ByVal v As Long)`); only non-value
  parameters obey the required-after-optional ordering. An interior required
  parameter after an `Optional` one is still flagged. (VBE-oracle verified.)
- **`exit-wrong-proc` no longer flags `Exit Function`/`Exit Sub` inside a
  `Property Get`.** A `Property Get` is value-returning, and VBE accepts every
  `Exit` kind there; `Property Let`/`Set`, `Sub`, and `Function` still require
  the matching keyword. (VBE-oracle verified across the full truth table.)

### Changed

- **`set-required` is reclassified from a compile error to a deterministic
  runtime error (Run-time error 91).** A bare assignment to an object target
  (`obj = ...` without `Set`) compiles cleanly and fails only when it executes -
  VBE-oracle verified across `= Null`, `= New`, and Function-return-name
  assignment. The finding itself is unchanged (it is still a real bug, e.g.
  `protGetNextDescendent = Null` should be `Set ... = Nothing`); only its evidence
  label is corrected, matching `object-variable-not-set`. The rule may now be
  downgraded to a warning via settings.

### Internal

- Added eight VBE-oracle fixtures covering the property value parameter, the
  `Exit`-in-Property truth table, and the missing-`Set` runtime-91 cases, and
  promoted the three rules to `vbe-oracle-verified` in the diagnostic influence
  audit.

## [2.5.1] - 2026-06-20

A correctness patch for the diagnostics engine.

### Fixed

- **`module-declaration-in-procedure` no longer suppresses a module's entire
  diagnostic output.** When a comment-only line was the first statement after a
  conditional-compilation directive (`#If` / `#Else` / `#End If`) inside a
  procedure body - a common 32/64-bit pattern - the rule's alternative-header
  probe tokenized the line to an empty list and threw a `TypeError`. Because
  `analyzeModule` converts any rule exception into an empty result, that single
  throw silently discarded **every** diagnostic for the affected module, not just
  the offending line. `tokenName` is now guarded against an empty token list, and
  its two near-identical copies are consolidated onto one implementation so the
  guard cannot drift again. (Behaviorally, the unguarded copy also mis-stripped an
  unterminated `[name` bracketed identifier; the unified version is correct.)

## [2.5.0] - 2026-06-17

Version 2.5.0 builds on the v2.4.0 static-analysis baseline with two goals, both
reaching their definition of done: completing the MS-VBAL §5.6 expression binder
and cashing it in for binder-dependent diagnostics, and finishing the
syntax-corpus mining so no source file is left un-dispositioned. The same
no-false-positive discipline applies - every shipped red has positive, negative,
and no-diagnostic controls plus a named evidence source (MS-VBAL, the Excel/VBE
oracle, or deterministic XLIDE metadata), and anything not provable stays quiet
and is deferred with a documented reason. The TypeScript suite grew to 2,071
tests; the Excel/VBE oracle now backs the diagnostics with 397 verified cases.
See `docs/static_analysis_completeness_2.5.0.md` for the auditable record.

### Added

- **`argument-shape-mismatch`** (compile-error): a bare array variable or
  same-module user-defined `Type` value passed where a parameter is a scalar - or
  a scalar (including `Variant`) passed where a parameter is declared an array -
  is a VBE compile error. The rule decides on declared shape only, never
  element-type coercion; it is oracle-verified across 9 cases and is disjoint from
  `byref-argument-type-mismatch`.
- **Operator-shape diagnostics**: `non-scalar-binary-operand` (an array or
  same-module `Type` used as the operand of a scalar-requiring operator),
  `is-operator-non-object` (`Is` on a provably scalar operand), and
  `typeof-is-always-false` (a `TypeOf x Is Y` that can never hold), all off the
  §5.6 expression AST.
- **Expression-AST structuring** for named arguments (`name:=expr`), omitted
  arguments, and bang (`!`) member access.

### Changed

- **Flow precision**: the shared dataflow now merges `If`/`ElseIf`/`Else` branch
  arms, so `object-variable-not-set` (Run-time error 91) and
  `unallocated-dynamic-array-access` (Run-time error 9) check accesses inside
  balanced `If` arms - conservatively falling back on any label, `GoTo`,
  `On Error`, or loop. Default-member (`VB_UserMemId`) matching is now a
  deterministic numeric parse against a named DISPID constant.
- **Syntax corpus fully mined**: every remaining `mining` source file is
  dispositioned and promoted to `reference`; zero files remain in `mining`.

### Performance

- A behavior-preserving pass on the per-edit analysis hot path: the operand rules
  share **one** expression-tree traversal per procedure body via an
  expression-visitor registry (rather than one walk each);
  `procedureHasUnstructuredFlow`, `moduleNonCallableSymbols`, and the same-module
  `Type`-name set are memoized per parse; `me-outside-object-module` rides the
  shared statement walk; and the branch-merge join drops a per-name allocation.
  The full 2,071-test suite stays byte-identical.

### Removed

- The one-time popup recommending users disable AI inline (ghost-text) completions
  for XLIDE VBA modules. XLIDE now coexists with inline suggestions - the `smartTab`
  keybinding yields to a visible suggestion so `Tab` accepts the ghost text - so
  the recommendation was obsolete.

### Deferred (documented)

- The comparison / Boolean / string-concatenation scalar-coercion matrix, Date
  coercion, and default-member-aware diagnostics - VBA coerces these at runtime,
  so no no-false-positive compile red is provable. Numeric/host boundary overflow
  and flow phase 2 (definite assignment) remain oracle- / binder-gated. See the
  completeness report.

## [2.4.0] - 2026-06-14

Version 2.4.0 is the static-analysis completeness release. It closes the
evidence-led completeness sprint: every shipped diagnostic now has positive,
negative, and no-diagnostic (no-false-positive) controls plus a named evidence
source - MS-VBAL, the Excel/VBE oracle, or deterministic XLIDE metadata - and
everything that cannot be proven without the expression binder or further oracle
mapping is explicitly deferred with a documented reason. The release ships with
an auditable completeness record (`docs/static_analysis_completeness_2.4.0.md`).
The TypeScript test suite grew to 1,954 tests; 342 Excel/VBE oracle cases now
back the diagnostics.

### Added

- **Numeric overflow diagnostics**, oracle-verified against the live Excel VBE:
  out-of-range `Long` and `Currency` literal assignments/arguments (Run-time
  error 6), and a new compile-time `suffixed-literal-overflow` for over-range
  `%` (Integer) type-suffixed literals. The `&` (Long) suffix is deliberately
  excluded because it is ambiguous with the concatenation operator.
- **Declaration and identifier diagnostics**: invalid identifier start/character,
  empty `Type`, duplicate `Type` fields, too-many-parameters, identifier-too-long,
  `Optional`/`ByVal` UDT-parameter constraints, and non-constant `Const`/`Enum`/
  parameter-default values.
- **Control-flow and statement diagnostics**: stray `Else`/`ElseIf` outside an
  `If`, duplicate `Case Else`, `Me` outside an object module, invalid assignment
  targets, `Open` missing `For`, `TypeOf` missing its operand, and impossible /
  too-many array-declaration bounds.

### Fixed

- The structural block-balance pass no longer emits phantom
  `unmatched-block-closer` / `missing-block-closer` errors when a `: Rem ...`
  comment trails a statement (`stripVba` now blanks `Rem` at any statement start).

### Changed

- Per-rule evidence audit across all 112 diagnostic codes; the syntax corpus and
  diagnostic-influence audit are now provenance-tracked and test-enforced.
- Minor live-diagnostics performance: two whole-source rules now use the shared
  cached tokenizer, removing redundant per-keystroke lexing.

## [2.3.0] - 2026-06-11

Version 2.3.0 is the audit-remediation release: roughly 205 commits of
performance, correctness, and packaging hardening across the analyzer, editor
providers, commands, webviews, Python bridge, and VSIX layout. The headline is
the VBA analysis engine, whose quadratic hot paths were rebuilt to scale
near-linearly with module size.

Internally, the release also restructured the code it hardened: the
diagnostics engine moved to a rule registry with per-family rule modules,
commands split into per-domain modules, webview HTML/CSS/JS moved to template
assets under `assets/webview/`, workbook module operations and the
per-workbook project index became shared services, and the C# and PowerShell
test-host sources were externalized to `assets/testhost/`. The TypeScript
test suite grew from 1,604 to 1,735 tests over the effort, joined by new
real-workbook Python backend tests.

### Changed

- **Analysis engine performance** - each analysis pass now lexes and parses a
  module once and shares statement tokens, signature tables, type
  environments, and member resolution across all rules, instead of re-lexing
  per statement and re-parsing the module for every dotted reference.
  Measured on a ~4,000-line module, full analysis dropped from ~115 s to
  ~0.95 s (~122x faster), and warm member completion resolves ~350x faster.
- **One shared project index per workbook** - diagnostics, completion, hover,
  signature help, navigation, and semantic tokens now read a single
  incremental per-workbook project index that folds in module changes,
  replacing four divergent caches that each rebuilt project context while
  typing.
- **Faster startup** - the Python backend now starts lazily on first use
  (expanding a workbook, an XLIDE command, or the sidebar becoming visible)
  instead of spawning in every window at activation, the Excel host object
  model builds lazily, and the extension bundle is smaller; measured window
  startup improved by about 12%. Workspaces without Excel workbooks never
  start Python.
- Rebuilt Smart Enter on the analyzer lexer's stripped-line substrate, so
  statements hidden in trailing `: Rem ...` comments no longer fool block
  auto-close, `With` continuation, or loop-iterator sync.
- Shrank the VSIX download from about 2.1 MB to about 536 KB: the marketplace
  icon went from 1.69 MB to a 28 KB 256x256 PNG, dev-only commands are hidden
  from the Command Palette outside development mode, and local development
  configuration and coverage output no longer leak into the package.

### Fixed

- Fixed silent data loss when saving a module that had also been edited in
  the Excel VBE: module file stats now derive from the real workbook file
  mtime, so VS Code's save-conflict detection prompts instead of silently
  overwriting the newer workbook copy.
- Fixed `getWorkbookInfo` and `listSheets` crashing on every workbook with
  openpyxl 3.1 and newer, where `ReadOnlyWorksheet` lost its `dimensions`
  property and `defined_names` became a dict.
- Fixed the lexer reading a file-number `#` (for example `Write #1, x`) as a
  date-literal opener, which swallowed the rest of the statement's tokens.
- Space-triggered completion no longer fires the full resolver cascade for
  spaces typed in ordinary code; `As `-type completion, `End`/`Exit`
  keywords, event stubs, and labels still work.
- Module-name input boxes now share one validator, closing the creation path
  that accepted digit-leading module names VBA rejects.
- The `xlide_createWorkbook` agent tool now refuses to overwrite an existing
  workbook instead of silently replacing it.
- A crashed Python backend now offers a Restart Backend action instead of
  asking for a whole window reload.
- Live Share guest writes are now recorded in the host's write audit and
  refresh the host's open editors instead of clobbering the guest's change on
  the next save.
- Stale dirty-module backups are now pruned on activation instead of
  accumulating in extension global storage.

## [2.1.2] - 2026-06-09

### Changed

- Refined the marketplace README positioning for new VBA programmers, students,
  experienced VBA developers, and agentic AI workflows over real workbook
  context.
- Clarified the XLIDE workflow around auto-detected workbooks, tree navigation,
  direct workbook read/write editing, local disk push/pull sync, detailed diffs,
  and committing exported modules to version control.
- Documented that import/export is workbook-scoped when multiple workbooks are
  present, including selected-workbook previews, sidecar settings, and import
  apply behavior.

## [2.1.1] - 2026-06-09

### Fixed

- Fixed module export/import preview coloring so create rows read as additions,
  delete rows read as removals, and overwrite/update rows keep modified
  treatment.
- Improved sync preview clarity with operation-specific diff titles, semantic
  status badges, a `Select Pending` action, and clearer copy-button tooltips for
  missing workbook or repo sides.
- Rewrote the README for a broader Excel-user audience, putting the main value
  proposition, getting-started path, and full cross-platform links first.

## [2.1.0] - 2026-06-09

### Added

- Added module-qualified procedure, function, constant, enum, and exported
  global resolution across diagnostics, completion, hover, signature help,
  rename, and Option Explicit checks.
- Added module-level XML documentation comment support so module summaries and
  member comments flow through IntelliSense surfaces.
- Added `XLIDE: Copy Performance Snapshot` and optional
  `xlide.performance.trace` output logging so editor, analysis, backend,
  virtual filesystem, sidebar, sync, documentation metadata, and VBA test
  latency can be diagnosed from one recent timing buffer.
- Expanded performance trace coverage across Python bridge startup/RPC calls,
  `xlide-vba://` reads/writes, workbook analysis stages, sidebar workbook
  discovery/rendering, module sync/export previews, analysis/test result
  webviews, documentation metadata reloads, and owned Excel test execution.
- Promoted a large wave of Excel host metadata for completion, hover, signature
  help, and receiver-chain inference, including WorksheetFunction, Pivot
  objects, QueryTables, chart internals, ShapeRange, comments, sort/filter
  helpers, form controls/OLEObjects, workbook connections, slicers/timelines,
  shape and chart formatting internals, conditional formatting subtypes,
  legacy drawing objects, sparklines, XML maps, publish objects, and web options.

### Changed

- Refocused and closed the Version 2.1.0 roadmap as the completed
  red-squiggle completeness sprint, with parser, binder, diagnostics, host
  metadata, rename, IntelliSense, and performance work prioritized by
  developer-experience impact.
- Moved all remaining open 2.1.0 backlog into `docs/roadmap_version_2.2.0.md`,
  with object member/event authoring continuation as the new 2.2 Priority 1.
- Aligned normal module rename behavior with the shared module-rename strategy
  so module-qualified references update consistently outside the class-module
  tree path.
- Moved user-facing documentation comment guidance into the user guides area and
  recorded internal oracle discipline for sequential, non-parallel runs.
- Improved workbook context and analysis responsiveness with bounded parallel
  module analysis, more explicit trace stages, cancellation/supersession
  handling, and cache pruning for editor project context.
- Changed XLIDE VBA editor defaults to use 4-space indentation and a quieter
  minimap/overview-ruler profile for large generated or workbook-backed modules.

### Fixed

- Hardened shared expression binding and name resolution for bare and
  module-qualified identifiers, procedure return variables, exported globals,
  constants, enum members, arrays, `With` receivers, source-shadowed runtime
  names, and host globals.
- Reduced false positives from live workbook testing around Option Explicit,
  module-qualified calls/reads, Attribute metadata placement, function return
  checks, array-return assignments, inactive `#If` branches, `VBA7`/platform
  defaults, parser-recovered procedure headers, and late-bound object/Variant
  receiver behavior.
- Expanded high-confidence red diagnostics for declaration order, parameter and
  property shapes, duplicate labels, enum ambiguity, conditional branch order,
  `For`/`Next` variable mismatches, `For Each` control/source typing,
  `ReDim`/`Erase`/`LBound`/`UBound` array misuse, deterministic runtime
  conversions, `Null`, `CVErr`, scalar/object `Set` usage, ByRef binding, and
  straight-line object-variable-not-set cases.
- Fixed source-shadowed runtime names, intrinsic/host-global resolution pressure,
  `With` receiver lookup, enum member ambiguity, and module-qualified exported
  member lookup in red-squiggle diagnostics and IntelliSense.

## [2.0.2] - 2026-06-04

### Fixed

- Fixed workbook analysis false positives in common line-numbered VBA, including
  `On Error GoTo 0`, `On Error GoTo -1`, `Erl`, and line-numbered
  `Select Case`/`Case` blocks.
- Hardened diagnostics and call analysis around numeric line labels for
  assignments, `Set` assignments, `Const` writes, procedure calls, argument
  counts, and mismatched `Exit` statements.
- Improved workbook analysis result navigation by queueing rapid row clicks and
  centering the selected finding in the opened module.

## [2.0.1] - 2026-06-04

### Changed

- Removed contribution links from the in-extension XLIDE sidebar so the product
  shell ends with Support actions.
- Moved open-source support links to the bottom of the repository README.
- Tightened VSIX packaging excludes so workbook files and test workbook folders
  stay out of Marketplace packages.

## [2.0.0] - 2026-06-04

Version 2 turns XLIDE from a workbook/module bridge into a fuller VBA
development environment for VS Code: project-aware editing, deterministic
analysis, previewable sync, workbook tests, safer workbook mutation, and
agent-verifiable workflows.

### Added

- **XLIDE Activity Bar/sidebar** - dedicated setup health, selected-workbook
  actions, global settings, support commands, and a stable workbook-action
  surface while keeping workbook/module navigation in the VS Code Explorer.
- **Workbook-wide VBA analysis** - `XLIDE: Analyze Workbook` opens a dedicated
  results UI with module grouping, severity filters, counts, copy/export
  actions, workbook/global rule settings, tracking controls, and click-through
  navigation.
- **Agent analysis verification** - `xlide_analyzeWorkbook` returns the same
  workbook analysis shape used by the UI:
  `{filePath, moduleCount, errorCount, warningCount, problems: [...]}`.
- **Deterministic diagnostic metadata** - rules now carry category,
  VBE-compile-equivalence, diagnostic kind, stable codes, and source labels so
  red diagnostics stay reserved for proven compile/runtime errors.
- **Expanded VBA diagnostics** - v2 adds and hardens high-confidence checks for
  block balance, unterminated strings, duplicate declarations, `Const`
  assignment, invalid procedure headers, unbalanced parentheses, declaration and
  call hygiene, argument counts and type mismatches, unknown calls, invalid
  declaration names, scalar member access, object/scalar `Set` usage, return
  assignment warnings, test marker syntax, and source-backed `member-not-found`.
- **Project-aware language service** - completions, hover, signature help,
  go-to-definition, find references, rename, semantic type coloring, and code
  actions now use the shared analyzer/project model where XLIDE can bind the
  target deterministically.
- **Syntax and editor hardening** - Smart Enter, block snippets, close-keyword
  completions, keyword casing, comment continuation, paired `For`/`Next`
  iterator edits, parser recovery, and MS-VBAL-backed keyword/token handling
  were expanded for common VBA editing flows.
- **Source-backed object/member understanding** - project classes, public
  fields, properties, return-name assignments, UDT fields, document/UserForm
  code names, known runtime signatures, and the first generated Excel host
  surfaces participate in completion, hover, navigation, diagnostics, and
  assignment validation where the surface is proven.
- **Documentation metadata** - inline `'''` XML doc comments and external
  `.vbref.xml` metadata enrich hover, completion, and signature help for
  source-backed and externally documented symbols.
- **Generated host/reference metadata slice** - generated Excel reference
  metadata is now used for the proven Excel `Workbook` surface, with coverage
  and provenance tracked separately from runtime extension code.
- **Workbook VBA test runner** - marked `@xlide-test` procedures run through an
  XLIDE-owned read-only Excel host, with `XlideAssert.bas` support, skip/xfail
  metadata, tag filters, current-module/current-test commands, rerun flows,
  output capture, artifacts, and `status_for_ci.json`.
- **Agent test execution** - `xlide_runVbaTests` runs the same workbook tests
  headlessly and returns `{ok, summary, artifacts, report}` for AI-agent and CI
  verification.
- **Previewable import/export sync** - bulk export/import and current-module
  export use diff previews, explicit apply steps, changed/skipped/removed/failed
  summaries, safe true-up behavior, and one workbook settings owner.
- **Workbook and global settings surfaces** - `xlide.openGlobalSettings`,
  workbook-facing analysis/sync settings, guarded severity overrides,
  untracked-rule controls, strict sidecar parsing, and provenance labels make
  settings explicit without weakening diagnostic determinism.
- **Code actions** - deterministic quick fixes/source actions cover the shipped
  safe edit set, including adding `Option Explicit`, fixing known call syntax,
  adding/removing `Set`, inserting block closers, moving misplaced `Option`
  statements, splitting local `Dim` initializers, adding suppression comments,
  creating safe private stubs, analyzing the current module, and exporting the
  current module.
- **Safety, trust, and recovery** - dirty `xlide-vba` backup restoration,
  explicit mutation/run commands, write audit summaries, workbook lock/open-state
  checks, COM timeout/cleanup handling, support bundles, copy diagnostics, and
  redacted support output make workbook operations easier to trust.
- **Performance budgets** - v2 records launch-facing latency budgets for
  keystroke diagnostics, module analysis, workbook analysis, project index
  rebuilds, and sidebar health refreshes; deeper performance hardening moved to
  the v2.1.0 roadmap.
- **User-facing documentation** - README and user guides now cover setup,
  workbook workflows, analysis/ignores, import/export sync, testing,
  automation/CI, safety/support, and the v2 feature surface.

### Changed

- Replaced the older dedicated `xlide.diagnostics.optionExplicit` model with
  guarded global/workbook analysis settings, including `visibleSeverities`,
  `untrackedRules`, and `ruleSeverityOverrides`.
- Consolidated workbook-specific configuration under
  `<workbook>.xlide_settings.json`; older workbook sidecar names are not part of
  the supported v2 settings contract.
- Moved remaining binder, designer/UserForm metadata, external metadata,
  host-metadata completeness, workbook-to-workbook transfer, and performance
  scale work to `docs/roadmap_version_2.1.0.md`.
- Kept hard object-member absence diagnostics limited to exhaustive receiver
  surfaces; incomplete host/designer/external surfaces can power completion and
  hover without inventing red `member-not-found` errors.
- Updated macro/test workflows so execution remains explicit, Windows Excel COM
  remains execution-only, and normal read/edit/analyze/sync workflows continue
  to use the Python backend.

### Fixed

- Malformed workbook settings sidecars now report explicit settings errors
  instead of being silently treated as empty defaults.
- Tightened Live Share guest messaging around the current supported behavior:
  guests can edit host-opened VBA buffers, but only the host can browse/open new
  workbook modules through XLIDE.
- Refined release docs and roadmap references so v2 is closed and forward
  scope points to the v2.1.0 roadmap and related sub-roadmaps.

## [1.0.9] - 2026-05-26

### Added

- **`xlide_listWorkbooks`** agent tool - discovers all `.xlsm`, `.xlsb`, and
  `.xlam` files in the workspace so an agent can find the target workbook.
- **`xlide_getWorkbookInfo`** agent tool - returns sheets, VBA modules, and
  named ranges in one round trip.
- **`xlide_listSheets`** agent tool - lists worksheet names and used dimensions
  for cell-range discovery.
- **`xlide_readFormulas`** agent tool - reads raw formula strings instead of
  computed values.
- **`xlide_runOpenpyxl`** agent tool - executes arbitrary openpyxl code against
  a workbook for worksheet-level automation.
- **`xlide_renameModule`** and **`xlide_deleteModule`** agent tools - expose
  existing module mutation support to AI agents.
- **`.github/copilot-instructions.md`** - canonical XLIDE agent workflow loaded
  automatically by Copilot in the repository.

### Fixed

- Clarified the `xlide_writeModule` tool description: writing a missing module
  name creates the module.
- Updated `xlide_readCells` and `xlide_writeCells` descriptions to direct
  agents through `xlide_listSheets` when the sheet name is unknown.

## [1.0.8] - 2026-05-26

### Fixed

- Refreshed the affected module's procedure list after Rename Symbol or manual
  source edits so the XLIDE Explorer no longer shows stale procedure names until
  a full refresh.

## [1.0.7] - 2026-05-26

### Changed

- Unified the XLIDE Explorer welcome message for host and Live Share guest
  sessions, including workbook discovery, Refresh, and Live Share notes.

## Earlier Development Notes

These notes predate the current v2 changelog structure and are kept for
historical context.

### Added

- Module tree accordion behavior and debounce.
- Add Class Module command and context-menu entry.
- Improved module type detection for UserForms and document modules.
- COM window restore/focus after opening a workbook or running a macro.
- Outline/breadcrumb symbol-kind polish for VBA declarations.
- Per-workbook module-list caching, filesystem watcher debounce, and RPC
  cancellation token support.
- Smoke test command, TypeScript/Python unit tests, and CI workflow.
- Protected-workbook editing, signature-invalidation notices, protection and
  signature badges, Validate VBA Project, and New Macro-Enabled Workbook.
- Early VBA snippets, enter-time block closing, status bar items, workbook-locked
  error UX, and marketplace display-name polish.

### Changed

- Reorganized context menus into create, edit, workbook, transfer, and settings
  groups.
- Split class-module creation into `xlide.newClassModule` instead of routing it
  through the generic new-module path.

---

*XLIDE follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/) conventions.*
