// Static AST ratchet for unlocalized English UI strings across webview scripts
// and extension UI commands/webviews (#523).
//
// Parses every webview script (`assets/webview/*.js`) and extension UI source
// file (`src/**/*.ts`, excluding pure analyzer/VBA/catalog/test/util modules)
// with the TypeScript compiler API and flags raw English string literals or
// template segments passed to user-visible DOM or VS Code notification sinks
// without going through an i18n helper (`uiT`, `t`, `i18n`, `ui`).
//
// Pre-existing legacy occurrences are tracked in `i18n-hardcoded-baseline.json`
// as a sorted canonical multiset so unrelated PRs are not blocked, while any
// NEW hardcoded UI string fails immediately. Localizing or removing a baselined
// string also fails until the baseline is tightened via:
//   UPDATE_I18N_BASELINE=1 npx vitest run tests/editor/i18nHardcodedAudit.test.ts

import * as fs from 'node:fs';
import * as path from 'node:path';
import * as ts from 'typescript';
import { describe, expect, it } from 'vitest';

const REPO_ROOT = path.resolve(__dirname, '../..');
const WEBVIEW_DIR = path.join(REPO_ROOT, 'assets', 'webview');
const SRC_DIR = path.join(REPO_ROOT, 'src');
const BASELINE_PATH = path.join(__dirname, 'i18n-hardcoded-baseline.json');

const DOM_PROP_SINKS = new Set(['textContent', 'innerText', 'title', 'placeholder', 'ariaLabel']);
const DOM_ATTR_SINKS = new Set(['aria-label', 'title', 'placeholder']);
const VSCODE_MESSAGE_SINKS = new Set(['showInformationMessage', 'showWarningMessage', 'showErrorMessage']);
const VSCODE_OPTION_SINKS = new Set(['showInputBox', 'showQuickPick', 'withProgress']);
const VSCODE_OPTION_PROPS = new Set(['prompt', 'placeHolder', 'title']);
const VSCODE_DIALOG_SINKS = new Set(['showOpenDialog', 'showSaveDialog']);
const VSCODE_DIALOG_PROPS = new Set(['title', 'openLabel', 'saveLabel']);

const SRC_EXCLUDED_DIR_PREFIXES = ['analyzer/', 'test/', 'vba/', 'util/'];

const ZERO_HARDCODED_REQUIRED_FILES: readonly string[] = [
    'assets/webview/moduleDependencyGraph.js',
    'assets/webview/projectHealth.js',
    'assets/webview/objectBrowser.js',
    'src/moduleDependencyGraphWebview.ts',
    'src/projectHealthWebview.ts',
    'src/vbaObjectBrowserWebview.ts',
    'src/vbaObjectBrowserCore.ts',
    'src/vbaProjectWideAnalysis.ts',
    'src/vbaCodeLensProvider.ts',
    'src/vbaCodeTagsView.ts',
    'src/vbaGitBlame.ts',
    'src/vbaRegionsView.ts',
    'src/commands/productivityCommands.ts',
    'src/vbaCallHierarchy.ts',
];

// Technical tokens, acronyms, key chords, and symbol names that remain untranslated across locales.
const PRESERVED_TOKEN_RE =
    /^(?:XLIDE|VBA|VBE|Git|UTF-8|UTF-16|BOM|CRLF|LF|CR|JSON|XML|CSV|HTML|CSS|SVG|URL|URI|HTTP|HTTPS|API|CLI|UI|IDE|COM|DLL|OCX|TLB|GUID|UUID|CLSID|IID|REG|SQL|ODBC|OLEDB|SQLite|Oracle|PostgreSQL|MySQL|Mermaid|Markdown|N\/A|NaN|True|False|Nothing|Null|Empty|Sub|Function|Property|Class|Module|UserForm|Power Query|Excel|Word|Access|PowerPoint|Outlook|Visio|Publisher|Office|Windows|Visual Studio|VS Code|Monaco|GitHub|StarfallCSS|Vim|HEAD|main|master|origin|0x[0-9A-Fa-f]+)$/i;

// All-caps status badges, short codes, and tag prefixes are preserved only when written in ALL CAPS
// so normal English prose words like "command", "line", "text", or "type" are never silently skipped.
const PRESERVED_CAPS_TOKEN_RE =
    /^(?:PQ|M|OK|ID|PR|CI|OS|RTL|LTR|LOC|NORMAL|INSERT|VISUAL|REPLACE|COMMAND|LINE|BLOCK|BG|KEY|FUNC|TYPE|TEXT|TODO|FIXME|NOTE|HACK|BUG|XXX)$/;

const SHORTCUT_RE =
    /^(?:(?:Ctrl|Alt|Shift|Meta|Cmd|Win|Fn)\+)+(?:[A-Za-z0-9]|F\d{1,2}|Space|Enter|Tab|Esc|Escape|Backspace|Delete|Insert|Home|End|PageUp|PageDown|Up|Down|Left|Right|Click|Drag|[[\]\\;',./`-])(?:\s*\/\s*(?:(?:Ctrl|Alt|Shift|Meta|Cmd|Win|Fn)\+)+[A-Za-z0-9]+)*$/i;

interface HardcodedHit {
    file: string;
    line: number;
    sink: string;
    text: string;
}

interface BaselinePayload {
    $comment: string;
    total: number;
    entries: string[];
}

function compareCanonicalKeys(a: string, b: string): number {
    return a.localeCompare(b, 'en') || (a < b ? -1 : a > b ? 1 : 0);
}

function isExcludedSrcFile(relFromSrc: string): boolean {
    if (SRC_EXCLUDED_DIR_PREFIXES.some((prefix) => relFromSrc.startsWith(prefix))) {
        return true;
    }
    if (/^uiI18n[^/]*\.ts$/.test(relFromSrc)) {
        return true;
    }
    if (relFromSrc === 'agentInstructions.ts') {
        return true;
    }
    if (/^powerQuery\/mCatalog[^/]*\.ts$/.test(relFromSrc)) {
        return true;
    }
    return false;
}

function isUserFacingEnglish(raw: string): boolean {
    const text = raw.replace(/\s+/g, ' ').trim();
    if (text.length < 2) {
        return false;
    }
    if (/^https?:\/\//i.test(text) || /^mailto:/i.test(text)) {
        return false;
    }
    if (/^(?:codicon-|xl-|ui\.[a-z0-9_.]+$)/i.test(text)) {
        return false;
    }
    if (/^'?@[A-Za-z][A-Za-z0-9_-]*(?:\(|\s|$)/.test(text)) {
        return false;
    }
    if (/^\.[a-z0-9]{1,6}$/i.test(text)) {
        return false;
    }
    if (SHORTCUT_RE.test(text) || PRESERVED_TOKEN_RE.test(text) || PRESERVED_CAPS_TOKEN_RE.test(text)) {
        return false;
    }

    // Strip placeholders, format specifiers, digits, and punctuation/arrows/symbols.
    const stripped = text
        .replace(/\{[A-Za-z0-9_]+\}/g, ' ')
        .replace(/%[sdif]/g, ' ')
        .replace(
            /[\d.,:;_+\-*/=<>!?()[\]{}'"`~@#$%^&|\\\u00b7\u2022\u2026\u00d7\u2014\u2013\u2192\u2190\u2191\u2193]/g,
            ' ',
        )
        .trim();
    if (!stripped) {
        return false;
    }

    const words = stripped.split(/\s+/).filter(Boolean);
    const meaningful = words.filter(
        (word) =>
            /[A-Za-z]{2,}/.test(word) &&
            !PRESERVED_TOKEN_RE.test(word) &&
            !PRESERVED_CAPS_TOKEN_RE.test(word) &&
            !SHORTCUT_RE.test(word),
    );
    return meaningful.length > 0;
}

function isLocalizedCall(node: ts.Expression): boolean {
    if (!ts.isCallExpression(node)) {
        return false;
    }
    const expr = node.expression;
    if (
        ts.isIdentifier(expr) &&
        (expr.text === 'uiT' ||
            expr.text === 'uiTPlural' ||
            expr.text === 't' ||
            expr.text === 'i18n' ||
            expr.text === 'ui')
    ) {
        return true;
    }
    if (
        ts.isPropertyAccessExpression(expr) &&
        (expr.name.text === 'uiT' ||
            expr.name.text === 'uiTPlural' ||
            expr.name.text === 'localize' ||
            expr.name.text === 't' ||
            expr.name.text === 'i18n')
    ) {
        return true;
    }
    return false;
}

function isErrorMessageCall(node: ts.Expression): boolean {
    if (!ts.isCallExpression(node)) {
        return false;
    }
    return ts.isIdentifier(node.expression) && node.expression.text === 'errorMessage';
}

function unwrapTsExpression(expr: ts.Expression): ts.Expression {
    let cur = expr;
    while (
        ts.isParenthesizedExpression(cur) ||
        ts.isAsExpression(cur) ||
        ts.isNonNullExpression(cur) ||
        ts.isSatisfiesExpression(cur)
    ) {
        cur = cur.expression;
    }
    return cur;
}

function isEnglishPluralSuffixTernary(expr: ts.Expression): boolean {
    const unwrapped = unwrapTsExpression(expr);
    if (!ts.isConditionalExpression(unwrapped)) {
        return false;
    }
    const left = unwrapTsExpression(unwrapped.whenTrue);
    const right = unwrapTsExpression(unwrapped.whenFalse);
    if (
        !(ts.isStringLiteral(left) || ts.isNoSubstitutionTemplateLiteral(left)) ||
        !(ts.isStringLiteral(right) || ts.isNoSubstitutionTemplateLiteral(right))
    ) {
        return false;
    }
    const pair = [left.text, right.text].sort();
    return pair[0] === '' && (pair[1] === 's' || pair[1] === 'es');
}

function collectHardcodedStrings(expr: ts.Expression | undefined, out: string[]): void {
    if (!expr) {
        return;
    }
    if (isErrorMessageCall(expr)) {
        return;
    }
    if (isEnglishPluralSuffixTernary(expr)) {
        out.push('plural suffix (? "" : "s")');
        return;
    }
    if (isLocalizedCall(expr) && ts.isCallExpression(expr)) {
        // Still inspect object-literal placeholder params passed into uiT/t(key, { ... })
        // so hardcoded English phrases or English plural suffixes interpolated into
        // localized templates are caught (#1908).
        for (let i = 1; i < expr.arguments.length; i++) {
            const arg = expr.arguments[i];
            if (ts.isObjectLiteralExpression(arg)) {
                for (const prop of arg.properties) {
                    if (ts.isPropertyAssignment(prop)) {
                        collectHardcodedStrings(prop.initializer, out);
                    }
                }
            }
        }
        return;
    }

    if (ts.isStringLiteral(expr) || ts.isNoSubstitutionTemplateLiteral(expr)) {
        if (isUserFacingEnglish(expr.text)) {
            out.push(expr.text.replace(/\s+/g, ' ').trim());
        }
        return;
    }

    if (ts.isTemplateExpression(expr)) {
        const parts = [expr.head.text];
        for (const span of expr.templateSpans) {
            parts.push('{...}');
            parts.push(span.literal.text);
            collectHardcodedStrings(span.expression, out);
        }
        const staticOnly = [expr.head.text, ...expr.templateSpans.map((span) => span.literal.text)].join(' ');
        if (isUserFacingEnglish(staticOnly)) {
            out.push(parts.join('').replace(/\s+/g, ' ').trim());
        }
        return;
    }

    if (
        ts.isParenthesizedExpression(expr) ||
        ts.isAsExpression(expr) ||
        ts.isNonNullExpression(expr) ||
        ts.isSatisfiesExpression(expr)
    ) {
        collectHardcodedStrings(expr.expression, out);
        return;
    }

    if (ts.isConditionalExpression(expr)) {
        collectHardcodedStrings(expr.whenTrue, out);
        collectHardcodedStrings(expr.whenFalse, out);
        return;
    }

    if (ts.isBinaryExpression(expr)) {
        const op = expr.operatorToken.kind;
        if (
            op === ts.SyntaxKind.PlusToken ||
            op === ts.SyntaxKind.BarBarToken ||
            op === ts.SyntaxKind.QuestionQuestionToken ||
            op === ts.SyntaxKind.AmpersandAmpersandToken
        ) {
            collectHardcodedStrings(expr.left, out);
            collectHardcodedStrings(expr.right, out);
        }
    }
}

function scanWebviewJsSource(fileName: string, relPath: string, sourceText: string): HardcodedHit[] {
    const sf = ts.createSourceFile(fileName, sourceText, ts.ScriptTarget.Latest, true, ts.ScriptKind.JS);
    const hits: HardcodedHit[] = [];

    const record = (node: ts.Node, sink: string, valueNode: ts.Expression): void => {
        const found: string[] = [];
        collectHardcodedStrings(valueNode, found);
        if (found.length === 0) {
            return;
        }
        const { line } = sf.getLineAndCharacterOfPosition(node.getStart(sf));
        for (const text of found) {
            hits.push({ file: relPath, line: line + 1, sink, text });
        }
    };

    const visit = (node: ts.Node): void => {
        // 1. el.textContent = ..., el.innerText = ..., el.title = ..., el.placeholder = ..., el.ariaLabel = ...
        if (
            ts.isBinaryExpression(node) &&
            node.operatorToken.kind === ts.SyntaxKind.EqualsToken &&
            ts.isPropertyAccessExpression(node.left) &&
            DOM_PROP_SINKS.has(node.left.name.text)
        ) {
            record(node, `.${node.left.name.text}`, node.right);
        }

        // 2. el.setAttribute('aria-label' | 'title' | 'placeholder', ...)
        if (
            ts.isCallExpression(node) &&
            ts.isPropertyAccessExpression(node.expression) &&
            node.expression.name.text === 'setAttribute' &&
            node.arguments.length >= 2 &&
            ts.isStringLiteral(node.arguments[0]) &&
            DOM_ATTR_SINKS.has(node.arguments[0].text)
        ) {
            record(node, `setAttribute(${node.arguments[0].text})`, node.arguments[1]);
        }

        // 3. document.createTextNode(...)
        if (
            ts.isCallExpression(node) &&
            ts.isPropertyAccessExpression(node.expression) &&
            node.expression.name.text === 'createTextNode' &&
            node.arguments.length >= 1
        ) {
            record(node, 'createTextNode', node.arguments[0]);
        }

        // 4. showToast(...) / window.showToast(...) & ctx.fillText(...)
        if (ts.isCallExpression(node) && node.arguments.length >= 1) {
            const callee = ts.isIdentifier(node.expression)
                ? node.expression.text
                : ts.isPropertyAccessExpression(node.expression)
                  ? node.expression.name.text
                  : '';
            if (callee === 'showToast') {
                record(node, 'showToast()', node.arguments[0]);
            } else if (callee === 'fillText') {
                record(node, 'fillText()', node.arguments[0]);
            }
        }

        // 5. el.innerHTML = ... / el.outerHTML = ... containing raw visible English text between HTML tags
        if (
            ts.isBinaryExpression(node) &&
            node.operatorToken.kind === ts.SyntaxKind.EqualsToken &&
            ts.isPropertyAccessExpression(node.left) &&
            (node.left.name.text === 'innerHTML' || node.left.name.text === 'outerHTML')
        ) {
            const found: string[] = [];
            collectHardcodedStrings(node.right, found);
            for (const text of found) {
                if (/>[^<]*[A-Za-z]{2,}[^<]*</.test(text)) {
                    const { line } = sf.getLineAndCharacterOfPosition(node.getStart(sf));
                    hits.push({ file: relPath, line: line + 1, sink: `.${node.left.name.text}`, text });
                }
            }
        }

        ts.forEachChild(node, visit);
    };

    visit(sf);
    return hits;
}

function scanSrcTsSource(fileName: string, relPath: string, sourceText: string): HardcodedHit[] {
    const sf = ts.createSourceFile(fileName, sourceText, ts.ScriptTarget.Latest, true, ts.ScriptKind.TS);
    const hits: HardcodedHit[] = [];

    const record = (node: ts.Node, sink: string, valueNode: ts.Expression): void => {
        const found: string[] = [];
        collectHardcodedStrings(valueNode, found);
        if (found.length === 0) {
            return;
        }
        const { line } = sf.getLineAndCharacterOfPosition(node.getStart(sf));
        for (const text of found) {
            hits.push({ file: relPath, line: line + 1, sink, text });
        }
    };

    const visit = (node: ts.Node): void => {
        // 1. vscode.window.showInformationMessage / showWarningMessage / showErrorMessage (message, modal detail/title, and action buttons)
        if (ts.isCallExpression(node) && node.arguments.length >= 1) {
            const sinkName = ts.isPropertyAccessExpression(node.expression)
                ? node.expression.name.text
                : ts.isIdentifier(node.expression)
                  ? node.expression.text
                  : '';
            if (VSCODE_MESSAGE_SINKS.has(sinkName)) {
                record(node, `${sinkName}()`, node.arguments[0]);
                for (let i = 1; i < node.arguments.length; i++) {
                    const arg = node.arguments[i];
                    if (ts.isObjectLiteralExpression(arg)) {
                        for (const prop of arg.properties) {
                            if (
                                ts.isPropertyAssignment(prop) &&
                                ts.isIdentifier(prop.name) &&
                                (prop.name.text === 'detail' || prop.name.text === 'title')
                            ) {
                                record(prop, `${sinkName}(${prop.name.text})`, prop.initializer);
                            }
                        }
                    } else {
                        record(arg, `${sinkName}(button)`, arg);
                    }
                }
            }

            // 1b. vscode.window.setStatusBarMessage(...)
            if (sinkName === 'setStatusBarMessage') {
                record(node, 'setStatusBarMessage()', node.arguments[0]);
            }

            // 1c. progress.report(...) notification text
            if (
                sinkName === 'report' &&
                ts.isPropertyAccessExpression(node.expression) &&
                /progress/i.test(node.expression.expression.getText(sf))
            ) {
                const firstArg = node.arguments[0];
                if (ts.isObjectLiteralExpression(firstArg)) {
                    for (const prop of firstArg.properties) {
                        if (
                            ts.isPropertyAssignment(prop) &&
                            ts.isIdentifier(prop.name) &&
                            prop.name.text === 'message'
                        ) {
                            record(prop, 'progress.report(message)', prop.initializer);
                        }
                    }
                } else {
                    record(node, 'progress.report()', firstArg);
                }
            }

            // 2. vscode.window.createWebviewPanel(viewType, title, ...)
            if (sinkName === 'createWebviewPanel' && node.arguments.length >= 2) {
                record(node, 'createWebviewPanel(title)', node.arguments[1]);
            }

            // 3. vscode.window.showInputBox / showQuickPick / withProgress option objects
            if (VSCODE_OPTION_SINKS.has(sinkName)) {
                for (const arg of node.arguments) {
                    if (ts.isObjectLiteralExpression(arg)) {
                        for (const prop of arg.properties) {
                            if (
                                ts.isPropertyAssignment(prop) &&
                                ts.isIdentifier(prop.name) &&
                                VSCODE_OPTION_PROPS.has(prop.name.text)
                            ) {
                                record(prop, `${sinkName}(${prop.name.text})`, prop.initializer);
                            }
                        }
                    }
                }
            }

            // 4. vscode.window.showOpenDialog / showSaveDialog option objects (title, openLabel, saveLabel, filters)
            if (VSCODE_DIALOG_SINKS.has(sinkName) && ts.isObjectLiteralExpression(node.arguments[0])) {
                for (const prop of node.arguments[0].properties) {
                    if (!ts.isPropertyAssignment(prop) || !ts.isIdentifier(prop.name)) {
                        continue;
                    }
                    if (VSCODE_DIALOG_PROPS.has(prop.name.text)) {
                        record(prop, `${sinkName}(${prop.name.text})`, prop.initializer);
                    } else if (prop.name.text === 'filters' && ts.isObjectLiteralExpression(prop.initializer)) {
                        for (const filterProp of prop.initializer.properties) {
                            if (ts.isPropertyAssignment(filterProp) && ts.isStringLiteral(filterProp.name)) {
                                record(filterProp, `${sinkName}(filters)`, filterProp.name);
                            }
                        }
                    }
                }
            }
        }

        // 5. StatusBarItem / TreeItem .tooltip = ... and StatusBarItem .text = ...
        if (
            ts.isBinaryExpression(node) &&
            node.operatorToken.kind === ts.SyntaxKind.EqualsToken &&
            ts.isPropertyAccessExpression(node.left)
        ) {
            if (node.left.name.text === 'tooltip') {
                record(node, '.tooltip', node.right);
            } else if (node.left.name.text === 'text' && /status/i.test(node.left.expression.getText(sf))) {
                record(node, 'statusBar.text', node.right);
            }
        }

        // 6. new vscode.CodeAction(title, ...) and new vscode.TreeItem(label, ...)
        if (ts.isNewExpression(node) && node.arguments && node.arguments.length >= 1) {
            const ctorName = ts.isPropertyAccessExpression(node.expression)
                ? node.expression.name.text
                : ts.isIdentifier(node.expression)
                  ? node.expression.text
                  : '';
            if (ctorName === 'CodeAction' || ctorName === 'TreeItem') {
                record(node, `new ${ctorName}()`, node.arguments[0]);
            }
        }

        // 7. Object Browser static library/type descriptions must go through uiT(...)
        if (
            relPath === 'src/vbaObjectBrowserCore.ts' &&
            ts.isPropertyAssignment(node) &&
            ts.isIdentifier(node.name) &&
            node.name.text === 'description'
        ) {
            record(node, 'objectBrowser.description', node.initializer);
        }

        ts.forEachChild(node, visit);
    };

    visit(sf);
    return hits;
}

function walkFiles(dir: string, ext: string, out: string[] = []): string[] {
    for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
        const full = path.join(dir, entry.name);
        if (entry.isDirectory()) {
            walkFiles(full, ext, out);
        } else if (entry.isFile() && entry.name.endsWith(ext) && !entry.name.endsWith('.d.ts')) {
            out.push(full);
        }
    }
    return out;
}

function scanRepository(): {
    webviewFileCount: number;
    srcFileCount: number;
    hits: HardcodedHit[];
} {
    const webviewFiles = walkFiles(WEBVIEW_DIR, '.js')
        .map((full) => ({ full, rel: path.relative(REPO_ROOT, full).replace(/\\/g, '/') }))
        .sort((a, b) => compareCanonicalKeys(a.rel, b.rel));

    const srcFiles = walkFiles(SRC_DIR, '.ts')
        .filter((full) => !isExcludedSrcFile(path.relative(SRC_DIR, full).replace(/\\/g, '/')))
        .map((full) => ({ full, rel: path.relative(REPO_ROOT, full).replace(/\\/g, '/') }))
        .sort((a, b) => compareCanonicalKeys(a.rel, b.rel));

    const hits: HardcodedHit[] = [];
    for (const file of webviewFiles) {
        hits.push(...scanWebviewJsSource(file.full, file.rel, fs.readFileSync(file.full, 'utf8')));
    }
    for (const file of srcFiles) {
        hits.push(...scanSrcTsSource(file.full, file.rel, fs.readFileSync(file.full, 'utf8')));
    }

    return {
        webviewFileCount: webviewFiles.length,
        srcFileCount: srcFiles.length,
        hits,
    };
}

function canonicalizeHits(hits: readonly HardcodedHit[]): {
    counts: Map<string, number>;
    sampleByKey: Map<string, HardcodedHit>;
    sortedEntries: string[];
} {
    const counts = new Map<string, number>();
    const sampleByKey = new Map<string, HardcodedHit>();
    for (const hit of hits) {
        const key = `${hit.file}|${hit.sink}|${hit.text}`;
        counts.set(key, (counts.get(key) ?? 0) + 1);
        if (!sampleByKey.has(key)) {
            sampleByKey.set(key, hit);
        }
    }
    const sortedEntries = [...counts.entries()]
        .sort((a, b) => compareCanonicalKeys(a[0], b[0]))
        .map(([key, count]) => (count === 1 ? key : `${key} (x${count})`));
    return { counts, sampleByKey, sortedEntries };
}

function parseBaselineEntries(entries: readonly string[]): Map<string, number> {
    const counts = new Map<string, number>();
    for (const entry of entries) {
        const match = /^(.*) \(x(\d+)\)$/.exec(entry);
        if (match) {
            counts.set(match[1], Number(match[2]));
        } else {
            counts.set(entry, 1);
        }
    }
    return counts;
}

describe('i18n hardcoded-string AST ratchet (#523)', () => {
    it('matches tests/editor/i18n-hardcoded-baseline.json with zero new unlocalized strings and no stale entries', () => {
        const { webviewFileCount, srcFileCount, hits } = scanRepository();
        expect(webviewFileCount, 'expected webview scripts in assets/webview/*.js').toBeGreaterThan(0);
        expect(srcFileCount, 'expected extension UI files in src/**/*.ts').toBeGreaterThan(0);

        const { counts: currentCounts, sampleByKey, sortedEntries } = canonicalizeHits(hits);

        if (process.env.UPDATE_I18N_BASELINE === '1') {
            const payload: BaselinePayload = {
                $comment:
                    'Ratchet baseline for uncataloged English UI strings in assets/webview/*.js and src/**/*.ts (#523). Do not add new entries; localize new UI strings via uiT(...) or t(...). Run `UPDATE_I18N_BASELINE=1 npx vitest run tests/editor/i18nHardcodedAudit.test.ts` after localizing existing strings to tighten the ratchet.',
                total: hits.length,
                entries: sortedEntries,
            };
            fs.writeFileSync(BASELINE_PATH, JSON.stringify(payload, null, 2) + '\n', 'utf8');
        }

        expect(
            fs.existsSync(BASELINE_PATH),
            'Missing tests/editor/i18n-hardcoded-baseline.json. Generate it with UPDATE_I18N_BASELINE=1 npx vitest run tests/editor/i18nHardcodedAudit.test.ts',
        ).toBe(true);

        const baseline = JSON.parse(fs.readFileSync(BASELINE_PATH, 'utf8')) as BaselinePayload;
        const baselineCounts = parseBaselineEntries(baseline.entries ?? []);

        const baselineSum = [...baselineCounts.values()].reduce((acc, n) => acc + n, 0);
        expect(baseline.total, 'baseline total must equal sum of multiset entry counts').toBe(baselineSum);

        const regressions: string[] = [];
        for (const [key, count] of currentCounts.entries()) {
            const allowed = baselineCounts.get(key) ?? 0;
            if (count > allowed) {
                const sample = sampleByKey.get(key)!;
                const [file, sink, text] = key.split('|');
                regressions.push(`  ${file}:${sample.line} [${sink}] "${text}" (found ${count}, baseline ${allowed})`);
            }
        }

        const stale: string[] = [];
        for (const [key, allowed] of baselineCounts.entries()) {
            const count = currentCounts.get(key) ?? 0;
            if (count < allowed) {
                stale.push(`  - ${key} (now ${count}, baseline ${allowed})`);
            }
        }

        expect(
            regressions,
            `New uncataloged English UI string(s) detected (localize via uiT(...) or t(...)):\n${regressions.join('\n')}`,
        ).toEqual([]);

        expect(
            stale,
            `Baseline entry/entries were localized or removed; tighten tests/editor/i18n-hardcoded-baseline.json via UPDATE_I18N_BASELINE=1 npx vitest run tests/editor/i18nHardcodedAudit.test.ts:\n${stale.join('\n')}`,
        ).toEqual([]);
    });

    it('has zero hardcoded UI strings in all newly ported webviews, commands, and providers', () => {
        const { hits } = scanRepository();
        const baseline = JSON.parse(fs.readFileSync(BASELINE_PATH, 'utf8')) as BaselinePayload;

        for (const relPath of ZERO_HARDCODED_REQUIRED_FILES) {
            const absPath = path.join(REPO_ROOT, relPath);
            expect(fs.existsSync(absPath), `expected newly ported file ${relPath} to exist`).toBe(true);

            const fileHits = hits.filter((h) => h.file === relPath);
            expect(
                fileHits,
                `expected zero hardcoded UI strings in ${relPath}, found:\n${fileHits
                    .map((h) => `  ${h.file}:${h.line} [${h.sink}] "${h.text}"`)
                    .join('\n')}`,
            ).toEqual([]);

            const baselined = (baseline.entries ?? []).filter((entry) => entry.startsWith(`${relPath}|`));
            expect(
                baselined,
                `expected zero baselined entries for ${relPath}, found:\n${baselined.join('\n')}`,
            ).toEqual([]);
        }
    });

    it('flags raw English UI sinks and allows localized calls and preserved technical tokens', () => {
        const webviewSample = [
            'el.textContent = "Save changes";',
            'el.innerText = "Hello world";',
            'el.title = "Hover details";',
            'el.placeholder = "Filter items...";',
            'el.ariaLabel = "Close panel";',
            'el.setAttribute("aria-label", "Filter results");',
            'el.setAttribute("title", "Sort descending");',
            'el.setAttribute("placeholder", "Search modules");',
            'document.createTextNode("Unlocalized node");',
            'showToast("Saved successfully");',
            'window.showToast("Action failed");',
            'ctx.fillText("Chart heading", 10, 20);',
            'el.innerHTML = "<span>Loading items</span>";',
            'el.textContent = t("okKey");',
            'el.textContent = t("fallbackKey", "English fallback ignored");',
            'el.textContent = i18n("pqKey", "English fallback ignored");',
            'el.textContent = ui("designerKey", "English fallback ignored");',
            'el.textContent = "XLIDE";',
            'el.textContent = "CSV";',
            'el.textContent = "Mermaid";',
            'el.textContent = "LOC";',
            'el.textContent = "OK";',
            'el.textContent = "LINE";',
            'el.textContent = "line 5";',
            'el.textContent = "->";',
            'el.setAttribute("aria-label", "Ctrl+Shift+P");',
        ].join('\n');

        const webviewHits = scanWebviewJsSource('sample.js', 'assets/webview/sample.js', webviewSample);
        expect(webviewHits.map((h) => `${h.sink}|${h.text}`)).toEqual([
            '.textContent|Save changes',
            '.innerText|Hello world',
            '.title|Hover details',
            '.placeholder|Filter items...',
            '.ariaLabel|Close panel',
            'setAttribute(aria-label)|Filter results',
            'setAttribute(title)|Sort descending',
            'setAttribute(placeholder)|Search modules',
            'createTextNode|Unlocalized node',
            'showToast()|Saved successfully',
            'showToast()|Action failed',
            'fillText()|Chart heading',
            '.innerHTML|<span>Loading items</span>',
            '.textContent|line 5',
        ]);

        const srcSample = [
            'vscode.window.showInformationMessage("Saved workbook");',
            'vscode.window.showWarningMessage("Unsaved changes remain");',
            'vscode.window.showErrorMessage(`Could not open ${name}`);',
            'vscode.window.showInformationMessage(uiT("ui.commands.saved"));',
            'vscode.window.showWarningMessage(uiT("ui.commands.warn", { detail: "missing file" }));',
            'vscode.window.showWarningMessage(t("ui.commands.warn"));',
            'vscode.window.showInputBox({ prompt: "Enter table name", placeHolder: "e.g. Orders" });',
            'vscode.window.showQuickPick(items, { placeHolder: "Choose a module" });',
            'vscode.window.withProgress({ title: "Loading workbook" }, work);',
            'vscode.window.createWebviewPanel("id", "Workbook Preview", 1);',
            'vscode.window.showOpenDialog({ title: "Pick file", filters: { "All Files": ["*"] } });',
            'vscode.window.showWarningMessage(uiT("ui.commands.warn"), { modal: true, detail: "Unsaved work" }, "Continue");',
            'vscode.window.setStatusBarMessage("XLIDE: opening workbook...");',
            'new vscode.CodeAction("Rename symbol");',
            'new vscode.TreeItem("No modules found");',
            'statusBarItem.text = "Ready to analyze";',
            'item.tooltip = "Open settings panel";',
            'progress.report("Analyzing workbook...");',
            'progress.report({ message: "Reading modules..." });',
            'vscode.window.showInformationMessage(uiT("ui.commands.saved", { suffix: count === 1 ? "" : "s" }));',
            'vscode.window.showErrorMessage(`XLIDE: ${errorMessage(err)}`);',
        ].join('\n');

        const srcHits = scanSrcTsSource('sample.ts', 'src/sample.ts', srcSample);
        expect(srcHits.map((h) => `${h.sink}|${h.text}`)).toEqual([
            'showInformationMessage()|Saved workbook',
            'showWarningMessage()|Unsaved changes remain',
            'showErrorMessage()|Could not open {...}',
            'showWarningMessage()|missing file',
            'showInputBox(prompt)|Enter table name',
            'showInputBox(placeHolder)|e.g. Orders',
            'showQuickPick(placeHolder)|Choose a module',
            'withProgress(title)|Loading workbook',
            'createWebviewPanel(title)|Workbook Preview',
            'showOpenDialog(title)|Pick file',
            'showOpenDialog(filters)|All Files',
            'showWarningMessage(detail)|Unsaved work',
            'showWarningMessage(button)|Continue',
            'setStatusBarMessage()|XLIDE: opening workbook...',
            'new CodeAction()|Rename symbol',
            'new TreeItem()|No modules found',
            'statusBar.text|Ready to analyze',
            '.tooltip|Open settings panel',
            'progress.report()|Analyzing workbook...',
            'progress.report(message)|Reading modules...',
            'showInformationMessage()|plural suffix (? "" : "s")',
        ]);
    });
});
