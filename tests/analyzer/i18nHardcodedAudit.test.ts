// Static AST and runtime pseudolocale audit for hardcoded English strings in
// `src/analyzer/` and `src/powerQuery/mLanguage.ts` (#1908).
//
// Enforces zero-baseline localization hygiene across the pure analyzer:
// 1. Static AST audit:
//    - Flags unlocalized English prose passed into `t(key, { ... })` params
//      (direct literals, template literals, and local variable/helper flows).
//    - Flags direct diagnostic, hover, completion, and annotation sinks not
//      routed through `t(...)`.
//    - Flags hardcoded English list conjunctions (`.join(' and ')` / `.join(' or ')`)
//      in favor of `joinLocalizedAnd(...)` / `joinLocalizedOr(...)`.
//    - Flags module top-level eager `t(...)` calls that would freeze English text
//      before `setAnalyzerMessages(locale)` runs at runtime.
// 2. Runtime pseudolocale audit:
//    - Replaces every canonical analyzer template with `⟪key⟫` markers while
//      preserving `{placeholders}`, executes a broad corpus of VBA diagnostics,
//      annotations, hover, completions, signature help, quick fixes, refactors,
//      derived host docs, and Power Query diagnostics, and asserts that zero
//      unlocalized English prose leaks outside `⟪...⟫` markers.

import * as fs from 'node:fs';
import * as path from 'node:path';
import * as ts from 'typescript';
import { afterEach, describe, expect, it } from 'vitest';
import {
	analyzeModule,
	encapsulateField,
	getCanonicalAnalyzerMessages,
	resetAnalyzerMessages,
	resolveDiagnosticCodeActions,
	resolveHover,
	resolveIdentifierCompletions,
	resolveKeywordCompletions,
	resolveSignatureHelp,
	resolveTypeCompletions,
	setAnalyzerMessages,
} from '../../src/analyzer';
import { readAttributeAnnotations } from '../../src/analyzer/annotations/attributeAnnotations';
import {
	resolveCommentAnnotationCompletions,
	resolveCommentAnnotationHover,
} from '../../src/analyzer/annotations/commentAnnotations';
import { resolveEventHandlerCompletions } from '../../src/analyzer/completion/eventHandlers';
import { derivedConstantDoc, derivedMemberDoc } from '../../src/analyzer/host/hostMemberDocs';
import { analyzeMFormula } from '../../src/powerQuery/mLanguage';
import { M_STDLIB_ENTRIES } from '../../src/powerQuery/mStdLib';

const REPO_ROOT = path.resolve(__dirname, '../..');
const ANALYZER_DIR = path.join(REPO_ROOT, 'src', 'analyzer');
const PQ_MLANGUAGE_FILE = path.join(REPO_ROOT, 'src', 'powerQuery', 'mLanguage.ts');

// Pure analyzer directories/files covered by the zero-baseline hardcoded-English audit.
// Excludes canonical English catalogs (`i18n*.ts`, `ruleMetadata*.ts`), generated
// COM/runtime reference tables (`host/*`, `runtime/*` except hand-written `hostMemberDocs.ts`),
// internal parser/formatter/symbol-index invariants, and generated VBA code builders
// (`refactor/*`, `codeActions/*`).
const AUDITED_ANALYZER_DIRS = [
	'annotations',
	'completion',
	'diagnostics',
	'docs',
	'flow',
	'hover',
	'signature',
];

const AUDITED_EXTRA_FILES = [
	'src/analyzer/host/hostMemberDocs.ts',
	'src/powerQuery/mLanguage.ts',
];

const EXCLUDED_REL_FILES = new Set([
	'src/analyzer/diagnostics/analyzeModule.ts',
	'src/analyzer/diagnostics/analysisCancellation.ts',
	'src/analyzer/diagnostics/ruleMetadata.ts',
	'src/analyzer/diagnostics/ruleMetadataCore.ts',
	'src/analyzer/diagnostics/ruleMetadataLanguage.ts',
	'src/analyzer/diagnostics/ruleMetadataRuntime.ts',
	'src/analyzer/diagnostics/heldObjects.ts',
	'src/analyzer/diagnostics/straightLineValuesEffects.ts',
	'src/analyzer/diagnostics/straightLineValuesState.ts',
]);

// VBA syntax phrases, keywords, event signatures, and technical tokens that remain
// untranslated across locales (case-sensitive for short/mixed words so lowercase prose
// words like "line", "type", "text", or "command" are never silently ignored).
const PRESERVED_EXACT_SNIPPET_RE =
	/^(?:Option\s+(?:Explicit|Base\s+[01]|Compare\s+(?:Binary|Text)|Private\s+Module)|Compare\s+(?:Binary|Text)|On\s+Error\s+(?:Resume\s+Next|GoTo\s+(?:0|-1))|End\s+(?:Sub|Function|Property|If|Select|With|Type|Enum)|Exit\s+(?:Sub|Function|Property|For|Do)|Property\s+(?:Get|Let|Set)|For\s+Each|Select\s+Case|Case\s+(?:Is|Else)|Do\s+(?:While|Until)|Loop\s+(?:While|Until)|Line\s+Input(?:\s+#)?|GoTo\s+\w+|Resume\s+Next|ReDim\s+Preserve|New\s+(?:Collection|Dictionary)|'New\s+Collection'|Declare\s+(?:PtrSafe\s+)?(?:Sub|Function)|#If\b|#ElseIf\b|#End\s+If|#Const\b|@End\s+Region|@end\s+region|read\s+write|Microsoft\s+Excel|Worksheet\s+or\s+Chart|worksheet\s+or\s+chart|Cancel\s+As\s+(?:Boolean|Integer)|ByVal\s+[\w\s,.:()]+|Index\s+As\s+Integer|not\s+logical|assigning\s+to\s+it|using\s+it)$/i;

const PRESERVED_WORD_RE =
	/^(?:XLIDE|VBA|VBE|VB6|VBA7|VBA6|COM|OLE|DLL|OCX|TLB|GUID|UUID|CLSID|IID|SQL|DAO|ADODB|MSForms|Office|Excel|Word|Access|PowerPoint|Outlook|Visio|Publisher|Windows|Win64|Power|Query|UserForm|StdFont|StdPicture|RegExp|VBScript|Scripting|Rubberduck|Sub|Function|Property|Get|Let|Set|End|Dim|Private|Public|Friend|Static|Const|Type|Enum|Class|Module|Option|Explicit|Base|Compare|Binary|Text|Database|If|Then|Else|ElseIf|Select|Case|For|Each|Next|Do|Loop|While|Wend|Until|With|GoTo|GoSub|Return|Exit|Call|ByVal|ByRef|Optional|ParamArray|As|New|Nothing|Null|Empty|Error|Missing|True|False|Variant|Object|String|Long|Integer|Double|Single|Boolean|Byte|Currency|Date|Decimal|LongPtr|LongLong|Any|Me|Implements|Declare|PtrSafe|Lib|Alias|Event|RaiseEvent|WithEvents|ReDim|Preserve|Erase|On|Resume|Input|Output|Append|Random|Open|Close|Print|Write|Read|Put|Seek|Lock|Unlock|Width|Name|Kill|Reset|ChDir|ChDrive|MkDir|RmDir|FileCopy|SetAttr|Scale|Circle|PSet|Step|To|In|Is|Like|And|Or|Xor|Eqv|Imp|Not|Mod|AddressOf|TypeOf|UBound|LBound|CVErr|Array|Collection|Dictionary|Err|Debug|Range|Worksheet|Workbook|Sheets|Worksheets|Cells|Rows|Columns|Value|Value2|Formula|Count|Item|Add|Remove|Application|ActiveSheet|ActiveWorkbook|ThisWorkbook|ThisDocument|ActiveDocument|ActivePresentation|CurrentDb|DoCmd|Screen|Forms|Reports|Controls|Recordset|Fields|Field|QueryDefs|TableDefs|Attribute|VB_Name|VB_Description|VB_VarDescription|VB_UserMemId|VB_PredeclaredId|VB_Exposed|NaN|Infinity|UTF-8|UTF-16|ASCII|ANSI|BOM|CRLF|LF|CR|JSON|XML|CSV|HTML|CSS|URL|URI|HTTP|HTTPS|API|CLI|IDE|UI|M|PQ|OK|ID|PR|CI|OS|RTL|LTR|TODO|FIXME|NOTE|HACK|BUG|XXX|HEAD)$/;

export interface AnalyzerAuditHit {
	file: string;
	line: number;
	category: 't-param' | 'direct-sink' | 'join-conjunction' | 'top-level-t' | 'plural-suffix';
	sink: string;
	text: string;
}

const UNLOCALIZED_T_PARAM_LITERALS = new Set([
	'method',
	'property',
	'event',
	'function',
	'statement',
	'read-only',
	'read/write',
	'write-only',
]);

function unwrapExpression(expr: ts.Expression): ts.Expression {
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
	const unwrapped = unwrapExpression(expr);
	if (!ts.isConditionalExpression(unwrapped)) {
		return false;
	}
	const left = unwrapExpression(unwrapped.whenTrue);
	const right = unwrapExpression(unwrapped.whenFalse);
	if (
		!(ts.isStringLiteral(left) || ts.isNoSubstitutionTemplateLiteral(left)) ||
		!(ts.isStringLiteral(right) || ts.isNoSubstitutionTemplateLiteral(right))
	) {
		return false;
	}
	const pair = [left.text, right.text].sort();
	return pair[0] === '' && (pair[1] === 's' || pair[1] === 'es');
}

function collectUnlocalizedMetadataLiterals(expr: ts.Expression | undefined, out: string[]): void {
	if (!expr || isLocalizedCall(expr)) {
		return;
	}
	const unwrapped = unwrapExpression(expr);
	if (ts.isStringLiteral(unwrapped) || ts.isNoSubstitutionTemplateLiteral(unwrapped)) {
		if (UNLOCALIZED_T_PARAM_LITERALS.has(unwrapped.text)) {
			out.push(unwrapped.text);
		}
		return;
	}
	if (ts.isConditionalExpression(unwrapped)) {
		collectUnlocalizedMetadataLiterals(unwrapped.whenTrue, out);
		collectUnlocalizedMetadataLiterals(unwrapped.whenFalse, out);
		return;
	}
	if (ts.isBinaryExpression(unwrapped)) {
		const op = unwrapped.operatorToken.kind;
		if (op === ts.SyntaxKind.BarBarToken || op === ts.SyntaxKind.QuestionQuestionToken) {
			collectUnlocalizedMetadataLiterals(unwrapped.left, out);
			collectUnlocalizedMetadataLiterals(unwrapped.right, out);
		}
	}
}

function walkTsFiles(dir: string, out: string[] = []): string[] {
	if (!fs.existsSync(dir)) {
		return out;
	}
	for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
		const full = path.join(dir, entry.name);
		if (entry.isDirectory()) {
			walkTsFiles(full, out);
		} else if (entry.isFile() && entry.name.endsWith('.ts') && !entry.name.endsWith('.d.ts')) {
			out.push(full);
		}
	}
	return out;
}

function looksLikeEnglishProse(raw: string): boolean {
	const s = raw.replace(/\s+/g, ' ').trim();
	if (s.length < 3) {
		return false;
	}
	if (/^[a-z0-9]+(?:-[a-z0-9]+)+$/.test(s)) {
		return false;
	}
	if (/^(?:vba|pq|rule|ui)\.[A-Za-z0-9_.-]+$/.test(s)) {
		return false;
	}
	if (/^'?@[A-Za-z][A-Za-z0-9_-]*(?:\s|$)/.test(s)) {
		return false;
	}
	if (/^https?:\/\//i.test(s)) {
		return false;
	}
	if (/^[A-Za-z_][A-Za-z0-9_.]*\(\)$/.test(s)) {
		return false;
	}
	if (PRESERVED_EXACT_SNIPPET_RE.test(s)) {
		return false;
	}
	// VBA snippet insertText or generated VBA signature strings
	if (/\$\{\d+:/.test(s) || /\$0\b/.test(s)) {
		return false;
	}

	const stripped = s
		.replace(/\{[A-Za-z0-9_.]+\}/g, ' ')
		.replace(/[\d.,:;_+\-*/=<>!?()[\]{}'"`~@#$%^&|\\]/g, ' ')
		.trim();
	if (!stripped) {
		return false;
	}
	const words = stripped.split(/\s+/).filter(Boolean);
	const englishWords = words.filter((word) => {
		if (!/^[A-Za-z]{2,}$/.test(word)) {
			return false;
		}
		if (PRESERVED_WORD_RE.test(word)) {
			return false;
		}
		if (/[a-z][A-Z]/.test(word)) {
			return false;
		}
		return true;
	});
	if (words.length >= 2 && englishWords.length >= 1) {
		return true;
	}
	// Single capitalized/lowercase sentence word with trailing sentence punctuation
	if (englishWords.length === 1 && /[.!?]$/.test(s) && s.includes(' ')) {
		return true;
	}
	return false;
}

function isLocalizedCall(node: ts.Expression): boolean {
	if (!ts.isCallExpression(node)) {
		return false;
	}
	if (ts.isIdentifier(node.expression)) {
		const name = node.expression.text;
		return name === 't' || name === 'uiT' || name === 'joinLocalizedAnd' || name === 'joinLocalizedOr';
	}
	return false;
}

function collectHardcodedProse(expr: ts.Expression | undefined, out: string[]): void {
	if (!expr || isLocalizedCall(expr)) {
		return;
	}
	if (ts.isStringLiteral(expr) || ts.isNoSubstitutionTemplateLiteral(expr)) {
		if (looksLikeEnglishProse(expr.text)) {
			out.push(expr.text.replace(/\s+/g, ' ').trim());
		}
		return;
	}
	if (ts.isTemplateExpression(expr)) {
		const parts = [expr.head.text];
		for (const span of expr.templateSpans) {
			parts.push('{...}');
			parts.push(span.literal.text);
			collectHardcodedProse(span.expression, out);
		}
		const staticOnly = [expr.head.text, ...expr.templateSpans.map((sp) => sp.literal.text)].join(' ');
		if (looksLikeEnglishProse(staticOnly)) {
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
		collectHardcodedProse(expr.expression, out);
		return;
	}
	if (ts.isConditionalExpression(expr)) {
		collectHardcodedProse(expr.whenTrue, out);
		collectHardcodedProse(expr.whenFalse, out);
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
			collectHardcodedProse(expr.left, out);
			collectHardcodedProse(expr.right, out);
		}
	}
}

function isInsideFunctionLike(node: ts.Node): boolean {
	let cur = node.parent;
	while (cur) {
		if (
			ts.isFunctionDeclaration(cur) ||
			ts.isFunctionExpression(cur) ||
			ts.isArrowFunction(cur) ||
			ts.isMethodDeclaration(cur) ||
			ts.isGetAccessorDeclaration(cur) ||
			ts.isSetAccessorDeclaration(cur) ||
			ts.isConstructorDeclaration(cur)
		) {
			return true;
		}
		cur = cur.parent;
	}
	return false;
}

const DIAGNOSTIC_PUSH_CALLEES = new Set([
	'push',
	'pushDiagnostic',
	'pushError',
	'addDiagnostic',
	'report',
	'emit',
]);

const PROSE_PROP_SINKS = new Set([
	'message',
	'reason',
	'description',
	'documentation',
	'detail',
]);

export function scanAnalyzerSource(fileName: string, relPath: string, sourceText: string): AnalyzerAuditHit[] {
	const sf = ts.createSourceFile(fileName, sourceText, ts.ScriptTarget.Latest, true, ts.ScriptKind.TS);
	const hits: AnalyzerAuditHit[] = [];

	// Pre-scan local const/let variables and helper functions initialized with unlocalized English prose
	// so we catch indirections like `const problem = 'has no elements'; t('key', { problem })`.
	const varProse = new Map<string, string[]>();
	const fnProse = new Map<string, string[]>();

	const preScan = (node: ts.Node): void => {
		if (ts.isVariableDeclaration(node) && ts.isIdentifier(node.name) && node.initializer) {
			const found: string[] = [];
			collectHardcodedProse(node.initializer, found);
			if (found.length > 0) {
				varProse.set(node.name.text, [...(varProse.get(node.name.text) ?? []), ...found]);
			}
		}
		if (
			(ts.isFunctionDeclaration(node) || ts.isFunctionExpression(node) || ts.isArrowFunction(node)) &&
			node.body
		) {
			const name =
				ts.isFunctionDeclaration(node) && node.name
					? node.name.text
					: ts.isVariableDeclaration(node.parent) && ts.isIdentifier(node.parent.name)
						? node.parent.name.text
						: undefined;
			if (name) {
				const found: string[] = [];
				const scanReturns = (n: ts.Node): void => {
					if (ts.isReturnStatement(n) && n.expression) {
						collectHardcodedProse(n.expression, found);
					} else if (n === node.body && !ts.isBlock(n)) {
						collectHardcodedProse(n as ts.Expression, found);
					} else if (
						n !== node.body &&
						(ts.isFunctionDeclaration(n) || ts.isFunctionExpression(n) || ts.isArrowFunction(n))
					) {
						return;
					} else {
						ts.forEachChild(n, scanReturns);
					}
				};
				scanReturns(node.body);
				if (found.length > 0) {
					fnProse.set(name, found);
				}
			}
		}
		ts.forEachChild(node, preScan);
	};
	preScan(sf);

	const lineOf = (node: ts.Node): number => sf.getLineAndCharacterOfPosition(node.getStart(sf)).line + 1;

	const visit = (node: ts.Node): void => {
		if (ts.isImportDeclaration(node) || ts.isExportDeclaration(node)) {
			return;
		}

		// 1. Flag top-level eager `t(...)` calls and inspect `t(key, { ... })` placeholder arguments.
		if (ts.isCallExpression(node) && ts.isIdentifier(node.expression) && node.expression.text === 't') {
			if (!isInsideFunctionLike(node)) {
				hits.push({
					file: relPath,
					line: lineOf(node),
					category: 'top-level-t',
					sink: 't()',
					text: node.getText(sf).replace(/\s+/g, ' ').slice(0, 100),
				});
			}
			if (node.arguments.length >= 2 && ts.isObjectLiteralExpression(node.arguments[1])) {
				const keyStr = ts.isStringLiteral(node.arguments[0]) ? node.arguments[0].text : '?';
				for (const prop of node.arguments[1].properties) {
					let propName = '';
					let propVal: ts.Expression | undefined;
					if (ts.isPropertyAssignment(prop)) {
						propName = prop.name.getText(sf);
						propVal = prop.initializer;
					} else if (ts.isShorthandPropertyAssignment(prop)) {
						propName = prop.name.text;
						propVal = prop.name;
					}
					if (!propVal) {
						continue;
					}
					if (isEnglishPluralSuffixTernary(propVal)) {
						hits.push({
							file: relPath,
							line: lineOf(prop),
							category: 'plural-suffix',
							sink: `t(${keyStr}).${propName}`,
							text: propVal.getText(sf).replace(/\s+/g, ' ').trim(),
						});
					}
					const direct: string[] = [];
					collectHardcodedProse(propVal, direct);
					collectUnlocalizedMetadataLiterals(propVal, direct);
					for (const text of direct) {
						hits.push({
							file: relPath,
							line: lineOf(prop),
							category: 't-param',
							sink: `t(${keyStr}).${propName}`,
							text,
						});
					}
					if (ts.isIdentifier(propVal) && varProse.has(propVal.text)) {
						hits.push({
							file: relPath,
							line: lineOf(prop),
							category: 't-param',
							sink: `t(${keyStr}).${propName}<-${propVal.text}`,
							text: varProse.get(propVal.text)![0],
						});
					} else if (
						ts.isCallExpression(propVal) &&
						ts.isIdentifier(propVal.expression) &&
						fnProse.has(propVal.expression.text)
					) {
						hits.push({
							file: relPath,
							line: lineOf(prop),
							category: 't-param',
							sink: `t(${keyStr}).${propName}<-${propVal.expression.text}()`,
							text: fnProse.get(propVal.expression.text)![0],
						});
					}
				}
			}
		}

		// 2. Direct diagnostic / hover / completion / annotation properties without `t(...)`.
		if (ts.isPropertyAssignment(node)) {
			const propName = ts.isIdentifier(node.name)
				? node.name.text
				: ts.isStringLiteral(node.name)
					? node.name.text
					: '';
			if (PROSE_PROP_SINKS.has(propName)) {
				const found: string[] = [];
				collectHardcodedProse(node.initializer, found);
				for (const text of found) {
					hits.push({
						file: relPath,
						line: lineOf(node),
						category: 'direct-sink',
						sink: `.${propName}`,
						text,
					});
				}
				if (ts.isIdentifier(node.initializer) && varProse.has(node.initializer.text)) {
					hits.push({
						file: relPath,
						line: lineOf(node),
						category: 'direct-sink',
						sink: `.${propName}<-${node.initializer.text}`,
						text: varProse.get(node.initializer.text)![0],
					});
				}
			}
		}

		// 3. Direct push/report diagnostic calls & hardcoded English `.join(' and ')` / `.join(' or ')`.
		if (ts.isCallExpression(node)) {
			const callee = ts.isIdentifier(node.expression)
				? node.expression.text
				: ts.isPropertyAccessExpression(node.expression)
					? node.expression.name.text
					: '';
			if (DIAGNOSTIC_PUSH_CALLEES.has(callee)) {
				for (const arg of node.arguments) {
					if (ts.isObjectLiteralExpression(arg)) {
						continue;
					}
					const found: string[] = [];
					collectHardcodedProse(arg, found);
					for (const text of found) {
						hits.push({
							file: relPath,
							line: lineOf(arg),
							category: 'direct-sink',
							sink: `${callee}()`,
							text,
						});
					}
				}
			}
			if (callee === 'join' && node.arguments.length === 1 && ts.isStringLiteral(node.arguments[0])) {
				const sep = node.arguments[0].text;
				if (/\b(?:and|or)\b/i.test(sep)) {
					hits.push({
						file: relPath,
						line: lineOf(node),
						category: 'join-conjunction',
						sink: '.join()',
						text: sep,
					});
				}
			}
		}

		ts.forEachChild(node, visit);
	};

	visit(sf);
	return hits;
}

function collectAuditedAnalyzerFiles(): Array<{ full: string; rel: string }> {
	const files: string[] = [];
	for (const sub of AUDITED_ANALYZER_DIRS) {
		files.push(...walkTsFiles(path.join(ANALYZER_DIR, sub)));
	}
	for (const relExtra of AUDITED_EXTRA_FILES) {
		const full = path.join(REPO_ROOT, relExtra);
		if (fs.existsSync(full)) {
			files.push(full);
		}
	}
	const seen = new Set<string>();
	const out: Array<{ full: string; rel: string }> = [];
	for (const full of files) {
		const rel = path.relative(REPO_ROOT, full).replace(/\\/g, '/');
		if (seen.has(rel) || EXCLUDED_REL_FILES.has(rel)) {
			continue;
		}
		seen.add(rel);
		out.push({ full, rel });
	}
	return out.sort((a, b) => a.rel.localeCompare(b.rel));
}

/**
 * Builds a pseudolocale catalog where every static text segment in every canonical
 * template is replaced by `⟪key⟫` markers while every `{placeholder}` stays OUTSIDE
 * `⟪...⟫`. Stripping all `⟪...⟫` tokens from a rendered message leaves ONLY
 * interpolated runtime values and any unlocalized hardcoded English prose.
 */
function buildPseudolocaleCatalog(): Record<string, string> {
	const canonical = getCanonicalAnalyzerMessages();
	const pseudo: Record<string, string> = {};
	const phRe = /\{[A-Za-z_][A-Za-z0-9_]*\}/g;
	for (const [key, template] of Object.entries(canonical)) {
		const placeholders = template.match(phRe) ?? [];
		pseudo[key] = placeholders.length > 0 ? `⟪${key}⟫${placeholders.join('⟪|⟫')}⟪/${key}⟫` : `⟪${key}⟫`;
	}
	return pseudo;
}

/**
 * Strips all `⟪...⟫` pseudolocale tokens and returns any remaining suspicious
 * English prose words not in the caller-supplied allowlist of test-fixture symbols.
 */
function findPseudolocaleEnglishResidue(rendered: string, fixtureIdentifiers: ReadonlySet<string>): string[] {
	const withoutPseudo = rendered.replace(/⟪[^⟪⟫]*⟫/g, ' ');
	const stripped = withoutPseudo
		.replace(/```[\s\S]*?```/g, ' ')
		.replace(/`[^`]*`/g, ' ')
		.replace(/https?:\/\/\S+/g, ' ')
		.replace(/'@[A-Za-z][A-Za-z0-9_-]*/g, ' ')
		.replace(/\b[a-z][a-z0-9]*(?:-[a-z0-9]+)+\b/g, ' ')
		.replace(/[\d.,:;_+\-*/=<>!?()[\]{}'"`~@#$%^&|\\]/g, ' ');
	const words = stripped.split(/\s+/).filter(Boolean);
	const leaks: string[] = [];
	for (const word of words) {
		if (!/^[A-Za-z]{2,}$/.test(word)) {
			continue;
		}
		if (fixtureIdentifiers.has(word.toLowerCase())) {
			continue;
		}
		if (PRESERVED_WORD_RE.test(word)) {
			continue;
		}
		if (/[a-z][A-Z]/.test(word)) {
			continue;
		}
		leaks.push(word);
	}
	return leaks;
}

afterEach(() => {
	resetAnalyzerMessages();
});

describe('analyzer hardcoded-English AST and pseudolocale audit (#1908)', () => {
	it('has zero hardcoded English prose, unlocalized t() params, English join conjunctions, or top-level eager t() calls across src/analyzer/', () => {
		const files = collectAuditedAnalyzerFiles();
		expect(files.length).toBeGreaterThan(100);
		expect(fs.existsSync(PQ_MLANGUAGE_FILE)).toBe(true);

		const allHits: AnalyzerAuditHit[] = [];
		for (const file of files) {
			allHits.push(...scanAnalyzerSource(file.full, file.rel, fs.readFileSync(file.full, 'utf8')));
		}

		expect(
			allHits.map((h) => `${h.file}:${h.line} [${h.category}:${h.sink}] ${JSON.stringify(h.text)}`),
			'Uncataloged English string(s) or top-level eager t() calls detected in analyzer sources:',
		).toEqual([]);
	}, 30_000);

	it('AST scanner catches all regression shapes and allows localized calls and preserved VBA tokens', () => {
		const sample = [
			'import { t, joinLocalizedAnd } from "../i18n";',
			'const BAD_TOP = t("vba.diag.example");',
			'const badLocal = "has no elements allocated";',
			'function badHelper(): string { return "expects an array argument"; }',
			'function demo(push: any, items: string[], count: number) {',
			'  push("rule-a", t("vba.diag.a", { problem: "takes at most 2 arguments" }));',
			'  push("rule-b", t("vba.diag.b", { problem: badLocal }));',
			'  push("rule-c", t("vba.diag.c", { problem: badHelper() }));',
			'  push("rule-d", "Cannot call this procedure here.");',
			'  push("rule-e", t("vba.diag.e", { count, suffix: count === 1 ? "" : "s" }));',
			'  push("rule-f", t("vba.hover.hostMember", { host: "Excel", kind: "property", access: "read-only" }));',
			'  const obj = { message: "Value is out of range.", detail: "Missing field" };',
			'  const joined = items.join(" and ");',
			'  const okJoined = joinLocalizedAnd(items);',
			'  const okLocalized = t("vba.diag.ok", { detail: t("vba.phrase.ok"), name: "Option Explicit" });',
			'  return { obj, joined, okJoined, okLocalized, BAD_TOP };',
			'}',
		].join('\n');

		const hits = scanAnalyzerSource('sample.ts', 'src/analyzer/diagnostics/rules/sample.ts', sample);
		expect(hits.map((h) => `${h.category}|${h.sink}|${h.text}`)).toEqual([
			'top-level-t|t()|t("vba.diag.example")',
			't-param|t(vba.diag.a).problem|takes at most 2 arguments',
			't-param|t(vba.diag.b).problem<-badLocal|has no elements allocated',
			't-param|t(vba.diag.c).problem<-badHelper()|expects an array argument',
			'direct-sink|push()|Cannot call this procedure here.',
			'plural-suffix|t(vba.diag.e).suffix|count === 1 ? "" : "s"',
			't-param|t(vba.hover.hostMember).kind|property',
			't-param|t(vba.hover.hostMember).access|read-only',
			'direct-sink|.message|Value is out of range.',
			'direct-sink|.detail|Missing field',
			'join-conjunction|.join()| and ',
		]);
	});

	it('emits zero unlocalized English prose under pseudolocale across diagnostics, annotations, hover, completions, quick fixes, refactors, and Power Query', () => {
		setAnalyzerMessages(buildPseudolocaleCatalog());

		const fixtureIds = new Set([
			'demo', 'foo', 'bar', 'baz', 'moda', 'modb', 'class1', 'sheet1', 'module1',
			'mytype', 'myenum', 'mysub', 'myfunc', 'nosuch', 'mymacro', 'items', 'arr',
			'obj', 'col', 'dict', 'rng', 'ws', 'wb', 'rs', 'errval', 'total', 'limit',
			'unusedvar', 'unusedstep', 'source', 'target', 'lbl', 'val', 'cnt', 'idx',
			'fixed', 'kernel', 'rec', 'prop', 'fld', 'tbl', 'qry', 'fnum', 'pathstr',
			'myprop', 'iface', 'impl', 'helper', 'calc', 'row', 'colidx', 'mylabel', 'line1',
			'workbook', 'open', 'beforeclose', 'activate', 'change', 'selectionchange',
			'cancel', 'sh', 'saveasui', 'closemode', 'xlprimary', 'xlaxisgroup', 'widget',
			'length', 'unknown', 'abc', 'extra', 'temp', 'badattr', 'ctrl', 'btn',
		]);

		const leaks: string[] = [];
		const checkText = (surface: string, text: string | undefined): void => {
			if (!text) {
				return;
			}
			const found = findPseudolocaleEnglishResidue(text, fixtureIds);
			if (found.length > 0) {
				leaks.push(`[${surface}] leaked [${found.join(', ')}] in: ${text}`);
			}
		};

		// 1. Broad VBA diagnostic corpus covering all 5 categories from #1908.
		const vbaSamples: Array<{ name: string; source: string; moduleKind?: 'standard' | 'class' | 'document' | 'form' }> = [
			{
				name: 'callByName-and-typeFieldArrays',
				source: [
					'Option Explicit',
					'Type MyType',
					'    Items() As Long',
					'End Type',
					'Sub Demo()',
					'    Dim rec As MyType',
					'    Debug.Print rec.Items(0)',
					'    Dim c As New Collection',
					'    CallByName c, "NoSuch", VbMethod',
					'    CallByName c, "Add", VbGet',
					'End Sub',
				].join('\r\n'),
			},
			{
				name: 'arrays-and-redim-and-subscripts',
				source: [
					'Option Explicit',
					'Sub Demo()',
					'    Dim arr() As Long',
					'    Dim x As Long',
					'    For Each x In arr',
					'    Next x',
					'    Dim fixed(1 To 3) As Long',
					'    Debug.Print fixed(5)',
					'    ReDim fixed(1 To 4)',
					'    ReDim Preserve arr(1 To 2, 1 To 3)',
					'    ReDim Preserve arr(1 To 4, 1 To 3)',
					'End Sub',
				].join('\r\n'),
			},
			{
				name: 'collections-objectState-and-statements',
				source: [
					'Option Explicit',
					'Sub Demo()',
					'    Dim col As New Collection',
					'    col.Add 1, "k"',
					'    col.Add 2, "k"',
					'    col.Remove 5',
					'    Dim obj As Object',
					'    Set obj = Nothing',
					'    Debug.Print obj.Name',
					'    With obj',
					'        Debug.Print .Name',
					'    End With',
					'End Sub',
				].join('\r\n'),
			},
			{
				name: 'malformed-parentheses-addressOf-overflow-file',
				source: [
					'Option Explicit',
					'#BadDirective',
					'Sub Demo()',
					'    Dim n As Integer',
					'    n = 40000',
					'    Dim p As Long',
					'    p = AddressOf Demo',
					'    Open "C:\\missing.txt" For Input Access Write As #1',
					'    Debug.Print (1 + 2',
					'    Dim k As Long',
					'    For k = 1 To 5',
					'        Debug.Print fixed(k)',
					'    Next k',
					'End Sub',
					':',
				].join('\r\n'),
			},
			{
				name: 'declarations-and-errors-and-assignments',
				source: [
					'Option Explicit',
					'Sub Demo()',
					'    Dim x As Long',
					'    x = 1 / 0',
					'    x = CVErr(2042)',
					'    Dim s As String',
					'    s = ""',
					'    Dim unusedVar As Long',
					'End Sub',
				].join('\r\n'),
			},
			{
				name: 'statementTypes-and-undeclared',
				source: [
					'Option Explicit',
					'Sub Demo()',
					'    Dim x As Long',
					'    Set x = Nothing',
					'    Erase x',
					'    Bar = 1',
					'End Sub',
				].join('\r\n'),
			},
		];

		let diagCount = 0;
		for (const sample of vbaSamples) {
			const diags = analyzeModule(sample.source, {
				moduleName: 'Module1',
				moduleKind: sample.moduleKind ?? 'standard',
			});
			diagCount += diags.length;
			for (const d of diags) {
				checkText(`diag:${sample.name}:${d.code}`, d.message);
			}
		}
		expect(diagCount).toBeGreaterThan(15);

		// 2. Ambiguous cross-module duplicates (exercises joinLocalizedAnd).
		const dupDiags = analyzeModule('Option Explicit\r\nSub Demo()\r\n    Helper\r\nEnd Sub\r\n', {
			moduleName: 'Module1',
			projectProcedures: new Map([
				['helper', [
					{ name: 'Helper', kind: 'sub', moduleName: 'ModA', visibility: 'public', parameters: [], returnType: undefined },
					{ name: 'Helper', kind: 'sub', moduleName: 'ModB', visibility: 'public', parameters: [], returnType: undefined },
				]],
			]),
		});
		expect(dupDiags.some((d) => d.code === 'ambiguous-project-procedure')).toBe(true);
		for (const d of dupDiags) {
			checkText(`dup:${d.code}`, d.message);
		}

		// 3. Attribute annotations (direct diagnostics).
		const attrResult = readAttributeAnnotations([
			"'@PredeclaredId",
			"'@PredeclaredId",
			"'@ExcelHotkey(\"AB\")",
			'Sub Demo()',
			"'@Exposed",
			'End Sub',
		].join('\r\n'));
		expect(attrResult.problems.length).toBeGreaterThan(0);
		for (const p of attrResult.problems) {
			checkText('attributeAnnotations', p.message);
		}

		// 4. Comment annotations hover & completions (including @Ignore rule mapping).
		const annotSrc = "'@EntryPoint\r\nPrivate Sub Demo()\r\nEnd Sub\r\n";
		const annotHover = resolveCommentAnnotationHover(annotSrc, 5);
		expect(annotHover).toBeDefined();
		if (annotHover) {
			checkText('annotHover.signature', annotHover.signature);
			for (const detail of annotHover.details) {
				checkText('annotHover.detail', detail);
			}
			checkText('annotHover.doc', annotHover.documentation);
		}
		const ignoreCompletions = resolveCommentAnnotationCompletions("'@Ignore ", 9);
		expect(ignoreCompletions.length).toBeGreaterThan(5);
		for (const item of ignoreCompletions) {
			checkText(`ignoreCompletion:${item.label}.detail`, item.detail);
			checkText(`ignoreCompletion:${item.label}.doc`, item.documentation);
		}
		const annotCompletions = resolveCommentAnnotationCompletions("'@", 2);
		expect(annotCompletions.length).toBeGreaterThan(10);
		for (const item of annotCompletions) {
			checkText(`annotCompletion:${item.label}.detail`, item.detail);
			checkText(`annotCompletion:${item.label}.doc`, item.documentation);
		}

		// 5. Event handler, keyword, identifier, and type completions.
		const eventCompletions = resolveEventHandlerCompletions('Private Sub Workbook_', 21, {
			moduleKind: 'document',
			moduleName: 'ThisWorkbook',
		});
		expect(eventCompletions.length).toBeGreaterThan(0);
		for (const item of eventCompletions) {
			checkText(`eventCompletion:${item.label}.detail`, item.detail);
			checkText(`eventCompletion:${item.label}.doc`, item.documentation);
		}

		const kwResult = resolveKeywordCompletions('Sub Demo()\r\n    Di', 18);
		expect(kwResult.items.length).toBeGreaterThan(0);
		for (const item of kwResult.items) {
			checkText(`kwCompletion:${item.label}.detail`, item.detail);
		}

		const idSrc = 'Sub Demo()\r\n    Dim total As Long\r\n    tot\r\nEnd Sub\r\n';
		const idItems = resolveIdentifierCompletions(idSrc, idSrc.indexOf('tot') + 3);
		for (const item of idItems) {
			checkText(`idCompletion:${item.label}.detail`, item.detail);
		}

		const typeSrc = 'Sub Demo()\r\n    Dim x As Str\r\nEnd Sub\r\n';
		const typeItems = resolveTypeCompletions(typeSrc, typeSrc.indexOf('Str') + 3);
		expect(typeItems.length).toBeGreaterThan(0);
		for (const item of typeItems) {
			checkText(`typeCompletion:${item.label}.detail`, item.detail);
		}

		// 6. Hover (local, runtime, and host member), signature help, derived host docs, quick fixes, and refactors.
		const hoverSrc = [
			'Public Sub Demo()',
			'    Dim total As Long',
			'    total = Len("abc")',
			'    Dim rng As Range',
			'    Debug.Print rng.Value',
			'End Sub',
		].join('\r\n') + '\r\n';
		for (const needle of ['Demo', 'Len', 'Value']) {
			const hoverInfo = resolveHover(hoverSrc, hoverSrc.indexOf(needle) + 1, { moduleName: 'Module1' });
			expect(hoverInfo, `expected hover for ${needle}`).toBeDefined();
			for (const detail of hoverInfo?.details ?? []) {
				checkText(`resolveHover(${needle}).detail`, detail);
			}
		}

		// Generated Power Query stdlib lazy documentation getters.
		const rawPqFn = M_STDLIB_ENTRIES.find(
			(e) => e.kind === 'function' && Boolean(Object.getOwnPropertyDescriptor(e, 'documentation')?.get),
		);
		const rawPqConst = M_STDLIB_ENTRIES.find(
			(e) => (e.kind === 'constant' || e.kind === 'type') && Boolean(Object.getOwnPropertyDescriptor(e, 'documentation')?.get),
		);
		expect(rawPqFn).toBeDefined();
		expect(rawPqConst).toBeDefined();
		if (rawPqFn) {
			const doc = rawPqFn.documentation;
			expect(doc).toMatch(/^⟪pq\.doc\.(?:categoryFunction|stdlibFunction)⟫/);
		}
		if (rawPqConst) {
			const doc = rawPqConst.documentation;
			expect(doc).toMatch(/^⟪pq\.doc\.(?:type|constant|constantWithValue)⟫/);
		}

		const sigSrc = 'Declare PtrSafe Sub Foo Lib "kernel32" (ByVal x As Long)\r\nSub Demo()\r\n    Foo(\r\nEnd Sub\r\n';
		const sigHelp = resolveSignatureHelp(sigSrc, sigSrc.indexOf('Foo(') + 4, { moduleName: 'Module1' });
		expect(sigHelp).toBeDefined();
		if (sigHelp) {
			checkText('signatureHelp.doc', sigHelp.documentation);
			for (const detail of sigHelp.details ?? []) {
				checkText('signatureHelp.detail', detail);
			}
		}

		const propDoc = derivedMemberDoc(
			{ name: 'Prop', kind: 'property', declaredType: 'Long', access: 'read-only' },
			'Widget',
		);
		checkText('derivedMemberDoc.prop', propDoc?.summary);
		const methDoc = derivedMemberDoc({ name: 'Calc', kind: 'method', returns: 'String' }, 'Widget');
		checkText('derivedMemberDoc.method', methDoc?.summary);
		const constDoc = derivedConstantDoc(
			{ name: 'xlPrimary', type: 'XlAxisGroup', value: 1 },
			{ name: 'XlAxisGroup', displayName: 'XlAxisGroup', constants: [] },
		);
		checkText('derivedConstantDoc', constDoc?.summary);

		const actions = resolveDiagnosticCodeActions('Sub Demo()\r\nEnd Sub\r\n', {
			code: 'option-explicit-missing',
			span: { start: 0, end: 3 },
			includeSuppressionAction: true,
		});
		expect(actions.length).toBeGreaterThan(0);
		for (const a of actions) {
			checkText('quickFix.title', a.title);
		}

		const encOk = encapsulateField({ source: 'Public Total As Long\r\n', offset: 8 });
		if (encOk.ok) {
			checkText('refactor.encapsulate.title', encOk.title);
		}
		const encFail = encapsulateField({ source: 'Public Const Limit As Long = 5\r\n', offset: 14 });
		if (!encFail.ok) {
			checkText('refactor.encapsulate.reason', encFail.reason);
		}

		// 7. Power Query M diagnostics.
		const pqDiags = analyzeMFormula([
			'let',
			'    Source = Text.Length("abc", "extra"),',
			'    UnusedStep = 1 / 0',
			'in',
			'    Source',
		].join('\n'));
		expect(pqDiags.length).toBeGreaterThanOrEqual(2);
		for (const d of pqDiags) {
			checkText(`pq:${d.code}`, d.message);
		}

		expect(leaks, 'Unlocalized English prose leaked under pseudolocale:').toEqual([]);
	});
});
