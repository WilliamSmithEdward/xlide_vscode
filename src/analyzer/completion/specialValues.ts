// Shared VBA special value literals, conditional compilation constants, and
// line-local statement-context predicates used across completion and hover.

import { STATEMENT_KEYWORDS } from '../call/callContext';
import { t } from '../i18n';
import { isIdentLike, matchParenFrom, tokensWithoutLeadingLineNumber } from '../lexer/tokenHelpers';
import type { VbaToken } from '../lexer/tokenKinds';

/**
 * Keywords after which the user is naming a NEW declaration rather than
 * referencing an existing object; suggesting existing identifiers there is
 * wrong (MS-VBAL 5.2/5.3 declarations).
 */
export const DECLARATION_INTRODUCERS = new Set([
	'dim',
	'const',
	'redim',
	'static',
	'public',
	'private',
	'friend',
	'global',
	'withevents',
	'sub',
	'function',
	'property',
	'type',
	'enum',
	'declare',
	'event',
]);

/** Keywords whose operand is a label or line number. */
export const LABEL_KEYWORDS = new Set(['goto', 'gosub', 'resume']);

export interface ValueLiteralSpec {
	readonly name: string;
	readonly typeName: string;
	readonly allowedInConditional: boolean;
	readonly detail: () => string;
	readonly doc?: () => string;
}

/**
 * MS-VBAL 3.3.5.2 literal-identifiers (True, False, Nothing, Empty, Null)
 * offered as value completions in expression/argument positions and hovered.
 */
export const VALUE_LITERALS: readonly ValueLiteralSpec[] = [
	{
		name: 'True',
		typeName: 'Boolean',
		allowedInConditional: true,
		detail: () => t('vba.completion.booleanLiteral'),
	},
	{
		name: 'False',
		typeName: 'Boolean',
		allowedInConditional: true,
		detail: () => t('vba.completion.booleanLiteral'),
	},
	{
		name: 'Empty',
		typeName: 'Variant',
		allowedInConditional: true,
		detail: () => t('vba.completion.emptyLiteral'),
		doc: () => t('vba.completion.emptyLiteralDoc'),
	},
	{
		name: 'Null',
		typeName: 'Variant',
		allowedInConditional: true,
		detail: () => t('vba.completion.nullLiteral'),
		doc: () => t('vba.completion.nullLiteralDoc'),
	},
	{
		name: 'Nothing',
		typeName: 'Object',
		allowedInConditional: false,
		detail: () => t('vba.completion.nothingLiteral'),
		doc: () => t('vba.completion.nothingLiteralDoc'),
	},
];

const VALUE_LITERALS_BY_LOWER = new Map<string, ValueLiteralSpec>(
	VALUE_LITERALS.map((spec) => [spec.name.toLowerCase(), spec]),
);

export function resolveValueLiteral(name: string): ValueLiteralSpec | undefined {
	return VALUE_LITERALS_BY_LOWER.get(name.toLowerCase());
}

export interface CompilerConstantSpec {
	readonly name: string;
	readonly doc: () => string;
}

/**
 * Built-in VBA conditional compilation constants (MS-VBAL 3.4.1).
 */
export const COMPILER_CONSTANTS: readonly CompilerConstantSpec[] = [
	{ name: 'VBA7', doc: () => t('vba.completion.compilerConstant.vba7') },
	{ name: 'VBA6', doc: () => t('vba.completion.compilerConstant.vba6') },
	{ name: 'Win64', doc: () => t('vba.completion.compilerConstant.win64') },
	{ name: 'Win32', doc: () => t('vba.completion.compilerConstant.win32') },
	{ name: 'Win16', doc: () => t('vba.completion.compilerConstant.win16') },
	{ name: 'Mac', doc: () => t('vba.completion.compilerConstant.mac') },
];

const COMPILER_CONSTANTS_BY_LOWER = new Map<string, CompilerConstantSpec>(
	COMPILER_CONSTANTS.map((spec) => [spec.name.toLowerCase(), spec]),
);

export function resolveCompilerConstant(name: string): CompilerConstantSpec | undefined {
	return COMPILER_CONSTANTS_BY_LOWER.get(name.toLowerCase());
}

export interface ModuleConditionalConstant {
	readonly name: string;
	readonly valueRaw?: string;
}

const MODULE_CONDITIONAL_CONST_RE = /^[ \t]*#[ \t]*Const[ \t]+([\p{L}_][\p{L}\p{M}\p{N}_]*)(?:[ \t]*=[ \t]*([^\r\n']*))?/gmu;

/**
 * Scans module `#Const` declarations without triggering a full lex pass.
 * Only called when the cursor is on a conditional-compilation directive line.
 */
export function collectModuleConditionalConstants(source: string): ModuleConditionalConstant[] {
	const out: ModuleConditionalConstant[] = [];
	const seen = new Set<string>();
	for (const match of source.matchAll(MODULE_CONDITIONAL_CONST_RE)) {
		const name = match[1];
		const key = name.toLowerCase();
		if (seen.has(key)) {
			continue;
		}
		seen.add(key);
		const raw = match[2]?.trim();
		out.push({ name, ...(raw ? { valueRaw: raw } : {}) });
	}
	return out;
}

/** True when `tokenIndex` sits on a `#If`, `#ElseIf`, or `#Const` directive line. */
export function isConditionalDirectiveLine(tokens: readonly VbaToken[], tokenIndex: number): boolean {
	let i = tokenIndex;
	while (i > 0 && tokens[i - 1].kind !== 'newline') {
		i -= 1;
	}
	while (i < tokens.length && tokens[i].kind === 'comment') {
		i += 1;
	}
	if (tokens[i]?.kind !== 'directive' || tokens[i].rawText !== '#') {
		return false;
	}
	const keyword = tokens[i + 1]?.rawText.toLowerCase();
	return keyword === 'if' || keyword === 'elseif' || keyword === 'const';
}

const VALUE_LITERAL_KEYWORDS = new Set([
	'if',
	'elseif',
	'case',
	'while',
	'until',
	'not',
	'and',
	'or',
	'xor',
	'eqv',
	'imp',
	'mod',
	'like',
	'to',
	'step',
]);

const NON_CALL_BARE_CALLEES = new Set([
	...STATEMENT_KEYWORDS,
	'true',
	'false',
	'empty',
	'null',
	'nothing',
	'me',
	'debug',
	'byval',
	'byref',
	'optional',
	'paramarray',
	'preserve',
	'each',
	'as',
	'new',
	'typeof',
	'addressof',
	'on',
	'option',
	'explicit',
	'base',
	'compare',
	'binary',
	'text',
]);

/** Closed bracketed names are words here, including when the lexer accepts an unfinished bracket. */
export function isFinishedWord(token: VbaToken): boolean {
	return isIdentLike(token) || (token.kind === 'bracketedIdentifier' && token.rawText.endsWith(']'));
}

/** Whether the `Is` at `isIndex` belongs to a `TypeOf x Is` test, not an object comparison. */
export function isTypeOfOperand(statement: readonly VbaToken[], isIndex: number): boolean {
	let depth = 0;
	for (let i = isIndex - 1; i >= 0; i -= 1) {
		const word = statement[i].rawText.toLowerCase();
		if (word === ')') {
			depth += 1;
		} else if (word === '(' && depth > 0) {
			depth -= 1;
		} else if (depth === 0 && word === 'typeof') {
			return true;
		} else if (depth === 0 && /^(and|or|xor|not|eqv|imp|is|then|\(|,|=)$/.test(word)) {
			return false;
		}
	}
	return false;
}

function isSingleLineIfBranchSeparator(tokens: readonly VbaToken[], index: number): boolean {
	const token = tokens[index];
	if (!token || !/^(then|else)$/i.test(token.rawText)) {
		return false;
	}
	const prevRaw = index > 0 ? tokens[index - 1].rawText : undefined;
	return prevRaw !== '.' && prevRaw !== '!';
}

export function statementPrefixBeforeCursor(
	tokens: readonly VbaToken[],
	previousIndex: number,
	statementStart: number,
): readonly VbaToken[] {
	if (previousIndex < 0) {
		return [];
	}
	const before = tokens[previousIndex];
	if (!before || before.kind === 'newline' || before.kind === 'colon' || isSingleLineIfBranchSeparator(tokens, previousIndex)) {
		return [];
	}
	let first = previousIndex;
	while (
		first > 0 &&
		tokens[first - 1].start >= statementStart &&
		!isSingleLineIfBranchSeparator(tokens, first - 1)
	) {
		first -= 1;
	}
	return tokensWithoutLeadingLineNumber(tokens.slice(first, previousIndex + 1));
}

function inDeclaredNameBeforeCursor(statement: readonly VbaToken[]): boolean {
	if (statement.length === 0 || !DECLARATION_INTRODUCERS.has(statement[0].rawText.toLowerCase())) {
		return false;
	}
	const procedure = statement.some((token) => /^(sub|function|property|declare|event)$/i.test(token.rawText));
	let depth = 0;
	let parameters = false;
	let value = false;
	for (const token of statement) {
		if (token.rawText === '(') {
			depth += 1;
			if (procedure && depth === 1 && !parameters) {
				parameters = true;
				value = false;
			}
		} else if (token.rawText === ')') {
			depth -= 1;
			if (parameters && depth === 0) {
				value = false;
			}
		} else if (depth === 0 || (parameters && depth === 1)) {
			if (token.rawText === ',') {
				value = false;
			} else if (token.rawText === '=') {
				value = true;
			}
		}
	}
	return !value && (depth === 0 || (parameters && depth === 1));
}

function isParenlessCallCalleePrefix(statement: readonly VbaToken[]): boolean {
	if (statement.length === 0) {
		return false;
	}
	let i = 0;
	let isMember = false;
	if (statement[i].rawText === '.') {
		isMember = true;
		i += 1;
	}
	if (i >= statement.length || !isFinishedWord(statement[i])) {
		return false;
	}
	const headLower = statement[i].rawText.toLowerCase();
	if (!isMember && statement.length === 1) {
		return !NON_CALL_BARE_CALLEES.has(headLower);
	}
	if (!isMember && NON_CALL_BARE_CALLEES.has(headLower) && headLower !== 'me' && headLower !== 'debug') {
		return false;
	}
	i += 1;
	while (i < statement.length) {
		const tok = statement[i];
		if (tok.rawText === '(') {
			const close = matchParenFrom(statement, i);
			const nextRaw = close >= 0 ? statement[close + 1]?.rawText : undefined;
			if (close < 0 || (nextRaw !== '.' && nextRaw !== '!' && nextRaw !== '(')) {
				return false;
			}
			i = close + 1;
			continue;
		}
		if (tok.rawText === '.' || tok.rawText === '!') {
			const member = statement[i + 1];
			if (!member || !isFinishedWord(member)) {
				return false;
			}
			isMember = true;
			i += 2;
			continue;
		}
		return false;
	}
	return isMember;
}

export function isValueLiteralCompletionContext(
	tokens: readonly VbaToken[],
	previousIndex: number,
	statement: readonly VbaToken[],
): boolean {
	if (previousIndex < 0 || statement.length === 0) {
		return false;
	}
	const before = tokens[previousIndex];
	if (!before || before.kind === 'newline' || before.kind === 'colon') {
		return false;
	}
	if (inDeclaredNameBeforeCursor(statement)) {
		return false;
	}
	if (before.kind === 'operator') {
		return before.rawText !== '!';
	}
	if (before.kind === 'punctuation') {
		return before.rawText === ',' || before.rawText === '(' || before.rawText === ';';
	}
	if (isIdentLike(before)) {
		const lower = before.rawText.toLowerCase();
		if (lower === 'is') {
			const isCaseIs = statement.length === 2 && statement[0].rawText.toLowerCase() === 'case';
			return !isCaseIs && !isTypeOfOperand(statement, statement.length - 1);
		}
		if (VALUE_LITERAL_KEYWORDS.has(lower)) {
			return true;
		}
	}
	return isParenlessCallCalleePrefix(statement);
}

export function isMeCompletionContext(
	tokens: readonly VbaToken[],
	previousIndex: number,
	statement: readonly VbaToken[],
): boolean {
	if (previousIndex < 0 || statement.length === 0) {
		return true;
	}
	const before = tokens[previousIndex];
	if (!before || before.kind === 'newline' || before.kind === 'colon') {
		return true;
	}
	if (before.rawText === '!') {
		return false;
	}
	if (inDeclaredNameBeforeCursor(statement)) {
		return false;
	}
	if (isIdentLike(before)) {
		const lower = before.rawText.toLowerCase();
		if (LABEL_KEYWORDS.has(lower) || lower === 'implements') {
			return false;
		}
		if (lower === 'is' && isTypeOfOperand(statement, statement.length - 1)) {
			return false;
		}
	}
	return true;
}

/** True when the cursor is in a `#If`, `#ElseIf` (before `Then`), or `#Const name = ` expression. */
export function isConditionalCompilationExpressionContext(statement: readonly VbaToken[]): boolean {
	if (statement.length < 2 || statement[0].kind !== 'directive' || statement[0].rawText !== '#') {
		return false;
	}
	const dir = statement[1].rawText.toLowerCase();
	if (dir === 'if' || dir === 'elseif') {
		return !statement.some((token) => token.rawText.toLowerCase() === 'then');
	}
	if (dir === 'const') {
		return statement.slice(2).some((token) => token.rawText === '=');
	}
	return false;
}

/** True while naming a new `#Const <name>` before `=`. */
export function isConditionalConstNameContext(statement: readonly VbaToken[]): boolean {
	if (statement.length < 2 || statement[0].kind !== 'directive' || statement[0].rawText !== '#') {
		return false;
	}
	return statement[1].rawText.toLowerCase() === 'const' &&
		!statement.slice(2).some((token) => token.rawText === '=');
}

/** True when the cursor sits directly after `Set <target> =` (including single-line `If ... Then Set`). */
export function isSetAssignmentValueContext(statement: readonly VbaToken[]): boolean {
	if (statement.length < 3 || statement[0].rawText.toLowerCase() !== 'set') {
		return false;
	}
	if (statement[statement.length - 1].rawText !== '=') {
		return false;
	}
	let depth = 0;
	let topLevelEquals = 0;
	for (const token of statement) {
		if (token.rawText === '(') {
			depth += 1;
		} else if (token.rawText === ')' && depth > 0) {
			depth -= 1;
		} else if (depth === 0 && token.rawText === '=') {
			topLevelEquals += 1;
		}
	}
	return topLevelEquals === 1;
}

/** True when the cursor sits directly after an object-comparison `Is` (not `TypeOf ... Is` or `Case Is`). */
export function isObjectIsComparisonContext(statement: readonly VbaToken[]): boolean {
	if (statement.length < 2) {
		return false;
	}
	const last = statement[statement.length - 1];
	if (!isIdentLike(last) || last.rawText.toLowerCase() !== 'is') {
		return false;
	}
	const isCaseIs = statement.length === 2 && statement[0].rawText.toLowerCase() === 'case';
	return !isCaseIs && !isTypeOfOperand(statement, statement.length - 1);
}

const AS_NEW_DECLARATION_HEADS = new Set([
	'dim',
	'private',
	'public',
	'friend',
	'global',
	'static',
	'redim',
]);

const AS_NEW_FORBIDDEN_WORDS = new Set([
	'sub',
	'function',
	'property',
	'declare',
	'event',
	'const',
	'withevents',
	'type',
	'enum',
]);

/**
 * True when the cursor is immediately after `As` in a variable declaration
 * where VBA permits `As New ClassName` (Dim/Private/Public/Friend/Global/Static/ReDim,
 * excluding WithEvents, Const, UDT fields, parameters, and procedure return types).
 */
export function isAsNewDeclarationContext(
	statementPrefix: readonly VbaToken[],
): boolean {
	if (statementPrefix.length < 3) {
		return false;
	}
	const last = statementPrefix[statementPrefix.length - 1];
	if (!isIdentLike(last) || last.rawText.toLowerCase() !== 'as') {
		return false;
	}
	if (!AS_NEW_DECLARATION_HEADS.has(statementPrefix[0].rawText.toLowerCase())) {
		return false;
	}
	let depth = 0;
	for (let i = 0; i < statementPrefix.length - 1; i += 1) {
		const raw = statementPrefix[i].rawText;
		if (raw === '(') {
			depth += 1;
		} else if (raw === ')' && depth > 0) {
			depth -= 1;
		} else if (depth === 0 && AS_NEW_FORBIDDEN_WORDS.has(raw.toLowerCase())) {
			return false;
		}
	}
	return depth === 0;
}

export function asNewDeclarationDetail(): string {
	return t('vba.completion.keyword.asNewDeclaration');
}

export function rgbColorLabel(): string {
	return t('vba.completion.rgbColorLabel');
}

export function rgbColorDetail(): string {
	return t('vba.completion.rgbColorDetail');
}

const EXPRESSION_INFIX_HEADS = new Set([
	'if',
	'elseif',
	'while',
	'until',
	'case',
	'select',
	'for',
	'do',
	'loop',
	'let',
	'set',
	'lset',
	'rset',
	'call',
	'print',
	'write',
	'error',
	'with',
	'raiseevent',
]);

/** True when `TypeOf <expr>` is complete and expects the `Is` keyword next. */
export function isTypeOfNeedsIsContext(
	statement: readonly VbaToken[],
	canEndExpr: (token: VbaToken | undefined) => boolean,
): boolean {
	if (statement.length < 2) {
		return false;
	}
	const last = statement[statement.length - 1];
	if (!canEndExpr(last) || last.rawText.toLowerCase() === 'typeof') {
		return false;
	}
	return isTypeOfOperand(statement, statement.length);
}

/** True when the cursor sits after a completed operand where an infix keyword operator is valid. */
export function isExpressionInfixContext(
	statement: readonly VbaToken[],
	inConditional: boolean,
	canEndExpr: (token: VbaToken | undefined) => boolean,
): boolean {
	if (statement.length === 0 || inDeclaredNameBeforeCursor(statement)) {
		return false;
	}
	const last = statement[statement.length - 1];
	if (!canEndExpr(last)) {
		return false;
	}
	if (inConditional) {
		return statement.length >= 3;
	}
	if (isParenlessCallCalleePrefix(statement)) {
		return false;
	}
	const head = statement[0].rawText.toLowerCase();
	if (EXPRESSION_INFIX_HEADS.has(head)) {
		return true;
	}
	if (statement.some((token) => token.rawText === '=' || token.rawText === '(')) {
		return true;
	}
	return statement.length >= 2 && !STATEMENT_KEYWORDS.has(head);
}
