import { VbaToken } from '../lexer/tokenKinds';
import {
	matchParenFrom,
	splitTopLevelTokenGroups,
	tokensWithoutLeadingLineNumber,
} from '../lexer/tokenHelpers';
import {
	AssignmentNode,
	BodyNode,
	CallNode,
	DoBlockNode,
	ExprNode,
	ForBlockNode,
	IfBlockNode,
	IfBranchNode,
	IndexExpr,
	ModuleKind,
	ModuleMember,
	SelectBlockNode,
	Span,
	StatementNode,
	WhileBlockNode,
	WithBlockNode,
} from './nodes';
import { ExprParseResult, parseExpression, parseParenlessArguments } from './parseExpression';
import {
	codeTokens,
	isThenOrElseKeywordAt,
	LogicalStatement,
	tokenWord,
} from './parserState';
import { parseFixedLengthStringType } from './fixedLengthString';
import { isTypeDeclarationSuffix } from './typeDeclarationSuffix';

export interface DeclaredNameInfo {
	name: string;
	nameSpan?: Span;
	nextIndex: number;
	typeSuffix?: string;
	typeSuffixSpan?: Span;
}

/** Mutable accumulator for one If-block arm while its body is being parsed. */
export interface IfBranchBuilder {
	branchKind: 'if' | 'elseif' | 'else';
	condition: ExprNode | null;
	conditionRaw?: string;
	conditionSpan?: Span;
	headerSpan: Span;
	body: BodyNode[];
}

/** Visibility / sharing modifiers that may lead a declaration (MS-VBAL 5.2.3). */
const LEADING_MODIFIERS = new Set(['public', 'private', 'friend', 'global', 'static']);

export type BlockOpenerKind = 'if' | 'for' | 'foreach' | 'do' | 'while' | 'with' | 'select';

/**
 * Whether `Property` at `index` opens a property procedure: only when Get, Let
 * or Set follows it. `Property` is a contextual word, not a reserved one, so
 * `Dim Property As Long` and `Property = 1` compile (issue #98, measured in
 * Excel 16.0), and a header is the only place the accessor word follows it.
 */
export function isPropertyHeader(tokens: readonly VbaToken[], index: number): boolean {
	const accessor = tokenWord(tokens[index + 1]);
	return accessor === 'get' || accessor === 'let' || accessor === 'set';
}

export function codeTokensAfterLineNumber(statement: LogicalStatement): VbaToken[] {
	return tokensWithoutLeadingLineNumber(codeTokens(statement));
}

/**
 * Recognises a body statement as a structured assignment or call (MS-VBAL
 * §5.4.3 / §5.4.2) using the §5.6 expression parser. Returns undefined to
 * fall back to a raw StatementNode whenever the statement is not a clean,
 * fully-modeled assignment/call - preserving every existing rule's input.
 * `tokens` is the line-number-stripped code-token slice; the returned node's
 * span covers the whole logical statement (parity with makeStatement).
 */
export function parseAssignmentOrCall(
	stmt: LogicalStatement,
	tokens: VbaToken[],
): AssignmentNode | CallNode | undefined {
	if (tokens.length === 0) {
		return undefined;
	}
	const span: Span = { start: stmt.start, end: stmt.end };

	// Optional leading Set / Let selects the assignment form.
	let lhsStart = 0;
	let isSet = false;
	let isLet = false;
	const head = tokenWord(tokens[0]);
	if (head === 'set') {
		isSet = true;
		lhsStart = 1;
	} else if (head === 'let') {
		isLet = true;
		lhsStart = 1;
	}

	// Assignment first: any top-level '=' is the assignment operator (never a
	// comparison, which only appears at paren depth > 0 or as <= >= <> :=).
	const eqIndex = topLevelEqualsIndex(tokens, lhsStart);
	if (eqIndex >= 0) {
		// Mid(...) = / Mid$(...) = is a dedicated statement form, not [Let] lhs = rhs.
		if (isMidStatementTarget(tokens, lhsStart)) {
			return undefined;
		}
		const lhs = parseExpression(tokens, lhsStart, eqIndex);
		if (!fullyConsumed(lhs, eqIndex)) {
			return undefined;
		}
		const rhs = parseExpression(tokens, eqIndex + 1, tokens.length);
		if (!fullyConsumed(rhs, tokens.length)) {
			return undefined;
		}
		return { kind: 'Assignment', isSet, isLet, lhs: lhs.expr, rhs: rhs.expr, span };
	}

	// A leading Set/Let with no '=' is a malformed assignment - leave it raw.
	if (lhsStart !== 0) {
		return undefined;
	}
	return parseCallStatement(tokens, span);
}

/** Recognises an explicit `Call` or implicit call statement (MS-VBAL §5.4.2). */
function parseCallStatement(tokens: VbaToken[], span: Span): CallNode | undefined {
	let calleeStart = 0;
	let hasCallKeyword = false;
	if (tokenWord(tokens[0]) === 'call') {
		hasCallKeyword = true;
		calleeStart = 1;
	}
	const parsed = parseExpression(tokens, calleeStart, tokens.length);
	if (!parsed.expr || parsed.diagnostics.length > 0) {
		// Null or malformed (the expression parser reported an error) - leave raw.
		return undefined;
	}

	if (parsed.endIndex === tokens.length) {
		// The whole remainder is one expression.
		if (parsed.expr.exprKind === 'IndexExpr') {
			const idx = parsed.expr as IndexExpr;
			return { kind: 'Call', hasCallKeyword, callee: idx.callee, args: idx.args, span };
		}
		if (hasCallKeyword) {
			// `Call Foo` with no argument list.
			return { kind: 'Call', hasCallKeyword: true, callee: parsed.expr, args: [], span };
		}
		// A bare identifier / member chain with no args is ambiguous (a call
		// with no parens vs. a split-off label) - keep it raw.
		return undefined;
	}

	// Trailing tokens after the callee: parenless argument list (implicit only).
	if (hasCallKeyword) {
		// `Call Foo 1, 2` is the call-requires-parens error shape - leave raw.
		return undefined;
	}
	const args = parseParenlessArguments(tokens, parsed.endIndex, tokens.length);
	if (!args) {
		return undefined; // bang access or other unmodeled / malformed shape - leave raw
	}
	return { kind: 'Call', hasCallKeyword: false, callee: parsed.expr, args, span };
}

export function makeBlockNode(
	source: string,
	opener: 'for' | 'foreach' | 'do' | 'while' | 'with' | 'select',
	body: BodyNode[],
	closed: boolean,
	span: Span,
	head: LogicalStatement,
	endStmt: LogicalStatement | undefined,
	nextOverride?: { name: string; span: Span },
): BodyNode {
	switch (opener) {
		case 'for':
		case 'foreach': {
			const control = forControlVariable(opener, head);
			const forEachSource = opener === 'foreach' ? forEachSourceExpression(source, head) : undefined;
			const bounds = opener === 'for' && control ? forBoundExpressions(head) : [];
			const next = nextOverride ?? nextControlVariable(endStmt);
			return {
				kind: 'ForBlock',
				each: opener === 'foreach',
				...(control ? {
					controlVariable: control.name,
					controlVariableSpan: control.span,
				} : {}),
				...(forEachSource ? {
					sourceExpression: forEachSource.raw,
					sourceExpressionSpan: forEachSource.span,
				} : {}),
				...(bounds.length > 0 ? { boundExpressions: bounds } : {}),
				...(next ? {
					nextVariable: next.name,
					nextVariableSpan: next.span,
				} : {}),
				body,
				closed,
				span,
			} satisfies ForBlockNode;
		}
		case 'do':
			return { kind: 'DoBlock', body, closed, span } satisfies DoBlockNode;
		case 'while':
			return { kind: 'WhileBlock', body, closed, span } satisfies WhileBlockNode;
		case 'with':
			return { kind: 'WithBlock', body, closed, span } satisfies WithBlockNode;
		case 'select':
			return { kind: 'SelectBlock', body, closed, span } satisfies SelectBlockNode;
	}
}

/**
 * Detects an `ElseIf`/`Else` arm header at the start of an `If` block body.
 * Returns the arm kind, or undefined for an ordinary statement.
 */
export function ifBranchMarker(stmt: LogicalStatement): 'elseif' | 'else' | undefined {
	const tokens = codeTokensAfterLineNumber(stmt);
	const head = tokenWord(tokens[0]);
	if (head === 'elseif') {
		return 'elseif';
	}
	// `Else If` (two tokens) is the same arm as `ElseIf`; a bare `Else` is the else arm.
	if (head === 'else') {
		return tokenWord(tokens[1]) === 'if' ? 'elseif' : 'else';
	}
	return undefined;
}

/** Begins an If-block arm, parsing the `If`/`ElseIf` entry condition. */
export function startIfBranch(
	source: string,
	branchKind: 'if' | 'elseif' | 'else',
	stmt: LogicalStatement,
): IfBranchBuilder {
	const headerSpan: Span = { start: stmt.start, end: stmt.end };
	if (branchKind === 'else') {
		return { branchKind, condition: null, headerSpan, body: [] };
	}
	const cond = parseThenCondition(source, stmt, branchKind);
	return { branchKind, ...cond, headerSpan, body: [] };
}

/**
 * Parses the condition between the `If`/`ElseIf` keyword(s) and the trailing
 * `Then`. `condition` is set only when the expression parses cleanly and fully;
 * `conditionRaw`/`conditionSpan` always reflect the source when present.
 */
function parseThenCondition(
	source: string,
	stmt: LogicalStatement,
	branchKind: 'if' | 'elseif',
): { condition: ExprNode | null; conditionRaw?: string; conditionSpan?: Span } {
	const tokens = codeTokensAfterLineNumber(stmt);
	// `If`/`ElseIf` is one token; `Else If` is two. Condition starts after them.
	const condStart = branchKind === 'elseif' && tokenWord(tokens[0]) === 'else' ? 2 : 1;
	let thenIndex = -1;
	for (let i = tokens.length - 1; i >= condStart; i--) {
		if (tokens[i].kind === 'keyword' && isThenOrElseKeywordAt(tokens, i, 'then')) {
			thenIndex = i;
			break;
		}
	}
	const condEnd = thenIndex >= 0 ? thenIndex : tokens.length;
	if (condEnd <= condStart) {
		return { condition: null };
	}
	const result = parseExpression(tokens, condStart, condEnd);
	const conditionSpan: Span = { start: tokens[condStart].start, end: tokens[condEnd - 1].end };
	return {
		condition: fullyConsumed(result, condEnd) ? result.expr : null,
		conditionRaw: source.slice(conditionSpan.start, conditionSpan.end),
		conditionSpan,
	};
}

/** Finalizes If-block arms, computing each arm's span up to the next arm/End If. */
export function finishIfBlock(
	builders: IfBranchBuilder[],
	body: BodyNode[],
	closed: boolean,
	span: Span,
): IfBlockNode {
	const branches: IfBranchNode[] = builders.map((builder, i) => {
		const end = builders[i + 1]?.headerSpan.start ?? span.end;
		return {
			kind: 'IfBranch',
			branchKind: builder.branchKind,
			condition: builder.condition,
			...(builder.conditionRaw !== undefined ? { conditionRaw: builder.conditionRaw } : {}),
			...(builder.conditionSpan ? { conditionSpan: builder.conditionSpan } : {}),
			body: builder.body,
			headerSpan: builder.headerSpan,
			span: { start: builder.headerSpan.start, end },
		} satisfies IfBranchNode;
	});
	return { kind: 'IfBlock', branches, body, closed, span };
}

function forControlVariable(
	opener: 'for' | 'foreach',
	stmt: LogicalStatement,
): { name: string; span: Span } | undefined {
	const tokens = codeTokensAfterLineNumber(stmt);
	const index = opener === 'foreach' ? 2 : 1;
	const nameToken = tokens[index];
	const name = simpleNameFromToken(nameToken);
	if (!name) {
		return undefined;
	}
	// Optional adjacent type-declaration suffix: `For i% = 1 To 10`.
	const maybeSuffix = tokens[index + 1];
	const afterIndex = maybeSuffix && maybeSuffix.start === nameToken.end && /^[$%&!#@^]$/.test(maybeSuffix.rawText)
		? index + 2
		: index + 1;
	if (opener === 'foreach') {
		if (tokenWord(tokens[afterIndex]) !== 'in') {
			return undefined;
		}
	} else if (tokens[afterIndex]?.rawText !== '=') {
		return undefined;
	}
	return { name, span: { start: nameToken.start, end: nameToken.end } };
}

function forEachSourceExpression(
	source: string,
	stmt: LogicalStatement,
): { raw: string; span: Span } | undefined {
	const tokens = codeTokensAfterLineNumber(stmt);
	const inIndex = tokenWord(tokens[3]) === 'in' ? 3 : -1;
	if (inIndex < 0 || inIndex + 1 >= tokens.length) {
		return undefined;
	}
	const first = tokens[inIndex + 1];
	const last = tokens[tokens.length - 1];
	return {
		raw: source.slice(first.start, last.end),
		span: { start: first.start, end: last.end },
	};
}

/** Every name a `Next a, b` lists, innermost loop first; empty for a bare `Next`. */
export function nextControlVariables(stmt: LogicalStatement | undefined): { name: string; span: Span }[] {
	if (!stmt) {
		return [];
	}
	const tokens = codeTokensAfterLineNumber(stmt);
	if (tokenWord(tokens[0]) !== 'next') {
		return [];
	}
	const out: { name: string; span: Span }[] = [];
	let i = 1;
	while (i < tokens.length) {
		const nameToken = tokens[i];
		const name = simpleNameFromToken(nameToken);
		if (!name) {
			return [];
		}
		let next = i + 1;
		if (tokens[next] && tokens[next].start === nameToken.end && /^[$%&!#@^]$/.test(tokens[next].rawText)) {
			next++;
		}
		if (tokens[next] && tokens[next].rawText !== ',') {
			return [];
		}
		out.push({ name, span: { start: nameToken.start, end: nameToken.end } });
		i = next + 1;
	}
	return out;
}

function nextControlVariable(
	stmt: LogicalStatement | undefined,
): { name: string; span: Span } | undefined {
	if (!stmt) {
		return undefined;
	}
	const tokens = codeTokensAfterLineNumber(stmt);
	if (tokenWord(tokens[0]) !== 'next' || tokens.length !== 2) {
		return undefined;
	}
	const nameToken = tokens[1];
	const name = simpleNameFromToken(nameToken);
	return name ? { name, span: { start: nameToken.start, end: nameToken.end } } : undefined;
}

function simpleNameFromToken(token: VbaToken | undefined): string | undefined {
	if (!token) {
		return undefined;
	}
	if (token.kind === 'identifier' || token.kind === 'keyword') {
		return token.rawText;
	}
	if (token.kind === 'bracketedIdentifier') {
		return stripBrackets(token.rawText);
	}
	return undefined;
}

export function blockCloser(opener: BlockOpenerKind): string {
	switch (opener) {
		case 'if':
			return 'endif';
		case 'for':
		case 'foreach':
			return 'next';
		case 'do':
			return 'loop';
		case 'while':
			return 'wend';
		case 'with':
			return 'endwith';
		case 'select':
			return 'endselect';
	}
}

/** Detect a block-opening statement (MS-VBAL 5.4). */
export function openerKind(stmt: LogicalStatement): BlockOpenerKind | undefined {
	const tokens = codeTokensAfterLineNumber(stmt);
	const w0 = tokenWord(tokens[0]);
	switch (w0) {
		case 'if': {
			// Multi-line If only when "Then" ends the line (MS-VBAL 5.4.2.8).
			// A single-line "If x Then stmt" is not a block, and neither is
			// "If x Then:", whose colon opens its statement list (MS-VBAL
			// 5.4.2.9, issue #84). `d.Then` ends in a member (issue #1496).
			return isThenOrElseKeywordAt(tokens, tokens.length - 1, 'then') && !stmt.endedByColon ? 'if' : undefined;
		}
		case 'for':
			return tokenWord(tokens[1]) === 'each' ? 'foreach' : 'for';
		case 'do':
			return 'do';
		case 'while':
			return 'while';
		case 'with':
			return 'with';
		case 'select':
			return tokenWord(tokens[1]) === 'case' ? 'select' : undefined;
		default:
			return undefined;
	}
}

/** Detect a block-closing statement and return its expected-closer tag. */
export function closerKind(stmt: LogicalStatement): string | undefined {
	const tokens = codeTokensAfterLineNumber(stmt);
	const w0 = tokenWord(tokens[0]);
	if (w0 === 'next') {
		return 'next';
	}
	if (w0 === 'loop') {
		return 'loop';
	}
	if (w0 === 'wend') {
		return 'wend';
	}
	if (w0 === 'endif') {
		// MS-VBAL 5.4.2.8 closes a block If with `End If` or the one word
		// `EndIf`, which the VBE stores as `End If` (issue #88).
		return 'endif';
	}
	if (w0 === 'end') {
		// "End" alone (MS-VBAL 5.4.7) is a statement, not a block closer.
		const w1 = tokenWord(tokens[1]);
		switch (w1) {
			case 'if':
				return 'endif';
			case 'with':
				return 'endwith';
			case 'select':
				return 'endselect';
			case 'sub':
				return 'endsub';
			case 'function':
				return 'endfunction';
			case 'property':
				return 'endproperty';
			case 'type':
				return 'endtype';
			case 'enum':
				return 'endenum';
			default:
				return undefined;
		}
	}
	return undefined;
}

/** A statement that should only appear at module level (recovery boundary). */
export function nestedTypeOrEnumBlockKind(stmt: LogicalStatement): 'type' | 'enum' | undefined {
	const tokens = codeTokensAfterLineNumber(stmt);
	const modIndex = leadingModifierCount(tokens);
	const head = tokenWord(tokens[modIndex]);
	return head === 'type' || head === 'enum' ? head : undefined;
}

export function isModuleLevelStarter(stmt: LogicalStatement): boolean {
	const tokens = codeTokens(stmt);
	const modIndex = leadingModifierCount(tokens);
	const head = tokenWord(tokens[modIndex]);
	switch (head) {
		case 'sub':
		case 'function':
		case 'type':
		case 'enum':
		case 'declare':
			return true;
		case 'property':
			// `Property = 1` inside a procedure assigns a variable named
			// Property; only `Property Get|Let|Set` starts a header (issue #98).
			return isPropertyHeader(tokens, modIndex);
		default:
			return tokenWord(tokens[0]) === 'attribute';
	}
}

export function isExportedProcedureAttribute(
	source: string,
	stmt: LogicalStatement,
	tokens: VbaToken[],
	procedureName: string,
	inMemberMetadataSlot: boolean,
): boolean {
	if (!startsAtPhysicalLineStart(source, stmt)) {
		return false;
	}
	if (!inMemberMetadataSlot) {
		return false;
	}
	const eqIndex = tokens.findIndex((t) => t.rawText === '=');
	if (eqIndex <= 1) {
		return false;
	}
	const attrName = tokens
		.slice(1, eqIndex)
		.map((token) => token.rawText)
		.join('');
	const dot = attrName.indexOf('.');
	if (dot <= 0) {
		return false;
	}
	const target = stripBrackets(attrName.slice(0, dot));
	const memberAttributeName = attrName.slice(dot + 1);
	// A shortcut key is a dotted name: Excel exports
	// `Attribute Name.VB_ProcData.VB_Invoke_Func = "k\n14"` (issue #186).
	return (
		target.toLowerCase() === procedureName.toLowerCase() &&
		/^VB_[A-Za-z0-9_]+(?:\.VB_[A-Za-z0-9_]+)*$/i.test(memberAttributeName)
	);
}

function startsAtPhysicalLineStart(source: string, stmt: LogicalStatement): boolean {
	const previousNewline = Math.max(
		source.lastIndexOf('\n', stmt.start - 1),
		source.lastIndexOf('\r', stmt.start - 1),
	);
	return stmt.start === previousNewline + 1;
}

// -- Token helpers -----------------------------------------------------

export function leadingModifierCount(tokens: VbaToken[]): number {
	let i = 0;
	while (tokens[i] && LEADING_MODIFIERS.has(tokenWord(tokens[i]))) {
		i++;
	}
	return i;
}

/** Split tokens[from, to) into comma-separated groups at paren depth 0. */
export function splitTopLevelCommas(tokens: VbaToken[], from: number, to: number): VbaToken[][] {
	return splitTopLevelTokenGroups(tokens, from, ',', to);
}

export function directiveCondition(
	source: string,
	tokens: VbaToken[],
	from: number,
): { raw?: string; span?: Span } {
	const to = tokenWord(tokens[tokens.length - 1]) === 'then'
		? tokens.length - 1
		: tokens.length;
	return tokenRangeRaw(source, tokens, from, to);
}

export function tokenRangeRaw(
	source: string,
	tokens: VbaToken[],
	from: number,
	to: number,
): { raw?: string; span?: Span } {
	if (from < 0 || from >= to || from >= tokens.length) {
		return {};
	}
	const startToken = tokens[from];
	const endToken = tokens[Math.min(to, tokens.length) - 1];
	if (!startToken || !endToken) {
		return {};
	}
	return {
		raw: source.slice(startToken.start, endToken.end),
		span: { start: startToken.start, end: endToken.end },
	};
}

/** Index of the matching ')', or the last token when unmatched. */
export function matchParen(tokens: VbaToken[], lparen: number): number {
	const close = matchParenFrom(tokens, lparen);
	return close >= 0 ? close : tokens.length - 1;
}

/** Index just past a parenthesized group starting at index i (on '('). */
export function skipParens(tokens: VbaToken[], i: number): number {
	return matchParen(tokens, i) + 1;
}

/** Capture a type expression starting at index i up to a terminator. */
export function captureType(
	source: string,
	tokens: VbaToken[],
	i: number,
	stopRaw?: string,
): string | undefined {
	if (!tokens[i]) {
		return undefined;
	}
	let depth = 0;
	let last = i;
	for (let j = i; j < tokens.length; j++) {
		const t = tokens[j];
		if (t.rawText === '(') {
			depth++;
		} else if (t.rawText === ')') {
			if (depth === 0) {
				break;
			}
			depth--;
		}
		if (depth === 0 && (t.rawText === ',' || (stopRaw && t.rawText === stopRaw))) {
			break;
		}
		last = j;
	}
	return source.slice(tokens[i].start, tokens[last].end);
}

export function captureDeclarationType(
	source: string,
	tokens: VbaToken[],
	i: number,
	stopRaw?: string,
): { asType?: string; fixedLength?: string } {
	const fixed = parseFixedLengthStringType(tokens, i);
	if (fixed) {
		return {
			asType: source.slice(tokens[i].start, tokens[i].end),
			fixedLength: source.slice(
				tokens[fixed.lengthIndex].start,
				tokens[fixed.lengthIndex].end,
			),
		};
	}
	return { asType: captureType(source, tokens, i, stopRaw) };
}

export function canonical(token: VbaToken | undefined): string {
	if (!token) {
		return '';
	}
	return token.canonicalText ?? token.rawText;
}

export function parseDeclaredName(
	tokens: VbaToken[],
	index: number,
	allowTypeSuffix: boolean,
): DeclaredNameInfo {
	const nameToken = tokens[index];
	const name = nameToken ? stripBrackets(nameToken.rawText) : '';
	const nameSpan = tokenSpan(nameToken);
	const suffixToken = allowTypeSuffix ? tokens[index + 1] : undefined;
	if (
		nameToken &&
		suffixToken &&
		nameToken.end === suffixToken.start &&
		isTypeDeclarationSuffix(suffixToken.rawText)
	) {
		return {
			name,
			nameSpan,
			nextIndex: index + 2,
			typeSuffix: suffixToken.rawText,
			typeSuffixSpan: { start: suffixToken.start, end: suffixToken.end },
		};
	}
	return { name, nameSpan, nextIndex: index + 1 };
}

/** Span of one token, or undefined when the token is missing. */
export function tokenSpan(token: VbaToken | undefined): Span | undefined {
	return token ? { start: token.start, end: token.end } : undefined;
}

export function stripBrackets(raw: string): string {
	if (raw.length >= 2 && raw.startsWith('[') && raw.endsWith(']')) {
		return raw.slice(1, -1);
	}
	return raw;
}

export function stringLiteralText(token: VbaToken | undefined): string | undefined {
	if (!token || token.kind !== 'stringLiteral') {
		return undefined;
	}
	const raw = token.rawText;
	if (raw.length >= 2 && raw.startsWith('"') && raw.endsWith('"')) {
		return raw.slice(1, -1).replace(/""/g, '"');
	}
	return raw;
}

export function makeStatement(source: string, stmt: LogicalStatement): StatementNode {
	const branches = singleLineIfBranchSpans(stmt);
	return {
		kind: 'Statement',
		raw: source.slice(stmt.start, stmt.end),
		span: { start: stmt.start, end: stmt.end },
		...(branches.length > 0 ? { singleLineIfBranches: branches } : {}),
		...(stmt.singleLineIfTail ? { singleLineIfTail: true } : {}),
	};
}

/**
 * The statements a single-line `If` executes: what follows `Then`, and what
 * follows `Else`. A block `If` ends at `Then` and yields none; its body is
 * parsed as ordinary statements. Recorded here so a rule can reach them
 * without re-tokenizing, and NOT walked globally: rules disagree about
 * whether they read a statement structurally or scan its text, and a global
 * visit double-reported the text-scanning ones (issue #46).
 */
function singleLineIfBranchSpans(stmt: LogicalStatement): Span[] {
	const tokens = codeTokensAfterLineNumber(stmt);
	if (tokenWord(tokens[0]) !== 'if') {
		return [];
	}
	// Each branch runs from the token after its Then or Else to the next
	// Then or Else keyword, which belongs to no branch: `If ok Then Beep
	// Else MsgBox "a"` calls Beep with no argument. A branch that is a
	// one-line If of its own, `Else If s Is Nothing Then Exit Sub`, keeps
	// its Then, as the rules that read it as an If need.
	const branches: { start: number; nestedIf: boolean; keyword: number }[] = [];
	const keywords: number[] = [];
	for (let i = 1; i < tokens.length; i += 1) {
		// A member named Then or Else, `d.Then`, starts no statement list.
		if (!isThenOrElseKeywordAt(tokens, i, 'then') && !isThenOrElseKeywordAt(tokens, i, 'else')) {
			continue;
		}
		keywords.push(tokens[i].start);
		const next = tokens[i + 1];
		if (next) {
			branches.push({ start: next.start, nestedIf: tokenWord(next) === 'if', keyword: keywords.length - 1 });
		}
	}
	return branches.map(({ start, nestedIf, keyword }, index) => ({
		start,
		end: nestedIf
			? (index + 1 < branches.length ? branches[index + 1].start : stmt.end)
			: (keyword + 1 < keywords.length ? keywords[keyword + 1] : stmt.end),
	}));
}

export function detectModuleKind(members: ModuleMember[]): ModuleKind {
	for (const m of members) {
		if (m.kind === 'Attribute' && /^VB_(Exposed|Creatable|PredeclaredId)$/i.test(m.name)) {
			return 'class';
		}
	}
	return 'unknown';
}

/**
 * Index of the first `=` assignment operator at paren/bracket depth 0 at or
 * after `from`, or -1. A depth-0 `=` is the statement's assignment operator
 * (MS-VBAL 5.4.3); `<=`/`>=`/`<>`/`:=` are distinct tokens, and an `=` inside
 * parentheses is a comparison, so neither is matched.
 */
function topLevelEqualsIndex(tokens: readonly VbaToken[], from: number): number {
	let depth = 0;
	for (let i = from; i < tokens.length; i++) {
		const raw = tokens[i].rawText;
		if (raw === '(' || raw === '[') {
			depth++;
		} else if (raw === ')' || raw === ']') {
			depth--;
		} else if (depth === 0 && tokens[i].kind === 'operator' && raw === '=') {
			return i;
		}
	}
	return -1;
}

/**
 * True when the LHS beginning at `start` is `Mid(`/`Mid$(`/`MidB(`/`MidB$(` -
 * the dedicated Mid (and byte-variant MidB) replacement statement
 * (MS-VBAL 5.4.3.x), which is not a generic `[Let] lhs = rhs` assignment even
 * though it carries a top-level `=`.
 */
function isMidStatementTarget(tokens: readonly VbaToken[], start: number): boolean {
	const word = tokenWord(tokens[start]);
	if (word !== 'mid' && word !== 'midb') {
		return false;
	}
	const after = tokens[start + 1];
	if (after?.rawText === '(') {
		return true;
	}
	return after?.rawText === '$' && tokens[start + 2]?.rawText === '(';
}

/**
 * The start, end and Step values of `For i = start To end [Step step]`, each
 * that parses whole. `To` and `Step` are read at parenthesis depth 0 only.
 */
function forBoundExpressions(stmt: LogicalStatement): ExprNode[] {
	const tokens = codeTokensAfterLineNumber(stmt);
	const cuts: number[] = [];
	let depth = 0;
	for (let i = 3; i < tokens.length; i++) {
		const raw = tokens[i].rawText;
		depth += raw === '(' ? 1 : raw === ')' ? -1 : 0;
		const word = tokenWord(tokens[i]);
		if (depth === 0 && (word === (cuts.length === 0 ? 'to' : 'step'))) {
			cuts.push(i);
			if (cuts.length === 2) {
				break;
			}
		}
	}
	const bounds: ExprNode[] = [];
	let from = 3;
	for (const to of [...cuts, tokens.length]) {
		const result = parseExpression(tokens, from, to);
		if (from < to && fullyConsumed(result, to)) {
			bounds.push(result.expr);
		}
		from = to + 1;
	}
	return bounds;
}

/**
 * True when an expression parse cleanly consumed exactly tokens[..to): it
 * produced a non-null expression, stopped at the boundary, AND reported no
 * diagnostics. The diagnostic check matters because the §5.6 parser is
 * error-tolerant - on a dangling operator or unclosed paren it still consumes
 * the offending token(s) to the boundary, so endIndex alone would accept a
 * truncated operand. Requiring zero diagnostics keeps a malformed statement as
 * a raw StatementNode instead of a structured node hiding a parse error.
 */
function fullyConsumed(
	result: ExprParseResult,
	to: number,
): result is ExprParseResult & { expr: ExprNode } {
	return result.expr !== null && result.endIndex === to && result.diagnostics.length === 0;
}
