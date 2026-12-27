// Control-flow rules for block statement context and For Each loop types.

import { resolveTypeName } from '../../completion/typeCompletion';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { VbaToken } from '../../lexer/tokenKinds';
import type {
	BodyNode,
	ForBlockNode,
	IfBlockNode,
	LeafStatementNode,
	ModuleNode,
	Span,
} from '../../parser/nodes';
import type { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { BareIdentifierContext } from '../../symbols/nameResolution';
import {
	type AnalyzeModuleOptions,
	procedureSymbolFor,
	type PushFn,
} from '../analysisContext';
import { sourceExpressionSyntaxProblem } from '../rules/shared';
import {
	declarationShapeEnvironmentFor,
	declaredShapeForSourceBinding,
	type DeclaredValueShape,
	isKnownScalarType,
	normalizeType,
	type SourceDeclaredShape,
} from '../typeInference';
import {
	absoluteSpan,
	activeModuleMembers,
	isInactiveNode,
	rawExpressionTokens,
	statementAndBranchSpans,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from '../walker';
import { t } from '../../i18n';

interface StatementContext {
	forDepth: number;
	doDepth: number;
	withDepth: number;
	selectDepth: number;
}

/**
 * Rules that depend on where a statement appears in the block tree:
 * `If` requires `Then`, `Case` belongs to `Select Case`, a leading `.member`
 * requires `With`, and loop exits require their matching loop.
 */
export function checkStatementContext(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const root: StatementContext = {
		forDepth: 0,
		doDepth: 0,
		withDepth: 0,
		selectDepth: 0,
	};

	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Statement') {
			continue;
		} else if (member.kind === 'Procedure') {
			checkContextBody(source, member.body, root, activity, push);
		}
	}
}

function checkContextBody(
	source: string,
	body: BodyNode[],
	ctx: StatementContext,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const node of body) {
		if (isInactiveNode(activity, node)) {
			continue;
		}
		switch (node.kind) {
			case 'Statement':
			case 'Assignment':
			case 'Call':
				// Leaf statements: leading-dot (outside-With) and Exit checks
				// re-tokenize the span, so Assignment/Call route here too.
				checkContextStatement(source, node, ctx, push);
				break;
			case 'ForBlock':
				checkForNextControlVariable(node, activity, push);
				checkContextBody(
					source,
					node.body,
					{ ...ctx, forDepth: ctx.forDepth + 1 },
					activity,
					push,
				);
				break;
			case 'DoBlock':
				checkContextBody(
					source,
					node.body,
					{ ...ctx, doDepth: ctx.doDepth + 1 },
					activity,
					push,
				);
				break;
			case 'WithBlock':
				checkContextBody(
					source,
					node.body,
					{ ...ctx, withDepth: ctx.withDepth + 1 },
					activity,
					push,
				);
				break;
			case 'SelectBlock':
				checkContextBody(
					source,
					node.body,
					{ ...ctx, selectDepth: ctx.selectDepth + 1 },
					activity,
					push,
				);
				break;
			case 'IfBlock':
				checkMalformedIfHeaders(source, node, push);
				checkContextBody(source, node.body, ctx, activity, push);
				break;
			case 'WhileBlock':
				checkContextBody(source, node.body, ctx, activity, push);
				break;
			case 'ConditionalDirective':
			case 'VariableGroup':
				break;
		}
	}
}

function checkForNextControlVariable(
	node: ForBlockNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	if (
		!node.controlVariable ||
		!node.controlVariableSpan ||
		!node.nextVariable ||
		!node.nextVariableSpan ||
		isInactiveNode(activity, { span: node.controlVariableSpan }) ||
		isInactiveNode(activity, { span: node.nextVariableSpan })
	) {
		return;
	}
	if (node.controlVariable.toLowerCase() === node.nextVariable.toLowerCase()) {
		return;
	}
	// The header and its `Next` must sit under the same arms for the pairing to
	// mean anything. A `For i` guarded by one chain and a `Next j` guarded by
	// another is a pairing no build necessarily makes - each arm is internally
	// consistent, and the parser just sees one loop (issues/58).
	if (activity && !activity.inSameBranch(node.controlVariableSpan, node.nextVariableSpan)) {
		return;
	}
	push(
		'nextVariableMismatch',
		t('vba.diag.controlFlow.nextVariableDoesNotMatchActive', { nextVariable: node.nextVariable, controlVariable: node.controlVariable }),
		node.nextVariableSpan,
	);
}

// Reserved keywords that can never appear inside a value expression, so finding
// one in a block-If branch condition is always a malformed header. `If`, `Else`,
// and `ElseIf` are statement-keywords and `Then` is a marker-keyword
// (MS-VBAL 3.3.5.2); none has any expression meaning. Operator keywords
// (`And`, `Or`, `Not`, `Is`, `TypeOf`, `New`, ...) are intentionally excluded.
const IF_CONDITION_RESERVED_KEYWORDS: ReadonlySet<string> = new Set([
	'if', 'then', 'else', 'elseif',
]);

/**
 * Flags a reserved If-control keyword sitting inside a block-If branch's
 * condition, which the VBE rejects with a Syntax error. Covers `If If True Then`
 * (the `If` keyword where the condition expression belongs) and
 * `If True Then Then` (a second `Then` before the block-opening `Then`).
 *
 * No false positives: it only matches `if`/`then`/`else`/`elseif` KEYWORD tokens,
 * so identifiers that merely contain those substrings (`IfCount`, `ThenValue`)
 * and legal expression keywords are never flagged. `#If`/`#ElseIf` directives are
 * a separate ConditionalDirective node, not an IfBlock, so they never reach here.
 */
function checkMalformedIfHeaders(source: string, node: IfBlockNode, push: PushFn): void {
	for (const branch of node.branches) {
		if (branch.branchKind === 'else') {
			continue;
		}
		const toks = statementTokens(source, branch.headerSpan);
		// The branch's leading If/ElseIf keyword (skip a leading line number or label).
		let startKw = -1;
		for (let i = 0; i < toks.length; i++) {
			if (toks[i].kind === 'keyword') {
				const w = tokenText(toks[i]);
				if (w === 'if' || w === 'elseif') {
					startKw = i;
				}
				break;
			}
			if (toks[i].kind !== 'integerLiteral' && toks[i].rawText !== ':') {
				break;
			}
		}
		if (startKw < 0) {
			continue;
		}
		// The block-opening `Then` is the last `then` keyword on the header
		// line. `d.Then` and `d!Then` are members, not the keyword (issue #1496).
		let closeThen = -1;
		for (let i = toks.length - 1; i > startKw; i--) {
			const previous = toks[i - 1];
			if (previous.rawText === '.' || (previous.rawText === '!' && previous.end === toks[i].start)) {
				continue;
			}
			if (toks[i].kind === 'keyword' && tokenText(toks[i]) === 'then') {
				closeThen = i;
				break;
			}
		}
		if (closeThen < 0) {
			continue;
		}
		for (let i = startKw + 1; i < closeThen; i++) {
			const tok = toks[i];
			const previous = toks[i - 1];
			if (previous && (previous.rawText === '.' || (previous.rawText === '!' && previous.end === tok.start))) {
				continue;
			}
			if (tok.kind === 'keyword' && IF_CONDITION_RESERVED_KEYWORDS.has(tokenText(tok))) {
				push(
					'ifReservedKeywordInCondition',
					t('vba.diag.controlFlow.unexpectedInTheIfCondition', { tok: tok.rawText }),
					absoluteSpan(branch.headerSpan, tok),
				);
				break;
			}
		}
	}
}

function checkContextStatement(
	source: string,
	stmt: LeafStatementNode,
	ctx: StatementContext,
	push: PushFn,
): void {
	const outerToks = statementTokensAfterLeadingLabel(source, stmt.span);
	const outerFirst = outerToks[0];
	if (outerFirst) {
		const w0 = tokenText(outerFirst);
		// `If n = 1 GoTo Done` needs no Then, with an Else after it or without
		// (issue #1732, measured in Excel, Word, PowerPoint and Access 16.0).
		// `If n = 1 GoSub Done` and a GoTo with no label are Syntax errors.
		const jumps = outerToks.some((t, i) => i > 1 && i < outerToks.length - 1 && t.kind === 'keyword' && tokenText(t) === 'goto' && tokenText(outerToks[i - 1]) !== 'error');
		if (w0 === 'if' && !jumps && !outerToks.some((t) => tokenText(t) === 'then')) {
			push(
				'ifMissingThen',
				t('vba.diag.controlFlow.ifStatementIsMissingThen'),
				absoluteSpan(stmt.span, outerFirst),
			);
		}
	}

	for (const span of statementAndBranchSpans(stmt)) {
		const toks = span === stmt.span ? outerToks : statementTokensAfterLeadingLabel(source, span);
		const first = toks[0];
		if (!first) {
			continue;
		}
		const w0 = tokenText(first);

		if (w0 === 'case' && ctx.selectDepth === 0) {
			push(
				'caseOutsideSelect',
				t('vba.diag.controlFlow.caseCanOnlyAppearInsideA'),
				absoluteSpan(span, first),
			);
		}

		if (first.rawText === '.' && ctx.withDepth === 0) {
			push(
				'memberAccessOutsideWith',
				t('vba.diag.controlFlow.aStatementThatStartsWithMust'),
				absoluteSpan(span, first),
			);
		} else if (ctx.withDepth === 0) {
			for (let k = 1; k + 1 < toks.length; k++) {
				if (toks[k].rawText !== '.' || !tokenName(toks[k + 1])) {
					continue;
				}
				const prevTok = toks[k - 1];
				const prevWord = tokenText(prevTok);
				const prevStartsOperand = prevTok.kind === 'operator'
					|| prevTok.rawText === '('
					|| prevTok.rawText === ','
					|| prevTok.rawText === ';'
					|| prevTok.rawText === ':='
					|| prevWord === 'if' || prevWord === 'elseif' || prevWord === 'then' || prevWord === 'else'
					|| prevWord === 'and' || prevWord === 'or' || prevWord === 'xor' || prevWord === 'eqv' || prevWord === 'imp' || prevWord === 'not' || prevWord === 'is' || prevWord === 'like' || prevWord === 'mod'
					|| prevWord === 'set' || prevWord === 'let' || prevWord === 'with' || prevWord === 'print'
					|| prevWord === 'to' || prevWord === 'step' || prevWord === 'case' || prevWord === 'in' || prevWord === 'while' || prevWord === 'until' || prevWord === 'call';
				if (prevStartsOperand) {
					push(
						'memberAccessOutsideWith',
						t('vba.diag.controlFlow.invalidOrUnqualifiedReferenceMemberAccess'),
						absoluteSpan(span, toks[k]),
					);
					break;
				}
			}
		}
		const leadingMember = toks[1];
		if (first.rawText === '.' && ctx.withDepth > 0 && (!leadingMember || !tokenName(leadingMember))) {
			push(
				'invalidExpressionSyntax',
				t('vba.diag.controlFlow.incompleteMemberAccessTypeAMember'),
				absoluteSpan(span, first),
			);
		}

		if (w0 === 'exit') {
			const target = toks[1];
			const targetWord = tokenText(target);
			if (target && targetWord === 'for' && ctx.forDepth === 0) {
				push(
					'exitOutsideBlock',
					t('vba.diag.controlFlow.exitForCanOnlyAppearInside'),
					exitPhraseSpan(span, first, target),
				);
			} else if (target && targetWord === 'do' && ctx.doDepth === 0) {
				push(
					'exitOutsideBlock',
					t('vba.diag.controlFlow.exitDoCanOnlyAppearInside'),
					exitPhraseSpan(span, first, target),
				);
			}
		}
	}
}

function exitPhraseSpan(base: Span, first: VbaToken, target: VbaToken): Span {
	return { start: base.start + first.start, end: base.start + target.end };
}

export function checkForEachLoopTypes(
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	opts: AnalyzeModuleOptions,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const localTypes: Array<{ name: string; kind: 'userType' | 'enum' }> = [];
	const localTypeNames = new Set<string>();
	for (const sym of symbols.root.children ?? []) {
		if (sym.kind === 'type' || sym.kind === 'enum') {
			const lower = sym.name.toLowerCase();
			if (!localTypeNames.has(lower)) {
				localTypeNames.add(lower);
				localTypes.push({ name: sym.name, kind: sym.kind === 'type' ? 'userType' : 'enum' });
			}
		}
	}
	// Replace any same-named entries already supplied by ProjectIndex so a
	// module's own Public Type/Enum is not duplicated into an ambiguous pair
	// (issue #1842) and module-local Types/Enums shadow project types.
	const effectiveOpts: AnalyzeModuleOptions = localTypes.length > 0
		? {
			...opts,
			projectTypes: [
				...(opts.projectTypes ?? []).filter((t) => !localTypeNames.has(t.name.toLowerCase())),
				...localTypes,
			],
		}
		: opts;
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		const shapes = declarationShapeEnvironmentFor(symbols, member);
		const procSym = procedureSymbolFor(symbols, member);
		const resolveShape = (name: string, context: BareIdentifierContext): SourceDeclaredShape =>
			declaredShapeForSourceBinding(
				symbols,
				procSym,
				effectiveOpts.projectVisibleSymbols,
				name,
				context,
			);
		checkForEachLoopTypesInBody(member.body, shapes, effectiveOpts, activity, push, resolveShape);
	}
}

function checkForEachLoopTypesInBody(
	body: BodyNode[],
	shapes: ReadonlyMap<string, DeclaredValueShape>,
	opts: AnalyzeModuleOptions,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	resolveShape?: (name: string, context: BareIdentifierContext) => SourceDeclaredShape,
): void {
	for (const node of body) {
		if (isInactiveNode(activity, node)) {
			continue;
		}
		if ('body' in node && Array.isArray(node.body)) {
			if (node.kind === 'ForBlock') {
				checkForEachControlVariableType(node, shapes, opts, activity, push, resolveShape);
				checkForEachSourceType(node, shapes, opts, activity, push, resolveShape);
			}
			checkForEachLoopTypesInBody(node.body, shapes, opts, activity, push, resolveShape);
		}
	}
}

function checkForEachControlVariableType(
	node: ForBlockNode,
	shapes: ReadonlyMap<string, DeclaredValueShape>,
	opts: AnalyzeModuleOptions,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	resolveShape?: (name: string, context: BareIdentifierContext) => SourceDeclaredShape,
): void {
	if (
		!node.each ||
		!node.controlVariable ||
		!node.controlVariableSpan ||
		isInactiveNode(activity, { span: node.controlVariableSpan })
	) {
		return;
	}
	const resolvedShape = resolveShape?.(node.controlVariable, 'assignmentTarget');
	const shape = resolvedShape?.resolved
		? resolvedShape.shape
		: shapes.get(node.controlVariable.toLowerCase());
	if (!shape) {
		return;
	}
	// Over an array the VBE accepts only a Variant control variable: `For Each
	// o In arr` with o As Object is "For Each control variable on arrays must
	// be Variant" (issue #125, measured in Excel 16.0), and so is a String.
	const sourceName = node.sourceExpression ? simpleForEachSourceName(node.sourceExpression) : undefined;
	const resolvedSource = sourceName ? resolveShape?.(sourceName, 'expression') : undefined;
	const sourceShape = resolvedSource?.resolved
		? resolvedSource.shape
		: sourceName ? shapes.get(sourceName.toLowerCase()) : undefined;
	if (sourceShape?.isArray && !shape.isArray) {
		const normalized = normalizeType(shape.asType);
		if (shape.asType && normalized !== 'variant') {
			push(
				'forEachControlVariableType',
				t('vba.diag.controlFlow.forEachControlVariableMustBe', { controlVariable: node.controlVariable, asType: shape.asType }),
				node.controlVariableSpan,
			);
			return;
		}
	}
	const problem = forEachControlVariableTypeProblem(shape, opts);
	if (!problem) {
		return;
	}
	push(
		'forEachControlVariableType',
		t('vba.diag.controlFlow.forEachControlVariableMustBe2', { controlVariable: node.controlVariable, problem }),
		node.controlVariableSpan,
	);
}

function checkForEachSourceType(
	node: ForBlockNode,
	shapes: ReadonlyMap<string, DeclaredValueShape>,
	opts: AnalyzeModuleOptions,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	resolveShape?: (name: string, context: BareIdentifierContext) => SourceDeclaredShape,
): void {
	if (
		!node.each ||
		!node.sourceExpression ||
		!node.sourceExpressionSpan ||
		isInactiveNode(activity, { span: node.sourceExpressionSpan })
	) {
		return;
	}
	const what = sourceExpressionSyntaxProblem(node.sourceExpression);
	if (what) {
		push(
			'malformedStatement',
			t('vba.diag.controlFlow.forEachTakesAVariableA', { what }),
			node.sourceExpressionSpan,
		);
		return;
	}
	const sourceName = simpleForEachSourceName(node.sourceExpression);
	if (!sourceName) {
		return;
	}
	const resolvedShape = resolveShape?.(sourceName, 'expression');
	const shape = resolvedShape?.resolved
		? resolvedShape.shape
		: shapes.get(sourceName.toLowerCase());
	if (!shape) {
		return;
	}
	const problem = forEachSourceTypeProblem(shape, opts);
	if (!problem) {
		return;
	}
	push(
		'forEachSourceType',
		t('vba.diag.controlFlow.forEachSourceMustBeA', { sourceName, problem }),
		node.sourceExpressionSpan,
	);
}

function forEachControlVariableTypeProblem(
	shape: DeclaredValueShape,
	opts: AnalyzeModuleOptions,
): string | undefined {
	if (shape.isArray) {
		return t('vba.phrase.controlFlowLoops.isArrayVariable');
	}
	if (!shape.asType) {
		return undefined;
	}
	const resolved = resolveTypeName(shape.asType, {
		projectTypes: opts.projectTypes,
		model: opts.hostModel,
	});
	if (resolved?.kind === 'userType') {
		return t('vba.phrase.controlFlowLoops.declaredAsUdt', { asType: shape.asType });
	}
	if (resolved?.kind === 'enum') {
		return t('vba.phrase.controlFlowLoops.declaredAsEnum', { asType: shape.asType });
	}
	if (resolved && resolved.kind !== 'primitive') {
		return undefined;
	}
	const normalized = normalizeType(shape.asType);
	if (!normalized || normalized === 'variant' || normalized === 'object') {
		return undefined;
	}
	if (isKnownScalarType(normalized)) {
		return t('vba.phrase.controlFlowLoops.declaredAsType', { asType: shape.asType });
	}
	return undefined;
}

function forEachSourceTypeProblem(
	shape: DeclaredValueShape,
	opts: AnalyzeModuleOptions,
): string | undefined {
	if (shape.isArray || !shape.asType) {
		return undefined;
	}
	const resolved = resolveTypeName(shape.asType, {
		projectTypes: opts.projectTypes,
		model: opts.hostModel,
	});
	if (resolved?.kind === 'userType' || resolved?.kind === 'enum') {
		return t('vba.phrase.controlFlowLoops.declaredAsType', { asType: shape.asType });
	}
	if (resolved && resolved.kind !== 'primitive') {
		return undefined;
	}
	const normalized = normalizeType(shape.asType);
	if (!normalized || normalized === 'variant' || normalized === 'object') {
		return undefined;
	}
	if (isKnownScalarType(normalized)) {
		return t('vba.phrase.controlFlowLoops.declaredAsType', { asType: shape.asType });
	}
	return undefined;
}

function simpleForEachSourceName(sourceExpression: string): string | undefined {
	const toks = rawExpressionTokens(sourceExpression);
	return toks.length === 1 ? tokenName(toks[0]) : undefined;
}
