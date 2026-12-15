// Rule family: control-flow rules (audit #0).
//
// Extracted verbatim from analyzeModule.ts: Exit statement kinds, GoTo label
// declarations/references, statement context (Case/Loop/Wend/Next placement),
// For Each control-variable and source types, and Else/ElseIf branch order.

import { resolveTypeName } from '../../completion/typeCompletion';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import {
	collectProcedureLabelDeclarations,
	collectProcedureLabelReferences,
} from '../../flow/procedureLabels';
import type { VbaToken } from '../../lexer/tokenKinds';
import {
	type BodyNode,
	type ForBlockNode,
	type IfBlockNode,
	isLeafStatement,
	type ModuleNode,
	type ProcedureNode,
	type SelectBlockNode,
	type Span,
	type LeafStatementNode,
} from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { BareIdentifierContext } from '../../symbols/nameResolution';
import {
	type AnalyzeModuleOptions,
	procedureSymbolFor,
	type PushFn,
} from '../analysisContext';
import { reportRepeatedKeys, scanConditionalCompilationBranchOrder, sourceExpressionSyntaxProblem } from '../rules/shared';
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
	forEachProcedureBodyLine,
	forEachStatement,
	isInactiveNode,
	rawExpressionTokens,
	statementAndBranchSpans,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
	type ProcedureStatementVisitor,
} from '../walker';
import { isDecimalLineNumber, startsPhysicalLine } from '../../lexer/tokenHelpers';
import { isReservedIdentifier } from '../../lexer/keywordTable';

/** Index of the `)` matching the `(` at `open`, or -1 if unbalanced. */
/**
 * Rule: an `Exit Sub` / `Exit Function` / `Exit Property` must match the kind of
 * the procedure that encloses it (the three Property accessors all map to
 * `Property`). `Exit Do` / `Exit For` are loop exits and are ignored here.
 *
 * Per-statement rule: rides the shared procedure-statement walk (audit #0).
 */
export function checkExitStatements(
	source: string,
	push: PushFn,
): ProcedureStatementVisitor {
	return (member) => {
		// VBE special-cases Property Get: it accepts `Exit Function` and `Exit Sub`
		// in addition to `Exit Property` (oracle-verified). A Property Get is
		// internally value-returning, so `Exit Function` compiles there, and
		// `Exit Sub` is tolerated too. Property Let/Set and Sub/Function still
		// require the matching keyword, so only Property Get is exempt.
		if (member.procKind === 'PropertyGet') {
			return () => undefined;
		}
		const expected = expectedExitWord(member.procKind);
		const label = enclosingProcLabel(member.procKind);
		return (stmt) => {
			for (const span of statementAndBranchSpans(stmt)) {
				const hit = exitTarget(source, span);
				if (hit && hit.word !== expected) {
					push(
						'exitWrongProcedure',
						`'Exit ${hit.word}' is not valid inside a ${label}; use 'Exit ${expected}'.`,
						hit.span,
					);
				}
			}
		};
	};
}

/** Maps a procedure kind to the keyword its `Exit` statement must use. */
function expectedExitWord(kind: ProcedureNode['procKind']): string {
	if (kind === 'Sub') {
		return 'Sub';
	}
	if (kind === 'Function') {
		return 'Function';
	}
	return 'Property';
}

/** Human label for a procedure kind, for diagnostic messages. */
function enclosingProcLabel(kind: ProcedureNode['procKind']): string {
	if (kind === 'Sub') {
		return 'Sub';
	}
	if (kind === 'Function') {
		return 'Function';
	}
	return 'Property procedure';
}

/** If a statement is `Exit Sub|Function|Property`, returns the word and span. */
function exitTarget(
	source: string,
	span: Span,
): { word: string; span: Span } | undefined {
	const toks = statementTokensAfterLeadingLabel(source, span);
	if (toks.length < 2 || toks[0].rawText.toLowerCase() !== 'exit') {
		return undefined;
	}
	const w = toks[1].rawText.toLowerCase();
	let word: string;
	if (w === 'sub') {
		word = 'Sub';
	} else if (w === 'function') {
		word = 'Function';
	} else if (w === 'property') {
		word = 'Property';
	} else {
		return undefined; // Exit Do / Exit For etc.
	}
	return {
		word,
		span: { start: span.start + toks[0].start, end: span.start + toks[1].end },
	};
}

/**
 * Rule: procedure-local control-flow labels must exist in the same procedure.
 * This covers the deterministic VBE "Label not defined" cases without letting
 * labels leak across procedures or across inactive conditional-compilation code.
 */
export function checkUndefinedLabels(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		// Grouped rather than deduplicated by name: a label placed once per arm
		// of a `#If` chain has several declarations, and which of them can serve
		// a given reference depends on where that reference sits. Keeping only
		// the first would answer for the wrong arm.
		const declarations = new Map<string, Span[]>();
		for (const label of collectProcedureLabelDeclarations(source, member, activity)) {
			const spans = declarations.get(label.key);
			if (spans) {
				spans.push(label.span);
			} else {
				declarations.set(label.key, [label.span]);
			}
		}
		for (const ref of collectProcedureLabelReferences(source, member, activity)) {
			// A label in a different arm from the reference is not a target: the
			// build that compiles the `GoTo` does not compile that label
			// (github.com/WilliamSmithEdward/xlide_vscode/issues/58).
			const reachable = (declarations.get(ref.key) ?? []).some(
				(span) => !activity?.mutuallyExclusive(span, ref.span),
			);
			if (!reachable) {
				push(
					'undefinedLabel',
					`Label '${ref.text}' is not defined in procedure '${member.name}'.`,
					ref.span,
				);
			}
		}
	}
}

/**
 * The reserved words a line may start with before a colon without a syntax
 * error, because the VBE reads them as their own statement there: `End:`,
 * `Stop:`, `Close:`, `Do:` (Do without Loop), `Print:` and the like (issue
 * #272, measured in Excel 16.0). Every other reserved word is "Syntax error"
 * as a label. Rem starts a comment.
 */
const RESERVED_LINE_STARTS: ReadonlySet<string> = new Set([
	'close', 'end', 'resume', 'return', 'stop', 'doevents', 'do', 'else', 'endif', 'loop', 'next', 'wend', 'rem',
]);

/** The reserved words that, before a colon, are a statement the VBE refuses for another reason. */
const RESERVED_LINE_ERRORS: Readonly<Record<string, string>> = {
	print: 'Method not valid without suitable object',
	scale: 'Method not valid without suitable object',
	cdec: 'Argument not optional',
	date: 'Invalid use of property',
};

/**
 * Rule: a line label cannot be a reserved word (issue #272, measured in Excel
 * 16.0 for every reserved word): `GoTo Fix` and a line `Fix:` are "Syntax
 * error", where `GoTo Mid` and `Mid:` compile, since Mid is a library
 * function a label may shadow. A jump's target is checked after GoTo, GoSub,
 * On ... GoTo and Resume, `On Error GoTo 0` and `Resume Next` aside.
 */
export function checkReservedLabels(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const reserved = (tok: VbaToken | undefined): boolean => tok !== undefined && tok.kind !== 'integerLiteral' && isReservedIdentifier(tok.rawText);
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		// A line that starts `Word:`. Read from the source, since the parser
		// takes `Dim:` and `Const:` as declarations and splits `Fix:` at the
		// colon (issue #272).
		forEachProcedureBodyLine(source, member, (line) => {
			if (activity?.isInactive(line)) {
				return;
			}
			const label = /^([ \t]*)([A-Za-z][A-Za-z0-9_]*)[ \t]*:(?!=)/.exec(source.slice(line.start, line.end));
			const lower = label?.[2].toLowerCase();
			if (!label || !lower || !isReservedIdentifier(lower) || RESERVED_LINE_STARTS.has(lower)
				|| (line.start > 0 && /[ \t]_[ \t]*\r?\n$/.test(source.slice(Math.max(0, line.start - 64), line.start)))) {
				return;
			}
			const span = { start: line.start + label[1].length, end: line.start + label[1].length + label[2].length };
			push(
				'malformedStatement',
				RESERVED_LINE_ERRORS[lower]
					? `'${label[2]}:' is the statement ${label[2]}, not a line label. This is a VBE compile error: ${RESERVED_LINE_ERRORS[lower]}.`
					: `'${label[2]}' is a reserved word, so '${label[2]}:' cannot be a line label. This is a VBE compile error: Syntax error.`,
				span,
			);
		});
		forEachStatement(member.body, (stmt) => {
			const toks = statementTokens(source, stmt.span);
			for (let k = 0; k + 1 < toks.length; k++) {
				const word = tokenText(toks[k]);
				const jumps = word === 'goto' || word === 'gosub' || (word === 'resume' && tokenText(toks[k + 1]) !== 'next');
				if (!jumps) {
					continue;
				}
				// `On x GoTo A, B`: each target after the comma too.
				for (let t = k + 1; t < toks.length; t += 2) {
					if (reserved(toks[t])) {
						push(
							'malformedStatement',
							`'${toks[t].rawText}' is a reserved word, so it cannot name a line label to jump to. This is a VBE compile error: Syntax error.`,
							absoluteSpan(stmt.span, toks[t]),
						);
						break;
					}
					if ((word !== 'goto' && word !== 'gosub') || toks[t + 1]?.rawText !== ',') {
						break;
					}
				}
			}
		}, activity);
	}
}

/**
 * Rule: procedure-local labels must be unique within the same procedure. This
 * catches duplicate named labels and normalized decimal line labels.
 *
 * A label placed once in each arm of a `#If` chain is placed once in whatever
 * build the compiler makes, so it is not a repeat - the same reasoning the
 * duplicate declaration rules use, and the same `mutuallyExclusive` question
 * (github.com/WilliamSmithEdward/xlide_vscode/issues/58). An `On Error GoTo
 * Fail` with a per-platform `Fail:` handler is the shape that hit this.
 */
export function checkDuplicateLabels(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		const placed = new Map<string, Span[]>();
		for (const label of collectProcedureLabelDeclarations(source, member, activity)) {
			const earlier = placed.get(label.key);
			if (!earlier) {
				placed.set(label.key, [label.span]);
				continue;
			}
			const collides = earlier.some(
				(prior) => !activity?.mutuallyExclusive(prior, label.span),
			);
			earlier.push(label.span);
			if (collides) {
				push(
					'duplicateLabel',
					`Label '${label.text}' is already defined in procedure '${member.name}'.`,
					label.span,
				);
			}
		}
	}
}

/** The largest line number the VBE accepts, the top of the Long range. */
const MAX_LINE_NUMBER = 2147483647;

/**
 * Rule: a line number is 0 to 2147483647. `2147483648 x = 1` and `-1 x = 1`
 * are each "Syntax error" in the VBE (issue #210, measured in Excel 16.0).
 */
export function checkLineNumberRange(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		forEachStatement(member.body, (stmt) => {
			const toks = statementTokens(source, stmt.span);
			const first = toks[0];
			if (first?.kind === 'integerLiteral' && /^\d+$/.test(first.rawText) && Number(first.rawText) > MAX_LINE_NUMBER) {
				push(
					'invalidLineNumber',
					`Line number ${first.rawText} is past ${MAX_LINE_NUMBER}, the largest the VBE accepts. This is a VBE compile error: Syntax error.`,
					absoluteSpan(stmt.span, first),
				);
				return;
			}
			// `x = 1: 20 y = 2`, `10 L1: 20`: a line number after a colon, even in
			// a one-line If's tail (issue #230, measured in Excel 16.0).
			if (isDecimalLineNumber(first) && !startsPhysicalLine(source, stmt.span.start)) {
				push(
					'invalidLineNumber',
					`Line number ${first.rawText} is not at the start of its line, the only place one goes. This is a VBE compile error: Syntax error.`,
					absoluteSpan(stmt.span, first),
				);
				return;
			}
			// `-1 x = 1`: a negative number where a line number goes. A
			// statement never opens with a minus, so this is no expression.
			const number = toks[1];
			const next = toks[2];
			if (
				first?.rawText === '-' && number?.kind === 'integerLiteral' && /^\d+$/.test(number.rawText)
				&& (next?.kind === 'identifier' || next?.kind === 'keyword')
			) {
				push(
					'invalidLineNumber',
					`A line number cannot be negative: -${number.rawText}. This is a VBE compile error: Syntax error.`,
					{ start: absoluteSpan(stmt.span, first).start, end: absoluteSpan(stmt.span, number).end },
				);
			}
		}, activity);
	}
}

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
		`Next variable '${node.nextVariable}' does not match active For control variable '${node.controlVariable}'.`,
		node.nextVariableSpan,
	);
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
				`For Each control variable '${node.controlVariable}' must be Variant when the source is an array, but it is declared As ${shape.asType}.`,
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
		`For Each control variable '${node.controlVariable}' must be Variant or Object, but ${problem}.`,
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
			`For Each takes a variable, a member or a call after In, and ${what} is none of them. This is a VBE compile error: Syntax error.`,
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
		`For Each source '${sourceName}' must be a collection object or array, but ${problem}.`,
		node.sourceExpressionSpan,
	);
}

function forEachControlVariableTypeProblem(
	shape: DeclaredValueShape,
	opts: AnalyzeModuleOptions,
): string | undefined {
	if (shape.isArray) {
		return 'it is an array variable';
	}
	if (!shape.asType) {
		return undefined;
	}
	const resolved = resolveTypeName(shape.asType, {
		projectTypes: opts.projectTypes,
		model: opts.hostModel,
	});
	if (resolved?.kind === 'userType') {
		return `it is declared As user-defined Type '${shape.asType}'`;
	}
	if (resolved?.kind === 'enum') {
		return `it is declared As Enum '${shape.asType}'`;
	}
	if (resolved && resolved.kind !== 'primitive') {
		return undefined;
	}
	const normalized = normalizeType(shape.asType);
	if (!normalized || normalized === 'variant' || normalized === 'object') {
		return undefined;
	}
	if (isKnownScalarType(normalized)) {
		return `it is declared As ${shape.asType}`;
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
		return `it is declared As ${shape.asType}`;
	}
	if (resolved && resolved.kind !== 'primitive') {
		return undefined;
	}
	const normalized = normalizeType(shape.asType);
	if (!normalized || normalized === 'variant' || normalized === 'object') {
		return undefined;
	}
	if (isKnownScalarType(normalized)) {
		return `it is declared As ${shape.asType}`;
	}
	return undefined;
}

function simpleForEachSourceName(sourceExpression: string): string | undefined {
	const toks = rawExpressionTokens(sourceExpression);
	return toks.length === 1 ? tokenName(toks[0]) : undefined;
}

export function checkElseBranchOrder(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	checkConditionalCompilationElseBranchOrder(source, mod, push);
	checkIfBlockElseBranchOrder(source, mod, activity, push);
}

function checkConditionalCompilationElseBranchOrder(
	source: string,
	mod: ModuleNode,
	push: PushFn,
): void {
	for (const issue of scanConditionalCompilationBranchOrder(mod).issues) {
		if (issue.kind === 'elseifAfterElse') {
			push(
				'elseBranchOrder',
				"'#ElseIf' cannot appear after '#Else' in the same conditional-compilation block.",
				conditionalDirectiveKeywordSpan(source, issue.directive),
			);
		} else {
			push(
				'elseBranchOrder',
				"Only one '#Else' branch is allowed in a conditional-compilation block.",
				conditionalDirectiveKeywordSpan(source, issue.directive),
			);
		}
	}
}

function checkIfBlockElseBranchOrder(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure') {
			checkIfBlockElseBranchOrderInBody(source, member.body, activity, push);
		}
	}
}

function checkIfBlockElseBranchOrderInBody(
	source: string,
	body: BodyNode[],
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const node of body) {
		if (isInactiveNode(activity, node)) {
			continue;
		}
		if (node.kind === 'IfBlock') {
			checkSingleIfBlockElseBranchOrder(source, node, activity, push);
		}
		if ('body' in node && Array.isArray(node.body)) {
			checkIfBlockElseBranchOrderInBody(source, node.body, activity, push);
		}
	}
}

function checkSingleIfBlockElseBranchOrder(
	source: string,
	node: { body: BodyNode[] },
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	// `Else` clauses above the one under test that could be compiled beside it.
	// An `Else` supplied by one arm of a `#If` chain and an `ElseIf` from
	// another arm never appear in the same build, and each arm on its own is
	// ordered correctly (issues/58).
	const elsesAbove: Span[] = [];
	for (const child of node.body) {
		if (isInactiveNode(activity, child)) {
			continue;
		}
		if (child.kind !== 'Statement') {
			continue;
		}
		const toks = statementTokensAfterLeadingLabel(source, child.span);
		const first = toks[0];
		const word = first ? tokenText(first) : undefined;
		if (word !== 'elseif' && word !== 'else') {
			continue;
		}
		if (child.singleLineIfTail) {
			continue; // after a one-line If's colon: never a clause of this block
		}
		const after = elsesAbove.some(
			(prior) => !activity?.mutuallyExclusive(prior, child.span),
		);
		if (word === 'elseif') {
			if (after) {
				push(
					'elseBranchOrder',
					"'ElseIf' cannot appear after 'Else' in the same If block.",
					absoluteSpan(child.span, first),
				);
			}
			continue;
		}
		if (after) {
			push(
				'elseBranchOrder',
				"Only one 'Else' branch is allowed in an If block.",
				absoluteSpan(child.span, first),
			);
		}
		elsesAbove.push(child.span);
	}
}

function conditionalDirectiveKeywordSpan(
	source: string,
	directive: { span: Span },
): Span {
	const tokens = statementTokens(source, directive.span);
	const marker = tokens[0];
	const keyword = tokens[1];
	if (marker?.kind === 'directive' && keyword) {
		return {
			start: directive.span.start + marker.start,
			end: directive.span.start + keyword.end,
		};
	}
	return directive.span;
}

/**
 * Rule: a `Select Case` block may contain at most one `Case Else`. VBE rejects a
 * second `Case Else` (it reports the later one as "Case without Select Case").
 * MS-VBAL 5.4.2.10; oracle-verified `duplicate_case_else_compile`. Only the
 * block's own direct `Case Else` clauses are counted (nested Selects are handled
 * independently), and inactive-branch clauses are skipped (no false positive).
 */
export function checkDuplicateCaseElse(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		forEachSelectBlock(member.body, activity, (select) => {
			// Every `Case Else` shares one key, so they all compete. Only the
			// arms of one `#If` chain are alternatives; an undecidable branch
			// still counts, which is what a genuine repeat inside one arm needs.
			reportRepeatedKeys(select.body, activity, {
				keyOf: (node) => (isLeafStatement(node) && !activity?.isInactive(node.span)
					&& caseElseTokens(source, node.span) ? 'case else' : undefined),
				spanOf: (node) => node.span,
				report: (repeat) => {
					const hit = caseElseTokens(source, repeat.span)!;
					push(
						'duplicateCaseElse',
						"A 'Select Case' block can have only one 'Case Else'.",
						{
							start: absoluteSpan(repeat.span, hit.caseTok).start,
							end: absoluteSpan(repeat.span, hit.elseTok).end,
						},
					);
				},
			});
		});
	}
}

/** The `Case` and `Else` tokens of a `Case Else` clause, or undefined. */
function caseElseTokens(
	source: string,
	span: Span,
): { caseTok: VbaToken; elseTok: VbaToken } | undefined {
	const toks = statementTokensAfterLeadingLabel(source, span);
	const caseTok = toks[0];
	const elseTok = toks[1];
	if (!caseTok || !elseTok || tokenText(caseTok) !== 'case' || tokenText(elseTok) !== 'else') {
		return undefined;
	}
	return { caseTok, elseTok };
}

/** Visits every active `SelectBlock` in a body, descending into nested blocks. */
function forEachSelectBlock(
	body: BodyNode[],
	activity: ConditionalActivityTracker | undefined,
	visit: (select: SelectBlockNode) => void,
): void {
	for (const node of body) {
		if (isInactiveNode(activity, node)) {
			continue;
		}
		if (node.kind === 'SelectBlock') {
			visit(node);
		}
		if ('body' in node && Array.isArray((node as { body?: unknown }).body)) {
			forEachSelectBlock((node as { body: BodyNode[] }).body, activity, visit);
		}
	}
}

/**
 * Rule: an `Else` or `ElseIf` clause may only appear inside an `If` block. A
 * stray one (an `Else`/`ElseIf` with no opening `If ... Then` block) is a compile
 * error - VBE reports "Else without If". Oracle-verified
 * (`corpus_ctrl_if_004_compile`). The block-balance pass already covers a stray
 * `End If`, but `Else`/`ElseIf` are not block closers, so they need this check.
 * Legit clauses - which the parser places directly inside an `IfBlock` body - are
 * never flagged (no false positive).
 */
export function checkElseWithoutIf(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const visit = (body: BodyNode[], insideIfBlock: boolean): void => {
		// One-line Ifs on the current logical line still without an Else. Each
		// may take one `Else` after a colon (MS-VBAL 5.4.2.9), innermost first.
		let openIfs = 0;
		for (const node of body) {
			if (isInactiveNode(activity, node)) {
				continue;
			}
			if (isLeafStatement(node)) {
				const toks = statementTokensAfterLeadingLabel(source, node.span);
				const first = toks[0];
				const word = first ? tokenText(first) : '';
				const elseTail = node.singleLineIfTail && word === 'else' && openIfs > 0;
				openIfs = Math.max(0, (node.singleLineIfTail ? openIfs : 0) + ifsMinusElses(toks));
				if (elseTail) {
					continue; // `If a Then b = 1: Else c = 2`
				}
				if (insideIfBlock && !node.singleLineIfTail) {
					continue; // a legit Else/ElseIf header inside its If block
				}
				if (word === 'else' || word === 'elseif') {
					push(
						'elseWithoutIf',
						`'${first!.rawText}' can only appear inside an 'If' block.`,
						absoluteSpan(node.span, first!),
					);
				}
				continue;
			}
			if ('body' in node && Array.isArray((node as { body?: unknown }).body)) {
				visit((node as { body: BodyNode[] }).body, node.kind === 'IfBlock');
			}
		}
	};
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure') {
			visit(member.body, false);
		}
	}
}

/**
 * `If` keyword tokens minus `Else` ones: the one-line Ifs a statement leaves
 * open. `End If` and member names (`obj.If`, `rs!Else`) are neither.
 */
function ifsMinusElses(toks: readonly VbaToken[]): number {
	let open = 0;
	for (let i = 0; i < toks.length; i++) {
		const prev = toks[i - 1];
		if (prev && (prev.rawText === '.' || prev.rawText === '!')) {
			continue;
		}
		const word = toks[i].kind === 'keyword' ? tokenText(toks[i]) : '';
		if (word === 'if' && tokenText(prev) !== 'end') {
			open += 1;
		} else if (word === 'else') {
			open -= 1;
		}
	}
	return open;
}

/**
 * Rule family on malformed leaf statements, both oracle-verified:
 *  - `invalid-assignment-target`: a statement of the form `<literal> = ...`
 *    (e.g. `1 = x`) - you cannot assign to a literal ("Syntax error";
 *    `corpus_bad_005_compile`). A line number is never directly followed by `=`,
 *    so this does not collide with line-numbered statements.
 *  - `open-missing-for`: an `Open` statement whose mode word stands without
 *    `For` ("Expected: For"; `corpus_edges_005_malformed_open_compile`) or that
 *    has no `As` clause. `For mode` itself is optional (issue #97).
 */
export function checkMalformedStatements(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		forEachStatement(
			member.body,
			(stmt) => {
				const toks = statementTokens(source, stmt.span);
				const first = toks[0];
				const second = toks[1];
				if (!first) {
					return;
				}
				if (
					second?.rawText === '=' &&
					(first.kind === 'integerLiteral' ||
						first.kind === 'floatLiteral' ||
						first.kind === 'stringLiteral')
				) {
					push(
						'invalidAssignmentTarget',
						'Cannot assign to a literal value.',
						absoluteSpan(stmt.span, first),
					);
				}
				if (tokenText(first) === 'open') {
					const problem = malformedOpenStatement(toks);
					if (problem) {
						push('openMissingForMode', problem, absoluteSpan(stmt.span, first));
					}
				}
			},
			activity,
		);
	}
}

/** The words the mode clause of an Open statement is made of. */
const OPEN_MODE_WORDS: ReadonlySet<string> = new Set(['input', 'output', 'append', 'binary', 'random']);

/**
 * Why an `Open` statement will not compile, or undefined when it will.
 *
 * `For mode` is OPTIONAL: `Open path As #f` opens the file for Random access,
 * and `Open path Access Read As #f` compiles too (issue #97; both run in
 * Excel 16.0). What the VBE refuses is a mode word standing without its `For`
 * ("Expected: For", oracle case corpus_edges_005_malformed_open_compile) and a
 * statement with no `As` clause at all ("Syntax error": `Open path` and
 * `Open path Len = 4`, measured 2026-09-26).
 */
function malformedOpenStatement(toks: readonly VbaToken[]): string | undefined {
	let sawAs = false;
	for (let i = 1; i < toks.length; i++) {
		const word = tokenText(toks[i]);
		if (word === 'as') {
			sawAs = true;
			continue;
		}
		if (i > 1 && OPEN_MODE_WORDS.has(word) && tokenText(toks[i - 1]) !== 'for') {
			// Output, Append, Random and Binary are contextual words a variable
			// may be named, so a mode word is one only where the grammar puts
			// it: after the path expression and before what follows the mode
			// (`Open path Output #1`, `Open path Output As #1`).
			const prev = toks[i - 1];
			const next = tokenText(toks[i + 1]);
			const endsOperand = prev.kind !== 'operator' && prev.rawText !== '(' && prev.rawText !== ',' && prev.rawText !== '.' && prev.rawText !== '!';
			const startsClause = next === '' || next === 'as' || next === 'access' || next === 'lock'
				|| next === 'shared' || next === '#';
			if (endsOperand && startsClause) {
				return `An 'Open' statement's mode '${toks[i].rawText}' must follow 'For'.`;
			}
		}
	}
	return sawAs ? undefined : "An 'Open' statement requires an 'As #filenumber' clause.";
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
					`Unexpected '${tok.rawText}' in the If condition.`,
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
				"If statement is missing 'Then'.",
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
				"'Case' can only appear inside a 'Select Case' block.",
				absoluteSpan(span, first),
			);
		}

		if (first.rawText === '.' && ctx.withDepth === 0) {
			push(
				'memberAccessOutsideWith',
				"A statement that starts with '.' must be inside a With block.",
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
						"Invalid or unqualified reference: '.' member access must be inside a With block.",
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
				"Incomplete member access: type a member name after '.'.",
				absoluteSpan(span, first),
			);
		}

		if (w0 === 'exit') {
			const target = toks[1];
			const targetWord = tokenText(target);
			if (target && targetWord === 'for' && ctx.forDepth === 0) {
				push(
					'exitOutsideBlock',
					"'Exit For' can only appear inside a For loop.",
					exitPhraseSpan(span, first, target),
				);
			} else if (target && targetWord === 'do' && ctx.doDepth === 0) {
				push(
					'exitOutsideBlock',
					"'Exit Do' can only appear inside a Do loop.",
					exitPhraseSpan(span, first, target),
				);
			}
		}
	}
}

function exitPhraseSpan(base: Span, first: VbaToken, target: VbaToken): Span {
	return { start: base.start + first.start, end: base.start + target.end };
}
