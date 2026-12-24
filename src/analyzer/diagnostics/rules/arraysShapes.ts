// Array shape tracking: fixed arrays, ReDim shapes, Array()/Split()/Filter()/Range value shapes, and element operands.

import { columnToIndex as columnNumber } from '../../../vba/excelAddress';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import {
	evaluateIntegerConstantExpression,
	parseVbaIntegerLiteral
} from '../../constants/integerConstantExpression';
import { jumpTargetLabelDeclaration } from '../../flow/procedureLabels';
import { topLevelEqualsIndex } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import { MAX_EXPRESSION_DEPTH } from '../../parser/expressionLimits';
import type {
	BodyNode,
	LeafStatementNode,
	ProcedureNode,
	Span
} from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import {
	procedureSymbolFor
} from '../analysisContext';
import { walkEnteringBlocks } from '../dataflow';
import { foldStringExpression,moduleCompare,type ModuleCompare } from '../knownStringCalls';
import { straightLineAssignments,type ReachingAssignments } from '../straightLineValues';
import {
	knownLocalLiteralValuesAt,
	normalizeType,
	stringConstantsInScope,
	stringLiteralValue,
	withKnownLocals
} from '../typeInference';
import {
	bareAssignmentTarget,
	forEachStatement,
	forEachVariableGroup,
	isInactiveNode,
	matchParenFrom,
	rawExpressionTokens,
	statementAndBranchSpans,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText
} from '../walker';

import {
	comparableArrayBoundKey,
	redimStatementTargets,
	splitTopLevelTokenGroups
} from './arraysTokens';

/** One dimension of an array whose bounds the code fixes. */
export interface ArrayDimensionBound {
	lower: number;
	upper: number;
	/** False when the lower bound came from Option Base rather than the text. */
	explicitLower: boolean;
}

/** An array whose every dimension's bounds are known from the text. */
export interface FixedArrayBound {
	name: string;
	dims: ArrayDimensionBound[];
	/** Where the bounds came from, for the message: 'Dim', 'Array(...)', 'Split(...)', 'Range(...).Value'. */
	origin: string;
	/** The arrays its elements hold, by position, where Array(...) of Array(...) built it. */
	elements?: ReadonlyArray<FixedArrayBound | undefined>;
	/** The literal each element holds, by position, where it is known (issue #260). */
	values?: ReadonlyArray<string | number | undefined>;
}

/** The String a name holds at the statement being read, or undefined (issue #260). */
export type StringValueOf = (tok: VbaToken) => string | undefined;

/** A subscript the array cannot take; a count the compiler refuses has its own rule. */
export interface SubscriptHit {
	span: Span;
	message: string;
	rule?: 'wrongNumberOfDimensions';
}

/**
 * Parses the single-dimension literal bounds of a fixed-size array declaration.
 * Returns undefined unless the declaration has exactly one dimension whose upper
 * bound folds to a literal integer (statically known). The lower bound is
 * reported only for an explicit literal `lower To upper` form; a single-bound
 * `Dim a(n)` leaves the lower bound Option-Base-dependent (0 or 1).
 */
/**
 * Parses the literal bounds of a fixed-size array declaration, one entry per
 * dimension. Undefined unless every dimension's upper bound (and any explicit
 * lower bound) folds to a literal integer. A dimension with no `To` takes
 * Option Base as its lower bound (issue #120: `Option Base 1` then `Dim a(3)`
 * refuses `a(0)`).
 */
export function parseFixedArrayBoundsForDecl(
	source: string,
	decl: { span: Span },
	optionBase: number,
): ArrayDimensionBound[] | undefined {
	const toks = statementTokens(source, decl.span);
	const open = toks.findIndex((tok) => tok.rawText === '(');
	if (open < 0) {
		return undefined;
	}
	const close = matchParenFrom(toks, open);
	if (close < 0) {
		return undefined;
	}
	return literalDimensions(toks.slice(open + 1, close), optionBase);
}

/** The bounds a parenthesised bounds list states, `2, 1 To 3`, when every one is a literal. */
export function literalDimensions(inner: readonly VbaToken[], optionBase: number): ArrayDimensionBound[] | undefined {
	const dims = splitTopLevelTokenGroups(inner, ',')
		.map((part) => part.filter((tok) => tok.kind !== 'comment'))
		.filter((dimTokens) => dimTokens.length > 0);
	if (dims.length === 0) {
		return undefined;
	}
	const out: ArrayDimensionBound[] = [];
	for (const dim of dims) {
		const bound = comparableArrayBoundKey(dim);
		if (bound.upperValue === undefined) {
			return undefined; // a Const or variable bound is not statically known
		}
		const hasTo = dim.some((tok) => tokenText(tok) === 'to');
		if (hasTo && bound.lowerValue === undefined) {
			return undefined;
		}
		out.push({
			lower: bound.lowerValue ?? optionBase,
			upper: bound.upperValue,
			explicitLower: bound.lowerValue !== undefined,
		});
	}
	return out;
}

/** A procedure's local fixed arrays whose bounds are literals, by lowercased name. */
export function localFixedArrays(
	source: string,
	proc: ProcedureNode,
	activity: ConditionalActivityTracker | undefined,
	optionBase: number,
): Map<string, FixedArrayBound> {
	return localFixedArrayDeclarationsForBody(source, proc.body, activity, optionBase);
}

/** Local, statically-bounded fixed arrays in a procedure body. */
export function localFixedArrayDeclarationsForBody(
	source: string,
	body: readonly BodyNode[],
	activity: ConditionalActivityTracker | undefined,
	optionBase: number,
): Map<string, FixedArrayBound> {
	const out = new Map<string, FixedArrayBound>();
	forEachVariableGroup(body as BodyNode[], (group) => {
		if (group.isConst) {
			return;
		}
		for (const decl of group.declarations) {
			if (!decl.isArray || !decl.arrayBounds) {
				continue; // dynamic arrays take their bounds from ReDim or a value
			}
			const lower = decl.name.toLowerCase();
			if (out.has(lower)) {
				continue;
			}
			const dims = parseFixedArrayBoundsForDecl(source, decl, optionBase);
			if (dims) {
				out.set(lower, { name: decl.name, dims, origin: 'Dim' });
			}
		}
	}, activity);
	return out;
}

/**
 * Dynamic-array and Variant locals whose bounds a value fixes (issue #120):
 * the local's ONLY assignment is `Array(...)`, `VBA.Array(...)`,
 * `Split(literal, literal[, limit])` or `Range("A1:B2").Value`, and nothing
 * else touches it (no ReDim, Erase, whole pass to a call, or Set).
 *
 *  - `Array(a, b)` is based at Option Base; `VBA.Array` ignores Option Base and
 *    is based at 0 (both measured in Excel 16.0).
 *  - `Array()` has UBound -1: every index is out of range.
 *  - `Split` is always 0-based and yields one part per delimiter plus one;
 *    Split("abc", ",") is one element, Split("a,b", ",") two. Split("") is
 *    empty, UBound -1, like `Array()` (issue #181).
 *  - A Range's `.Value` over a multi-cell address literal is a 1-based
 *    two-dimensional array of the address's rows and columns.
 */
export function knownArrayShapes(
	source: string,
	body: readonly BodyNode[],
	symbols: ReturnType<typeof buildModuleSymbols>,
	proc: ProcedureNode,
	activity: ConditionalActivityTracker | undefined,
	optionBase: number,
): Map<string, FixedArrayBound> {
	const candidates = arrayValueLocals(symbols, proc);
	if (candidates.size === 0) {
		return new Map();
	}
	const stringsAt = stringValuesAt(source, symbols, proc, activity);
	const compare = moduleCompare(source);
	const assignments = new Map<string, FixedArrayBound[]>();
	const spoiled = new Set<string>();
	const spoil = (lower: string | undefined): void => {
		if (lower && candidates.has(lower)) {
			spoiled.add(lower);
		}
	};
	forEachStatement(body as BodyNode[], (stmt) => {
		for (const span of statementAndBranchSpans(stmt)) {
			const toks = statementTokensAfterLeadingLabel(source, span);
			const head = tokenText(toks[0]);
			const bare = bareAssignmentTarget(source, span);
			if (bare) {
				const lower = bare.name.toLowerCase();
				if (!candidates.has(lower)) {
					continue;
				}
				const shape = arrayValueShape(bare.valueTokens, bare.name, optionBase, stringsAt(stmt), compare);
				if (!shape) {
					spoil(lower);
				} else {
					const list = assignments.get(lower) ?? [];
					list.push(shape);
					assignments.set(lower, list);
				}
				continue;
			}
			if (head === 'redim' || head === 'erase' || head === 'set' || head === 'input' || head === 'get' || head === 'line') {
				for (const tok of toks) {
					spoil(tokenName(tok)?.toLowerCase());
				}
				continue;
			}
			// Passed whole to a call: `Fill v`, `Fill(v)`, `x = Fill(v)`.
			for (let i = 0; i < toks.length; i++) {
				const name = tokenName(toks[i])?.toLowerCase();
				if (!name || !candidates.has(name)) {
					continue;
				}
				const prev = toks[i - 1];
				const next = toks[i + 1];
				if (next?.rawText === '(') {
					continue; // an index, not a whole pass
				}
				const opensSlot = prev === undefined || prev.rawText === '(' || prev.rawText === ',' || prev.kind === 'identifier' || prev.kind === 'keyword';
				const closesSlot = next === undefined || next.rawText === ')' || next.rawText === ',' || next.rawText === ':' || next.kind === 'comment';
				if (opensSlot && closesSlot && prev?.kind !== 'operator' && next?.kind !== 'operator' && tokenText(prev) !== 'in') {
					spoil(name);
				}
			}
		}
	}, activity);
	const out = new Map<string, FixedArrayBound>();
	for (const [lower, shapes] of assignments) {
		if (!spoiled.has(lower) && shapes.length === 1) {
			out.set(lower, shapes[0]);
		}
	}
	return out;
}

/**
 * What a String local or a String Const holds as each statement starts, for
 * the text and delimiter of `Split(s, d)` and the match of `Filter` (issue
 * #260). A local is read where the array is built, not where it is indexed.
 */
export function stringValuesAt(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	proc: ProcedureNode,
	activity: ConditionalActivityTracker | undefined,
): (stmt: BodyNode) => StringValueOf {
	let valuesAt: ReturnType<typeof knownLocalLiteralValuesAt> | undefined;
	let consts: ReadonlyMap<string, string> | undefined;
	return (stmt) => (tok) => {
		const lower = tokenName(tok)?.toLowerCase();
		if (!lower) {
			return undefined;
		}
		valuesAt ??= knownLocalLiteralValuesAt(source, proc, symbols, activity);
		const local = valuesAt(stmt).get(lower);
		if (local) {
			return local.kind === 'string' && !local.contentMutated ? (local.value as string) : undefined;
		}
		return (consts ??= stringConstantsInScope(symbols, proc)).get(lower);
	};
}

/** The dynamic-array and Variant locals a value can give bounds to, lowercased to declared name. */
function arrayValueLocals(symbols: ReturnType<typeof buildModuleSymbols>, proc: ProcedureNode): Map<string, string> {
	const out = new Map<string, string>();
	for (const child of procedureSymbolFor(symbols, proc)?.children ?? []) {
		if (child.kind !== 'localVariable' || child.visibility === 'Static') {
			continue;
		}
		const type = normalizeType(child.asType);
		if (child.isArray ? child.arrayBounds === undefined : (type === undefined || type === 'variant')) {
			out.set(child.name.toLowerCase(), child.name);
		}
	}
	return out;
}

/**
 * {@link knownArrayShapes} at each statement (issue #180). Where the last
 * assignment to reach a statement in a straight line builds an array, the
 * statement sees its bounds, though the local is assigned again elsewhere:
 * `v = Array(1, 2): Debug.Print v(2): v = Array(1, 2, 3)` reads past the end.
 * Where it reaches with any other value, the local is not known to be an
 * array there.
 */
export function knownArrayShapesAt(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	proc: ProcedureNode,
	activity: ConditionalActivityTracker | undefined,
	optionBase: number,
): (stmt: BodyNode) => ReadonlyMap<string, FixedArrayBound> {
	const whole = knownArrayShapes(source, proc.body, symbols, proc, activity, optionBase);
	const compare = moduleCompare(source);
	const locals = arrayValueLocals(symbols, proc);
	const reaching = locals.size === 0 ? new Map() : straightLineAssignments(source, proc.body, activity);
	// Each assignment's shape, built with the Strings its own statement sees
	// and keyed by its first value token, which the reaching value shares.
	const built = new Map<VbaToken, FixedArrayBound | undefined>();
	if (locals.size > 0) {
		const stringsAt = stringValuesAt(source, symbols, proc, activity);
		forEachStatement(proc.body as BodyNode[], (stmt) => {
			const bare = bareAssignmentTarget(source, stmt.span);
			const first = bare?.valueTokens.find((tok) => tok.kind !== 'comment');
			if (bare && first && locals.has(bare.name.toLowerCase())) {
				built.set(first, arrayValueShape(bare.valueTokens, locals.get(bare.name.toLowerCase())!, optionBase, stringsAt(stmt), compare));
			}
		}, activity);
	}
	const results = new Map<ReachingAssignments, ReadonlyMap<string, FixedArrayBound>>();
	return (stmt) => {
		const assignments = reaching.get(stmt);
		if (!assignments) {
			return whole;
		}
		let result = results.get(assignments);
		if (!result) {
			const next = new Map(whole);
			for (const lower of locals.keys()) {
				if (!assignments.has(lower)) {
					next.delete(lower);
				}
			}
			for (const [lower, value] of assignments) {
				if (!locals.has(lower)) {
					continue;
				}
				const shape = built.has(value[0]) ? built.get(value[0]) : arrayValueShape(value, locals.get(lower)!, optionBase, undefined, compare);
				if (shape) {
					next.set(lower, shape);
				} else {
					next.delete(lower);
				}
			}
			result = next;
			results.set(assignments, result);
		}
		return result;
	};
}

/**
 * The bounds the last `ReDim` gave a dynamic array or Variant local, at each
 * statement it reaches (issue #238): `ReDim a(3)` then `a(7)` is error 9.
 * A ReDim whose bounds are not literals, any other whole mention of the name
 * (`Erase a`, `a = b`, `Fill a`), a ReDim inside a single-line If, and a
 * label or GoSub end what is known. Blocks are entered as issue #237 enters
 * them.
 */
export function redimShapesAt(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	proc: ProcedureNode,
	activity: ConditionalActivityTracker | undefined,
	optionBase: number,
): Map<LeafStatementNode, ReadonlyMap<string, FixedArrayBound>> {
	const out = new Map<LeafStatementNode, ReadonlyMap<string, FixedArrayBound>>();
	const locals = arrayValueLocals(symbols, proc);
	if (locals.size === 0) {
		return out;
	}
	let shapes = new Map<string, FixedArrayBound>();
	// Only output maps and branch snapshots need copying before mutation.
	const retained = new WeakSet<Map<string, FixedArrayBound>>();
	const changed = (): void => {
		if (retained.has(shapes)) {
			shapes = new Map(shapes);
		}
	};
	const forget = (names: Iterable<string>): void => {
		let copied = false;
		for (const lower of names) {
			if (shapes.has(lower)) {
				if (!copied) {
					changed();
					copied = true;
				}
				shapes.delete(lower);
			}
		}
	};
	// A bound computed from what is known: `n = 2 + 1: ReDim a(n)`,
	// `ReDim a(Len(s) - 1)` with s known, `ReDim a(UBound(b))` with b a fixed
	// local array (issue #350, measured in Excel 16.0).
	let valuesAt: ReturnType<typeof knownLocalLiteralValuesAt> | undefined;
	let fixedLocals: Map<string, FixedArrayBound> | undefined;
	const computedValue = (node: LeafStatementNode, toks: readonly VbaToken[]): number | undefined => {
		const known = (valuesAt ??= knownLocalLiteralValuesAt(source, proc, symbols, activity))(node);
		const parts: string[] = [];
		for (let i = 0; i < toks.length; i++) {
			const word = tokenText(toks[i]);
			const close = toks[i + 1]?.rawText === '(' ? matchParenFrom(toks, i + 1) : -1;
			const arg = close === i + 3 ? tokenName(toks[i + 2])?.toLowerCase() : undefined;
			if (arg && (word === 'len' || word === 'ubound' || word === 'lbound')) {
				const held = known.get(arg);
				const dim = word === 'len' ? undefined : (fixedLocals ??= localFixedArrays(source, proc, activity, optionBase)).get(arg)?.dims[0];
				const value = word === 'len' ? (held?.kind === 'string' ? (held.value as string).length : undefined) : word === 'ubound' ? dim?.upper : dim?.lower;
				if (value === undefined) {
					return undefined;
				}
				parts.push(String(value));
				i = close;
				continue;
			}
			parts.push(toks[i].rawText);
		}
		return evaluateIntegerConstantExpression(parts.join(' '), withKnownLocals({ get: () => undefined }, known));
	};
	const computedDimension = (node: LeafStatementNode, span: Span): ArrayDimensionBound | undefined => {
		const toks = rawExpressionTokens(source.slice(span.start, span.end));
		const to = toks.findIndex((tok) => tokenText(tok) === 'to');
		const upper = computedValue(node, to < 0 ? toks : toks.slice(to + 1));
		const lowerValue = to < 0 ? undefined : computedValue(node, toks.slice(0, to));
		return upper === undefined || (to >= 0 && lowerValue === undefined) ? undefined : { lower: lowerValue ?? optionBase, upper, explicitLower: to >= 0 };
	};
	const visit = (node: BodyNode): void => {
		if (!isLeafStatement(node)) {
			return;
		}
		if (jumpTargetLabelDeclaration(source, node.span)) {
			forget([...shapes.keys()]);
		}
		const toks = statementTokensAfterLeadingLabel(source, node.span);
		// A ReDim's bounds are not subscripts: `ReDim Preserve a(5)` reads no a(5).
		if (shapes.size > 0 && !toks.some((tok) => tokenText(tok) === 'redim')) {
			retained.add(shapes);
			out.set(node, shapes);
		}
		if (tokenText(toks[0]) === 'gosub') {
			forget([...shapes.keys()]);
			return;
		}
		// A ReDim a single-line If runs may not run: it only ends what is known.
		const conditional = node.singleLineIfTail === true || (node.kind === 'Statement' && node.singleLineIfBranches !== undefined);
		const redims = conditional ? [] : redimStatementTargets(source, node.span);
		const reshaped = new Set(redims.map((target) => target.name.toLowerCase()));
		forget([...shapeTouches(source, node)].filter((lower) => !reshaped.has(lower)));
		for (const target of redims) {
			const lower = target.name.toLowerCase();
			const name = locals.get(lower);
			const dims = target.dimensions.map((dim): ArrayDimensionBound | undefined => {
				if (dim.upperValue !== undefined && (dim.lowerKey === undefined || dim.lowerValue !== undefined)) {
					return { lower: dim.lowerValue ?? optionBase, upper: dim.upperValue, explicitLower: dim.lowerValue !== undefined };
				}
				return computedDimension(node, dim.span);
			});
			changed();
			if (name && dims.length > 0 && dims.every((dim) => dim !== undefined)) {
				shapes.set(lower, { name, dims: dims as ArrayDimensionBound[], origin: 'ReDim' });
			} else {
				shapes.delete(lower);
			}
		}
	};
	walkEnteringBlocks(source, proc.body, (node) => isInactiveNode(activity, node), visit, {
		snapshot: () => {
			retained.add(shapes);
			return shapes;
		},
		restore: (saved) => {
			shapes = saved;
			retained.add(saved);
		},
		forget,
		touches: (stmt) => shapeTouches(source, stmt),
	});
	return out;
}

/**
 * The names a statement may reshape: every name in a ReDim, and a name used
 * whole rather than indexed, as `Erase a` and `Fill a` use it. `a(1) = 2`
 * leaves a's bounds alone.
 */
function shapeTouches(source: string, stmt: LeafStatementNode): Set<string> {
	const toks = statementTokensAfterLeadingLabel(source, stmt.span);
	const redim = toks.some((tok) => tokenText(tok) === 'redim');
	const out = new Set<string>();
	for (let i = 0; i < toks.length; i++) {
		const lower = tokenName(toks[i])?.toLowerCase();
		if (!lower || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!') {
			continue;
		}
		if (redim || toks[i + 1]?.rawText !== '(') {
			out.add(lower);
		}
	}
	return out;
}

/**
 * The bounds of the array `Array(...)`, `Split(...)`, `Filter(...)` or
 * `Range(...).Value` builds, or undefined. `strings` gives the String a name
 * holds where the value is read, so `Split(s, ",")` is known when s is
 * (issue #260).
 */
export function arrayValueShape(valueTokens: readonly VbaToken[], name: string, optionBase: number, strings?: StringValueOf, compare?: ModuleCompare): FixedArrayBound | undefined {
	return arrayValueShapeAtDepth(valueTokens, name, optionBase, strings, compare, 0);
}

function arrayValueShapeAtDepth(valueTokens: readonly VbaToken[], name: string, optionBase: number, strings: StringValueOf | undefined, compare: ModuleCompare | undefined, nesting: number): FixedArrayBound | undefined {
	if (nesting >= MAX_EXPRESSION_DEPTH) { return undefined; }
	const toks = valueTokens.filter((tok) => tok.kind !== 'comment');
	if (toks.length === 0) {
		return undefined;
	}
	let index = 0;
	let vbaQualified = false;
	if (tokenText(toks[0]) === 'vba' && toks[1]?.rawText === '.') {
		vbaQualified = true;
		index = 2;
	}
	const callee = tokenText(toks[index]);
	if ((callee === 'array' || callee === 'split' || callee === 'filter') && toks[index + 1]?.rawText === '(') {
		const close = matchParenFrom(toks, index + 1);
		if (close !== toks.length - 1) {
			return undefined;
		}
		const inner = toks.slice(index + 2, close);
		if (callee === 'array') {
			const groups = inner.length === 0 ? [] : splitTopLevelTokenGroups(inner, ',');
			const lower = vbaQualified ? 0 : optionBase;
			const elements = groups.map((group) => arrayValueShapeAtDepth(group, name, optionBase, strings, compare, nesting + 1));
			const values = groups.map((group) => literalElementValue(group));
			return {
				name,
				dims: [{ lower, upper: lower + groups.length - 1, explicitLower: true }],
				origin: vbaQualified ? 'VBA.Array(...)' : 'Array(...)',
				...(elements.some((element) => element !== undefined) ? { elements } : {}),
				...(values.some((value) => value !== undefined) ? { values } : {}),
			};
		}
		const args = splitTopLevelTokenGroups(inner, ',');
		if (callee === 'filter') {
			return filterShape(args, name, optionBase, strings, compare, nesting);
		}
		if (args.length < 1 || args.length > 4) {
			return undefined;
		}
		const text = stringArgument(args[0], strings);
		const delimiter = args.length >= 2 && args[1].length > 0 ? stringArgument(args[1], strings) : ' ';
		// Limit -1 keeps every part, 0 none, n at most n; any other
		// negative is error 5, which this leaves alone.
		const limit = args.length >= 3 && args[2].length > 0 ? signedIntegerArgument(args[2]) : -1;
		// An empty delimiter splits nothing: the whole text is the one element
		// (issue #685, measured in Excel 16.0: `Split("a,b", "")(1)` raises 9, and
		// `Split("", "")(0)` is "").
		if (text !== undefined && delimiter === '' && limit !== undefined && limit >= -1) {
			const parts = limit === 0 ? [] : [text];
			return { name, dims: [{ lower: 0, upper: parts.length - 1, explicitLower: true }], origin: 'Split(...)', ...(parts.length > 0 ? { values: parts } : {}) };
		}
		const textCompare = args.length === 4 ? compareArgument(args[3]) : defaultCompare(compare, delimiter);
		if (text === undefined || delimiter === undefined || delimiter.length === 0 || limit === undefined || limit < -1 || textCompare === undefined) {
			return undefined;
		}
		const values = text.length === 0 || limit === 0 ? [] : splitParts(text, delimiter, limit, textCompare);
		if (!values) {
			return undefined;
		}
		return {
			name,
			dims: [{ lower: 0, upper: values.length - 1, explicitLower: true }],
			origin: 'Split(...)',
			...(values.length > 0 ? { values } : {}),
		};
	}
	// `Range("A1:B2").Value` and `Worksheets(1).Range("A1:B2").Value`; Value2 too (issue #278).
	const block = rangeValueBlock(toks);
	if (block && (block.rows > 1 || block.cols > 1)) {
		return {
			name,
			dims: [{ lower: 1, upper: block.rows, explicitLower: true }, { lower: 1, upper: block.cols, explicitLower: true }],
			origin: 'Range(...).Value',
		};
	}
	// `Application.Transpose(Range("A1:A3").Value)`: one column becomes a
	// 1-D array from 1, a row or a block a 2-D one turned over (issue #278,
	// measured in Excel 16.0).
	const transposed = transposeArgument(toks);
	const inner = transposed ? rangeValueBlock(transposed) : undefined;
	if (inner && (inner.rows > 1 || inner.cols > 1)) {
		return {
			name,
			dims: inner.cols === 1
				? [{ lower: 1, upper: inner.rows, explicitLower: true }]
				: [{ lower: 1, upper: inner.cols, explicitLower: true }, { lower: 1, upper: inner.rows, explicitLower: true }],
			origin: 'Transpose(...)',
		};
	}
	return undefined;
}

/** Finds the `(` matching the `)` at `close` in a single O(N) backward scan. */
function matchParenBackward(toks: readonly VbaToken[], close: number): number {
	let depth = 0;
	for (let i = close; i >= 0; i--) {
		const raw = toks[i].rawText;
		if (raw === ')') {
			depth++;
		} else if (raw === '(') {
			depth--;
			if (depth === 0) {
				return i;
			}
		}
	}
	return -1;
}

/** The rows and columns of a literal `[...]Range("A1:B2").Value` or `.Value2`, the whole of `toks`. */
export function rangeValueBlock(toks: readonly VbaToken[]): { rows: number; cols: number } | undefined {
	const member = tokenText(toks[toks.length - 1]);
	if ((member !== 'value' && member !== 'value2') || toks[toks.length - 2]?.rawText !== '.' || toks[toks.length - 3]?.rawText !== ')') {
		return undefined;
	}
	const close = toks.length - 3;
	const open = close - 2;
	if (open <= 0 || toks[open]?.rawText !== '(' || tokenText(toks[open - 1]) !== 'range' || toks[open + 1].kind !== 'stringLiteral') {
		return undefined;
	}
	const text = toks[open + 1].rawText.slice(1, -1);
	const address = /^([A-Za-z]{1,3})(\d+)(?::([A-Za-z]{1,3})(\d+))?$/.exec(text);
	if (!address) {
		return undefined;
	}
	const rows = Math.abs(Number(address[4] ?? address[2]) - Number(address[2])) + 1;
	const cols = Math.abs(columnNumber(address[3] ?? address[1]) - columnNumber(address[1])) + 1;
	return { rows, cols };
}

/**
 * Whether `toks` read one cell's value: `Range("A1")`, `Cells(1, 2)`, either
 * with `.Value` or `.Value2`, after any receiver (issue #278).
 */
export function singleCellValue(toks: readonly VbaToken[]): boolean {
	const member = tokenText(toks[toks.length - 1]);
	const end = (member === 'value' || member === 'value2') && toks[toks.length - 2]?.rawText === '.' ? toks.length - 3 : toks.length - 1;
	if (toks[end]?.rawText !== ')') {
		return false;
	}
	const open = matchParenBackward(toks, end);
	const callee = open > 0 ? tokenText(toks[open - 1]) : '';
	if (open <= 0 || (open > 1 && toks[open - 2]?.rawText !== '.')) {
		return false;
	}
	const args = splitTopLevelTokenGroups(toks.slice(open + 1, end), ',');
	if (callee === 'range') {
		const block = args.length === 1 && args[0].length === 1 && args[0][0].kind === 'stringLiteral'
			? /^([A-Za-z]{1,3})(\d+)(?::([A-Za-z]{1,3})(\d+))?$/.exec(args[0][0].rawText.slice(1, -1))
			: undefined;
		return block !== undefined && block !== null && (block[3] === undefined || (block[3].toLowerCase() === block[1].toLowerCase() && block[4] === block[2]));
	}
	return callee === 'cells' && args.length === 2 && args.every((arg) => arg.length === 1 && arg[0].kind === 'integerLiteral');
}

/** The argument of `Application.Transpose(...)` or `WorksheetFunction.Transpose(...)` that is the whole of `toks`. */
function transposeArgument(toks: readonly VbaToken[]): VbaToken[] | undefined {
	const at = toks.findIndex((tok, i) => tokenText(tok) === 'transpose' && toks[i + 1]?.rawText === '(' && toks[i - 1]?.rawText === '.');
	const receiver = at > 0 ? toks.slice(0, at - 1).map((tok) => tokenText(tok)).join('') : '';
	if (at < 0 || !['application', 'worksheetfunction', 'application.worksheetfunction'].includes(receiver) || matchParenFrom(toks, at + 1) !== toks.length - 1) {
		return undefined;
	}
	return toks.slice(at + 2, toks.length - 1) as VbaToken[];
}

/**
 * `Filter(source, match[, include[, compare]])` over an array whose every
 * element is a known string or whole number: the elements whose text holds
 * `match` (or lacks it, with include False), 0-based whatever Option Base
 * says (measured in Excel 16.0, issue #260). An empty match keeps every
 * element.
 */
function filterShape(args: readonly (readonly VbaToken[])[], name: string, optionBase: number, strings: StringValueOf | undefined, compare: ModuleCompare | undefined, nesting: number): FixedArrayBound | undefined {
	if (args.length < 2 || args.length > 4) {
		return undefined;
	}
	const source = arrayValueShapeAtDepth(args[0], name, optionBase, strings, compare, nesting + 1);
	const match = stringArgument(args[1], strings);
	const include = args.length >= 3 && args[2].length > 0 ? booleanArgument(args[2]) : true;
	const textCompare = args.length === 4 ? compareArgument(args[3]) : defaultCompare(compare, match);
	if (!source || source.dims.length !== 1 || match === undefined || include === undefined || textCompare === undefined) {
		return undefined;
	}
	const texts: string[] = [];
	for (let k = 0; k <= source.dims[0].upper - source.dims[0].lower; k++) {
		const value = source.values?.[k];
		if (value === undefined || source.elements?.[k] !== undefined) {
			return undefined;
		}
		texts.push(String(value));
	}
	const kept: string[] = [];
	for (const text of texts) {
		const holds = textCompare ? caselessSearch(text, match)?.(0) : text.indexOf(match);
		if (holds === undefined) {
			return undefined;
		}
		if ((holds >= 0) === include) {
			kept.push(text);
		}
	}
	return {
		name,
		dims: [{ lower: 0, upper: kept.length - 1, explicitLower: true }],
		origin: 'Filter(...)',
		...(kept.length > 0 ? { values: kept } : {}),
	};
}

/**
 * The names whose elements a statement of the procedure may write, so the
 * values an Array or Split gave them are not trusted (issue #260): `v(1) = 2`,
 * a writing statement that mentions them (Set, LSet, Mid, Input #, Get #,
 * ReDim, Erase), and an element passed alone to a call, ByRef by default.
 */
export function elementsWrittenIn(source: string, proc: ProcedureNode, activity: ConditionalActivityTracker | undefined): Set<string> {
	const out = new Set<string>();
	forEachStatement(proc.body as BodyNode[], (stmt) => {
		for (const span of statementAndBranchSpans(stmt)) {
			const toks = statementTokensAfterLeadingLabel(source, span);
			const head = tokenText(toks[0]);
			if (ELEMENT_WRITING_HEADS.has(head)) {
				for (const tok of toks) {
					const lower = tokenName(tok)?.toLowerCase();
					if (lower) {
						out.add(lower);
					}
				}
				continue;
			}
			const call = topLevelEqualsIndex(toks) < 0;
			for (let i = 0; i + 1 < toks.length; i++) {
				const lower = tokenName(toks[i])?.toLowerCase();
				if (!lower || toks[i + 1].rawText !== '(') {
					continue;
				}
				const close = matchParenFrom(toks, i + 1);
				const next = toks[close + 1];
				const prev = toks[i - 1];
				const target = i === (head === 'let' ? 1 : 0) && next?.rawText === '=';
				const opensSlot = prev?.rawText === '(' || prev?.rawText === ',' || (call && i > 0 && (prev.kind === 'identifier' || prev.kind === 'keyword'));
				const closesSlot = next === undefined || next.rawText === ')' || next.rawText === ',' || next.rawText === ':';
				if (target || (opensSlot && closesSlot)) {
					out.add(lower);
				}
			}
		}
	}, activity);
	return out;
}

const ELEMENT_WRITING_HEADS: ReadonlySet<string> = new Set(['set', 'lset', 'rset', 'mid', 'mid$', 'input', 'get', 'line', 'redim', 'erase']);

/** An operand that reads one element of an array whose values are known. */
export interface ElementOperand {
	/** The operand's first and last token. */
	first: number;
	last: number;
	value: string | number;
}

/**
 * The element `v(1)` or `Split("1 b")(1)` reads, where the operand ends at
 * token `end` (issue #260). `shapes` holds the arrays the locals are known
 * to be.
 */
export function elementOperandEndingAt(toks: readonly VbaToken[], end: number, shapes: ReadonlyMap<string, FixedArrayBound>, optionBase: number): ElementOperand | undefined {
	if (toks[end]?.rawText !== ')') {
		return undefined;
	}
	let depth = 0;
	for (let open = end; open >= 0; open--) {
		if (toks[open].rawText === ')') {
			depth++;
		} else if (toks[open].rawText === '(' && --depth === 0) {
			return elementAt(toks, open, end, shapes, optionBase);
		}
	}
	return undefined;
}

/** The element an operand starting at token `start` reads, as {@link elementOperandEndingAt}. */
export function elementOperandStartingAt(toks: readonly VbaToken[], start: number, shapes: ReadonlyMap<string, FixedArrayBound>, optionBase: number): ElementOperand | undefined {
	if (!tokenName(toks[start]) || toks[start + 1]?.rawText !== '(') {
		return undefined;
	}
	let close = matchParenFrom(toks, start + 1);
	if (close > 0 && toks[close + 1]?.rawText === '(') {
		close = matchParenFrom(toks, close + 1);
	}
	const element = close > 0 ? elementOperandEndingAt(toks, close, shapes, optionBase) : undefined;
	const next = toks[close + 1]?.rawText;
	return element?.first === start && next !== '(' && next !== '.' && next !== '!' ? element : undefined;
}

function elementAt(toks: readonly VbaToken[], open: number, close: number, shapes: ReadonlyMap<string, FixedArrayBound>, optionBase: number): ElementOperand | undefined {
	let shape: FixedArrayBound | undefined;
	let first = open - 1;
	if (toks[first]?.rawText === ')') {
		// `Split(...)(k)`, `Array(...)(k)`, `Filter(...)(k)`.
		let depth = 0;
		let callOpen = first;
		for (; callOpen >= 0; callOpen--) {
			if (toks[callOpen].rawText === ')') {
				depth++;
			} else if (toks[callOpen].rawText === '(' && --depth === 0) {
				break;
			}
		}
		first = callOpen - 1;
		if (first >= 2 && toks[first - 1].rawText === '.' && tokenText(toks[first - 2]) === 'vba') {
			first -= 2;
		}
		const callee = tokenText(toks[callOpen - 1]);
		if (callOpen < 1 || (callee !== 'split' && callee !== 'array' && callee !== 'filter')) {
			return undefined;
		}
		shape = arrayValueShape(toks.slice(first, open), '', optionBase);
	} else {
		const lower = tokenName(toks[first])?.toLowerCase();
		shape = lower ? shapes.get(lower) : undefined;
	}
	const before = toks[first - 1]?.rawText;
	if (!shape || shape.dims.length !== 1 || before === '.' || before === '!') {
		return undefined;
	}
	const index = signedIntegerArgument(toks.slice(open + 1, close).filter((tok) => tok.kind !== 'comment'));
	const position = index === undefined ? -1 : index - shape.dims[0].lower;
	const value = shape.values?.[position];
	return value === undefined || shape.elements?.[position] !== undefined ? undefined : { first, last: close, value };
}

/** The parts `Split` returns for a non-empty text, at most `limit` of them unless it is -1. */
function splitParts(text: string, delimiter: string, limit: number, textCompare: boolean): string[] | undefined {
	const parts: string[] = [];
	let from = 0;
	// A limit of one returns the original text without comparing a delimiter.
	const search = textCompare && limit !== 1
		? caselessSearch(text, delimiter)
		: (from: number) => text.indexOf(delimiter, from);
	if (!search) {
		return undefined;
	}
	while (limit === -1 || parts.length < limit - 1) {
		const at = search(from);
		if (at < 0) {
			break;
		}
		parts.push(text.slice(from, at));
		from = at + delimiter.length;
	}
	parts.push(text.slice(from));
	return parts;
}

/** Prepare a vbTextCompare search for ASCII text, whose case folding is certain. */
function caselessSearch(text: string, needle: string): ((from: number) => number) | undefined {
	if (/[^\x00-\x7f]/.test(text + needle)) {
		return undefined;
	}
	const foldedText = text.toLowerCase();
	const foldedNeedle = needle.toLowerCase();
	return (from) => foldedText.indexOf(foldedNeedle, from);
}

/** A string literal, or a name `strings` knows, as an argument. */
function stringArgument(arg: readonly VbaToken[], strings: StringValueOf | undefined): string | undefined {
	if (arg.length !== 1) {
		// `Split(LCase("a,b"), ",")`, `Split("ab" & "c", ",")` (issue #509).
		return foldStringExpression(arg, {
			nameValue: (tok) => (tok.kind === 'identifier' ? strings?.(tok) : undefined),
			integerValue: (toks) => signedIntegerArgument(toks.filter((tok) => tok.kind !== 'comment')),
		});
	}
	if (arg[0].kind === 'stringLiteral') {
		return stringLiteralValue(arg[0].rawText);
	}
	return arg[0].kind === 'identifier' ? strings?.(arg[0]) : undefined;
}

/** An integer literal, with a leading minus or not. */
function signedIntegerArgument(arg: readonly VbaToken[]): number | undefined {
	const negative = arg.length === 2 && arg[0].rawText === '-';
	if (arg.length !== (negative ? 2 : 1) || arg[arg.length - 1].kind !== 'integerLiteral') {
		return undefined;
	}
	const value = parseVbaIntegerLiteral(arg[arg.length - 1].rawText);
	return value === undefined ? undefined : negative ? -value : value;
}

/** True, False or an integer literal, as Filter's include. */
function booleanArgument(arg: readonly VbaToken[]): boolean | undefined {
	const word = arg.length === 1 ? tokenText(arg[0]) : '';
	if (word === 'true' || word === 'false') {
		return word === 'true';
	}
	const value = signedIntegerArgument(arg);
	return value === undefined ? undefined : value !== 0;
}

/** Whether a compare argument asks for vbTextCompare; undefined for anything else than the two. */
/**
 * Whether Split or Filter with no compare argument compares as text: it
 * takes the module's Option Compare, and Text and Database both ignore
 * case (issues #353 and #405, measured in Excel 16.0 and Access 16.0).
 * Where the module's setting is not known, only a delimiter or match with
 * no cased letter is settled, since both comparisons then agree.
 */
function defaultCompare(compare: ModuleCompare | undefined, text: string | undefined): boolean | undefined {
	if (compare !== undefined) {
		return compare !== 'binary';
	}
	return text !== undefined && text.toLowerCase() === text.toUpperCase() ? false : undefined;
}

function compareArgument(arg: readonly VbaToken[]): boolean | undefined {
	const word = arg.length === 1 ? tokenText(arg[0]) : '';
	if (word === 'vbbinarycompare' || word === 'vbtextcompare') {
		return word === 'vbtextcompare';
	}
	const value = signedIntegerArgument(arg);
	return value === 0 || value === 1 ? value === 1 : undefined;
}

/** The string or whole number one `Array(...)` element is written as. */
function literalElementValue(group: readonly VbaToken[]): string | number | undefined {
	const toks = group.filter((tok) => tok.kind !== 'comment');
	if (toks.length === 1 && toks[0].kind === 'stringLiteral') {
		return stringLiteralValue(toks[0].rawText);
	}
	return signedIntegerArgument(toks);
}
