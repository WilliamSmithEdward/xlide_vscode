// Array rules: LBound/UBound arguments, indexed Next counters, ReDim targets/bounds/type/preserve, and declaration bounds.

import type { ProjectTypeName } from '../../completion/typeCompletion';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import {
	type IntegerConstantLookup
} from '../../constants/integerConstantExpression';
import type { HostObjectModel } from '../../host/excelObjectModel';
import { libraryTypeNames } from '../../host/libraryTypeNames';
import { t } from '../../i18n';
import type {
	BodyNode,
	ModuleNode,
	ProcedureNode,
	Span,
	TypeFieldNode,
	VariableDeclNode,
	VariableGroupNode
} from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { VbaSymbol } from '../../symbols/symbolModel';
import {
	procedureSymbolFor,
	type PushFn,
} from '../analysisContext';
import { selectArms } from '../blockHeaders';
import { splitArgSlots } from '../callExtraction';
import { isBareOrVbaQualifiedIntrinsicCall,sourceExpressionSyntaxProblem } from '../rules/shared';
import {
	declarationShapeEnvironmentFor,
	declaredShapeForSourceBinding,
	isKnownScalarType,
	knownLocalLiteralValuesAt,
	normalizeType,
	procedureIntegerConstantLookup,
	scopedIntegerConstantLookup,
	sourceIdentifierBinding,
	withKnownLocals,
	type DeclaredValueShape,
	type SourceDeclaredShape
} from '../typeInference';
import {
	activeModuleMembers,
	blockFooterLineSpan,
	forEachVariableGroup,
	isInactiveNode,
	matchParenFrom,
	pluralizeCount,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
	type ProcedureStatementVisitor
} from '../walker';
import { constantNumberFolder } from './overflow';

import {
	boundOutsideLong,
	impossibleBounds,
	MAX_ARRAY_DIMENSIONS,
	moduleIntegerConstants,
	moduleOptionBase,
	oneLineText,
	redimStatementTargets,
	redimTargetBounds,
	redimTargets,
	splitTopLevelTokenGroups,
	tokenGroupSpan,
	type BoundScope,
	type RedimDimension,
	type RedimTarget
} from './arraysTokens';

/** Per-statement rule: rides the shared procedure-statement walk (audit #0). */
export function checkArrayBoundIntrinsicArguments(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	push: PushFn,
): ProcedureStatementVisitor {
	return (member) => {
		const shapes = declarationShapeEnvironmentFor(symbols, member);
		const procSym = procedureSymbolFor(symbols, member);
		return (stmt) => {
			for (const hit of scalarLocalsIndexed(source, stmt.span, member, shapes)) {
				push('scalarIndexed', t('vba.diag.arrays.isDeclaredAsWhichIsNo', { name: hit.name, asType: hit.asType }), hit.span);
			}
			for (const hit of arrayBoundSyntaxProblems(source, stmt.span)) {
				push('malformedStatement', hit.message, hit.span);
			}
			for (const hit of arrayBoundScalarArguments(
				source,
				stmt.span,
				shapes,
				(name) => declaredShapeForSourceBinding(
					symbols,
					procSym,
					projectVisibleSymbols,
					name,
					'expression',
				),
			)) {
				push(
					'arrayBoundRequiresArray',
					t('vba.diag.arrays.requiresAnArrayArgumentButIs', { functionName: hit.functionName, name: hit.name, asType: hit.asType }),
					hit.span,
				);
			}
		};
	};
}

/**
 * `For i = 1 To 2 ... Next i(1)`: a Next given a subscript. On a counter of
 * a numeric or Date type it is Expected array, and on a Variant one Invalid
 * Next control variable reference; a Boolean or String counter is
 * for-counter-type's first (issue #1417, measured in Excel, Word, PowerPoint
 * and Access 16.0). A type character on the name, `Next i&(1)`, changes
 * nothing.
 */
export function checkIndexedNextCounters(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		let shapes: ReadonlyMap<string, DeclaredValueShape> | undefined;
		const visit = (body: readonly BodyNode[]): void => {
			for (const node of body) {
				if (isInactiveNode(activity, node)) {
					continue;
				}
				// The parser drops a Next variable a subscript follows, so read the footer.
				const indexed = node.kind === 'ForBlock' && !node.each && node.closed ? indexedNextVariable(source, node.span) : undefined;
				if (indexed) {
					shapes ??= declarationShapeEnvironmentFor(symbols, member);
					const shape = shapes.get(indexed.name.toLowerCase());
					const type = shape && !shape.isArray ? normalizeType(shape.asType ?? 'Variant') : undefined;
					if (type === 'variant') {
						push('nextVariableMismatch', t('vba.diag.arrays.nextNamesItsCounterWithA', { name: indexed.name }), indexed.span);
					} else if (type && isKnownScalarType(type) && type !== 'boolean' && type !== 'string') {
						push('scalarIndexed', t('vba.diag.arrays.isDeclaredAsWhichIsNo', { name: indexed.name, asType: shape!.asType }), indexed.span);
					}
				}
				// An If block's flat body holds every arm's statements.
				if ('body' in node && Array.isArray(node.body)) {
					visit(node.body as BodyNode[]);
				}
			}
		};
		visit(member.body);
	}
}

/** `Next i(1)` or `Next i&(1)` on a For block's last line: the name and its span. */
function indexedNextVariable(source: string, span: Span): { name: string; span: Span } | undefined {
	const footer = blockFooterLineSpan(source, span);
	const toks = statementTokensAfterLeadingLabel(source, footer);
	const name = tokenText(toks[0]) === 'next' ? tokenName(toks[1]) : undefined;
	if (!name) {
		return undefined;
	}
	const suffix = toks[2] && toks[2].start === toks[1].end && /^[%&^@!#$]$/.test(toks[2].rawText) ? 1 : 0;
	return toks[2 + suffix]?.rawText === '('
		? { name, span: { start: footer.start + toks[1].start, end: footer.start + toks[1].end } }
		: undefined;
}

/** The type each type-declaration character stands for. */
const CHARACTER_TYPES: Readonly<Record<string, string>> = {
	'%': 'integer', '&': 'long', '^': 'longlong', '@': 'currency', '!': 'single', '#': 'double', '$': 'string',
};

/**
 * `Dim f As Long: Main = f(1)`: a number, string or date variable given
 * a subscript is the VBE compile error Expected array (issue #417,
 * Excel 16.0). The procedure's own name is a call, and declarations are
 * left to the declaration rules.
 */
function scalarLocalsIndexed(
	source: string,
	span: Span,
	proc: ProcedureNode,
	shapes: ReadonlyMap<string, DeclaredValueShape>,
): Array<{ name: string; asType: string; span: Span }> {
	const toks = statementTokensAfterLeadingLabel(source, span);
	const lead = tokenText(toks[0]);
	if (['dim', 'redim', 'static', 'const', 'private', 'public', 'global', 'erase'].includes(lead)) {
		return [];
	}
	const out: Array<{ name: string; asType: string; span: Span }> = [];
	for (let i = 0; i < toks.length - 1; i++) {
		const name = tokenName(toks[i]);
		// `s$(1)` indexes s the same way (issue #1752, measured in Excel 16.0).
		const suffix = toks[i + 1].start === toks[i].end && /^[%&^@!#$]$/.test(toks[i + 1].rawText)
			&& toks[i + 2]?.rawText === '(' && toks[i + 2].start === toks[i + 1].end ? 1 : 0;
		if (!name || toks[i + 1 + suffix].rawText !== '(' || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!'
			|| name.toLowerCase() === proc.name.toLowerCase()) {
			continue;
		}
		const shape = shapes.get(name.toLowerCase());
		const normalized = shape && !shape.isArray && shape.asType ? normalizeType(shape.asType) : undefined;
		// A character that names another type is that error first, which
		// type-suffix-mismatch reports.
		if (!normalized || !isKnownScalarType(normalized) || (suffix && CHARACTER_TYPES[toks[i + 1].rawText] !== normalized)) {
			continue;
		}
		out.push({ name, asType: shape!.asType!, span: { start: span.start + toks[i].start, end: span.start + toks[i].end } });
	}
	return out;
}

/**
 * `UBound(5)`, `LBound("abc")`, `UBound(-5)` and `UBound(5 + 1)`: what
 * UBound and LBound read is an array variable, a member or a call, and
 * anything else is a Syntax error (measured in Excel 16.0). `VBA.UBound`
 * is left alone: UBound is no member of VBA, which the VBE reports first.
 */
function arrayBoundSyntaxProblems(source: string, span: Span): Array<{ span: Span; message: string }> {
	const toks = statementTokens(source, span);
	const out: Array<{ span: Span; message: string }> = [];
	for (let i = 0; i < toks.length - 2; i++) {
		const word = tokenText(toks[i]);
		if ((word !== 'ubound' && word !== 'lbound') || toks[i + 1].rawText !== '(' || toks[i - 1]?.rawText === '.') {
			continue;
		}
		const close = matchParenFrom(toks, i + 1);
		const split = close < 0 ? undefined : splitArgSlots(toks.slice(i + 2, close), span.start);
		const first = split?.slots[0]?.filter((tok) => tok.kind !== 'comment' && tok.kind !== 'newline') ?? [];
		// `UBound((a))` is reported as an array in parentheses already.
		if (first.length === 0 || first[0].rawText === '(') {
			continue;
		}
		const at = { start: span.start + first[0].start, end: span.start + first[first.length - 1].end };
		const what = sourceExpressionSyntaxProblem(source.slice(at.start, at.end));
		if (what) {
			out.push({
				span: at,
				message: t('vba.diag.arrays.takesAnArrayVariableAMember', { token: toks[i].rawText, what }),
			});
		}
	}
	return out;
}

interface ArrayBoundScalarArgument {
	functionName: string;
	name: string;
	span: Span;
	asType: string;
}

function arrayBoundScalarArguments(
	source: string,
	span: Span,
	shapes: ReadonlyMap<string, DeclaredValueShape>,
	resolveShape?: (name: string) => SourceDeclaredShape,
): ArrayBoundScalarArgument[] {
	const toks = statementTokens(source, span);
	const hits: ArrayBoundScalarArgument[] = [];
	for (let i = 0; i < toks.length - 2; i++) {
		const functionName = tokenName(toks[i]);
		const lower = functionName?.toLowerCase();
		if (lower !== 'lbound' && lower !== 'ubound') {
			continue;
		}
		if (toks[i + 1]?.rawText !== '(' || !isBareOrVbaQualifiedIntrinsicCall(toks, i)) {
			continue;
		}
		const close = matchParenFrom(toks, i + 1);
		if (close < 0) {
			continue;
		}
		const inner = toks.slice(i + 2, close);
		if (inner.length === 0) {
			continue;
		}
		const split = splitArgSlots(inner, span.start);
		const firstSlot = split.slots[0] ?? [];
		if (firstSlot.length !== 1) {
			continue;
		}
		const argName = tokenName(firstSlot[0]);
		if (!argName) {
			continue;
		}
		const resolvedShape = resolveShape?.(argName);
		const shape = resolvedShape?.resolved
			? resolvedShape.shape
			: shapes.get(argName.toLowerCase());
		if (!shape || shape.isArray || !shape.asType) {
			continue;
		}
		// Only a Variant can hold an array: a Collection, Object or Type
		// is refused as well (issue #417, Excel 16.0).
		const normalized = normalizeType(shape.asType);
		if (!normalized || normalized === 'variant' || normalized === 'any') {
			continue;
		}
		hits.push({
			functionName: functionName!,
			name: argName,
			span: split.spans[0] ?? { start: span.start + firstSlot[0].start, end: span.start + firstSlot[0].end },
			asType: shape.asType,
		});
	}
	return hits;
}

interface RedimBlockedDeclaration {
	name: string;
	span: Span;
	kind: 'fixedArray' | 'scalar';
}

/**
 * Rule: ReDim can allocate dynamic arrays, but it cannot resize a variable that
 * was already declared as a scalar or as a fixed-size array.
 */
export function checkInvalidRedimTargets(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): ProcedureStatementVisitor {
	const moduleDeclarations = redimBlockedDeclarationsForModule(mod, activity);
	return (member) => {
		const localDeclarations = redimBlockedDeclarationsForBody(member.body, activity);
		const localNames = declarationNamesForBody(member.body, activity);
		const procSym = procedureSymbolFor(symbols, member);
		return (stmt) => {
			const withoutBounds = redimTargetsWithoutBounds(source, stmt.span);
			for (const hit of withoutBounds) {
				push('malformedStatement', t('vba.diag.arrays.redimTargetIsMissingABound', { hit: hit.text, example: hit.example }), hit.span);
			}
			for (const target of redimTargets(source, stmt.span)) {
				// A target without bounds is a Syntax error, which the VBE reports first.
				if (withoutBounds.some((hit) => hit.span.start === target.span.start)) {
					continue;
				}
				const lower = target.name.toLowerCase();
				// A Const or Enum member is no array (issue #255): "Expected array".
				const binding = sourceIdentifierBinding(symbols, procSym, projectVisibleSymbols, target.name, 'expression');
				if (binding.scope !== 'ambiguous' && binding.definitions.length > 0 && binding.definitions.every((definition) => definition.kind === 'constant' || definition.kind === 'enumMember')) {
					push('scalarRedim', t('vba.diag.arrays.isAConstantWhichRedimCannot', { name: target.name }), target.span);
					continue;
				}
				const resolvedShape = declaredShapeForSourceBinding(
					symbols,
					procSym,
					projectVisibleSymbols,
					target.name,
					'assignmentTarget',
				);
				const declaration = resolvedShape.resolved
					? redimBlockedDeclarationForShape(target.name, target.span, resolvedShape.shape)
					: localDeclarations.get(lower) ??
						(localNames.has(lower) ? undefined : moduleDeclarations.get(lower));
				if (!declaration) {
					continue;
				}
				if (declaration.kind === 'scalar') {
					push(
						'scalarRedim',
						t('vba.diag.arrays.scalarVariableCannotBeResizedWith', { name: target.name }),
						target.span,
					);
					continue;
				}
				push(
					'fixedArrayRedim',
					t('vba.diag.arrays.fixedSizeArrayCannotBeResized', { name: target.name }),
					target.span,
				);
			}
		};
	};
}

function redimBlockedDeclarationForShape(
	name: string,
	span: Span,
	shape: DeclaredValueShape | undefined,
): RedimBlockedDeclaration | undefined {
	if (!shape) {
		return undefined;
	}
	if (!shape.isArray) {
		if (isVariantLikeRedimTargetType(shape.asType)) {
			return undefined;
		}
		return { name, span, kind: 'scalar' };
	}
	if (shape.isFixedArray) {
		return { name, span, kind: 'fixedArray' };
	}
	return undefined;
}

function isVariantLikeRedimTargetType(asType: string | undefined): boolean {
	return !asType || normalizeType(asType) === 'variant';
}

function redimBlockedDeclarationsForModule(
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
): Map<string, RedimBlockedDeclaration> {
	const declarations = new Map<string, RedimBlockedDeclaration>();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup') {
			addRedimBlockedDeclarations(member, declarations);
		}
	}
	return declarations;
}

function redimBlockedDeclarationsForBody(
	body: BodyNode[],
	activity: ConditionalActivityTracker | undefined,
): Map<string, RedimBlockedDeclaration> {
	const declarations = new Map<string, RedimBlockedDeclaration>();
	forEachVariableGroup(body, (group) => addRedimBlockedDeclarations(group, declarations), activity);
	return declarations;
}

function declarationNamesForBody(
	body: BodyNode[],
	activity: ConditionalActivityTracker | undefined,
): Set<string> {
	const names = new Set<string>();
	forEachVariableGroup(body, (group) => {
		for (const decl of group.declarations) {
			names.add(decl.name.toLowerCase());
		}
	}, activity);
	return names;
}

function addRedimBlockedDeclarations(
	group: VariableGroupNode,
	out: Map<string, RedimBlockedDeclaration>,
): void {
	for (const decl of group.declarations) {
		const kind = redimBlockedDeclarationKind(decl);
		if (!kind) {
			continue;
		}
		const lower = decl.name.toLowerCase();
		if (!out.has(lower)) {
			out.set(lower, { name: decl.name, span: decl.span, kind });
		}
	}
}

function redimBlockedDeclarationKind(decl: VariableDeclNode): RedimBlockedDeclaration['kind'] | undefined {
	if (!decl.isArray) {
		if (isVariantLikeRedimTargetType(decl.asType)) {
			return undefined;
		}
		return 'scalar';
	}
	return decl.arrayBounds ? 'fixedArray' : undefined;
}

/**
 * `ReDim a()`, `ReDim a`, `ReDim m(1, )` and `ReDim a(1 To )`: each ReDim
 * target ends in its bounds, a list with an upper bound for each dimension
 * and, with To, a lower bound before it, and a target without them is a
 * Syntax error (measured in Excel, Word, PowerPoint and
 * Access 16.0). MS-VBAL 5.4.3.3:
 * https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/22b5d372-0a54-4617-9462-4934b5edc88c
 */
function redimTargetsWithoutBounds(source: string, span: Span): Array<{ text: string; example: string; span: Span }> {
	const toks = statementTokensAfterLeadingLabel(source, span);
	if (tokenText(toks[0]) !== 'redim') {
		return [];
	}
	const out: Array<{ text: string; example: string; span: Span }> = [];
	for (const group of splitTopLevelTokenGroups(toks.slice(tokenText(toks[1]) === 'preserve' ? 2 : 1), ',')) {
		const { target, name, missing } = redimTargetBounds(group.filter((tok) => tok.kind !== 'comment'));
		if (missing) {
			out.push({
				text: oneLineText(source, tokenGroupSpan(span, target)),
				example: `${oneLineText(source, tokenGroupSpan(span, name))}(1 To 3)`,
				span: tokenGroupSpan(span, target),
			});
		}
	}
	return out;
}

/** The type a suffix character gives a name: `x$` is a String. */
const SUFFIX_TYPES: Readonly<Record<string, string>> = {
	'%': 'integer', '&': 'long', '^': 'longlong', '@': 'currency', '!': 'single', '#': 'double', '$': 'string',
};

/**
 * The element type a dynamic array was declared with, lowercased: `Dim x() As
 * String` is string and `Dim v()` Variant. Undefined for anything that is not
 * a dynamic array, and for a fixed-length string, whose ReDim is not judged.
 */
function dynamicArrayElementType(decl: VariableDeclNode): string | undefined {
	if (!decl.isArray || (decl.arrayBounds ?? '').trim() !== '' || decl.fixedLength !== undefined) {
		return undefined;
	}
	if (decl.asType) {
		return decl.asType.replace(/\s+/g, '').toLowerCase();
	}
	return decl.typeSuffix ? SUFFIX_TYPES[decl.typeSuffix] : 'variant';
}

/**
 * Rule: a ReDim may not give a dynamic array another element type. `Dim x()
 * As String` then `ReDim x(1) As Long` is "Can't change data types of array
 * elements" in the VBE, and so is `Dim v()` then `ReDim v(1) As Long`, with
 * Preserve or without; a Variant that is not an array takes any ReDim
 * (issue #212, measured in Excel 16.0).
 */
export function checkRedimTypeChange(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	symbols?: ReturnType<typeof buildModuleSymbols>,
	projectTypes?: readonly ProjectTypeName[],
	model?: HostObjectModel,
): ProcedureStatementVisitor {
	const identity = elementTypeIdentityResolver(symbols, projectTypes, model);
	const moduleArrays = new Map<string, string | undefined>();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup' && !member.isConst) {
			for (const decl of member.declarations) {
				const key = decl.name.toLowerCase();
				moduleArrays.set(key, moduleArrays.has(key) ? undefined : dynamicArrayElementType(decl));
			}
		}
	}
	return (member) => {
		const localArrays = new Map<string, string | undefined>();
		forEachVariableGroup(member.body, (group) => {
			for (const decl of group.declarations) {
				const key = decl.name.toLowerCase();
				localArrays.set(key, localArrays.has(key) ? undefined : dynamicArrayElementType(decl));
			}
		}, activity);
		const params = new Set(member.params.map((param) => param.name.toLowerCase()));
		return (stmt) => {
			for (const target of redimStatementTargets(source, stmt.span)) {
				if (!target.asType || /\*/.test(target.asType.name)) {
					continue;
				}
				const key = target.name.toLowerCase();
				if (params.has(key)) {
					continue;
				}
				const declared = localArrays.has(key) ? localArrays.get(key) : moduleArrays.get(key);
				if (declared === undefined) {
					continue;
				}
				// The same type spelled two ways, `Collection` and
				// `VBA.Collection`, is no change (issue #1412).
				const before = identity(declared);
				const after = identity(target.asType.name);
				if (before === undefined || after === undefined || before === after) {
					continue;
				}
				push(
					'redimTypeChange',
					t('vba.diag.arrays.wasDeclaredWithElementsOfAnother', { name: target.name, name2: target.asType.name }),
					target.asType.span,
				);
			}
		};
	};
}

/** The intrinsic types a ReDim can name, lowercased. */
const INTRINSIC_ELEMENT_TYPES: ReadonlySet<string> = new Set([
	'byte', 'boolean', 'integer', 'long', 'longlong', 'longptr', 'currency', 'single', 'double', 'date', 'string', 'object', 'variant', 'decimal',
]);

/**
 * Which type an element type names, as a key two spellings of one type
 * share: a project's own Collection is not VBA.Collection, and an unqualified
 * Collection is the project's when the project has one, VBA's otherwise
 * (issue #1412, measured in Excel, Word, PowerPoint and Access 16.0). An
 * unqualified name resolves the way VBA does: the project's types, then its
 * intrinsic ones, then VBA's library, the host's, DAO in Access, Office and
 * stdole. A name qualified by anything else gives undefined, and the
 * comparison is not made; a name none of those knows keys on its spelling.
 */
function elementTypeIdentityResolver(
	symbols: ReturnType<typeof buildModuleSymbols> | undefined,
	projectTypes: readonly ProjectTypeName[] | undefined,
	model: HostObjectModel | undefined,
): (type: string) => string | undefined {
	const own = new Set<string>();
	for (const type of projectTypes ?? []) {
		own.add(type.name.toLowerCase());
	}
	for (const child of symbols?.root.children ?? []) {
		if (child.kind === 'type' || child.kind === 'enum') {
			own.add(child.name.toLowerCase());
		}
	}
	const host = (model?.hostName ?? 'Excel').toLowerCase();
	const libraries = ['vba', host, ...(host === 'access' ? ['dao'] : []), 'office', 'stdole'];
	return (type) => {
		const lower = type.replace(/\s+/g, '').toLowerCase();
		const dot = lower.lastIndexOf('.');
		if (dot >= 0) {
			const library = lower.slice(0, dot);
			const name = lower.slice(dot + 1);
			return libraries.includes(library) && libraryTypeNames(library)?.has(name) ? `${library}.${name}` : undefined;
		}
		if (own.has(lower)) {
			return `project.${lower}`;
		}
		if (INTRINSIC_ELEMENT_TYPES.has(lower)) {
			return lower;
		}
		const library = libraries.find((candidate) => libraryTypeNames(candidate)?.has(lower));
		return library ? `${library}.${lower}` : `unresolved.${lower}`;
	};
}

/**
 * Rule: ReDim lower bounds must not be greater than their upper bounds, a
 * bound being a literal or a constant expression (issue #209): `ReDim a(LO To
 * HI)` with LO = 5 and HI = 1 raises error 9. Also: a ReDim of more than 60
 * dimensions, which the VBE refuses as a syntax error (issue #209).
 */
export function checkRedimImpossibleBounds(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectIntegerConstants: ReadonlyMap<string, string | undefined> | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	hostModel?: HostObjectModel,
): ProcedureStatementVisitor {
	const moduleDeclarations = redimBlockedDeclarationsForModule(mod, activity);
	const optionBase = moduleOptionBase(mod, activity);
	const moduleConstants = moduleIntegerConstants(mod, projectIntegerConstants, activity);
	const folder = constantNumberFolder(symbols, projectVisibleSymbols);
	return (member) => {
		const localDeclarations = redimBlockedDeclarationsForBody(member.body, activity);
		const localNames = declarationNamesForBody(member.body, activity);
		let constants: IntegerConstantLookup | undefined;
		const constantsLookup = (): IntegerConstantLookup => constants ??= procedureIntegerConstantLookup(
			member, moduleConstants, symbols, projectVisibleSymbols, activity, hostModel,
		);
		const valuesAt = knownLocalLiteralValuesAt(source, member, symbols, activity);
		const fold = (text: string): number | undefined => folder(text, member);
		return (stmt) => {
			// `zz = -1` then `ReDim a(zz)` (issue #238).
			const lookup = (): IntegerConstantLookup => withKnownLocals(constantsLookup(), valuesAt(stmt));
			for (const target of redimStatementTargets(source, stmt.span)) {
				if (target.dimensions.length > MAX_ARRAY_DIMENSIONS) {
					push(
						'tooManyArrayDimensions',
						t('vba.diag.arrays.redimOfHasDimensionsVbaAllows', { name: target.name, count: target.dimensions.length, MAX_ARRAY_DIMENSIONS }),
						target.span,
					);
				}
				const lowerName = target.name.toLowerCase();
				const blockedDeclaration = localDeclarations.get(lowerName) ??
					(localNames.has(lowerName) ? undefined : moduleDeclarations.get(lowerName));
				if (blockedDeclaration) {
					continue;
				}
				target.dimensions.forEach((dimension, index) => {
					const outside = boundOutsideLong(source, dimension.span, lookup(), fold);
					if (outside !== undefined) {
						push(
							'arithmeticOverflow',
							t('vba.diag.arrays.redimBoundForDimensionOfIs', { outside, arg: index + 1, name: target.name }),
							dimension.span,
						);
						return;
					}
					// `ReDim a(-1)`: the lower bound is Option Base, 0 by default,
					// and an upper bound below it is the same impossibility as
					// `ReDim a(5 To 1)` (issue #120, measured in Excel 16.0).
					const bounds = impossibleBounds(source, dimension.span, lookup(), optionBase);
					if (!bounds) {
						return;
					}
					push(
						'redimImpossibleBounds',
						t('vba.diag.arrays.redimLowerBoundIsGreaterThan', { lowerText: bounds.lowerText, upper: bounds.upper, arg: index + 1, name: target.name }),
						dimension.span,
					);
				});
			}
		};
	};
}

/**
 * Rule family on `Dim`/`Static`/`Private`/`Public` array *declarations* and on
 * Type members:
 *  - `array-declaration-impossible-bounds`: a dimension whose lower bound is
 *    above its upper one, "Range has no values" in the VBE. A bound is a
 *    literal or a constant expression the module, the procedure, another
 *    module's Public Const, an Enum or the host defines (issue #209,
 *    measured in Excel 16.0): `Dim a(LO To HI)`, `Dim a(-LO)` below Option
 *    Base, `Dim a(1.5 To 1)`, which rounds to 2. A bound that names a
 *    variable stays quiet.
 *  - `array-bound-overflow`: a bound a Long cannot hold, "Overflow" in the
 *    VBE: `Dim a(2147483648#)`, `Dim a(N)` with N a Double Const past the
 *    range (issue #1412). The dimension is not also judged for its order.
 *  - `too-many-array-dimensions`: more than 60 dimensions (the VBA maximum;
 *    oracle-verified `corpus_array_limit_001b_compile`), in a Type member too.
 * ReDim is covered separately by checkRedimImpossibleBounds.
 */
export function checkArrayDeclarationBounds(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectIntegerConstants: ReadonlyMap<string, string | undefined> | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	hostModel?: HostObjectModel,
): void {
	const optionBase = moduleOptionBase(mod, activity);
	const moduleConstants = moduleIntegerConstants(mod, projectIntegerConstants, activity);
	let moduleLookup: IntegerConstantLookup | undefined;
	const moduleScope = (): IntegerConstantLookup => moduleLookup ??= scopedIntegerConstantLookup(
		moduleConstants, symbols, undefined, projectVisibleSymbols, hostModel,
	);
	// Read only for a bound that whole-number folding cannot read.
	const folder = constantNumberFolder(symbols, projectVisibleSymbols);
	const moduleFold = (text: string): number | undefined => folder(text);
	const inspectGroup = (group: VariableGroupNode, scope: BoundScope): void => {
		for (const decl of group.declarations) {
			if (!decl.isArray || decl.arrayBounds === undefined || isInactiveNode(activity, decl)) {
				continue;
			}
			inspectArrayDeclaration(source, decl, scope, optionBase, push);
		}
	};
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup') {
			inspectGroup(member, { lookup: moduleScope, fold: moduleFold });
		} else if (member.kind === 'Type') {
			for (const field of member.fields) {
				if (field.isArray && !isInactiveNode(activity, field)) {
					inspectArrayDeclaration(source, field, { lookup: moduleScope, fold: moduleFold }, optionBase, push);
				}
			}
		} else if (member.kind === 'Procedure') {
			let constants: IntegerConstantLookup | undefined;
			const procedureScope = (): IntegerConstantLookup => constants ??= procedureIntegerConstantLookup(
				member, moduleConstants, symbols, projectVisibleSymbols, activity, hostModel,
			);
			const scope: BoundScope = { lookup: procedureScope, fold: (text) => folder(text, member) };
			forEachVariableGroup(member.body, (group) => inspectGroup(group, scope), activity);
		}
	}
}

function inspectArrayDeclaration(
	source: string,
	decl: VariableDeclNode | TypeFieldNode,
	scope: BoundScope,
	optionBase: number,
	push: PushFn,
): void {
	const toks = statementTokens(source, decl.span);
	const open = toks.findIndex((tok) => tok.rawText === '(');
	if (open < 0) {
		return;
	}
	const close = matchParenFrom(toks, open);
	if (close < 0) {
		return;
	}
	const dims = splitTopLevelTokenGroups(toks.slice(open + 1, close), ',')
		.map((part) => part.filter((tok) => tok.kind !== 'comment'))
		.filter((dimTokens) => dimTokens.length > 0);

	if (dims.length > MAX_ARRAY_DIMENSIONS) {
		push(
			'tooManyArrayDimensions',
			t('vba.diag.arrays.arrayHasDimensionsVbaAllowsAt', { name: decl.name, dimsCount: dims.length, MAX_ARRAY_DIMENSIONS }),
			decl.nameSpan ?? decl.span,
		);
	}

	dims.forEach((dimTokens, index) => {
		const span = tokenGroupSpan(decl.span, dimTokens);
		const outside = boundOutsideLong(source, span, scope.lookup(), scope.fold);
		if (outside !== undefined) {
			push(
				'arrayBoundOverflow',
				t('vba.diag.arrays.arrayBoundForDimensionIsOutside', { name: decl.name, outside, arg: index + 1 }),
				span,
			);
			return;
		}
		const bounds = impossibleBounds(source, span, scope.lookup(), optionBase);
		if (!bounds) {
			return;
		}
		push(
			'arrayDeclarationImpossibleBounds',
			t('vba.diag.arrays.arrayLowerBoundIsGreaterThan', { name: decl.name, lowerText: bounds.lowerText, upper: bounds.upper, arg: index + 1 }),
			span,
		);
	});
}

/**
 * Rule: ReDim Preserve may only resize the last dimension of an already
 * allocated dynamic array. This tracks simple, active ReDim shapes in a
 * conservative per-body flow so nested branch updates do not leak outward.
 */
export function checkRedimPreserveDimensions(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	let optionBase: number | undefined;
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		checkRedimPreserveDimensionsInBody(source, member.body, new Map(), activity, push, optionBase ??= moduleOptionBase(mod, activity));
	}
}

function checkRedimPreserveDimensionsInBody(
	source: string,
	body: readonly BodyNode[],
	initialShapes: ReadonlyMap<string, RedimTarget>,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	base: number,
): Set<string> {
	const shapes = new Map(initialShapes);
	const mutated = new Set<string>();
	for (const node of body) {
		if (isInactiveNode(activity, node)) {
			continue;
		}
		if (node.kind === 'Statement') {
			// After Erase a dynamic array has no bounds, and ReDim Preserve sets
			// them afresh, the first dimension included (issue #420).
			const toks = statementTokensAfterLeadingLabel(source, node.span);
			if (tokenText(toks[0]) === 'erase') {
				for (const tok of toks.slice(1)) {
					const erased = tokenName(tok);
					if (erased) {
						const lower = erased.toLowerCase();
						shapes.delete(lower);
						mutated.add(lower);
					}
				}
				continue;
			}
			for (const target of redimStatementTargets(source, node.span)) {
				const lower = target.name.toLowerCase();
				if (target.preserve) {
					const previous = shapes.get(lower);
					const reason = previous
						? redimPreserveDimensionMismatch(previous, target, base)
						: undefined;
					if (reason) {
						push(
							'redimPreserveDimensionChange',
							t('vba.diag.arrays.redimPreserveCanOnlyResizeThe', { name: target.name, reason }),
							target.span,
						);
					}
				}
				if (target.dimensions.length > 0) {
					shapes.set(lower, target);
					mutated.add(lower);
				}
			}
			continue;
		}
		let blockMutated: Set<string> | undefined;
		if (node.kind === 'IfBlock') {
			blockMutated = new Set<string>();
			for (const branch of node.branches) {
				for (const name of checkRedimPreserveDimensionsInBody(source, branch.body, shapes, activity, push, base)) {
					blockMutated.add(name);
				}
			}
		} else if (node.kind === 'SelectBlock') {
			blockMutated = new Set<string>();
			for (const arm of selectArms(source, node.body)) {
				for (const name of checkRedimPreserveDimensionsInBody(source, arm, shapes, activity, push, base)) {
					blockMutated.add(name);
				}
			}
		} else if ('body' in node && Array.isArray((node as { body?: unknown }).body)) {
			blockMutated = checkRedimPreserveDimensionsInBody(
				source,
				(node as { body: BodyNode[] }).body,
				shapes,
				activity,
				push,
				base,
			);
		}
		if (blockMutated) {
			for (const name of blockMutated) {
				shapes.delete(name);
				mutated.add(name);
			}
		}
	}
	return mutated;
}

function redimPreserveDimensionMismatch(
	previous: RedimTarget,
	current: RedimTarget,
	base: number,
): string | undefined {
	// A bound written with no lower takes the Option Base: after
	// `ReDim a(1 To 3)`, `ReDim Preserve a(UBound(a) + 1)` moves the lower
	// bound to 0, which raises 9 (issue #342, measured in Excel 16.0).
	const movesLower = (before: RedimDimension | undefined, after: RedimDimension | undefined): boolean =>
		before !== undefined && after !== undefined
		&& ((before.lowerWritten === true && after.lowerWritten === false && before.lowerValue !== undefined && before.lowerValue !== base)
			|| (before.lowerWritten === false && after.lowerWritten === true && after.lowerValue !== undefined && after.lowerValue !== base));
	if (previous.dimensions.length === current.dimensions.length) {
		for (let i = 0; i < current.dimensions.length; i++) {
			if (movesLower(previous.dimensions[i], current.dimensions[i])) {
				const lower = previous.dimensions[i].lowerValue ?? base;
				const now = current.dimensions[i].lowerValue ?? base;
				return `The lower bound of dimension ${i + 1} changes under Preserve, from ${lower} to ${now}: a bound written without one takes the Option Base.`;
			}
		}
	}
	if (
		previous.dimensions.length > 0 &&
		current.dimensions.length > 0 &&
		previous.dimensions.length !== current.dimensions.length
	) {
		return `Previous ReDim has ${pluralizeCount(previous.dimensions.length, 'dimension')}, but this ReDim Preserve has ${current.dimensions.length}.`;
	}
	const comparableCount = Math.min(previous.dimensions.length, current.dimensions.length) - 1;
	for (let i = 0; i < comparableCount; i++) {
		const prevDim = previous.dimensions[i];
		const currDim = current.dimensions[i];
		if (prevDim?.upperValue !== undefined && currDim?.upperValue !== undefined) {
			if ((prevDim.lowerValue ?? base) !== (currDim.lowerValue ?? base) || prevDim.upperValue !== currDim.upperValue) {
				return `Dimension ${i + 1} changes before the final dimension.`;
			}
			continue;
		}
		const before = prevDim?.key;
		const after = currDim?.key;
		if (before && after && before !== after) {
			return `Dimension ${i + 1} changes before the final dimension.`;
		}
	}
	const finalIndex = Math.min(previous.dimensions.length, current.dimensions.length) - 1;
	if (finalIndex >= 0) {
		const prevFinal = previous.dimensions[finalIndex];
		const currFinal = current.dimensions[finalIndex];
		if (prevFinal?.lowerValue !== undefined && currFinal?.lowerValue !== undefined) {
			if (prevFinal.lowerValue !== currFinal.lowerValue) {
				return `The lower bound of dimension ${finalIndex + 1} changes under Preserve.`;
			}
		} else {
			const beforeLower = prevFinal?.lowerKey;
			const afterLower = currFinal?.lowerKey;
			if (beforeLower && afterLower && beforeLower !== afterLower) {
				return `The lower bound of dimension ${finalIndex + 1} changes under Preserve.`;
			}
		}
	}
	return undefined;
}
