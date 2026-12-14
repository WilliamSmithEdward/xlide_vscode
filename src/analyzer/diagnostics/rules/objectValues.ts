// Rule: an object read as a value when its type has no default member to
// give one (issue #183). Measured in Excel 16.0 (build 20326, 2026-09-29);
// each compiles and raises every time it runs.
//
//  - A class with no default member: `s = c`, `v = c` into a Variant,
//    `Debug.Print c`, `c & "x"`, `c + 1`, `If c = 1` -> 438, Object doesn't
//    support this property or method. So do a Worksheet and a Workbook.
//  - A Collection, whose default member Item needs an index: `v = c` and
//    `Debug.Print c` -> 450, Wrong number of arguments or invalid property
//    assignment. With an operator, or into a String or other typed value,
//    it does not compile, which is collection-operand's. Excel's collections
//    whose default is their Item do the same: Hyperlinks, Areas, Borders,
//    Windows, Workbooks, Shapes (issue #221).
//  - Excel's other objects with no default member raise 438 as a Worksheet
//    does: Workbook, Font, Interior, Validation, Window, PageSetup, Border,
//    Shape, Hyperlink (issue #221).
//  - An object variable still Nothing raises 91 first.
//
// A class's default member read the wrong way (issue #256, measured in
// Excel 16.0): one whose first parameter is required, read with no
// argument, raises 449, Argument not optional; one with no parameter that
// returns a Collection stores that object in a Variant (build 20430).
// Only a second Let reads the Collection default and raises 450. Debug.Print
// of the class raises 13; this rule does not diagnose that context.
// A class with no default member indexed, `c(1)`, raises 438.
// For Each over a class asks its -4 member (`VB_UserMemId = -4`) for an
// enumerator: with none it raises 438, and with one returning a
// Collection rather than an object it raises 451.
//
// `Set o = c`, passing `c` to a Variant parameter and `c Is Nothing` read no
// value and run. The write side, `Let c = ...`, is set-required's.

import type { VbaToken } from '../../lexer/tokenKinds';
import type { MemberCompletionContext } from '../../completion/memberAccess';
import type { BodyNode, LeafStatementNode, ProcedureNode, Span } from '../../parser/nodes';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { ACTIVE_SHEET_HELD, heldObjectsAt, type HeldObjects } from '../heldObjects';
import { parseVbaIntegerLiteral } from '../../constants/integerConstantExpression';
import type { VbaProjectClassMember, VbaProjectClassMembers } from '../../symbols/symbolModel';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import { createObjectDefaultQueries, daoWholeValueError, defTypeOf, inferMemberExpressionType, isKnownObjectAssignmentType, isKnownScalarType, normalizeType, objectLetAssignmentVerdict, typeEnvironmentFor, typeFieldDeclaredType } from '../typeInference';
import {
	bareAssignmentTarget,
	firstExecutableTokenIndex,
	matchParenFrom,
	statementAndBranchSpans,
	statementTokens,
	tokenName,
	tokenText,
	type ProcedureStatementVisitor,
} from '../walker';
import { builtinNameBefore, ONE_VALUE_BUILTINS } from './shared';

const SCALAR_OPERATORS: ReadonlySet<string> = new Set(['=', '<', '>', '<=', '>=', '<>', '+', '-', '*', '/', '\\', '&', '^']);

export function checkObjectDefaultValues(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	memberCtx: MemberCompletionContext,
	push: PushFn,
	activity?: ConditionalActivityTracker,
): ProcedureStatementVisitor {
	const defaultQueries = createObjectDefaultQueries(memberCtx);
	// Facts belong to this invocation, so later metadata is read anew.
	const classForType = (type: string | undefined): VbaProjectClassMembers | undefined => {
		const lower = type?.trim().split('.').pop()?.toLowerCase();
		if (!lower) { return undefined; }
		const found = defaultQueries.projectClassNamed(lower);
		return found?.exhaustive === true ? found : undefined;
	};
	const defaultReads = new Map<VbaProjectClassMembers, { hasDefault: boolean; problem: string | undefined }>();
	const defaultFactsFor = (cls: VbaProjectClassMembers): { hasDefault: boolean; problem: string | undefined } => {
		let facts = defaultReads.get(cls);
		if (!facts) {
			const member = cls.members.find((candidate) => candidate.defaultMember);
			facts = { hasDefault: member !== undefined, problem: defaultReadProblem(member) };
			defaultReads.set(cls, facts);
		}
		return facts;
	};
	const hasDefault = (cls: VbaProjectClassMembers): boolean => defaultFactsFor(cls).hasDefault;
	const enumerators = new Map<VbaProjectClassMembers, VbaProjectClassMember | undefined>();
	const enumeratorFor = (cls: VbaProjectClassMembers): VbaProjectClassMember | undefined => {
		if (!enumerators.has(cls)) {
			enumerators.set(cls, cls.members.find((member) => dispatchId(member) === -4));
		}
		return enumerators.get(cls);
	};
	const moduleAutoInstanced = new Set<string>();
	const moduleArrays = new Set<string>();
	const moduleDefaultCandidates = new Set<string>();
	const host = memberCtx.model?.hostName ?? 'Excel';
	const readsByType = host === 'Excel' ? EXCEL_DEFAULT_READS : host === 'Word' ? WORD_DEFAULT_READS : new Set<string>();
	const moduleNames = new Set((symbols.root.children ?? []).map((child) => child.name.toLowerCase()));
	for (const child of symbols.root.children ?? []) {
		if (child.isAutoInstantiated) {
			moduleAutoInstanced.add(child.name.toLowerCase());
		}
		if (child.isArray) {
			moduleArrays.add(child.name.toLowerCase());
		}
		const type = normalizeType(child.asType ?? (child.kind === 'moduleVariable' ? defTypeOf(symbols, child.name) : undefined));
		if (type === 'object' || (type !== undefined && readsByType.has(type))) {
			moduleDefaultCandidates.add(child.name.toLowerCase());
		}
	}
	return (proc: ProcedureNode) => {
		const env = typeEnvironmentFor(symbols, proc);
		// An array of a class is no object of it: `ReDim a(1 To 16)` and
		// `a(1)` on `Dim a() As K1` read no default member (issue #738).
		const own = procedureSymbolFor(symbols, proc)?.children ?? [];
		const ownNames = new Set([...own.map((child) => child.name.toLowerCase()), ...proc.params.map((param) => param.name.toLowerCase())]);
		const arrays = new Set([
			...own.filter((child) => child.isArray).map((child) => child.name.toLowerCase()),
			...proc.params.filter((param) => param.isArray).map((param) => param.name.toLowerCase()),
			...[...moduleArrays].filter(lower => !ownNames.has(lower)),
		]);
		const verdicts = new Map<string, ReturnType<typeof objectLetAssignmentVerdict>>();
		const verdictFor = (lower: string): ReturnType<typeof objectLetAssignmentVerdict> => {
			let verdict = verdicts.get(lower);
			if (verdict === undefined) {
				// The procedure's own name is its return value only as a target;
				// read, it is a recursive call.
				const type = lower === proc.name.toLowerCase() || arrays.has(lower) ? undefined : env.get(lower);
				verdict = type ? defaultQueries.verdictFor(type) : 'unknown';
				verdicts.set(lower, verdict);
			}
			return verdict;
		};
		// An `As New` variable is never Nothing when read. A local shadows a
		// module-level variable of the same name.
		const autoInstanced = new Set(moduleAutoInstanced);
		for (const child of procedureSymbolFor(symbols, proc)?.children ?? []) {
			if (child.isAutoInstantiated) {
				autoInstanced.add(child.name.toLowerCase());
			} else {
				autoInstanced.delete(child.name.toLowerCase());
			}
		}
		const isObjectVariable = (name: string): boolean => {
			const type = env.get(name.toLowerCase());
			return type !== undefined && isKnownObjectAssignmentType(type, memberCtx, defaultQueries.resolveType);
		};
		// A Let target of a declared scalar type: `s = c` with s a String.
		const isTypedValue = (name: string): boolean => {
			const lower = name.toLowerCase();
			const type = normalizeType(lower === proc.name.toLowerCase() ? proc.returnType : env.get(lower));
			return type !== undefined && isKnownScalarType(type);
		};
		const isCollection = (lower: string): boolean => lower !== proc.name.toLowerCase() && normalizeType(env.get(lower)) === 'collection';
		const classOf = (lower: string): VbaProjectClassMembers | undefined =>
			lower === proc.name.toLowerCase() || arrays.has(lower) ? undefined : classForType(env.get(lower));
		checkForEachEnumerators(proc.body, classOf, enumeratorFor, activity, push);
		// An Object holding a Collection, `Set x = New Collection` with x As
		// Object, is late bound: its value read raises 450 when it runs, and
		// a Let to it 438 (issue #415, measured in Excel 16.0).
		// Candidates are a superset: the environment still resolves shadowing,
		// return types and DefType locals before either table includes a name.
		const candidates = new Set([...moduleDefaultCandidates, ...ownNames, proc.name.toLowerCase(), ...(symbols.implicitLocals?.get(proc.span.start) ?? [])]);
		const lateBound = new Set<string>();
		// Excel's Application and Names, and Word's Document, by their own
		// rules (issues #415 and #438). An Object holding one is read late.
		const hostDefaults = new Map<string, string>();
		for (const lower of candidates) {
			const type = normalizeType(env.get(lower));
			if (type === 'object') {
				lateBound.add(lower);
			}
			if (lower !== proc.name.toLowerCase() && type !== undefined
				&& (readsByType.has(type) || (readsByType.size > 0 && type === 'object'))) {
				hostDefaults.set(lower, type);
			}
		}
		// An Object holding any other host object, `Set o = Range("A1").Font`,
		// reads as that object does, late (issue #685).
		let heldAt: ((node: BodyNode) => HeldObjects) | undefined;
		const heldOf = (stmt: BodyNode, lower: string): string | undefined => (heldAt ??= heldObjectsAt(source, proc, symbols, activity,
			(value, offset) => hostChainType(source, value, offset, memberCtx, (name) => env.has(name) || moduleNames.has(name))))(stmt).classes.get(lower);
		return (stmt) => {
			if (lateBound.size > 0) {
				checkHeldObjects(source, stmt, lateBound, (lower) => heldOf(stmt, lower), defaultQueries, push);
			}
			if (hostDefaults.size > 0) {
				const held = (lower: string): string | undefined => heldOf(stmt, lower)?.toLowerCase();
				for (const span of statementAndBranchSpans(stmt)) {
					for (const hit of hostDefaultReads(source, span, hostDefaults, held)) {
						push(hit.rule, hit.message, { start: span.start + hit.tok.start, end: span.start + hit.tok.end });
					}
				}
			}
			// `If c Then` on a Collection is condition-values' (issues #268, #424).
			const condition = statementTokens(source, stmt.span);
			// `If ws Then`, `ws(1)`, `CStr(ws)`: a type with no default member
			// has no value there either (issue #415, measured in Excel 16.0 on
			// a Worksheet, a Workbook and a Font).
			for (const hit of noDefaultReads(condition, ['if', 'elseif'].includes(tokenText(condition[0])), (lower) => verdictFor(lower) === 'noDefault' && !classOf(lower))) {
				const lower = hit.rawText.toLowerCase();
				const type = env.get(lower)!;
				const nothing = autoInstanced.has(lower) ? '' : `, or '91' while it is Nothing`;
				push('objectDefaultValue', `'${hit.rawText}' is ${article(type)} ${type}, which has no default member, so it has no value to read here. This will raise Run-time error '438': Object doesn't support this property or method${nothing}.`, { start: stmt.span.start + hit.start, end: stmt.span.start + hit.end });
			}
			for (const span of statementAndBranchSpans(stmt)) {
				for (const hit of hostChainReads(source, span, memberCtx, (lower) => env.has(lower) || moduleNames.has(lower), isObjectVariable, defaultQueries)) {
					push(hit.rule, hit.message, { start: span.start + hit.start, end: span.start + hit.end });
				}
				for (const hit of collectionArguments(statementTokens(source, span), isCollection, moduleNames)) {
					const at = { start: span.start + hit.start, end: span.start + hit.end };
					if (hit.compiles) {
						push('objectDefaultValue', `${hit.what} is a Collection: its default member Item needs an index, so ${hit.fn} has no value to read. This will raise Run-time error '450': Wrong number of arguments or invalid property assignment.`, at);
					} else {
						push('collectionOperand', `${hit.what} is a Collection: its default member Item needs an index, so ${hit.fn} has no value to take. This is a VBE compile error: Argument not optional.`, at);
					}
				}
				const created = newObjectLetIntoVariant(source, span, env, proc, arrays, (variable, field) => typeFieldDeclaredType(symbols, procedureSymbolFor(symbols, proc), undefined, variable, field));
				if (created) {
					const verdict = defaultQueries.verdictFor(created.type);
					if (verdict === 'noDefault' || (verdict === 'argument' && normalizeType(created.type) === 'collection')) {
						push(
							'objectDefaultValue',
							verdict === 'noDefault'
								? `'New ${created.type}' is assigned without Set, so its value is read, and ${created.type} has no default member to give one. This will raise Run-time error '438': Object doesn't support this property or method.`
								: `'New ${created.type}' is assigned without Set, so its value is read, and a Collection's default member Item needs an index. This will raise Run-time error '450': Wrong number of arguments or invalid property assignment.`,
							created.span,
						);
					}
				}
				for (const hit of indexedWithoutDefault(statementTokens(source, span), classOf, hasDefault)) {
					push('objectDefaultValue', hit.message, { start: span.start + hit.tok.start, end: span.start + hit.tok.end });
				}
				for (const read of valueReads(source, span, stmt.kind === 'Statement' && stmt.singleLineIfBranches !== undefined && span === stmt.span, isObjectVariable, isTypedValue)) {
					const lower = tokenName(read.tok)!.toLowerCase();
					const cls = classOf(lower);
					const wrongWay = cls && !read.operator && !read.intoTypedValue ? defaultFactsFor(cls).problem : undefined;
					if (wrongWay) {
						push('objectDefaultValue', `'${read.tok.rawText}' is ${article(cls!.name)} ${cls!.name}, ${wrongWay}`, { start: span.start + read.tok.start, end: span.start + read.tok.end });
						continue;
					}
					const verdict = verdictFor(lower);
					if (verdict !== 'noDefault' && verdict !== 'argument') {
						continue;
					}
					const type = env.get(lower)!;
					// DAO checks the missing index itself (issue #464).
					const daoError = verdict === 'argument' && !read.operator && !read.intoTypedValue ? daoWholeValueError(type) : undefined;
					if (daoError) {
						const nothing = autoInstanced.has(lower) ? '' : `, or '91' while it is Nothing`;
						push('objectDefaultValue', `'${read.tok.rawText}' is ${article(type)} ${type}: read whole, its default member reaches an Item that needs an index, so it has no value to read here. This will raise Run-time error ${daoError}${nothing}.`, { start: span.start + read.tok.start, end: span.start + read.tok.end });
						continue;
					}
					// A default member that needs an index raises 450 read as a
					// value; with an operator, or into a typed value, it is a
					// compile error, collection-operand's.
					if (verdict === 'argument' && (read.operator || read.intoTypedValue || !defaultQueries.needsIndex(type))) {
						continue;
					}
					const nothing = autoInstanced.has(lower) ? '' : `, or '91' while it is Nothing`;
					const at: Span = { start: span.start + read.tok.start, end: span.start + read.tok.end };
					push(
						'objectDefaultValue',
						verdict === 'noDefault'
							? `'${read.tok.rawText}' is ${article(type)} ${type}, which has no default member, so it has no value to read here. This will raise Run-time error '438': Object doesn't support this property or method${nothing}.`
							: `'${read.tok.rawText}' is ${article(type)} ${type}: its default member Item needs an index, so it has no value to read here. This will raise Run-time error '450': Wrong number of arguments or invalid property assignment${nothing}.`,
						at,
					);
				}
			}
		};
	};
}

/**
 * Excel's Application gives its Name, "Microsoft Excel", as its value: set,
 * `x + 1`, `x = 0` and `If x Then` raise 13, and `x(1)` does not compile,
 * since Name takes no argument. Names gives its Item, whose argument the
 * call needs: `v = x` set raises 449, and `x & "a"` does not compile, Type
 * mismatch (issue #415, each measured in Excel 16.0).
 */
const EXCEL_DEFAULT_READS: ReadonlySet<string> = new Set(['application', 'names']);
/**
 * Word's Document gives its Name, a file name, which is no number: set,
 * `x + 1` and `If x Then` raise 13. Through an Object, `x(1)` raises 451 and
 * `x = 5` 5861, "'Name' is a read only property" (issue #438, measured in
 * Word 16.0). Typed, those two are compile errors found elsewhere.
 */
const WORD_DEFAULT_READS: ReadonlySet<string> = new Set(['document']);
/** What each type with a String default gives as its value, for the message. */
const NAME_DEFAULTS: Readonly<Record<string, { what: string; value: string }>> = {
	application: { what: 'the Application', value: 'its Name, "Microsoft Excel"' },
	document: { what: 'a Document', value: 'its Name, a file name' },
};
const ARITHMETIC: ReadonlySet<string> = new Set(['-', '*', '/', '\\', '^', 'mod']);
const COMPARISONS: ReadonlySet<string> = new Set(['=', '<>', '<', '>', '<=', '>=', '+']);

function hostDefaultReads(
	source: string,
	span: Span,
	typed: ReadonlyMap<string, string>,
	held: (lower: string) => string | undefined,
): Array<{ tok: VbaToken; rule: 'objectDefaultValue' | 'argumentCount' | 'assignmentTypeMismatch'; message: string }> {
	const toks = statementTokens(source, span);
	const first = firstExecutableTokenIndex(toks);
	if (tokenText(toks[first]) === 'set') {
		return [];
	}
	const target = bareAssignmentTarget(source, span);
	const eq = target ? toks.findIndex((tok) => tok.rawText === '=') : -1;
	const then = ['if', 'elseif'].includes(tokenText(toks[first])) ? toks.findIndex((tok) => tokenText(tok) === 'then') : -1;
	const numeric = (tok: VbaToken | undefined): boolean => tok?.kind === 'integerLiteral' || tok?.kind === 'floatLiteral';
	const out: Array<{ tok: VbaToken; rule: 'objectDefaultValue' | 'argumentCount' | 'assignmentTypeMismatch'; message: string }> = [];
	// `x = 5` on an Object holding a Document (issue #438).
	const targetLower = target?.name.toLowerCase();
	if (targetLower && typed.get(targetLower) === 'object' && held(targetLower) === 'document' && toks[first]?.rawText !== '.') {
		const tok = toks.find((candidate) => tokenName(candidate)?.toLowerCase() === targetLower)!;
		return [{ tok, rule: 'objectDefaultValue', message: `'${tok.rawText}' holds a Document, whose default member Name no Let reaches. This will raise Run-time error '5861': 'Name' is a read only property.` }];
	}
	for (let i = first; i < toks.length; i++) {
		const lower = tokenName(toks[i])?.toLowerCase();
		const declared = lower ? typed.get(lower) : undefined;
		// `nm!Total` is a member access, `nm.Item("Total")` (issue #1743).
		if (!declared || i === eq - 1 || ['.', '!'].includes(toks[i - 1]?.rawText ?? '') || ['.', '!'].includes(toks[i + 1]?.rawText ?? '')) {
			continue;
		}
		// An Object is read as what it holds, late.
		const late = declared === 'object';
		const type = late ? held(lower!) : declared;
		if (!type || !(type in NAME_DEFAULTS || (!late && type === 'names'))) {
			continue;
		}
		const before = i - 1 === eq ? undefined : toks[i - 1];
		const after = toks[i + 1];
		const op = (tok: VbaToken | undefined): string => (tok ? tokenText(tok) || tok.rawText : '');
		const named = NAME_DEFAULTS[type];
		if (named) {
			if (after?.rawText === '(') {
				// Typed, a Document's index is argument-count's from its type library.
				if (late && type === 'document') {
					out.push({ tok: toks[i], rule: 'objectDefaultValue', message: `'${toks[i].rawText}' holds a Document, whose default member Name takes no argument. This will raise Run-time error '451': Property let procedure not defined and property get procedure did not return an object.` });
				} else if (!late && type === 'application') {
					out.push({ tok: toks[i], rule: 'argumentCount', message: `'${toks[i].rawText}' is the Application, whose default member Name takes no argument. This is a VBE compile error: Wrong number of arguments or invalid property assignment.` });
				}
				continue;
			}
			if (held(lower!) !== type) {
				continue;
			}
			const condition = then > 0 && i === first + 1 && i + 1 === then;
			const arithmetic = ARITHMETIC.has(op(after)) || ARITHMETIC.has(op(before));
			const numericCompare = (COMPARISONS.has(op(after)) && numeric(toks[i + 2])) || (COMPARISONS.has(op(before)) && before !== undefined && numeric(toks[i - 2]));
			if (condition || arithmetic || numericCompare) {
				out.push({ tok: toks[i], rule: 'assignmentTypeMismatch', message: `'${toks[i].rawText}' ${late ? 'holds' : 'is'} ${named.what}, whose value is ${named.value}, which is not a number. This will raise Run-time error '13': Type mismatch.` });
			}
			continue;
		}
		// Names.
		if (op(after) === '&' || op(before) === '&') {
			out.push({ tok: toks[i], rule: 'objectDefaultValue', message: `'${toks[i].rawText}' is a Names collection, whose default member Item needs its argument, so '&' has no value to join. This is a VBE compile error: Type mismatch.` });
			continue;
		}
		if (i === eq + 1 && i === toks.length - 1 && held(lower!) === 'names') {
			out.push({ tok: toks[i], rule: 'objectDefaultValue', message: `'${toks[i].rawText}' is a Names collection, whose default member Item needs its argument, so it has no value to read here. This will raise Run-time error '449': Argument not optional.` });
		}
	}
	return out;
}

/**
 * Excel types with no default member that the model does not list in full,
 * so it cannot tell: WorksheetFunction, and Comment, which Range.Comment
 * gives as Nothing where the cell has none (issue #685, each read as a
 * value measured in Excel 16.0: 438, and 91 with no comment).
 */
const EXCEL_NO_DEFAULT: ReadonlySet<string> = new Set(['worksheetfunction', 'comment']);

/**
 * What reading an Object as a value raises when it holds this class: a
 * Collection, Sheets, a Dictionary or Hyperlinks need an index or key, 450;
 * Names its argument, 449; a type with no default member, 438 (issues #415
 * and #685, measured in Excel 16.0). Undefined where the class is not
 * judged here: Application and Document have rules of their own.
 */
function heldValueError(held: string, defaultQueries: ReturnType<typeof createObjectDefaultQueries>): { what: string; error: string } | undefined {
	const key = hostTypeKey(held);
	const needsIndex = "This will raise Run-time error '450': Wrong number of arguments or invalid property assignment.";
	switch (key) {
		case 'collection':
			return { what: 'a Collection, whose default member Item needs an index', error: needsIndex };
		case 'sheets':
			return { what: 'a Sheets collection, whose default member Item needs an index', error: needsIndex };
		case 'scripting.dictionary':
			return { what: 'a Dictionary, whose default member Item needs a key', error: needsIndex };
		case 'names':
			return { what: 'a Names collection, whose default member Item needs its argument', error: "This will raise Run-time error '449': Argument not optional." };
		case 'worksheet or chart':
			return { what: 'a Worksheet or a Chart, neither of which has a default member', error: "This will raise Run-time error '438': Object doesn't support this property or method." };
		case undefined:
		case 'application':
		case 'document':
			return undefined;
	}
	if (EXCEL_NO_DEFAULT.has(key)) {
		const none = key === 'comment' ? ", or '91' while it holds no comment" : '';
		return { what: `${article(held)} ${held}, which has no default member`, error: `This will raise Run-time error '438': Object doesn't support this property or method${none}.` };
	}
	// A class of the project has rules of its own (issue #256).
	const name = held.split('.').pop()!.toLowerCase();
	if (defaultQueries.projectTypeNamed(name) !== undefined) {
		return undefined;
	}
	const verdict = defaultQueries.verdictFor(held);
	return verdict === 'noDefault' ? { what: `${article(held)} ${held}, which has no default member`, error: "This will raise Run-time error '438': Object doesn't support this property or method." }
		: verdict === 'argument' ? { what: `${article(held)} ${held}, whose default member Item needs an index`, error: needsIndex }
			: undefined;
}

/** `x + 1`, `If x Then`, `CStr(x)` and `x = 5` on an Object local that holds a Collection or a host object here. */
function checkHeldObjects(
	source: string,
	stmt: LeafStatementNode,
	lateBound: ReadonlySet<string>,
	heldOf: (lower: string) => string | undefined,
	defaultQueries: ReturnType<typeof createObjectDefaultQueries>,
	push: PushFn,
): void {
	const toks = statementTokens(source, stmt.span);
	if (!toks.some((tok) => lateBound.has(tokenName(tok)?.toLowerCase() ?? '')) || tokenText(toks[0]) === 'set') {
		return;
	}
	const at = (tok: VbaToken): Span => ({ start: stmt.span.start + tok.start, end: stmt.span.start + tok.end });
	const target = bareAssignmentTarget(source, stmt.span);
	if (target && lateBound.has(target.name.toLowerCase()) && heldOf(target.name.toLowerCase())?.toLowerCase() === 'collection') {
		push('objectDefaultValue', `'${target.name}' holds a Collection, whose default member Item needs an index, so a Let cannot reach it. This will raise Run-time error '438': Object doesn't support this property or method.`, target.span);
		return;
	}
	const isLateBound = (name: string): boolean => lateBound.has(name.toLowerCase());
	const reads = [
		...valueReads(source, stmt.span, stmt.kind === 'Statement' && stmt.singleLineIfBranches !== undefined, () => false, () => false).map((read) => read.tok),
		...noDefaultReads(toks, ['if', 'elseif'].includes(tokenText(toks[0])), isLateBound, false),
	];
	for (const tok of reads) {
		const lower = tokenName(tok)?.toLowerCase();
		const held = lower && isLateBound(lower) ? heldOf(lower) : undefined;
		const problem = held ? heldValueError(held, defaultQueries) : undefined;
		if (problem) {
			push('objectDefaultValue', `'${tok.rawText}' holds ${problem.what}, so it has no value to read here. ${problem.error}`, at(tok));
		}
	}
}

/**
 * Plain names read as a value where valueReads does not look: the whole
 * condition of an If or ElseIf, an index `x(1)` with no member after it, and
 * a whole argument of a built-in that reads one value. Offsets are the
 * statement's. Indexed reads can be excluded when judging the whole object.
 */
function noDefaultReads(toks: readonly VbaToken[], ifHead: boolean, judged: (lower: string) => boolean, includeIndexed = true): VbaToken[] {
	const out: VbaToken[] = [];
	const then = ifHead ? toks.findIndex((tok) => tokenText(tok) === 'then') : -1;
	if (then === 2 && tokenName(toks[1]) && judged(tokenName(toks[1])!.toLowerCase())) {
		out.push(toks[1]);
	}
	for (let i = 0; i < toks.length; i++) {
		const name = tokenName(toks[i]);
		if (!name || !judged(name.toLowerCase()) || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!') {
			continue;
		}
		const close = includeIndexed && toks[i + 1]?.rawText === '(' ? matchParenFrom(toks, i + 1) : -1;
		const indexed = close > i + 2 && toks[close + 1]?.rawText !== '.' && toks[close + 1]?.rawText !== '=';
		const argument = toks[i + 1]?.rawText !== '(' && toks[i + 1]?.rawText !== '.' && ['(', ','].includes(toks[i - 1]?.rawText ?? '')
			&& [')', ','].includes(toks[i + 1]?.rawText ?? '') && ONE_VALUE_BUILTINS.has(tokenText(toks[builtinNameBefore(toks, i)]));
		if (indexed || argument) {
			out.push(toks[i]);
		}
	}
	return out;
}

/**
 * Built-ins whose argument takes a value, measured in Excel 16.0 with a
 * Collection (issue #242): a typed parameter refuses it while compiling,
 * `Len(c)`, `CStr(c)`, `Abs(c)`; a Variant one asks the Item for a value
 * at run time and raises 450, `InStr(c, "a")`, `Format(c)`, `Hex(c)`.
 * `TypeName(c)` and `IsNumeric(c)` read no value.
 */
const REFUSING_BUILTINS: ReadonlySet<string> = new Set([
	'len', 'cstr', 'val', 'clng', 'cdbl', 'cint', 'cbool', 'cdate', 'trim$', 'ucase$', 'lcase$',
	'instrrev', 'asc', 'chr', 'abs',
]);
const VALUE_READING_BUILTINS: ReadonlySet<string> = new Set([
	'instr', 'format', 'ucase', 'lcase', 'trim', 'ltrim', 'rtrim', 'left', 'right', 'mid', 'cvar', 'strcomp', 'hex',
]);

/**
 * A Collection, a variable or `New Collection`, as the first argument of
 * one of those built-ins. Offsets are the statement's.
 */
function collectionArguments(
	toks: readonly VbaToken[],
	isCollection: (lower: string) => boolean,
	moduleNames: ReadonlySet<string>,
): Array<{ start: number; end: number; fn: string; what: string; compiles: boolean }> {
	const out: Array<{ start: number; end: number; fn: string; what: string; compiles: boolean }> = [];
	for (let i = 0; i + 2 < toks.length; i++) {
		// `Trim$(` lexes as Trim and a `$` of its own.
		const suffixed = toks[i + 1].rawText === '$';
		const fn = toks[i].rawText.toLowerCase() + (suffixed ? '$' : '');
		const open = suffixed ? i + 2 : i + 1;
		const refuses = REFUSING_BUILTINS.has(fn);
		if ((!refuses && !VALUE_READING_BUILTINS.has(fn)) || toks[open]?.rawText !== '(' || moduleNames.has(toks[i].rawText.toLowerCase())) {
			continue;
		}
		const qualified = toks[i - 1]?.rawText === '.';
		if (qualified && tokenText(toks[i - 2]) !== 'vba') {
			continue;
		}
		const a = toks[open + 1];
		if (!a) {
			continue;
		}
		const created = tokenText(a) === 'new' && tokenText(toks[open + 2]) === 'collection';
		const last = created ? open + 2 : open + 1;
		const closes = toks[last + 1]?.rawText === ')' || toks[last + 1]?.rawText === ',';
		const name = tokenName(a)?.toLowerCase();
		if (!closes || (!created && (!name || !isCollection(name)))) {
			continue;
		}
		out.push({
			start: a.start,
			end: toks[last].end,
			fn: toks[i].rawText + (suffixed ? '$' : ''),
			what: created ? "'New Collection'" : `'${a.rawText}'`,
			compiles: !refuses,
		});
	}
	return out;
}

/**
 * The names a statement reads as a value: the whole value of a Let
 * (`s = c`), an item Debug.Print prints (`Debug.Print "a"; c`), and an operand
 * of a scalar operator (`c & "x"`). A name followed by `(`, `.` or `!`, or
 * after a `.` or `!`, is a call or a member access, not the object's own
 * value: `"x" & rst!Field1` reads a Field (issue #1743).
 */
function valueReads(
	source: string,
	span: Span,
	ifHead: boolean,
	isObjectVariable: (name: string) => boolean,
	isTypedValue: (name: string) => boolean,
): Array<{ tok: VbaToken; operator: boolean; intoTypedValue?: boolean }> {
	const toks = statementTokens(source, span);
	const first = firstExecutableTokenIndex(toks);
	const head = tokenText(toks[first]);
	if (head === 'set') {
		return [];
	}
	const out: Array<{ tok: VbaToken; operator: boolean; intoTypedValue?: boolean }> = [];
	const plainName = (i: number): boolean => tokenName(toks[i]) !== undefined
		&& !['.', '!'].includes(toks[i - 1]?.rawText ?? '') && !['(', '.', '!'].includes(toks[i + 1]?.rawText ?? '');
	const target = bareAssignmentTarget(source, span);
	const eq = target ? toks.findIndex((tok) => tok.rawText === '=') : -1;
	if (target) {
		const value = target.valueTokens.filter((tok) => tok.kind !== 'comment');
		// A Let into an object variable is set-required's.
		if (value.length === 1 && eq + 1 === toks.indexOf(value[0]) && plainName(eq + 1) && !isObjectVariable(target.name)) {
			out.push({ tok: value[0], operator: false, intoTypedValue: isTypedValue(target.name) });
		}
	}
	if (head === 'debug' && toks[first + 1]?.rawText === '.' && tokenText(toks[first + 2]) === 'print') {
		let depth = 0;
		for (let i = first + 3; i < toks.length; i++) {
			const raw = toks[i].rawText;
			depth += raw === '(' ? 1 : raw === ')' ? -1 : 0;
			const before = toks[i - 1]?.rawText;
			const after = toks[i + 1]?.rawText;
			const alone = (i === first + 3 || before === ',' || before === ';') && (after === undefined || after === ',' || after === ';' || toks[i + 1].kind === 'comment');
			if (depth === 0 && alone && plainName(i)) {
				out.push({ tok: toks[i], operator: false });
			}
		}
	}
	const then = ifHead ? toks.findIndex((tok) => tokenText(tok) === 'then') : -1;
	const limit = then > 0 ? then : toks.length;
	// Whole Let/Print values have no adjacent scalar operator. Each token
	// below is visited once, so operator reads cannot duplicate earlier reads.
	for (let i = first; i < limit; i++) {
		if (i === eq - 1 || !plainName(i)) {
			continue;
		}
		const previous = i - 1 === eq ? undefined : toks[i - 1];
		const isOperator = (tok: VbaToken | undefined): boolean => tok !== undefined
			&& ((tok.kind === 'operator' && SCALAR_OPERATORS.has(tok.rawText)) || tokenText(tok) === 'mod');
		if (isOperator(toks[i + 1]) || isOperator(previous)) {
			out.push({ tok: toks[i], operator: true });
		}
	}
	return out;
}

/**
 * The host type an Excel expression of globals and members gives:
 * `ActiveWorkbook.Names` a Names, `Range("A1").Font` a Font, and
 * ActiveSheet a Worksheet or a Chart. Undefined for anything the source
 * declares, or the model does not type.
 */
function hostChainType(
	source: string,
	chain: readonly VbaToken[],
	offset: number,
	memberCtx: MemberCompletionContext,
	declared: (lower: string) => boolean,
): string | undefined {
	const head = tokenName(chain[0])?.toLowerCase();
	if (!head || declared(head) || (memberCtx.model?.hostName ?? 'Excel') !== 'Excel') {
		return undefined;
	}
	if (chain.length === 1) {
		return head === 'activesheet' ? ACTIVE_SHEET_HELD : head === 'activeworkbook' || head === 'thisworkbook' ? 'Workbook'
			: head === 'worksheetfunction' ? 'WorksheetFunction' : undefined;
	}
	return chain.some((tok) => tok.rawText === '.') ? inferMemberExpressionType(source, [...chain], offset, memberCtx)?.type : undefined;
}

/** A host type's lowercased name, Excel's prefix off; the Worksheets property gives a Sheets object (issue #404). */
function hostTypeKey(type: string | undefined): string | undefined {
	return normalizeType(type)?.replace(/^excel\./, '').replace(/^worksheets$/, 'sheets');
}

/**
 * A host object read whole as a value, `v = ActiveWorkbook.Names`,
 * `CStr(Range("A1").Font)` or `ActiveWorkbook & ""` (issue #685, measured
 * in Excel 16.0): the expression's type, from the host's model, decides.
 * One with no default member raises 438. Names, whose Item needs its
 * argument, raises 449 read whole and does not compile with `&` or in a
 * built-in (Type mismatch); Sheets raises 450 and does not compile there
 * (Argument not optional). ActiveSheet is a Worksheet or a Chart, and
 * neither has a default member.
 */
function hostChainReads(
	source: string,
	span: Span,
	memberCtx: MemberCompletionContext,
	declared: (lower: string) => boolean,
	isObjectVariable: (name: string) => boolean,
	defaultQueries: ReturnType<typeof createObjectDefaultQueries>,
): Array<{ start: number; end: number; rule: 'objectDefaultValue' | 'collectionOperand'; message: string }> {
	const toks = statementTokens(source, span);
	const first = firstExecutableTokenIndex(toks);
	if (tokenText(toks[first]) === 'set' || (memberCtx.model?.hostName ?? 'Excel') !== 'Excel') {
		return [];
	}
	const target = bareAssignmentTarget(source, span);
	const eq = target && !isObjectVariable(target.name) ? toks.findIndex((tok) => tok.rawText === '=') : -1;
	const out: Array<{ start: number; end: number; rule: 'objectDefaultValue' | 'collectionOperand'; message: string }> = [];
	for (let i = eq < 0 ? first : eq + 1; i < toks.length; i++) {
		if (!tokenName(toks[i]) || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!') {
			continue;
		}
		// The chain from here: names, `.member` and `(arguments)`.
		let end = i;
		while (end + 1 < toks.length) {
			if (toks[end + 1].rawText === '(') {
				const close = matchParenFrom(toks, end + 1);
				if (close < 0) {
					break;
				}
				end = close;
			} else if (toks[end + 1].rawText === '.' && tokenName(toks[end + 2])) {
				end += 2;
			} else {
				break;
			}
		}
		const chain = toks.slice(i, end + 1);
		const start = i;
		const before = toks[start - 1];
		const after = toks[end + 1];
		const whole = start === eq + 1 && eq >= 0 && end === toks.length - 1;
		const joined = before?.rawText === '&' || after?.rawText === '&';
		const builtin = before?.rawText === '(' && after?.rawText === ')' && tokenText(toks[start - 2]) === 'cstr' && toks[start - 3]?.rawText !== '.';
		// Not read whole here, its parts may be: `CStr(ActiveWorkbook)`.
		if (!whole && !joined && !builtin) {
			continue;
		}
		const type = hostChainType(source, chain, span.start, memberCtx, declared);
		const normalized = hostTypeKey(type);
		if (!type || !normalized) {
			continue;
		}
		i = end;
		const shown = chain.map((tok) => tok.rawText).join('');
		const at = { start: chain[0].start, end: chain[chain.length - 1].end };
		// Through ActiveSheet, an Object, the rest is bound late: what would
		// not compile raises when it runs.
		const late = tokenText(chain[0]) === 'activesheet' && chain.length > 1;
		const verdict = normalized === 'worksheet or chart' || EXCEL_NO_DEFAULT.has(normalized) ? 'noDefault' : normalized === 'sheets' ? 'argument' : defaultQueries.verdictFor(type);
		if (verdict === 'noDefault') {
			const what = normalized === 'worksheet or chart' ? 'a Worksheet or a Chart, neither of which has' : `${article(type)} ${type}, which has`;
			const none = normalized === 'comment' ? ", or '91' where the cell has no comment" : '';
			out.push({ ...at, rule: 'objectDefaultValue', message: `'${shown}' is ${what} no default member, so it has no value to read here. This will raise Run-time error '438': Object doesn't support this property or method${none}.` });
		} else if (normalized === 'names') {
			out.push(whole || late
				? { ...at, rule: 'objectDefaultValue', message: `'${shown}' is a Names collection, whose default member Item needs its argument, so it has no value to read here. This will raise Run-time error '449': Argument not optional.` }
				: { ...at, rule: 'objectDefaultValue', message: `'${shown}' is a Names collection, whose default member Item needs its argument, so it has no value to take here. This is a VBE compile error: Type mismatch.` });
		} else if (verdict === 'argument' && (normalized === 'sheets' || late)) {
			const what = normalized === 'sheets' ? 'a Sheets collection' : `${article(type)} ${type}`;
			out.push(whole || late
				? { ...at, rule: 'objectDefaultValue', message: `'${shown}' is ${what}, whose default member Item needs an index, so it has no value to read here. This will raise Run-time error '450': Wrong number of arguments or invalid property assignment.` }
				: { ...at, rule: 'collectionOperand', message: `'${shown}' is ${what}, whose default member Item needs an index, so it has no value to take here. This is a VBE compile error: Argument not optional.` });
		}
	}
	return out;
}

/**
 * `v = New Collection` into a Variant, or into the Function's own result: a
 * Let, which reads the new object's default value (issue #219, measured in
 * Excel 16.0; `Set v = New Collection` runs). Into a typed scalar the VBE
 * refuses it while compiling, which is not judged here.
 */
function newObjectLetIntoVariant(
	source: string,
	span: Span,
	env: ReadonlyMap<string, string>,
	proc: ProcedureNode,
	arrays: ReadonlySet<string>,
	fieldType: (variable: string, field: string) => { asType?: string } | undefined,
): { type: string; span: Span } | undefined {
	const target = bareAssignmentTarget(source, span);
	if (!target) {
		return newObjectLetIntoVariantPart(statementTokens(source, span), span, env, arrays, fieldType);
	}
	const value = target.valueTokens.filter((tok) => tok.kind !== 'comment');
	if (value.length !== 2 || tokenText(value[0]) !== 'new' || !tokenName(value[1])) {
		return undefined;
	}
	const lower = target.name.toLowerCase();
	const isResult = proc.procKind === 'Function' && lower === proc.name.toLowerCase();
	if (!isResult && !env.has(lower)) {
		return undefined;
	}
	const declared = normalizeType(isResult ? proc.returnType : env.get(lower));
	if ((declared !== undefined && declared !== 'variant') || (isResult && proc.typeSuffix)) {
		return undefined;
	}
	return { type: value[1].rawText, span: { start: span.start + value[0].start, end: span.start + value[1].end } };
}

/**
 * `v(0) = New Collection` with v an array of Variant, and `t.v = New
 * Collection` with v a Variant field: the Let reads the object's value as
 * a whole variable's does (issue #306, measured in Excel 16.0: 450).
 */
function newObjectLetIntoVariantPart(
	all: readonly VbaToken[],
	span: Span,
	env: ReadonlyMap<string, string>,
	arrays: ReadonlySet<string>,
	fieldType: (variable: string, field: string) => { asType?: string } | undefined,
): { type: string; span: Span } | undefined {
	const toks = all.filter((tok) => tok.kind !== 'comment');
	let i = firstExecutableTokenIndex(toks);
	if (tokenText(toks[i]) === 'let') {
		i++;
	}
	const name = tokenName(toks[i]);
	if (!name) {
		return undefined;
	}
	let equals = -1;
	let declared: string | undefined;
	if (toks[i + 1]?.rawText === '(' && arrays.has(name.toLowerCase())) {
		equals = matchParenFrom(toks, i + 1) + 1;
		declared = env.get(name.toLowerCase());
	} else if (toks[i + 1]?.rawText === '.' && tokenName(toks[i + 2]) && toks[i + 3]?.rawText === '=') {
		const field = fieldType(name, toks[i + 2].rawText);
		if (!field) {
			return undefined;
		}
		equals = i + 3;
		declared = field.asType;
	}
	const value = toks.slice(equals + 1);
	const type = normalizeType(declared);
	if (equals <= i || toks[equals]?.rawText !== '=' || (type !== undefined && type !== 'variant')
		|| value.length !== 2 || tokenText(value[0]) !== 'new' || !tokenName(value[1])) {
		return undefined;
	}
	return { type: value[1].rawText, span: { start: span.start + value[0].start, end: span.start + value[1].end } };
}

/** The DISPID a member's attribute gives it: 0 for the default, -4 for the enumerator. */
function dispatchId(member: VbaProjectClassMember): number | undefined {
	const attr = (member.attributes ?? []).find((candidate) => /^vb_(var)?usermemid$/i.test(candidate.name));
	const raw = attr?.valueRaw.trim() ?? '';
	const value = raw.startsWith('-') ? parseVbaIntegerLiteral(raw.slice(1)) : parseVbaIntegerLiteral(raw);
	return value === undefined ? undefined : raw.startsWith('-') ? -value : value;
}

/** Why reading a class's default member with no argument fails, or undefined. */
function defaultReadProblem(member: VbaProjectClassMember | undefined): string | undefined {
	if (!member) {
		return undefined;
	}
	const first = /^[^(]*\(([^,)]*)/.exec(member.signature ?? '')?.[1]?.trim() ?? '';
	// The signature writes an Optional parameter in brackets: `Item([i As Long = 1])`.
	if (first !== '' && !first.startsWith('[') && !/^paramarray\b/i.test(first)) {
		return `whose default member ${member.name} takes an argument this read does not give. This will raise Run-time error '449': Argument not optional.`;
	}
	// Let evaluates the class default only once, even when it returns an object.
	// Its return type alone cannot establish a failure at this read.
	return undefined;
}

/** `c(1)` on a class with no default member to take the index. */
function indexedWithoutDefault(
	toks: readonly VbaToken[],
	classOf: (lower: string) => VbaProjectClassMembers | undefined,
	hasDefault: (cls: VbaProjectClassMembers) => boolean,
): Array<{ tok: VbaToken; message: string }> {
	const out: Array<{ tok: VbaToken; message: string }> = [];
	for (let i = 0; i + 1 < toks.length; i++) {
		const lower = tokenName(toks[i])?.toLowerCase();
		const cls = lower && toks[i + 1].rawText === '(' && toks[i - 1]?.rawText !== '.' && toks[i - 1]?.rawText !== '!' ? classOf(lower) : undefined;
		if (cls && !hasDefault(cls)) {
			out.push({ tok: toks[i], message: `'${toks[i].rawText}' is ${article(cls.name)} ${cls.name}, which has no default member to take an index. This will raise Run-time error '438': Object doesn't support this property or method.` });
		}
	}
	return out;
}

/** `For Each v In c` over a class: the -4 member it needs, and what that returns. */
function checkForEachEnumerators(
	body: readonly BodyNode[],
	classOf: (lower: string) => VbaProjectClassMembers | undefined,
	enumeratorFor: (cls: VbaProjectClassMembers) => VbaProjectClassMember | undefined,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const node of body) {
		if (activity?.isInactive(node.span)) {
			continue;
		}
		if (node.kind === 'ForBlock' && node.each && node.sourceExpressionSpan) {
			const over = node.sourceExpression?.trim() ?? '';
			const cls = /^[\p{L}_][\p{L}\p{N}_]*$/u.test(over) ? classOf(over.toLowerCase()) : undefined;
			const enumerator = cls ? enumeratorFor(cls) : undefined;
			const returns = normalizeType(enumerator?.returns);
			if (cls && !enumerator) {
				push('objectDefaultValue', `'${over}' is ${article(cls.name)} ${cls.name}, which has no member marked VB_UserMemId = -4 for For Each to ask for its elements. This will raise Run-time error '438': Object doesn't support this property or method.`, node.sourceExpressionSpan);
			} else if (cls && enumerator && returns === 'collection') {
				push('objectDefaultValue', `'${over}' is ${article(cls.name)} ${cls.name}, whose enumerator ${enumerator.name} returns a Collection, not the enumerator object For Each needs. This will raise Run-time error '451': Property let procedure not defined and property get procedure did not return an object.`, node.sourceExpressionSpan);
			}
		}
		if (node.kind === 'IfBlock') {
			for (const branch of node.branches) {
				if (!activity?.isInactive(branch.headerSpan)) {
					checkForEachEnumerators(branch.body, classOf, enumeratorFor, activity, push);
				}
			}
		} else if ('body' in node && Array.isArray(node.body)) {
			checkForEachEnumerators(node.body as BodyNode[], classOf, enumeratorFor, activity, push);
		}
	}
}

function article(type: string): string {
	return /^[aeiou]/i.test(type) ? 'an' : 'a';
}
