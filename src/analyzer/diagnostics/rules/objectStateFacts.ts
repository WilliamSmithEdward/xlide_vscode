// Object-state module facts and qualified module-variable tracking (issues #240, #343, #562, #1411).

import type { MemberCompletionContext } from '../../completion/memberAccess';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { VbaToken } from '../../lexer/tokenKinds';
import type {
	BodyNode,
	LeafStatementNode,
	ModuleNode,
	ProcedureNode,
} from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { VbaSymbol } from '../../symbols/symbolModel';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import { statementLabelDeclarations } from '../../flow/procedureLabels';
import {
	createObjectAssignmentTypeResolver,
	createObjectDefaultQueries,
	functionResultFor,
	tokensMayRunCode,
} from '../typeInference';
import { OBJECT_NOTHING } from '../straightLineValues';
import { splitTopLevelTokenGroups } from '../../lexer/tokenHelpers';
import {
	activeModuleMembers,
	blockHeaderLineSpan,
	blockHeaderStatements,
	isInactiveNode,
	matchParenFrom,
	rawExpressionTokens,
	statementAndBranchSpans,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from '../walker';
import { t } from '../../i18n';

export interface LocalObjectVariable {
	name: string;
	asType: string;
	/**
	 * A Function's own result: Nothing until the function Sets it, so a Let
	 * into it raises 91 (issue #193). Only a Let reads it; inside the function
	 * its name with a dot or in a With is a recursive call.
	 */
	letOnly?: boolean;
	/** A Variant: Nothing only once `Set v = Nothing` (issue #343). Only member reads are judged. */
	variant?: boolean;
	/** A variable of the module, followed from `Set mc = Nothing` in the procedure (issue #618). */
	module?: boolean;
}

export type ObjectVariableState = 'unset' | 'set' | 'unknown';

export type ObjectTypeResolver = ReturnType<typeof createObjectAssignmentTypeResolver>;
export type ObjectDefaultQueries = ReturnType<typeof createObjectDefaultQueries>;

/** A standard module's object variable named through its module: `Module2.g`. */
export interface QualifiedModuleObject {
	display: string;
	/** In the module's own code, the bare name a reset may use: `Set g = Nothing`. */
	bare?: string;
}

/**
 * The qualified module variables a procedure may set to Nothing, for the
 * object walk to follow: none unless its text has a qualified reset, or a
 * bare one in code that names its own module.
 */
export function qualifiedResetCandidates(
	source: string,
	member: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	memberCtx: MemberCompletionContext,
	resolveObjectType: ObjectTypeResolver,
): Map<string, QualifiedModuleObject> {
	const text = source.slice(member.span.start, member.span.end);
	const qualifiedReset = /\bset\s+[\w[\]]+\s*\.\s*[\w[\]]+\s*=\s*nothing\b/i.test(text);
	if (!qualifiedReset && !(/\bset\s+[\w[\]]+\s*=\s*nothing\b/i.test(text) && text.toLowerCase().includes(`${symbols.moduleName.toLowerCase()}.`))) {
		return new Map();
	}
	return qualifiedModuleObjects(symbols, member, memberCtx, resolveObjectType);
}

/** What the object walk asks of the qualified module variables it follows. */
export interface QualifiedModuleTracking {
	onStatement(stmt: LeafStatementNode): void;
	onBlock(node: BodyNode): void;
	/** The followed variables a statement in a nested block may change. */
	touches(stmt: LeafStatementNode): string[];
}

/**
 * `Set Module2.g = Nothing` and then `Module2.g.Count`: the module variable is
 * Nothing at the read, which raises 91 (issue #1411, measured in Excel, Word,
 * PowerPoint and Access 16.0, for Print, Call, a labelled line, With, an If's
 * condition and an assignment). Each variable is a `module2.g` key in the
 * walk's state, so blocks, If arms, loops and jumps treat it as they treat a
 * local. A statement that may run code, or names the variable other than to
 * read a member of it, may change it; so may an If whose condition names it,
 * which may be its guard.
 */
export function qualifiedModuleTracking(
	source: string,
	member: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	objects: ReadonlyMap<string, QualifiedModuleObject>,
	state: Map<string, ObjectVariableState>,
	report: PushFn,
): QualifiedModuleTracking {
	// The followed name at token i, as its key.
	const qualifiedAt = (toks: readonly VbaToken[], i: number): string | undefined => {
		const qualifier = tokenName(toks[i]);
		const name = tokenName(toks[i + 2]);
		if (!qualifier || !name || toks[i + 1]?.rawText !== '.' || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!') {
			return undefined;
		}
		const key = `${qualifier.toLowerCase()}.${name.toLowerCase()}`;
		return objects.has(key) ? key : undefined;
	};
	const memberRead = (toks: readonly VbaToken[], i: number): boolean =>
		(toks[i + 3]?.rawText === '.' || toks[i + 3]?.rawText === '!') && tokenName(toks[i + 4]) !== undefined;
	const reportReads = (toks: readonly VbaToken[], offset: number, end: number): void => {
		for (let i = 0; i + 4 < end; i++) {
			const key = qualifiedAt(toks, i);
			if (key && state.get(key) === 'unset' && memberRead(toks, i)) {
				report(
					'objectVariableNotSet',
					`Object variable '${objects.get(key)!.display}' is Nothing before member access. This will raise Run-time error '91': Object variable or With block variable not set.`,
					{ start: offset + toks[i].start, end: offset + toks[i + 2].end },
				);
			}
		}
	};
	const mayChange = (toks: readonly VbaToken[]): boolean => {
		const rest: VbaToken[] = [];
		let named = false;
		for (let i = 0; i < toks.length; i++) {
			if (qualifiedAt(toks, i)) {
				named ||= !memberRead(toks, i);
				i += 2;
				continue;
			}
			rest.push(toks[i]);
		}
		return named || tokensMayRunCode(rest, member, symbols);
	};
	const demoteAll = (): void => {
		for (const key of objects.keys()) {
			if (state.get(key) === 'unset') {
				state.set(key, 'unknown');
			}
		}
	};
	// `Set Module2.g = ...`, or `Set g = ...` in Module2's own code.
	const resetOf = (toks: readonly VbaToken[]): { key: string; value: VbaToken[] } | undefined => {
		if (tokenText(toks[0]) !== 'set') {
			return undefined;
		}
		const qualified = qualifiedAt(toks, 1);
		const bare = qualified ? undefined : tokenName(toks[1])?.toLowerCase();
		const key = qualified ?? [...objects].find(([, object]) => bare !== undefined && object.bare === bare)?.[0];
		const equals = qualified ? 4 : 2;
		return key && toks[equals]?.rawText === '='
			? { key, value: toks.slice(equals + 1).filter((tok) => tok.kind !== 'comment') }
			: undefined;
	};
	const onStatement = (stmt: LeafStatementNode): void => {
		const toks = statementTokensAfterLeadingLabel(source, stmt.span);
		// A single-line If always reads its condition; its arms may not run.
		const thenIndex = statementAndBranchSpans(stmt).length > 1 ? toks.findIndex((tok) => tokenText(tok) === 'then') : -1;
		reportReads(toks, stmt.span.start, thenIndex > 0 ? thenIndex : toks.length);
		const reset = thenIndex > 0 ? undefined : resetOf(toks);
		if (reset) {
			const nothing = reset.value.length === 1 && tokenText(reset.value[0]) === 'nothing';
			state.set(reset.key, nothing ? 'unset' : 'unknown');
			if (tokensMayRunCode(reset.value, member, symbols)) {
				demoteAll();
			}
			return;
		}
		if (mayChange(toks)) {
			demoteAll();
		}
	};
	return {
		onStatement,
		onBlock: (node) => {
			if (node.kind === 'WithBlock') {
				const header = statementTokensAfterLeadingLabel(source, blockHeaderLineSpan(source, node.span));
				const key = tokenText(header[0]) === 'with' && header.length === 4 ? qualifiedAt(header, 1) : undefined;
				if (key && state.get(key) === 'unset') {
					report(
						'objectVariableNotSet',
						`Object variable '${objects.get(key)!.display}' is Nothing before With member access. This will raise Run-time error '91': Object variable or With block variable not set.`,
						{ start: node.span.start + header[1].start, end: node.span.start + header[3].end },
					);
				}
				return;
			}
			if (node.kind === 'IfBlock') {
				node.branches.forEach((branch, index) => {
					if (branch.branchKind === 'else') {
						return;
					}
					const toks = statementTokens(source, branch.headerSpan);
					// The first condition always runs; a later one only when those before fail.
					if (index === 0) {
						reportReads(toks, branch.headerSpan.start, toks.length);
					}
					if (toks.some((_, i) => qualifiedAt(toks, i) !== undefined) || tokensMayRunCode(toks, member, symbols)) {
						demoteAll();
					}
				});
				return;
			}
			if (node.kind === 'SelectBlock' || node.kind === 'DoBlock' || node.kind === 'WhileBlock' || node.kind === 'ForBlock') {
				const { before } = blockHeaderStatements(source, node);
				if (before) {
					onStatement(before);
				}
			}
		},
		touches: (stmt) => statementAndBranchSpans(stmt).some((span) => mayChange(statementTokensAfterLeadingLabel(source, span)))
			? [...objects.keys()]
			: [],
	};
}

/**
 * The standard modules' object variables a procedure can name through their
 * module, by `module.variable`: every Public one of the project's other
 * standard modules, and each of this module's own when it is a standard
 * module. `As New` ones are never Nothing at a read. None when a local, a
 * parameter or a variable of this module takes the module's name.
 */
function qualifiedModuleObjects(
	symbols: ReturnType<typeof buildModuleSymbols>,
	member: ProcedureNode,
	memberCtx: MemberCompletionContext,
	resolveObjectType: ObjectTypeResolver,
): Map<string, QualifiedModuleObject> {
	const procSym = procedureSymbolFor(symbols, member);
	const locals = new Set((procSym?.children ?? []).map((child) => child.name.toLowerCase()));
	const moduleVariables = new Set((symbols.root.children ?? []).filter((child) => child.kind === 'moduleVariable').map((child) => child.name.toLowerCase()));
	const shadowed = (moduleName: string): boolean => locals.has(moduleName.toLowerCase()) || moduleVariables.has(moduleName.toLowerCase());
	const tracked = (symbol: VbaSymbol): boolean => symbol.kind === 'moduleVariable' && !symbol.isArray && !symbol.isAutoInstantiated
		&& !!symbol.asType && resolveObjectType(symbol.asType) !== undefined;
	const out = new Map<string, QualifiedModuleObject>();
	const own = symbols.moduleName.toLowerCase();
	for (const symbol of memberCtx.projectSymbols ?? []) {
		if (symbol.moduleName.toLowerCase() !== own && tracked(symbol) && !shadowed(symbol.moduleName)) {
			out.set(`${symbol.moduleName.toLowerCase()}.${symbol.name.toLowerCase()}`, { display: `${symbol.moduleName}.${symbol.name}` });
		}
	}
	if (symbols.moduleKind === 'standard' && !shadowed(symbols.moduleName)) {
		for (const symbol of symbols.root.children ?? []) {
			if (tracked(symbol)) {
				const lower = symbol.name.toLowerCase();
				out.set(`${own}.${lower}`, { display: `${symbols.moduleName}.${symbol.name}`, ...(locals.has(lower) ? {} : { bare: lower }) });
			}
		}
	}
	return out;
}

/** Words that raise or end before a Function could return: Err.Raise, Error, End, Stop. */
const PREEMPTING_WORDS: ReadonlySet<string> = new Set(['raise', 'error', 'stop']);

/**
 * The Functions of the module, by lowercased name, that return an object
 * and never name their result: each returns Nothing (issue #240, measured
 * in Excel 16.0), so `F().Count` raises 91. A body that may raise or end
 * first is left out.
 */
export function functionsReturningNothing(
	source: string,
	mod: ModuleNode,
	resolveObjectType: ObjectTypeResolver,
	activity: ConditionalActivityTracker | undefined,
): Map<string, ProcedureNode> {
	const out = new Map<string, ProcedureNode>();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure' || member.procKind !== 'Function' || !member.returnType || /\(\s*\)\s*$/.test(member.returnType)) {
			continue;
		}
		if (resolveObjectType(member.returnType) === undefined) {
			continue;
		}
		const lower = member.name.toLowerCase();
		const body = statementTokens(source, { start: member.span.start, end: member.span.end });
		// The header names it once and `End Function` closes it. `Set F =
		// Nothing` names it and still returns Nothing (issue #343).
		const named = body.filter((tok, i) => tokenName(tok)?.toLowerCase() === lower
			&& !(tokenText(body[i - 1]) === 'set' && body[i + 1]?.rawText === '=' && tokenText(body[i + 2]) === 'nothing')).length;
		const preempts = body.some((tok, i) => PREEMPTING_WORDS.has(tokenText(tok)) || (tokenText(tok) === 'end' && i > 0 && !['function', 'if', 'select', 'with', 'sub', 'property'].includes(tokenText(body[i + 1]))));
		if (named === 1 && !preempts) {
			out.set(lower, member);
		}
	}
	return out;
}

/** `F().Count` or `F.Count` on a Function that returns Nothing. Offsets are the statement's. */
export function nothingResultMemberAccess(
	source: string,
	toks: readonly VbaToken[],
	functions: ReadonlyMap<string, ProcedureNode>,
): Array<{ start: number; end: number; message: string }> {
	const out: Array<{ start: number; end: number; message: string }> = [];
	for (let i = 0; i < toks.length - 1; i++) {
		const fn = functions.get(tokenName(toks[i])?.toLowerCase() ?? '');
		if (!fn || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!') {
			continue;
		}
		let end = i;
		if (toks[i + 1].rawText === '(') {
			let depth = 0;
			for (let k = i + 1; k < toks.length; k++) {
				depth += toks[k].rawText === '(' ? 1 : toks[k].rawText === ')' ? -1 : 0;
				if (depth === 0) {
					end = k;
					break;
				}
			}
		} else if (fn.params.length > 0) {
			continue;
		}
		if (toks[end + 1]?.rawText !== '.' || !tokenName(toks[end + 2])) {
			continue;
		}
		const setsNothing = fn.body.length > 0 && new RegExp(`\\bset\\s+${fn.name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s*=\\s*nothing\\b`, 'i').test(source.slice(fn.span.start, fn.span.end));
		out.push({
			start: toks[i].start,
			end: toks[end].end,
			message: t('vba.diag.objectState.functionAndHasNoObjectTo', { name: fn.name, arg: setsNothing ? 'sets its result to Nothing' : 'never sets its result, so it returns Nothing', token: toks[end + 2].rawText }),
		});
	}
	return out;
}

/**
 * `MaybeColl(False).Count`: an object Function of the module called with
 * literal arguments, which leave its result Nothing (issue #562). Offsets
 * are the statement's.
 */
export function nothingCallMemberAccess(
	source: string,
	toks: readonly VbaToken[],
	functions: ReadonlyMap<string, ProcedureNode>,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
): Array<{ start: number; end: number; message: string }> {
	const out: Array<{ start: number; end: number; message: string }> = [];
	for (let i = 0; i + 1 < toks.length; i++) {
		const fn = functions.get(tokenName(toks[i])?.toLowerCase() ?? '');
		if (!fn || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!' || toks[i + 1].rawText !== '(') {
			continue;
		}
		const close = matchParenFrom(toks, i + 1);
		if (close < 0 || toks[close + 1]?.rawText !== '.' || !tokenName(toks[close + 2])) {
			continue;
		}
		const args = splitTopLevelTokenGroups(toks, i + 2, ',', close);
		const literal = (arg: readonly VbaToken[]): boolean => {
			const parts = arg.filter((tok) => tok.kind !== 'comment');
			const atom = parts[0]?.rawText === '-' ? parts.slice(1) : parts;
			return atom.length === 1 && (atom[0].kind === 'integerLiteral' || atom[0].kind === 'floatLiteral' || (parts.length === 1 && (atom[0].kind === 'stringLiteral' || ['true', 'false'].includes(tokenText(atom[0])))));
		};
		if (close === i + 2 || !args.every(literal)) {
			continue;
		}
		const result = functionResultFor(source, fn, symbols, activity, args.map((arg) => {
			const word = tokenText(arg[0]);
			return word === 'true' || word === 'false' ? rawExpressionTokens(word === 'true' ? '-1' : '0') : arg;
		}), true);
		if (result !== OBJECT_NOTHING) {
			continue;
		}
		out.push({
			start: toks[i].start,
			end: toks[close].end,
			message: t('vba.diag.objectState.functionReturnsNothingForTheseArguments', { name: fn.name, token: toks[close + 2].rawText }),
		});
	}
	return out;
}

/** What the walk needs to know about the module's other procedures (issue #343). */
export interface ModuleObjectFacts {
	/** The Functions that return Nothing, by lowercased name. */
	nothingFunctions: ReadonlyMap<string, ProcedureNode>;
	/**
	 * The procedures whose object parameter's first use is a member read, by
	 * lowercased name: for each such parameter's position, the read as written,
	 * `c.Count`. Passed Nothing, the procedure raises 91 there.
	 */
	memberFirst: ReadonlyMap<string, ReadonlyMap<number, string>>;
	/** Of `intersect` and `union`, the ones that are Excel's here: no procedure of the project takes the name. */
	excelRangeMethods: ReadonlySet<string>;
}

const MODULE_OBJECT_FACTS = new WeakMap<ModuleNode, { source: string; activity: ConditionalActivityTracker | undefined; memberCtx: MemberCompletionContext; facts: ModuleObjectFacts }>();

export function moduleObjectFacts(
	source: string,
	mod: ModuleNode,
	memberCtx: MemberCompletionContext,
	activity: ConditionalActivityTracker | undefined,
): ModuleObjectFacts {
	const cached = MODULE_OBJECT_FACTS.get(mod);
	if (cached && cached.source === source && cached.activity === activity && cached.memberCtx === memberCtx) {
		cached.source = source;
		return cached.facts;
	}
	const memberFirst = new Map<string, Map<number, string>>();
	const resolveObjectType = createObjectAssignmentTypeResolver(memberCtx);
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure' || member.procKind === 'PropertyLet' || member.procKind === 'PropertySet') {
			continue;
		}
		const reads = new Map<number, string>();
		member.params.forEach((param, k) => {
			if (!param.paramArray && !param.isArray && param.asType && resolveObjectType(param.asType) !== undefined) {
				const read = firstUseMemberRead(source, member, param.name.toLowerCase(), activity);
				if (read) {
					reads.set(k, read);
				}
			}
		});
		if (reads.size > 0) {
			memberFirst.set(member.name.toLowerCase(), reads);
		}
	}
	const excelRangeMethods = new Set<string>();
	if ((memberCtx.model?.hostName ?? 'Excel') === 'Excel') {
		const own = new Set(activeModuleMembers(mod, activity).filter((member) => member.kind === 'Procedure').map((member) => member.name.toLowerCase()));
		for (const surface of memberCtx.projectClassMembers ?? []) {
			if (surface.kind === 'standardModule') {
				for (const member of surface.members) {
					own.add(member.name.toLowerCase());
				}
			}
		}
		for (const name of ['intersect', 'union']) {
			if (!own.has(name)) {
				excelRangeMethods.add(name);
			}
		}
	}
	const facts = { nothingFunctions: functionsReturningNothing(source, mod, resolveObjectType, activity), memberFirst, excelRangeMethods };
	MODULE_OBJECT_FACTS.set(mod, { source, activity, memberCtx, facts });
	return facts;
}

/** Statement heads that leave, jump, raise or change error handling. */
const STRAIGHT_LINE_ENDS: ReadonlySet<string> = new Set(['on', 'resume', 'gosub', 'goto', 'exit', 'end', 'stop', 'return', 'error', 'err']);

/**
 * The member read, `c.Count`, when the first statement of the procedure to
 * name `lower` reads a member of it, and every statement before that runs
 * in a straight line: no block, label, On Error or single-line If.
 */
function firstUseMemberRead(
	source: string,
	member: ProcedureNode,
	lower: string,
	activity: ConditionalActivityTracker | undefined,
): string | undefined {
	for (const node of member.body) {
		if (isInactiveNode(activity, node) || node.kind === 'VariableGroup') {
			continue;
		}
		if (!isLeafStatement(node) || statementAndBranchSpans(node).length > 1 || statementLabelDeclarations(source, node.span).length > 0) {
			return undefined;
		}
		const toks = statementTokensAfterLeadingLabel(source, node.span);
		const head = tokenText(toks[0]);
		if (STRAIGHT_LINE_ENDS.has(head)) {
			return undefined;
		}
		const at = toks.findIndex((tok, i) => tokenName(tok)?.toLowerCase() === lower && toks[i - 1]?.rawText !== '.' && toks[i - 1]?.rawText !== '!');
		if (at < 0) {
			continue;
		}
		const name = tokenName(toks[at + 2]);
		return head !== 'set' && toks[at + 1]?.rawText === '.' && name ? `${toks[at].rawText}.${name}` : undefined;
	}
	return undefined;
}
