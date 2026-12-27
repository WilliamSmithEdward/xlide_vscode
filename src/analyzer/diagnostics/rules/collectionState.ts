// Rule family: a VBA.Collection whose contents the code makes plain (issue #121).
//
// Every case was measured in Excel 16.0 (build 20326, 2026-09-26) on a local
// `New Collection` with only the Adds shown; each compiles and raises every
// time it runs.
//
//  - collection-index-out-of-range: `c(1)`, `c(0)`, `c(-1)` or `c.Remove 1`
//    with nothing added -> 5 (Invalid procedure call or argument); `c(0)`,
//    `c(-1)`, `c.Item(2)`, `c(3)` after two Adds, `c.Remove 0`, `c.Remove 2`
//    after one Add -> 9 (Subscript out of range). Collections are 1-based.
//  - collection-key-not-found: `c("nokey")`, `c.Item("nokey")`, `c.Remove "x"`
//    when the key was never added, or was removed -> 5. Keys compare without
//    case: `c.Add 1, "k"` then `c("K")` runs.
//  - collection-key-in-use: `c.Add 1, "k"` then `c.Add 2, "K"` -> 457.
//  - collection-add-argument (issue #219): a key that is a number or True,
//    `c.Add "x", 5` -> 13, and so is a Variant never assigned, which is
//    Empty; Before and After together -> 5. Before or After
//    on an empty collection -> 5, and outside 1 to Count -> 9, are
//    collection-index-out-of-range's.
//  - array-subscript-out-of-bounds (issue #248): `c.Add Array(1, 2)` then
//    `c(1)(5)` indexes past the end of the array the item holds -> 9.
//
// The rule follows a procedure's top-level statements in order, as the file
// rule does: a block ends what is known, and any use of the variable other
// than Add, Remove, Item, Count and indexing ends it too.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { evaluateIntegerConstantExpression, resolveRawIntegerConstants } from '../../constants/integerConstantExpression';
import type { HostObjectModel } from '../../host/excelObjectModel';
import type { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { VbaSymbol } from '../../symbols/symbolModel';
import { collectModuleLiteralIntegerConstants } from '../constExpr';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, ModuleNode, ProcedureNode, Span } from '../../parser/nodes';
import { walkEnteringBlocks } from '../dataflow';
import { isLeafStatement } from '../../parser/nodes';
import { jumpTargetLabelDeclaration } from '../../flow/procedureLabels';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import { calleeMemberCalls, type CalleeMemberCalls } from '../calleeArguments';
import { isKnownScalarType, knownLocalLiteralValuesAt, normalizeType, procedureIntegerConstantLookup, unreachableStatementsIn, withKnownLocals } from '../typeInference';
import {
	activeModuleMembers,
	blockHeaderLineSpan,
	matchParenFrom,
	setAssignmentTarget,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from '../walker';
import { bankersRound, nameMentions, namesIn } from './shared';
import { moduleOptionBase } from './arrays';
import {
	checkStatement,
	cloneStates,
	collectionLocals,
	emptyContents,
	forgetCollection,
	forgetMentioned,
	heldItemRead,
	literalIndex,
	literalKeyText,
	type CollectionContents,
	type KeyOf,
} from './collectionStateOperations';
import {
	checkCollectionLoopCounters,
	checkScalarElements,
	simulateCountedLoop,
	simulateFillingLoop,
} from './collectionStateLoops';
import { t } from '../../i18n';

export { checkCollectionLoopCounters };

export function checkCollectionState(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	symbols?: ReturnType<typeof buildModuleSymbols>,
	projectIntegerConstants?: ReadonlyMap<string, string | undefined>,
	projectVisibleSymbols?: readonly VbaSymbol[],
	hostModel?: HostObjectModel,
	procedureFilter?: (member: ProcedureNode) => boolean,
): void {
	const moduleConstants = collectModuleLiteralIntegerConstants(mod, activity, resolveRawIntegerConstants(projectIntegerConstants ?? new Map(), new Map()));
	const calleeCalls = calleeMemberCalls(source);
	const optionBase = moduleOptionBase(mod, activity);
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure' && procedureFilter && !procedureFilter(member)) { continue; }
		if (member.kind !== 'Procedure') {
			continue;
		}
		// Do not assume mutations succeeded when an error handler can resume.
		if (/\bon\s+error\b/i.test(source.slice(member.span.start, member.span.end))) { continue; }
		const staticProcedure = /\bstatic\s+(?:sub|function|property)\b/i.test(source.slice(member.span.start, member.body[0]?.span.start ?? member.span.end));
		const autoInstanced = collectionLocals(member, activity, staticProcedure);
		const states = new Map<string, CollectionContents>();
		for (const name of autoInstanced.newLocals) {
			states.set(name, emptyContents());
		}
		if (states.size === 0 && autoInstanced.plainLocals.size === 0 && !/\bWith[ \t]+New[ \t]+Collection\b/i.test(source.slice(member.span.start, member.span.end))) {
			continue;
		}
		// A Variant local named nowhere but one statement is Empty there.
		let mentions: Map<string, number> | undefined;
		const isEmpty = (lower: string): boolean => autoInstanced.variantLocals.has(lower)
			&& (mentions ??= nameMentions(source, member, activity)).get(lower) === 1;
		// An index through a Const or a local with one known value (issue #238).
		const constants = symbols ? procedureIntegerConstantLookup(member, moduleConstants, symbols, projectVisibleSymbols, activity, hostModel) : undefined;
		const valuesAt = symbols ? knownLocalLiteralValuesAt(source, member, symbols, activity) : undefined;
		// Code that never runs changes nothing and raises nothing (issue #406).
		const unreachable = symbols ? unreachableStatementsIn(source, member, symbols, activity) : undefined;
		// A scalar or Variant local, or the Function's result, which a
		// Collection's value is Let into (issue #452).
		const holdsValue = (type: string | undefined): boolean => {
			const normalized = normalizeType(type);
			return normalized === undefined || normalized === 'variant' || isKnownScalarType(normalized);
		};
		const scalars = new Set((symbols ? procedureSymbolFor(symbols, member)?.children ?? [] : [])
			.filter((child) => child.kind === 'localVariable' && !child.isArray && holdsValue(child.asType))
			.map((child) => child.name.toLowerCase()));
		if (member.procKind === 'Function' && holdsValue(member.returnType)) {
			scalars.add(member.name.toLowerCase());
		}
		const scalarLocal = (lower: string): boolean => scalars.has(lower);
		// Blocks are entered with the state they start with (issue #237).
		const visit = (node: BodyNode): void => {
			if (!isLeafStatement(node) || unreachable?.has(node)) {
				return; // a Dim inside the body declares, and runs nothing
			}
			if (node.kind === 'Statement' && node.singleLineIfBranches) {
				forgetMentioned(source, node.span, states);
				// `If x Then .Add 20` inside `With c` may change c (issue #584).
				const within = withSubjects[withSubjects.length - 1];
				if (within && reachesSubject(statementTokensAfterLeadingLabel(source, node.span), within)) {
					forgetCollection(states, subjectName(within));
				}
				return;
			}
			const own = statementTokensAfterLeadingLabel(source, node.span);
			if (own.length === 0) {
				return;
			}
			// Inside `With c` or `With New Collection`, `.Item(2)` is the
			// subject's (issue #295, measured in Excel 16.0).
			const subject = withSubjects[withSubjects.length - 1];
			const toks = subject ? withReceiver(own, subject) : own;
			// A label may be reached from anywhere; a GoSub may run any statement.
			if (jumpTargetLabelDeclaration(source, node.span) || tokenText(toks[0]) === 'gosub') {
				states.clear();
			}
			// `Set c = New Collection` starts an empty collection. `Set o = c`
			// makes o and c one collection, so they share one state and an Add
			// through either is seen by both (issue #147). Any other Set ends
			// tracking of its target, and of every tracked collection its value
			// names, since the value's new holder can change it unseen.
			const set = setAssignmentTarget(source, node.span);
			if (set) {
				const lower = set.name.toLowerCase();
				const value = toks.slice(toks.findIndex((tok) => tok.rawText === '=') + 1);
				const isCollectionLocal = autoInstanced.plainLocals.has(lower) || autoInstanced.newLocals.has(lower);
				const aliased = value.length === 1 ? tokenName(value[0])?.toLowerCase() : undefined;
				if (isCollectionLocal && value.length === 2 && tokenText(value[0]) === 'new' && tokenText(value[1]) === 'collection') {
					states.set(lower, emptyContents());
					return;
				}
				if (isCollectionLocal && aliased !== undefined && states.has(aliased)) {
					states.set(lower, states.get(aliased)!);
					return;
				}
				const item = heldItemRead(value, states);
				if (item && (item.held === 'number' || item.held === 'string')) {
					const first = value[0];
					const last = value[value.length - 1];
					const held = item.held === 'number'
						? t('vba.direct.collectionState.heldNumber')
						: t('vba.direct.collectionState.heldString');
					push('variantValueMisuse', t('vba.diag.collectionState.holdsANotAnObjectSo', { list: value.map((tok) => tok.rawText).join(''), held }), { start: node.span.start + first.start, end: node.span.start + last.end });
				}
				forgetCollection(states, lower);
				for (const tok of value) {
					const mentioned = tokenName(tok)?.toLowerCase();
					if (mentioned && states.has(mentioned)) {
						forgetCollection(states, mentioned);
					}
				}
				return;
			}
			const lookup = constants && valuesAt ? withKnownLocals(constants, valuesAt(node)) : undefined;
			// `c(1.6)` rounds to 2, half to even (issue #349, measured in Excel 16.0).
			const indexOf = (arg: readonly VbaToken[]): number | undefined => literalIndex(arg)
				?? (arg.length === 1 && arg[0].kind === 'floatLiteral' && Number.isFinite(Number(arg[0].rawText.replace(/[!#@]$/, ''))) ? bankersRound(Number(arg[0].rawText.replace(/[!#@]$/, ''))) : undefined)
				?? (lookup ? evaluateIntegerConstantExpression(arg.map((tok) => tok.rawText).join(' '), lookup) : undefined);
			const held = valuesAt?.(node);
			const keyOf: KeyOf = (arg) => {
				const local = arg.length === 1 ? tokenName(arg[0])?.toLowerCase() : undefined;
				const value = local ? held?.get(local) : undefined;
				return literalKeyText(arg) ?? (value?.kind === 'string' && !value.contentMutated ? value.value as string : undefined);
			};
			// `R1 c` where R1 only adds to or removes from its parameter: c
			// changes as those calls change it (issue #685).
			const replays = replayedCalls(toks, states, calleeCalls);
			if (replays) {
				for (const [lower, calls] of replays) {
					for (const call of calls) {
						let raised: Replayed | undefined;
						checkStatement(node.span, call, states, (rule, message) => { raised ??= { rule, message }; }, isEmpty, indexOf, optionBase, lookup, scalarLocal, keyOf);
						if (raised) {
							const hit = replayedDiagnostic(node.span, toks, lower, call, raised);
							push(hit.rule, hit.message, hit.span);
						}
						if (raised || !states.has(lower)) {
							forgetCollection(states, lower);
							break;
						}
					}
				}
				return;
			}
			checkStatement(node.span, toks, states, push, isEmpty, indexOf, optionBase, lookup, scalarLocal, keyOf);
		};
		const leaves = new Map<BodyNode, { after: Map<string, CollectionContents>; aliases: string[] }>();
		// The subject of each With block the walk is in: a tracked local's
		// name, its element `c(1)`, `New Collection` for a new one, or
		// undefined for anything else.
		const withSubjects: Array<WithSubject | undefined> = [];
		const enterWith = (node: BodyNode): void => {
			const header = statementTokensAfterLeadingLabel(source, blockHeaderLineSpan(source, node.span));
			const name = header.length === 2 ? tokenName(header[1]) : undefined;
			const element = header.length >= 5 && header[2].rawText === '(' && matchParenFrom(header, 2) === header.length - 1 ? tokenName(header[1]) : undefined;
			if (name && states.has(name.toLowerCase())) {
				withSubjects.push(name);
			} else if (element && states.has(element.toLowerCase())) {
				// `With c(1)` on a collection whose element is a collection:
				// `.Item(2)` reads as `c(1).Item(2)` (issue #295).
				withSubjects.push(header.slice(1));
			} else if (header.length === 3 && tokenText(header[1]) === 'new' && tokenText(header[2]) === 'collection') {
				states.set(NEW_WITH_SUBJECT.toLowerCase(), emptyContents());
				withSubjects.push(NEW_WITH_SUBJECT);
			} else {
				withSubjects.push(undefined);
			}
		};
		walkEnteringBlocks(source, member.body, (node) => activity?.isInactive(node.span) === true, visit, {
			snapshot: () => cloneStates(states),
			restore: (saved) => {
				states.clear();
				for (const [lower, contents] of cloneStates(saved)) {
					states.set(lower, contents);
				}
			},
			forget: (names) => {
				for (const lower of names) {
					forgetCollection(states, lower);
				}
			},
			// `With c` reads c and changes nothing; its body's lines say what they do,
			// a `.Add` among them naming the subject (issue #584).
			touches: (stmt) => {
				const toks = statementTokensAfterLeadingLabel(source, stmt.span);
				// `With c(1)` reads one element, by a literal, and changes nothing.
				if (tokenText(toks[0]) === 'with' && (toks.length === 2
					|| (toks.length === 5 && toks[2].rawText === '(' && (toks[3].kind === 'integerLiteral' || toks[3].kind === 'stringLiteral') && toks[4].rawText === ')'))) {
					return new Set<string>();
				}
				const names = namesIn(source, stmt.span);
				const within = withSubjects[withSubjects.length - 1];
				return within && reachesSubject(toks, within) ? new Set([...names, subjectName(within)]) : names;
			},
			withBodyRunsThrough: true,
			// A counted loop that removes or reads by its counter (issue #263),
			// or fills or empties a collection (issue #350).
			enter: (node) => {
				if (node.kind === 'WithBlock') {
					enterWith(node);
				}
				checkScalarElements(source, node, states, symbols ? procedureSymbolFor(symbols, member)?.children ?? [] : [], push);
				simulateCountedLoop(source, node, states, push, activity);
				const after = unreachable?.has(node) ? undefined : simulateFillingLoop(source, node, states, push, activity);
				if (after) {
					// Another name for the same collection, `Set o = c` above,
					// is not followed past the loop.
					const aliases = [...states].filter(([lower, contents]) => !after.has(lower) && [...after.keys()].some((name) => states.get(name) === contents)).map(([lower]) => lower);
					leaves.set(node, { after, aliases });
				}
			},
			exit: (node) => {
				if (node.kind === 'WithBlock' && withSubjects.pop() === NEW_WITH_SUBJECT) {
					forgetCollection(states, NEW_WITH_SUBJECT.toLowerCase());
				}
				const left = leaves.get(node);
				for (const [lower, contents] of left?.after ?? []) {
					states.set(lower, contents);
				}
				for (const lower of left?.aliases ?? []) {
					forgetCollection(states, lower);
				}
			},
		});
	}
}

/**
 * The member calls a call statement's callee makes on the tracked objects
 * passed to it, when each tracked name the statement mentions is one of
 * them, passed whole. Undefined otherwise, and the statement is judged as
 * any other (issue #685).
 */
export function replayedCalls(
	toks: readonly VbaToken[],
	states: ReadonlyMap<string, unknown>,
	calleeCalls: CalleeMemberCalls,
): ReadonlyMap<string, readonly (readonly VbaToken[])[]> | undefined {
	const mentioned = toks.filter((tok, i) => states.has(tokenName(tok)?.toLowerCase() ?? '') && toks[i - 1]?.rawText !== '.');
	if (mentioned.length === 0) {
		return undefined;
	}
	const replays = calleeCalls(toks);
	return mentioned.every((tok) => replays.has(tokenName(tok)!.toLowerCase())) ? replays : undefined;
}

/** What a replayed callee statement raised. */
export interface Replayed {
	rule: Parameters<PushFn>[0];
	message: string;
}

/**
 * A callee statement that raises, reported at the call on the object passed
 * to it: `AddK d` twice, AddK doing `p.Add "k", 1`, raises 457 the second
 * time (issue #685, measured in Excel 16.0).
 */
export function replayedDiagnostic(base: Span, toks: readonly VbaToken[], lower: string, call: readonly VbaToken[], raised: Replayed): Replayed & { span: Span } {
	const at = tokenText(toks[0]) === 'call' ? 1 : 0;
	const arg = toks.find((tok, i) => i > at && tokenName(tok)?.toLowerCase() === lower) ?? toks[at];
	let text = '';
	call.forEach((tok, i) => {
		const tight = i === 0 || tok.rawText === '.' || tok.rawText === ',' || tok.rawText === ')' || call[i - 1].rawText === '.' || call[i - 1].rawText === '(';
		text += (tight ? '' : ' ') + tok.rawText;
	});
	return { rule: raised.rule, message: t('vba.diag.collectionState.runsHere', { token: toks[at].rawText, text, message: raised.message }), span: { start: base.start + arg.start, end: base.start + arg.end } };
}

/** A With block's subject: a name, or the tokens of an element, `c ( 1 )`. */
type WithSubject = string | readonly VbaToken[];

/** The lowercased local a With subject is, or is an element of. */
function subjectName(subject: WithSubject): string {
	return (typeof subject === 'string' ? subject : subject[0].rawText).toLowerCase();
}

/** Whether a statement inside `With subject` reaches the subject by a leading dot. */
function reachesSubject(toks: readonly VbaToken[], subject: WithSubject): boolean {
	return withReceiver(toks.filter((tok) => tok.kind !== 'comment'), subject).length > toks.filter((tok) => tok.kind !== 'comment').length;
}

/** The name a `With New Collection` block's collection is followed under. */
const NEW_WITH_SUBJECT = 'New Collection';

/**
 * A statement's tokens with the With subject before each member the block
 * reaches by a leading dot: `.Item(2)` reads as `c.Item(2)`.
 */
export function withReceiver(toks: readonly VbaToken[], subject: WithSubject): VbaToken[] {
	const out: VbaToken[] = [];
	toks.forEach((tok, i) => {
		const before = toks[i - 1];
		const leading = tok.rawText === '.' && (!before || (before.kind !== 'identifier' && before.kind !== 'bracketedIdentifier' && before.rawText !== ')' && !(before.kind === 'keyword' && tokenText(before) === 'me')));
		if (leading && tokenName(toks[i + 1])) {
			if (typeof subject === 'string') {
				out.push({ ...tok, kind: 'identifier', rawText: subject, end: tok.start });
			} else {
				out.push(...subject.map((part) => ({ ...part, start: tok.start, end: tok.start })));
			}
		}
		out.push(tok);
	});
	return out;
}
