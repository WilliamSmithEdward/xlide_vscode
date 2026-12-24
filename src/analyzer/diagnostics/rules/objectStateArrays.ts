// Object-array element tracking and For Each over empty object arrays (issue #489).

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, ProcedureNode, Span } from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import {
	blockHeaderLineSpan,
	forEachStatement,
	isInactiveNode,
	matchParenFrom,
	statementAndBranchSpans,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from '../walker';
import type { ObjectTypeResolver, ObjectVariableState } from './objectStateFacts';
import { t } from '../../i18n';

/** The object arrays of a procedure and the elements its code names by a literal index. */
export interface ObjectArrayElements {
	/** By lowercased name: the array as declared, and whether its bounds are fixed. */
	arrays: Map<string, { name: string; fixed: boolean }>;
	/** By state key, `a(0)`: the array and the index. */
	keys: Map<string, { array: string; index: number }>;
}

/**
 * The local arrays of an object type, not `As New`, and every `a(n)` the
 * procedure writes with a whole-number literal n (issue #489, measured in
 * Excel 16.0). Only those elements are followed.
 */
export function objectArrayElements(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	proc: ProcedureNode,
	resolveObjectType: ObjectTypeResolver,
	activity: ConditionalActivityTracker | undefined,
): ObjectArrayElements {
	const arrays = new Map<string, { name: string; fixed: boolean }>();
	for (const child of procedureSymbolFor(symbols, proc)?.children ?? []) {
		const elementType = child.asType?.replace(/\(\s*\)\s*$/, '');
		if (child.kind === 'localVariable' && child.isArray && child.visibility !== 'Static' && !child.isAutoInstantiated
			&& elementType && resolveObjectType(elementType) !== undefined) {
			arrays.set(child.name.toLowerCase(), { name: child.name, fixed: child.arrayBounds !== undefined });
		}
	}
	const keys = new Map<string, { array: string; index: number }>();
	if (arrays.size === 0) {
		return { arrays, keys };
	}
	// `With a(0)` names an element too (issue #295).
	const withHeaders: Span[] = [];
	const visitWiths = (list: readonly BodyNode[]): void => {
		for (const node of list) {
			if (node.kind === 'WithBlock') {
				withHeaders.push(blockHeaderLineSpan(source, node.span));
			}
			if (node.kind === 'IfBlock') {
				for (const branch of node.branches) {
					visitWiths(branch.body);
				}
			} else if ('body' in node && Array.isArray(node.body)) {
				visitWiths(node.body as BodyNode[]);
			}
		}
	};
	visitWiths(proc.body);
	const spans = [...withHeaders];
	forEachStatement(proc.body, (stmt) => {
		spans.push(stmt.span);
	}, activity);
	for (const span of spans) {
		const toks = statementTokens(source, span);
		for (let i = 0; i + 3 < toks.length; i++) {
			const lower = tokenName(toks[i])?.toLowerCase();
			if (lower && arrays.has(lower) && toks[i - 1]?.rawText !== '.' && toks[i + 1].rawText === '(' && toks[i + 2].kind === 'integerLiteral' && toks[i + 3].rawText === ')') {
				const index = Number(toks[i + 2].rawText.replace(/[%&^]$/, ''));
				if (Number.isInteger(index)) {
					keys.set(`${lower}(${index})`, { array: lower, index });
				}
			}
		}
	}
	return { arrays, keys };
}

/**
 * `For Each x In a` over a fixed array of objects the procedure never fills:
 * x is Nothing on the first pass, so the body's first use of it through a
 * member raises 91 (issue #489, measured in Excel 16.0).
 */
export function checkForEachOverEmptyObjectArray(
	source: string,
	member: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	resolveObjectType: ObjectTypeResolver,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const { arrays } = objectArrayElements(source, symbols, member, resolveObjectType, activity);
	const empty = new Set([...arrays].filter(([, array]) => array.fixed).map(([lower]) => lower));
	if (empty.size === 0) {
		return;
	}
	forEachStatement(member.body, (stmt) => {
		for (const span of statementAndBranchSpans(stmt)) {
			const toks = statementTokensAfterLeadingLabel(source, span);
			for (const lower of [...empty]) {
				// Any write of an element, or a whole mention, may fill it.
				const named = toks.some((tok, i) => tokenName(tok)?.toLowerCase() === lower && toks[i - 1]?.rawText !== '.'
					&& (toks[i + 1]?.rawText !== '(' || tokenText(toks[i - 1]) === 'set' || ['redim', 'erase'].includes(tokenText(toks[0]))));
				if (named) {
					empty.delete(lower);
				}
			}
		}
	}, activity);
	const visit = (body: readonly BodyNode[]): void => {
		for (const node of body) {
			if (isInactiveNode(activity, node) || !('body' in node) || !Array.isArray(node.body)) {
				continue;
			}
			const over = node.kind === 'ForBlock' && node.each ? node.sourceExpression?.trim().toLowerCase() : undefined;
			const control = node.kind === 'ForBlock' ? node.controlVariable?.toLowerCase() : undefined;
			if (over && control && empty.has(over)) {
				for (const stmt of node.body as BodyNode[]) {
					if (isInactiveNode(activity, stmt)) {
						continue;
					}
					if (!isLeafStatement(stmt) || statementAndBranchSpans(stmt).length > 1) {
						break;
					}
					const toks = statementTokensAfterLeadingLabel(source, stmt.span);
					const at = toks.findIndex((tok, i) => tokenName(tok)?.toLowerCase() === control && toks[i - 1]?.rawText !== '.');
					if (at < 0) {
						continue;
					}
					if (tokenText(toks[0]) !== 'set' && toks[at + 1]?.rawText === '.' && tokenName(toks[at + 2])) {
						push(
							'objectVariableNotSet',
							t('vba.diag.objectState.takesEachElementOfWhichThe', { token: toks[at].rawText, name: arrays.get(over)!.name }),
							{ start: stmt.span.start + toks[at].start, end: stmt.span.start + toks[at].end },
						);
					}
					break;
				}
			}
			visit(node.body as BodyNode[]);
		}
	};
	visit(member.body);
}

/** The element keys of an array, `a(0)` and the rest. */
function elementKeysOf(elements: ObjectArrayElements, array: string): string[] {
	return [...elements.keys].filter(([, element]) => element.array === array).map(([key]) => key);
}

/**
 * What a statement does to the followed elements, after its reads: `Set
 * a(0) = ...` sets one, `Set a(i) = ...` may set any, a plain ReDim and
 * Erase leave every one Nothing, ReDim Preserve keeps them, and any other
 * whole mention of the array may change them.
 */
export function updateElements(toks: readonly VbaToken[], elements: ObjectArrayElements, state: Map<string, ObjectVariableState>): void {
	const head = tokenText(toks[0]);
	for (const array of elements.arrays.keys()) {
		const keys = elementKeysOf(elements, array);
		if (keys.length === 0 || !toks.some((tok) => tokenName(tok)?.toLowerCase() === array)) {
			continue;
		}
		if (head === 'set' && tokenName(toks[1])?.toLowerCase() === array && toks[2]?.rawText === '(') {
			const close = matchParenFrom(toks, 2);
			const literal = close === 4 && toks[3].kind === 'integerLiteral' ? `${array}(${Number(toks[3].rawText.replace(/[%&^]$/, ''))})` : undefined;
			const value = toks.slice(close + 2).filter((tok) => tok.kind !== 'comment');
			const nothing = value.length === 1 && tokenText(value[0]) === 'nothing';
			if (literal && state.has(literal)) {
				state.set(literal, nothing ? 'unset' : 'set');
			} else if (!literal) {
				for (const key of keys) {
					state.set(key, 'unknown');
				}
			}
			continue;
		}
		// A Set in a one-line If's branch may run or not.
		if (head !== 'set' && toks.some((tok, i) => tokenText(tok) === 'set' && tokenName(toks[i + 1])?.toLowerCase() === array)) {
			for (const key of keys) {
				if (state.get(key) === 'unset') {
					state.set(key, 'unknown');
				}
			}
			continue;
		}
		if (head === 'redim' || head === 'erase') {
			if (!(head === 'redim' && tokenText(toks[1]) === 'preserve')) {
				for (const key of keys) {
					state.set(key, 'unset');
				}
			}
			continue;
		}
		// `Fill a`, `b = a`: the whole array, which the callee or a copy may change.
		const whole = toks.some((tok, i) => tokenName(tok)?.toLowerCase() === array && toks[i - 1]?.rawText !== '.' && toks[i + 1]?.rawText !== '(');
		if (whole) {
			for (const key of keys) {
				state.set(key, 'unknown');
			}
		}
	}
}

/** The followed elements a statement may change, for a block that runs it or not. */
export function elementTouches(toks: readonly VbaToken[], elements: ObjectArrayElements): string[] {
	const out: string[] = [];
	for (const array of elements.arrays.keys()) {
		if (toks.some((tok, i) => tokenName(tok)?.toLowerCase() === array && toks[i - 1]?.rawText !== '.' && (toks[i + 1]?.rawText !== '(' || tokenText(toks[0]) === 'set'))
			|| (['redim', 'erase'].includes(tokenText(toks[0])) && toks.some((tok) => tokenName(tok)?.toLowerCase() === array))) {
			out.push(...elementKeysOf(elements, array));
		}
	}
	return out;
}

/** `a(0).Count` with a(0) still Nothing. Offsets are the statement's. */
export function unsetElementAccesses(toks: readonly VbaToken[], elements: ObjectArrayElements, state: ReadonlyMap<string, ObjectVariableState>): Array<{ text: string; start: number; end: number }> {
	const out: Array<{ text: string; start: number; end: number }> = [];
	for (let i = 0; i + 5 < toks.length; i++) {
		const lower = tokenName(toks[i])?.toLowerCase();
		if (!lower || !elements.arrays.has(lower) || toks[i - 1]?.rawText === '.' || toks[i + 1].rawText !== '(' || toks[i + 2].kind !== 'integerLiteral' || toks[i + 3].rawText !== ')'
			|| toks[i + 4].rawText !== '.' || !tokenName(toks[i + 5])) {
			continue;
		}
		const key = `${lower}(${Number(toks[i + 2].rawText.replace(/[%&^]$/, ''))})`;
		if (state.get(key) === 'unset') {
			out.push({ text: toks.slice(i, i + 4).map((tok) => tok.rawText).join(''), start: toks[i].start, end: toks[i + 3].end });
		}
	}
	return out;
}
