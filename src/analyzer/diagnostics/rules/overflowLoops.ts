// Rule family: accumulating-loop and endless-step overflow checks.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { parseVbaIntegerLiteral } from '../../constants/integerConstantExpression';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, ForBlockNode, ProcedureNode, Span } from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { jumpTargetLabelDeclaration } from '../../flow/procedureLabels';
import { type PushFn } from '../analysisContext';
import { type KnownLocalValue } from '../typeInference';
import {
	blockFooterLineSpan,
	blockHeaderLineSpan,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from '../walker';
import { formatLocalizedIndefinite, t } from '../../i18n';
import {
	type NameLookup,
	type NumericType,
	RANGES,
	WHOLE_TYPES,
	article,
	inRange,
	isOverflow,
	numericTypeOf,
} from './overflowNumerics';
import { TypedFolder } from './overflowFolder';

/** Statement heads after which a loop's pass may not run on. */
const LOOP_LEAVING_HEADS: ReadonlySet<string> = new Set(['exit', 'goto', 'gosub', 'resume', 'return', 'on', 'stop']);

/** The most passes a loop is run for to find its overflow. */
const MAX_ACCUMULATED_PASSES = 100000;

/**
 * A whole-number local a loop changes by the same statement every pass,
 * until it no longer fits its type (issue #263, measured in Excel 16.0):
 *
 *  - `For i = 1 To 300: t = t + i` on an Integer t, and `p = p * i` from
 *    p = 1 to 20 on a Long, are run pass by pass from the value the local
 *    holds as the loop starts.
 *  - `Do: i = i + 1: Loop Until i > 32767` on an Integer, and
 *    `While b <= 255: b = b + 1: Wend` on a Byte, cannot end any other way:
 *    no value of the type passes the exit test.
 *
 * The step is the loop's own top-level statement `x = x + k`, `x = x - k` or
 * `x = x * k`, k a whole number or the counter; nothing else in the body
 * names x, and nothing may leave the pass.
 */
export function checkAccumulatingLoops(
	source: string,
	proc: ProcedureNode,
	env: ReadonlyMap<string, string>,
	names: NameLookup,
	startValues: (node: BodyNode) => ReadonlyMap<string, KnownLocalValue>,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const visit = (body: readonly BodyNode[]): void => {
		for (const node of body) {
			if (activity?.isInactive(node.span) || !('body' in node) || !Array.isArray(node.body)) {
				continue;
			}
			if (node.kind === 'ForBlock') {
				accumulateFor(source, node, env, names, startValues(node), activity, push);
			} else if (node.kind === 'DoBlock' || node.kind === 'WhileBlock') {
				endlessStep(source, node, env, activity, push, startValues(node));
			}
			visit(node.body as BodyNode[]);
		}
	};
	visit(proc.body);
}

interface LoopStep {
	name: string;
	type: NumericType;
	op: '+' | '-' | '*';
	/** The other operand: a whole number, or the counter. */
	by: number | 'counter';
	span: Span;
	text: string;
}

/** The body's one step of a whole-number local, when the body is plain statements that run every pass. */
function loopStepIn(
	source: string,
	body: readonly BodyNode[],
	env: ReadonlyMap<string, string>,
	counter: string | undefined,
	activity: ConditionalActivityTracker | undefined,
	only?: string,
): LoopStep | undefined {
	const statements: Array<{ toks: readonly VbaToken[]; span: Span }> = [];
	for (const node of body) {
		if (activity?.isInactive(node.span)) {
			continue;
		}
		if (!isLeafStatement(node) || (node.kind === 'Statement' && node.singleLineIfBranches)) {
			return undefined;
		}
		const toks = statementTokens(source, node.span);
		if (LOOP_LEAVING_HEADS.has(tokenText(toks[0])) || (tokenText(toks[0]) === 'end' && toks.length === 1) || jumpTargetLabelDeclaration(source, node.span)) {
			return undefined;
		}
		statements.push({ toks, span: node.span });
	}
	let step: LoopStep | undefined;
	for (const { toks, span } of statements) {
		const target = tokenName(toks[0])?.toLowerCase();
		const type = target ? numericTypeOf(env.get(target)) : undefined;
		if (!target || toks[1]?.rawText !== '=' || !type || !WHOLE_TYPES.has(type) || type === 'longlong' || (only && target !== only)) {
			continue;
		}
		const value = toks.slice(2);
		const self = (tok: VbaToken | undefined): boolean => tokenName(tok)?.toLowerCase() === target;
		const operand = (tok: VbaToken | undefined): number | 'counter' | undefined => {
			if (tok?.kind === 'integerLiteral') {
				return parseVbaIntegerLiteral(tok.rawText);
			}
			return counter && tokenName(tok)?.toLowerCase() === counter ? 'counter' : undefined;
		};
		if (value.length !== 3 || !['+', '-', '*'].includes(value[1].rawText)) {
			continue;
		}
		const op = value[1].rawText as LoopStep['op'];
		const by = self(value[0]) ? operand(value[2]) : op !== '-' && self(value[2]) ? operand(value[0]) : undefined;
		if (by === undefined || step) {
			return undefined; // one step only
		}
		step = { name: target, type, op, by, span, text: source.slice(span.start, span.end).trim() };
	}
	if (!step) {
		return undefined;
	}
	// Nothing else names the local.
	const mentions = statements.filter(({ toks }) => toks.some((tok, k) => tokenName(tok)?.toLowerCase() === step!.name && toks[k - 1]?.rawText !== '.'));
	return mentions.length === 1 ? step : undefined;
}

function accumulateFor(
	source: string,
	node: ForBlockNode,
	env: ReadonlyMap<string, string>,
	names: NameLookup,
	start: ReadonlyMap<string, KnownLocalValue>,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	if (node.each || !node.controlVariable) {
		return;
	}
	const counter = node.controlVariable.toLowerCase();
	const header = statementTokensAfterLeadingLabel(source, blockHeaderLineSpan(source, node.span));
	const eq = header.findIndex((tok) => tok.rawText === '=');
	const to = header.findIndex((tok) => tokenText(tok) === 'to');
	const stepAt = header.findIndex((tok) => tokenText(tok) === 'step');
	const fold = (toks: readonly VbaToken[]): number | undefined => {
		const folded = toks.length === 0 ? undefined : new TypedFolder(toks, node.span.start, names).fold();
		return folded && !isOverflow(folded) && Number.isInteger(folded.value) ? folded.value : undefined;
	};
	const first = eq > 0 && to > eq ? fold(header.slice(eq + 1, to)) : undefined;
	const limit = to > 0 ? fold(header.slice(to + 1, stepAt > 0 ? stepAt : header.length)) : undefined;
	const increment = stepAt > 0 ? fold(header.slice(stepAt + 1)) : 1;
	if (first === undefined || limit === undefined || !increment) {
		return;
	}
	const step = loopStepIn(source, node.body as BodyNode[], env, counter, activity);
	const initial = step ? start.get(step.name) : undefined;
	if (!step || step.name === counter || initial?.kind !== 'number' || !Number.isInteger(initial.value)) {
		return;
	}
	let value = initial.value as number;
	let passes = 0;
	for (let c = first; increment > 0 ? c <= limit : c >= limit; c += increment) {
		if (++passes > MAX_ACCUMULATED_PASSES) {
			return;
		}
		const by = step.by === 'counter' ? c : step.by;
		value = step.op === '+' ? value + by : step.op === '-' ? value - by : value * by;
		if (!inRange(value, step.type)) {
			if (passes === 1) {
				return; // the walk into the loop reports its first pass
			}
			push(
				'arithmeticOverflow',
				t('vba.diag.overflow.onThePassOfTheFor', { controlVariable: node.controlVariable, c, step: step.text, name: step.name, value, label: formatLocalizedIndefinite(RANGES[step.type].label) }),
				{ start: step.span.start, end: step.span.start + source.slice(step.span.start, step.span.end).trimEnd().length },
			);
			return;
		}
	}
}

/** `Do ... Loop Until i > 32767` stepping an Integer: no value ends the loop, so the step overflows. */
function endlessStep(
	source: string,
	node: BodyNode,
	env: ReadonlyMap<string, string>,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	startValues: ReadonlyMap<string, KnownLocalValue>,
): void {
	// The test: `Do While x`, `Do Until x`, `Loop While x`, `Loop Until x`, `While x`.
	const header = statementTokensAfterLeadingLabel(source, blockHeaderLineSpan(source, node.span));
	const footer = statementTokensAfterLeadingLabel(source, blockFooterLineSpan(source, node.span));
	const tests: Array<{ keyword: string; condition: readonly VbaToken[] }> = [];
	for (const line of [header, footer]) {
		const head = tokenText(line[0]);
		const word = head === 'while' ? 'while' : (head === 'do' || head === 'loop') ? tokenText(line[1]) : '';
		if (word === 'while' || word === 'until') {
			tests.push({ keyword: word, condition: line.slice(head === 'while' ? 1 : 2) });
		}
	}
	if (tests.length !== 1) {
		return;
	}
	const { keyword, condition } = tests[0];
	if (condition.length !== 3 && condition.length !== 4) {
		return;
	}
	// `x op c`, the constant signed or not.
	const name = tokenName(condition[0])?.toLowerCase();
	const op = condition[1]?.rawText;
	const negative = condition.length === 4 && condition[2].rawText === '-';
	const literal = condition[negative ? 3 : 2];
	const raw = literal?.kind === 'integerLiteral' ? parseVbaIntegerLiteral(literal.rawText) : undefined;
	if (!name || raw === undefined || !['<', '<=', '>', '>=', '=', '<>'].includes(op)) {
		return;
	}
	const limit = negative ? -raw : raw;
	const start = startValues.get(name);
	// The body is plain statements with no Exit, GoTo or End: loopStepIn
	// finds the step only there.
	const step = loopStepIn(source, (node as { body: BodyNode[] }).body, env, undefined, activity, name);
	if (!step || step.op === '*' || step.by === 'counter' || step.by <= 0) {
		return;
	}
	const range = RANGES[step.type];
	const holds = (w: number): boolean => op === '<' ? w < limit : op === '<=' ? w <= limit : op === '>' ? w > limit : op === '>=' ? w >= limit : op === '=' ? w === limit : w !== limit;
	const ends = (w: number): boolean => keyword === 'while' ? !holds(w) : holds(w);
	// The test changes at the constant, so the range's ends and the values
	// around the constant show whether any value ends the loop.
	const probes = [range.min, range.max, limit - 1, limit, limit + 1].filter((w) => w >= range.min && w <= range.max);
	const condText = condition.map((tok) => tok.rawText).join(' ');
	const isAn = article(range.label) === 'an';
	let reason = keyword === 'while'
		? (isAn
			? t('vba.phrase.overflowLoops.runsWhileAlwaysAn', { condition: condText, type: range.label })
			: t('vba.phrase.overflowLoops.runsWhileAlwaysA', { condition: condText, type: range.label }))
		: (isAn
			? t('vba.phrase.overflowLoops.endsOnlyWhenNeverAn', { condition: condText, type: range.label })
			: t('vba.phrase.overflowLoops.endsOnlyWhenNeverA', { condition: condText, type: range.label }));
	if (probes.some(ends)) {
		// From a known start the loop reaches only start, start + step, ...:
		// `i = 0: Do Until i < 0: i = i + 1000` never ends before 33000
		// overflows an Integer (issue #479, measured in Excel 16.0).
		const held = start?.kind === 'number' && Number.isInteger(start.value) ? start.value as number : start?.kind === 'empty' ? 0 : undefined;
		if (held === undefined || held < range.min || held > range.max) {
			return;
		}
		const delta = step.op === '+' ? step.by : -step.by;
		const last = Math.floor(((delta > 0 ? range.max : range.min) - held) / delta);
		const reached = (k: number): number | undefined => (k >= 0 && k <= last ? held + k * delta : undefined);
		const nearest = [limit - 1, limit, limit + 1].flatMap((w) => [Math.floor((w - held) / delta), Math.ceil((w - held) / delta)]);
		const candidates = [0, last, ...nearest].map(reached).filter((w): w is number => w !== undefined);
		// A test after the step reads the stepped value; one before reads the start too.
		const footTest = tokenText(footer[0]) === 'loop' && ['while', 'until'].includes(tokenText(footer[1]));
		if (candidates.some((w) => ends(w) && !(footTest && w === held))) {
			return;
		}
		reason = keyword === 'while'
			? t('vba.phrase.overflowLoops.fromStartKeepsTrue', { start: held, condition: condText })
			: t('vba.phrase.overflowLoops.fromStartNeverTrue', { start: held, condition: condText });
	}
	push(
		'arithmeticOverflow',
		t('vba.diag.overflow.isAndSoRunsUntilIt', { name: step.name, label: formatLocalizedIndefinite(range.label), reason, step: step.text }),
		{ start: step.span.start, end: step.span.start + source.slice(step.span.start, step.span.end).trimEnd().length },
	);
}
