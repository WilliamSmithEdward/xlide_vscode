// The drawing methods' special forms.
//
// An Access report draws with Line, Circle, PSet and Scale, and writes with
// Print, as a VB6 form does, and the VBE reads their arguments in forms of
// their own rather than as an argument list:
//
//   Me.Line (0, 0)-(100, 100), vbRed, BF
//   Me.Line Step(10, 10)-Step(100, 100), , B
//   Me.Circle (100, 100), 50, vbBlue, 0, 3.14, 0.5
//   Me.PSet Step(1, 1), vbRed
//   Me.Scale (0, 0)-(10, 10)
//   Me.Print "x"; "y", 1;
//
// Through any object, `Me.`, a variable As Report or `Me.Report.`, as bare.
// Step and the B and BF flags name no variable. The VBE refuses `Me.Line
// (0, 0)` with no end, a flag other than B or BF, `Me.Circle 100, 50` with
// no parentheses, `Me.Circle (1, 1)` with no radius, `Me.Scale (0, 0)` with
// one point, and any of them after a With block's bare dot, each a
// Syntax error (measured in Access 16.0 through the VBE oracle). The rules
// that read an argument list skip a statement this module recognises, and
// the malformed-statement rule reports the refused ones.

import { t } from '../i18n';
import type { Span } from '../parser/nodes';
import { tokenizeCached } from '../lexer/tokenize';
import type { VbaToken } from '../lexer/tokenKinds';
import { isIdentLike, matchParenFrom, tokensWithoutLeadingLineNumber, tokenWord } from '../lexer/tokenHelpers';

type DrawingMethod = 'line' | 'circle' | 'pset' | 'scale' | 'print';

const METHODS: ReadonlySet<string> = new Set<DrawingMethod>(['line', 'circle', 'pset', 'scale', 'print']);

/** A statement that calls a drawing method in its special form. */
export interface DrawingForm {
	method: DrawingMethod;
	/** The method's name. */
	name: Span;
	/** The whole statement. */
	statement: Span;
	/** Step and the B or BF flag: words of the form, not names. */
	formWords: readonly Span[];
	/** Why the VBE refuses the statement, a Syntax error; undefined where it compiles. */
	refused?: string;
}

/** The module's drawing statements, keyed by where the method's name starts. */
export function drawingForms(source: string): ReadonlyMap<number, DrawingForm> {
	if (cache?.source === source) {
		return cache.forms;
	}
	const forms = new Map<number, DrawingForm>();
	let statement: VbaToken[] = [];
	const flush = (): void => {
		const form = statement.length > 1 ? drawingForm(statement) : undefined;
		if (form) {
			forms.set(form.name.start, form);
		}
		statement = [];
	};
	for (const tok of tokenizeCached(source)) {
		if (tok.kind === 'comment') {
			continue;
		}
		if (tok.kind === 'newline' || tok.kind === 'colon') {
			flush();
			continue;
		}
		statement.push(tok);
		// A one-line If's branches are statements of their own.
		const word = tokenWord(tok);
		if (word === 'then' || word === 'else') {
			statement = [];
		}
	}
	flush();
	cache = { source, forms };
	return forms;
}

let cache: { source: string; forms: ReadonlyMap<number, DrawingForm> } | undefined;

/** The drawing statement holding an offset, if any. */
export function drawingFormAt(source: string, offset: number): DrawingForm | undefined {
	for (const form of drawingForms(source).values()) {
		if (form.statement.start <= offset && offset < form.statement.end) {
			return form;
		}
	}
	return undefined;
}

/** Whether a name is one of a drawing statement's Step or flag words. */
export function isDrawingFormWord(source: string, span: Span): boolean {
	const form = drawingFormAt(source, span.start);
	return form !== undefined && form.formWords.some((word) => word.start === span.start);
}

function drawingForm(all: readonly VbaToken[]): DrawingForm | undefined {
	const toks = tokensWithoutLeadingLineNumber([...all]);
	const leadingDot = toks[0]?.rawText === '.';
	// The target: `Line`, `Me.Line`, `r.Line`, `Me.Report.Line`, `Reports("R").Line`.
	let i = leadingDot ? 1 : 0;
	let names = 0;
	for (;;) {
		if (!toks[i] || !isIdentLike(toks[i])) {
			return undefined;
		}
		names++;
		let after = i + 1;
		if (toks[after]?.rawText === '(') {
			const close = matchParenFrom(toks, after);
			if (close < 0 || (toks[close + 1]?.rawText !== '.' && toks[close + 1]?.rawText !== '!')) {
				break;
			}
			after = close + 1;
		}
		if (toks[after]?.rawText !== '.' && toks[after]?.rawText !== '!') {
			break;
		}
		i = after + 1;
	}
	const method = tokenWord(toks[i]) as DrawingMethod;
	if (!METHODS.has(method)) {
		return undefined;
	}
	const qualified = leadingDot || names > 1;
	// A bare Print is the statement's own, and a bare one of the others only
	// needs its Step and flag words known.
	if (!qualified && method === 'print') {
		return undefined;
	}
	const args = toks.slice(i + 1);
	const shape = readShape(method, args, qualified);
	if (!shape) {
		return undefined;
	}
	const at = (tok: VbaToken): Span => ({ start: tok.start, end: tok.end });
	const methodName = toks[i].rawText;
	// Only the qualified forms were measured refused.
	const refusedFn = !qualified ? undefined : shape.refused
		?? (leadingDot && method !== 'print'
			? () => t('vba.direct.drawingForms.withDotSpecialForm', { method: methodName })
			: undefined);
	const form: DrawingForm = {
		method,
		name: at(toks[i]),
		statement: { start: toks[0].start, end: toks[toks.length - 1].end },
		formWords: shape.words.map(at),
	};
	if (refusedFn) {
		Object.defineProperty(form, 'refused', {
			enumerable: true,
			configurable: true,
			get: refusedFn,
		});
	}
	return form;
}

interface Shape {
	words: VbaToken[];
	refused?: () => string;
}

/**
 * Reads a point, `(x, y)` or `Step(x, y)`, from `at`: the index after it,
 * or -1 where there is none.
 */
function readPoint(args: readonly VbaToken[], at: number, words: VbaToken[]): number {
	let open = at;
	if (tokenWord(args[at]) === 'step' && args[at + 1]?.rawText === '(') {
		open = at + 1;
	}
	if (args[open]?.rawText !== '(') {
		return -1;
	}
	const close = matchParenFrom(args, open);
	if (close < 0 || !hasTopLevelComma(args, open + 1, close)) {
		return -1;
	}
	if (open > at) {
		words.push(args[at]);
	}
	return close + 1;
}

function hasTopLevelComma(toks: readonly VbaToken[], from: number, to: number): boolean {
	let depth = 0;
	for (let i = from; i < to; i++) {
		const text = toks[i].rawText;
		if (text === '(') {
			depth++;
		} else if (text === ')') {
			depth--;
		} else if (text === ',' && depth === 0) {
			return true;
		}
	}
	return false;
}

/** The arguments after the point or points, split at top-level commas. */
function trailingSlots(args: readonly VbaToken[], from: number): VbaToken[][] | undefined {
	if (from >= args.length) {
		return [];
	}
	if (args[from].rawText !== ',') {
		return undefined;
	}
	const slots: VbaToken[][] = [];
	let depth = 0;
	let slot: VbaToken[] = [];
	for (let i = from + 1; i < args.length; i++) {
		const text = args[i].rawText;
		if (text === ',' && depth === 0) {
			slots.push(slot);
			slot = [];
			continue;
		}
		if (text === '(') {
			depth++;
		} else if (text === ')') {
			depth--;
		}
		slot.push(args[i]);
	}
	slots.push(slot);
	return slots;
}

function readShape(method: DrawingMethod, args: readonly VbaToken[], qualified: boolean): Shape | undefined {
	const words: VbaToken[] = [];
	switch (method) {
		case 'print':
			return { words };
		case 'scale': {
			if (args.length === 0) {
				return qualified ? { words } : undefined;
			}
			const first = readPoint(args, 0, words);
			if (first === args.length) {
				return { words, refused: () => t('vba.direct.drawingForms.scalePoints') };
			}
			const second = first > 0 && args[first]?.rawText === '-' ? readPoint(args, first + 1, words) : -1;
			return second === args.length ? { words } : undefined;
		}
		case 'circle':
		case 'pset': {
			if (args.length === 0) {
				return undefined;
			}
			const end = readPoint(args, 0, words);
			if (end < 0) {
				const displayMethod = method === 'circle' ? 'Circle' : 'PSet';
				return qualified
					? { words, refused: () => t('vba.direct.drawingForms.pointInParentheses', { method: displayMethod }) }
					: undefined;
			}
			if (method === 'circle' && end === args.length) {
				return { words, refused: () => t('vba.direct.drawingForms.circleNeedsRadius') };
			}
			return trailingSlots(args, end) ? { words } : undefined;
		}
		case 'line': {
			let at = 0;
			if (args[0]?.rawText !== '-') {
				at = readPoint(args, 0, words);
				if (at < 0) {
					return undefined;
				}
				if (args[at]?.rawText !== '-') {
					return { words, refused: () => t('vba.direct.drawingForms.lineSecondPoint') };
				}
			}
			const end = readPoint(args, at + 1, words);
			if (end < 0) {
				return { words, refused: () => t('vba.direct.drawingForms.lineSecondPointParens') };
			}
			const slots = trailingSlots(args, end);
			if (!slots || slots.length > 2) {
				return { words, refused: () => t('vba.direct.drawingForms.lineTrailingArgs') };
			}
			const flag = slots[1];
			if (flag && flag.length > 0) {
				const word = flag.length === 1 ? tokenWord(flag[0]) : '';
				if (word !== 'b' && word !== 'bf') {
					// The Syntax error stands for the flag; it is no undeclared name.
					if (flag.length === 1) {
						words.push(flag[0]);
					}
					return { words, refused: () => t('vba.direct.drawingForms.lineFlagInvalid') };
				}
				words.push(flag[0]);
			}
			return { words };
		}
	}
}
