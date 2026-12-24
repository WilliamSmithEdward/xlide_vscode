// Power Query M tokenizer and low-level token navigation helpers.
//
// Zero `vscode` dependency so it is fast, deterministic, and unit-testable.

import { unquoteMIdentifier } from '../vba/powerQuery/sectionParser';
import { M_KEYWORDS_LIST, M_PRIMITIVE_TYPES } from './mStdLib';

type MTokenKind =
	| 'keyword'
	| 'type'
	| 'intrinsic'
	| 'ident'
	| 'quotedIdent'
	| 'string'
	| 'number'
	| 'operator'
	| 'punct'
	| 'comment';

export interface MToken {
	kind: MTokenKind;
	text: string;
	start: number;
	end: number;
	unterminated?: boolean;
}

const KEYWORD_SET = new Set(M_KEYWORDS_LIST);
const PRIMITIVE_TYPE_SET = new Set(M_PRIMITIVE_TYPES);

/** Full Power Query M tokenizer with unterminated-literal tracking. */
export function tokenizeM(source: string): MToken[] {
	const out: MToken[] = [];
	let i = 0;
	const n = source.length;
	while (i < n) {
		const ch = source[i];
		if (ch === ' ' || ch === '\t' || ch === '\r' || ch === '\n') {
			i++;
			continue;
		}
		if (ch === '/' && source[i + 1] === '/') {
			const start = i;
			i += 2;
			while (i < n && source[i] !== '\n' && source[i] !== '\r') { i++; }
			out.push({ kind: 'comment', text: source.slice(start, i), start, end: i });
			continue;
		}
		if (ch === '/' && source[i + 1] === '*') {
			const start = i;
			i += 2;
			let closed = false;
			while (i < n) {
				if (source[i] === '*' && source[i + 1] === '/') {
					i += 2;
					closed = true;
					break;
				}
				i++;
			}
			out.push({ kind: 'comment', text: source.slice(start, i), start, end: i, ...(closed ? {} : { unterminated: true }) });
			continue;
		}
		if (ch === '#' && source[i + 1] === '"') {
			const start = i;
			i += 2;
			let closed = false;
			while (i < n) {
				if (source[i] === '"') {
					if (source[i + 1] === '"') { i += 2; continue; }
					i++;
					closed = true;
					break;
				}
				i++;
			}
			out.push({ kind: 'quotedIdent', text: source.slice(start, i), start, end: i, ...(closed ? {} : { unterminated: true }) });
			continue;
		}
		if (ch === '"') {
			const start = i;
			i++;
			let closed = false;
			while (i < n) {
				if (source[i] === '"') {
					if (source[i + 1] === '"') { i += 2; continue; }
					i++;
					closed = true;
					break;
				}
				i++;
			}
			out.push({ kind: 'string', text: source.slice(start, i), start, end: i, ...(closed ? {} : { unterminated: true }) });
			continue;
		}
		if (ch === '#' && i + 1 < n && /[A-Za-z_]/.test(source[i + 1])) {
			const start = i;
			i += 2;
			while (i < n && /[A-Za-z0-9_]/.test(source[i])) { i++; }
			out.push({ kind: 'intrinsic', text: source.slice(start, i), start, end: i });
			continue;
		}
		if (/[A-Za-z_]/.test(ch)) {
			const start = i;
			i++;
			while (i < n && /[A-Za-z0-9_]/.test(source[i])) { i++; }
			const text = source.slice(start, i);
			const kind: MTokenKind = KEYWORD_SET.has(text)
				? 'keyword'
				: PRIMITIVE_TYPE_SET.has(text)
					? 'type'
					: 'ident';
			out.push({ kind, text, start, end: i });
			continue;
		}
		if (/[0-9]/.test(ch)) {
			const start = i;
			i++;
			while (i < n && /[0-9A-Fa-fxX._eE+-]/.test(source[i])) {
				if ((source[i] === '+' || source[i] === '-') && !/[eE]/.test(source[i - 1])) { break; }
				if (source[i] === '.' && source[i + 1] === '.') { break; }
				i++;
			}
			out.push({ kind: 'number', text: source.slice(start, i), start, end: i });
			continue;
		}
		const two = source.slice(i, i + 2);
		if (two === '=>' || two === '..' || two === '??' || two === '<>' || two === '<=' || two === '>=') {
			out.push({ kind: 'operator', text: two, start: i, end: i + 2 });
			i += 2;
			continue;
		}
		if ('=+-*/&<>@!?'.includes(ch)) {
			out.push({ kind: 'operator', text: ch, start: i, end: i + 1 });
			i++;
			continue;
		}
		out.push({ kind: 'punct', text: ch, start: i, end: i + 1 });
		i++;
	}
	return out;
}

export function findTopLevelMatchingIn(tokens: readonly MToken[]): MToken | undefined {
	if (tokens.length === 0 || tokens[0].kind !== 'keyword' || tokens[0].text !== 'let') {
		return undefined;
	}
	let parenDepth = 0;
	let bracketDepth = 0;
	let braceDepth = 0;
	let letDepth = 1;
	for (let i = 1; i < tokens.length; i++) {
		const tok = tokens[i];
		if (tok.text === '(') { parenDepth++; }
		else if (tok.text === ')') { parenDepth = Math.max(0, parenDepth - 1); }
		else if (tok.text === '[') { bracketDepth++; }
		else if (tok.text === ']') { bracketDepth = Math.max(0, bracketDepth - 1); }
		else if (tok.text === '{') { braceDepth++; }
		else if (tok.text === '}') { braceDepth = Math.max(0, braceDepth - 1); }
		else if (tok.kind === 'keyword' && tok.text === 'let' && bracketDepth === 0 && tokens[i - 1]?.text !== '.') {
			letDepth++;
		} else if (tok.kind === 'keyword' && tok.text === 'in' && bracketDepth === 0 && tokens[i - 1]?.text !== '.') {
			letDepth--;
			if (letDepth === 0 && parenDepth === 0 && bracketDepth === 0 && braceDepth === 0) {
				return tok;
			}
		}
	}
	return undefined;
}

export function computeNonReferenceIndices(tokens: readonly MToken[]): Set<number> {
	const skip = new Set<number>();
	const bracketFrames: Array<{ mode: 'fieldOrKey' | 'value'; parenDepth: number; braceDepth: number }> = [];
	const lambdaScopes: Array<{ names: Set<string>; parenDepth: number; bracketDepth: number; braceDepth: number; letDepth: number }> = [];
	let parenDepth = 0;
	let bracketDepth = 0;
	let braceDepth = 0;
	let letDepth = 0;

	for (let i = 0; i < tokens.length; i++) {
		const tok = tokens[i];
		if (tok.text === '(') {
			// Detect lambda parameter list `(a, b as number) => ...`
			let depth = 1;
			let j = i + 1;
			while (j < tokens.length && depth > 0) {
				if (tokens[j].text === '(') { depth++; }
				else if (tokens[j].text === ')') { depth--; }
				j++;
			}
			let arrowIdx = j;
			if (tokens[arrowIdx]?.kind === 'keyword' && tokens[arrowIdx].text === 'as') {
				arrowIdx++;
				while (arrowIdx < tokens.length && tokens[arrowIdx].text !== '=>' && tokens[arrowIdx].text !== ',' && tokens[arrowIdx].text !== ')') {
					arrowIdx++;
				}
			}
			if (tokens[arrowIdx]?.text === '=>') {
				const paramNames = new Set<string>();
				let expectParam = true;
				for (let k = i + 1; k < j - 1; k++) {
					const pt = tokens[k];
					if (pt.text === ',') {
						expectParam = true;
						continue;
					}
					if (!expectParam) { continue; }
					if (pt.kind === 'keyword' && pt.text === 'optional') { continue; }
					if (pt.kind === 'ident' || pt.kind === 'quotedIdent') {
						paramNames.add(unquoteMIdentifier(pt.text));
						skip.add(k);
						expectParam = false;
					}
				}
				if (paramNames.size > 0) {
					lambdaScopes.push({ names: paramNames, parenDepth, bracketDepth, braceDepth, letDepth });
				}
			}
			parenDepth++;
			continue;
		}
		if (tok.text === ')') {
			parenDepth = Math.max(0, parenDepth - 1);
			while (lambdaScopes.length > 0) {
				const top = lambdaScopes[lambdaScopes.length - 1];
				if (parenDepth < top.parenDepth) { lambdaScopes.pop(); } else { break; }
			}
			continue;
		}
		if (tok.text === '[') {
			bracketDepth++;
			bracketFrames.push({ mode: 'fieldOrKey', parenDepth, braceDepth });
			continue;
		}
		if (tok.text === ']') {
			bracketDepth = Math.max(0, bracketDepth - 1);
			bracketFrames.pop();
			while (lambdaScopes.length > 0) {
				const top = lambdaScopes[lambdaScopes.length - 1];
				if (bracketDepth < top.bracketDepth) { lambdaScopes.pop(); } else { break; }
			}
			continue;
		}
		if (tok.text === '=') {
			const topFrame = bracketFrames[bracketFrames.length - 1];
			if (topFrame && topFrame.mode === 'fieldOrKey' && parenDepth === topFrame.parenDepth && braceDepth === topFrame.braceDepth) {
				topFrame.mode = 'value';
			}
			continue;
		}
		if (tok.text === '{') {
			braceDepth++;
			continue;
		}
		if (tok.text === '}') {
			braceDepth = Math.max(0, braceDepth - 1);
			while (lambdaScopes.length > 0) {
				const top = lambdaScopes[lambdaScopes.length - 1];
				if (braceDepth < top.braceDepth) { lambdaScopes.pop(); } else { break; }
			}
			continue;
		}
		if (tok.kind === 'keyword' && tok.text === 'let' && bracketDepth === 0 && tokens[i - 1]?.text !== '.') {
			letDepth++;
			continue;
		}
		if (tok.kind === 'keyword' && tok.text === 'in' && bracketDepth === 0 && tokens[i - 1]?.text !== '.') {
			letDepth = Math.max(0, letDepth - 1);
			while (lambdaScopes.length > 0 && letDepth < lambdaScopes[lambdaScopes.length - 1].letDepth) {
				lambdaScopes.pop();
			}
			continue;
		}
		if (tok.text === ',' || tok.text === ';') {
			if (tok.text === ',') {
				const topFrame = bracketFrames[bracketFrames.length - 1];
				if (topFrame && parenDepth === topFrame.parenDepth && braceDepth === topFrame.braceDepth) {
					topFrame.mode = 'fieldOrKey';
				}
			}
			while (lambdaScopes.length > 0) {
				const top = lambdaScopes[lambdaScopes.length - 1];
				if (parenDepth === top.parenDepth && bracketDepth === top.bracketDepth && braceDepth === top.braceDepth && letDepth === top.letDepth) {
					lambdaScopes.pop();
				} else {
					break;
				}
			}
			continue;
		}
		if (tok.kind !== 'ident' && tok.kind !== 'quotedIdent') {
			continue;
		}
		const prev = tokens[i - 1]?.text;
		const next = tokens[i + 1]?.text;
		// Member access `.Member`, field access `[Order Date]`, or record literal key `[Line Total = 1]`
		const topFrame = bracketFrames[bracketFrames.length - 1];
		const inBracketFieldOrKey = !!topFrame && topFrame.mode === 'fieldOrKey' && parenDepth === topFrame.parenDepth && braceDepth === topFrame.braceDepth;
		if (prev === '.' || prev === '[' || inBracketFieldOrKey || (bracketFrames.length > 0 && prev === ',' && next === '=')) {
			skip.add(i);
			continue;
		}
		const name = unquoteMIdentifier(tok.text);
		for (let s = lambdaScopes.length - 1; s >= 0; s--) {
			if (lambdaScopes[s].names.has(name)) {
				skip.add(i);
				break;
			}
		}
	}
	return skip;
}

export function unquoteMString(raw: string): string {
	const t = raw.trim();
	if (t.length >= 2 && t.startsWith('"') && t.endsWith('"')) {
		return t.slice(1, -1).replace(/""/g, '"');
	}
	return t;
}

export function findMatchingBrace(tokens: readonly MToken[], openIdx: number): number {
	let depth = 0;
	for (let i = openIdx; i < tokens.length; i++) {
		if (tokens[i].text === '{') { depth++; }
		else if (tokens[i].text === '}') {
			depth--;
			if (depth === 0) { return i; }
		}
	}
	return -1;
}
