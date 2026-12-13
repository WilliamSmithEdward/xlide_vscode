// Pure TypeScript Power Query M lexer, analyzer, diagnostics, call-context
// resolver, column-name inference, symbol references, and formatter.
//
// Zero `vscode` dependency so it is fast, deterministic, and unit-testable.

import {
	extractAppliedSteps,
	formatMIdentifier,
	unquoteMIdentifier,
	type PowerQueryStep,
} from '../vba/powerQuery/sectionParser';
import {
	M_KEYWORDS_LIST,
	M_PRIMITIVE_TYPES,
	M_STDLIB_BY_NAME,
	M_STDLIB_BY_NAMESPACE,
	type MLibraryEntry,
} from './mStdLib';

export type MTokenKind =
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

export interface MDiagnostic {
	code: string;
	severity: 'error' | 'warning' | 'info';
	message: string;
	start: number;
	end: number;
}

export interface MCallContext {
	calleeName: string;
	entry?: MLibraryEntry;
	activeParameter: number;
	openParenOffset: number;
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

function levenshtein(a: string, b: string): number {
	const m = a.length;
	const n = b.length;
	const dp: number[] = Array.from({ length: n + 1 }, (_, j) => j);
	for (let i = 1; i <= m; i++) {
		let prev = dp[0];
		dp[0] = i;
		for (let j = 1; j <= n; j++) {
			const tmp = dp[j];
			const cost = a[i - 1].toLowerCase() === b[j - 1].toLowerCase() ? 0 : 1;
			dp[j] = Math.min(dp[j] + 1, dp[j - 1] + 1, prev + cost);
			prev = tmp;
		}
	}
	return dp[n];
}

function closestMember(namespace: string, member: string): string | undefined {
	const entries = M_STDLIB_BY_NAMESPACE.get(namespace);
	if (!entries) { return undefined; }
	let best: string | undefined;
	let bestDist = 4;
	for (const e of entries) {
		const d = levenshtein(member, e.member);
		if (d < bestDist) {
			bestDist = d;
			best = e.name;
		}
	}
	return best;
}

/**
 * Analyzes a Power Query M formula and returns syntax, semantic, and style
 * diagnostics.
 */
export function analyzeMFormula(source: string): MDiagnostic[] {
	const diagnostics: MDiagnostic[] = [];
	const allTokens = tokenizeM(source);

	// 1. Unterminated literals & comments
	for (const tok of allTokens) {
		if (!tok.unterminated) { continue; }
		const label = tok.kind === 'comment'
			? 'Unterminated block comment (missing */).'
			: tok.kind === 'quotedIdent'
				? 'Unterminated quoted identifier (missing closing ").'
				: 'Unterminated string literal (missing closing ").';
		diagnostics.push({ code: 'pq-unterminated', severity: 'error', message: label, start: tok.start, end: tok.end });
	}

	const tokens = allTokens.filter((t) => t.kind !== 'comment');

	// 2. Balanced delimiters (), [], {}, and let/in pairs
	const delimStack: Array<{ open: string; expected: string; start: number; end: number }> = [];
	const pairs: Record<string, string> = { '(': ')', '[': ']', '{': '}' };
	const closers = new Set([')', ']', '}']);
	const letStack: MToken[] = [];

	for (let i = 0; i < tokens.length; i++) {
		const tok = tokens[i];
		if (tok.text in pairs) {
			delimStack.push({ open: tok.text, expected: pairs[tok.text], start: tok.start, end: tok.end });
		} else if (closers.has(tok.text)) {
			const top = delimStack[delimStack.length - 1];
			if (!top) {
				diagnostics.push({
					code: 'pq-unmatched-delimiter',
					severity: 'error',
					message: `Unexpected '${tok.text}' with no matching opener.`,
					start: tok.start,
					end: tok.end,
				});
			} else if (top.expected !== tok.text) {
				diagnostics.push({
					code: 'pq-mismatched-delimiter',
					severity: 'error',
					message: `Expected '${top.expected}' to close '${top.open}', found '${tok.text}'.`,
					start: tok.start,
					end: tok.end,
				});
				delimStack.pop();
			} else {
				delimStack.pop();
			}
		} else if (tok.kind === 'keyword' && tok.text === 'let') {
			letStack.push(tok);
		} else if (tok.kind === 'keyword' && tok.text === 'in') {
			if (letStack.length === 0) {
				diagnostics.push({
					code: 'pq-stray-in',
					severity: 'error',
					message: `Unexpected 'in' without a matching 'let'.`,
					start: tok.start,
					end: tok.end,
				});
			} else {
				// Trailing comma directly before `in`
				const prev = tokens[i - 1];
				if (prev?.text === ',') {
					diagnostics.push({
						code: 'pq-trailing-comma',
						severity: 'error',
						message: `Trailing comma before 'in' is not valid in Power Query M.`,
						start: prev.start,
						end: prev.end,
					});
				}
				letStack.pop();
			}
		}
	}

	for (const unclosed of delimStack) {
		diagnostics.push({
			code: 'pq-unclosed-delimiter',
			severity: 'error',
			message: `Unclosed '${unclosed.open}' (missing '${unclosed.expected}').`,
			start: unclosed.start,
			end: unclosed.end,
		});
	}
	for (const unclosedLet of letStack) {
		diagnostics.push({
			code: 'pq-unclosed-let',
			severity: 'error',
			message: `'let' expression is missing a matching 'in' clause.`,
			start: unclosedLet.start,
			end: unclosedLet.end,
		});
	}

	// 3. Duplicate step names & unused intermediate steps in top-level `let ... in ...`
	const steps = extractAppliedSteps(source);
	if (steps.length > 0) {
		const seen = new Map<string, PowerQueryStep>();
		for (const step of steps) {
			const prev = seen.get(step.name);
			if (prev) {
				diagnostics.push({
					code: 'pq-duplicate-step',
					severity: 'error',
					message: `Duplicate step name '${step.name}' in let expression.`,
					start: step.startOffset,
					end: step.startOffset + step.rawName.length,
				});
			} else {
				seen.set(step.name, step);
			}
		}

		// Check if each non-result step is referenced anywhere in subsequent steps or in `in`
		const inTok = findLastToken(tokens, (t) => t.kind === 'keyword' && t.text === 'in');
		const afterIn = inTok ? source.slice(inTok.end) : '';
		for (let s = 0; s < steps.length; s++) {
			const step = steps[s];
			if (step.isResult) { continue; }
			const referencedLater =
				steps.slice(s + 1).some((later) => hasIdentifierReference(later.expression, step.name))
				|| hasIdentifierReference(afterIn, step.name);
			if (!referencedLater) {
				diagnostics.push({
					code: 'pq-unused-step',
					severity: 'info',
					message: `Step '${step.name}' is never referenced by a later step or the 'in' result.`,
					start: step.startOffset,
					end: step.startOffset + step.rawName.length,
				});
			}
		}
	}

	// 4. Known standard-library namespace member & argument count checks
	for (let i = 0; i < tokens.length; i++) {
		const tok = tokens[i];
		if (tok.kind === 'ident' && tokens[i + 1]?.text === '.' && tokens[i + 2]?.kind === 'ident') {
			const ns = tok.text;
			const memberTok = tokens[i + 2];
			if (M_STDLIB_BY_NAMESPACE.has(ns)) {
				const fullName = `${ns}.${memberTok.text}`;
				const entry = M_STDLIB_BY_NAME.get(fullName);
				if (!entry) {
					const suggestion = closestMember(ns, memberTok.text);
					diagnostics.push({
						code: 'pq-unknown-stdlib-member',
						severity: 'warning',
						message: suggestion
							? `'${fullName}' is not a known Excel Power Query member. Did you mean '${suggestion}'?`
							: `'${fullName}' is not a known Excel Power Query member.`,
						start: tok.start,
						end: memberTok.end,
					});
				} else if (entry.kind === 'function' && tokens[i + 3]?.text === '(') {
					checkCallArgCount(tokens, i + 3, entry, diagnostics);
				}
			}
		} else if (tok.kind === 'intrinsic' && tokens[i + 1]?.text === '(') {
			const entry = M_STDLIB_BY_NAME.get(tok.text);
			if (entry && entry.kind === 'intrinsic') {
				checkCallArgCount(tokens, i + 1, entry, diagnostics);
			}
		}
	}

	return diagnostics;
}

function findLastToken(tokens: readonly MToken[], predicate: (tok: MToken) => boolean): MToken | undefined {
	for (let i = tokens.length - 1; i >= 0; i--) {
		if (predicate(tokens[i])) { return tokens[i]; }
	}
	return undefined;
}

function hasIdentifierReference(expression: string, name: string): boolean {
	const tokens = tokenizeM(expression).filter((t) => t.kind !== 'comment');
	for (let i = 0; i < tokens.length; i++) {
		const tok = tokens[i];
		if (tok.kind !== 'ident' && tok.kind !== 'quotedIdent') { continue; }
		if (unquoteMIdentifier(tok.text) !== name) { continue; }
		if (tokens[i - 1]?.text === '.' || tokens[i - 1]?.text === '[') { continue; }
		return true;
	}
	return false;
}

function checkCallArgCount(
	tokens: readonly MToken[],
	openParenIdx: number,
	entry: MLibraryEntry,
	diagnostics: MDiagnostic[],
): void {
	let depth = 0;
	let argCount = 0;
	let hasTokenInArg = false;
	let closeIdx = -1;
	for (let i = openParenIdx; i < tokens.length; i++) {
		const t = tokens[i].text;
		if (t === '(' || t === '[' || t === '{') {
			depth++;
			if (depth > 1) { hasTokenInArg = true; }
		} else if (t === ')' || t === ']' || t === '}') {
			depth--;
			if (depth === 0) {
				if (hasTokenInArg) { argCount++; }
				closeIdx = i;
				break;
			}
			hasTokenInArg = true;
		} else if (t === ',' && depth === 1) {
			argCount++;
			hasTokenInArg = false;
		} else if (depth >= 1) {
			hasTokenInArg = true;
		}
	}
	if (closeIdx < 0) {
		return; // Unclosed call already reported
	}
	if (argCount < entry.minArgs || argCount > entry.maxArgs) {
		const expected = entry.minArgs === entry.maxArgs
			? `${entry.minArgs}`
			: `${entry.minArgs}-${entry.maxArgs}`;
		diagnostics.push({
			code: 'pq-argument-count',
			severity: 'error',
			message: `'${entry.name}' expects ${expected} argument(s), but got ${argCount}.`,
			start: tokens[openParenIdx].start,
			end: tokens[closeIdx].end,
		});
	}
}

/**
 * Resolves the enclosing function call at `offset` for SignatureHelp.
 */
export function resolveMCallAtOffset(source: string, offset: number): MCallContext | undefined {
	const tokens = tokenizeM(source.slice(0, offset)).filter((t) => t.kind !== 'comment');
	const stack: Array<{ openIdx: number; commaCount: number }> = [];
	for (let i = 0; i < tokens.length; i++) {
		const t = tokens[i].text;
		if (t === '(' || t === '[' || t === '{') {
			stack.push({ openIdx: i, commaCount: 0 });
		} else if (t === ')' || t === ']' || t === '}') {
			stack.pop();
		} else if (t === ',' && stack.length > 0) {
			stack[stack.length - 1].commaCount++;
		}
	}
	for (let s = stack.length - 1; s >= 0; s--) {
		const frame = stack[s];
		if (tokens[frame.openIdx].text !== '(') { continue; }
		const before = tokens[frame.openIdx - 1];
		if (!before) { continue; }
		let calleeName: string | undefined;
		if (before.kind === 'intrinsic') {
			calleeName = before.text;
		} else if (before.kind === 'ident' && tokens[frame.openIdx - 2]?.text === '.' && tokens[frame.openIdx - 3]?.kind === 'ident') {
			calleeName = `${tokens[frame.openIdx - 3].text}.${before.text}`;
		} else if (before.kind === 'ident' || before.kind === 'quotedIdent') {
			calleeName = unquoteMIdentifier(before.text);
		}
		if (calleeName) {
			return {
				calleeName,
				entry: M_STDLIB_BY_NAME.get(calleeName),
				activeParameter: frame.commaCount,
				openParenOffset: tokens[frame.openIdx].start,
			};
		}
	}
	return undefined;
}

/**
 * Infers known column names referenced or introduced in an M query (from
 * `#table({"Col1", ...})`, `Table.AddColumn(..., "NewCol", ...)`,
 * `Table.RenameColumns(...)`, `Table.SelectColumns(...)`,
 * `Table.TransformColumnTypes(...)`, and existing `[Col]` accesses).
 */
export function inferKnownColumns(source: string): string[] {
	const cols = new Set<string>();
	// 1. #table({"Col1", "Col2"}, ...)
	const hashTableRe = /#table\s*\(\s*\{([^}]*)\}/gi;
	let m: RegExpExecArray | null;
	while ((m = hashTableRe.exec(source)) !== null) {
		for (const sm of m[1].matchAll(/"((?:""|[^"])+)"/g)) {
			cols.add(sm[1].replace(/""/g, '"'));
		}
	}
	// 2. Table.AddColumn(prev, "NewCol", ...)
	for (const am of source.matchAll(/Table\.(?:AddColumn|AddIndexColumn|AddRankColumn|DuplicateColumn)\s*\([^,]+,\s*"((?:""|[^"])+)"/gi)) {
		cols.add(am[1].replace(/""/g, '"'));
	}
	// 3. Table.TransformColumnTypes / Table.TransformColumns / Table.RenameColumns: {{"Col", ...}}
	for (const tm of source.matchAll(/Table\.(?:TransformColumnTypes|TransformColumns)\s*\([^,]+,\s*\{([\s\S]*?)\}\s*\)/gi)) {
		for (const pair of tm[1].matchAll(/\{\s*"((?:""|[^"])+)"/g)) {
			cols.add(pair[1].replace(/""/g, '"'));
		}
	}
	for (const rm of source.matchAll(/Table\.RenameColumns\s*\([^,]+,\s*\{([\s\S]*?)\}\s*\)/gi)) {
		for (const pair of rm[1].matchAll(/\{\s*"(?:""|[^"])+"\s*,\s*"((?:""|[^"])+)"/g)) {
			cols.add(pair[1].replace(/""/g, '"'));
		}
	}
	// 4. Existing `[Column]` field accesses
	for (const fm of source.matchAll(/\[([A-Za-z_][A-Za-z0-9_ ]*)\]/g)) {
		const name = fm[1].trim();
		if (name && !name.includes('=')) {
			cols.add(name);
		}
	}
	return [...cols].sort();
}

/**
 * Finds all identifier occurrences of `targetName` in `source` (excluding
 * strings, comments, `.Member` and `[Field]`), returning exact start/end offsets.
 */
export function findMIdentifierOccurrences(
	source: string,
	targetName: string,
): Array<{ start: number; end: number }> {
	const tokens = tokenizeM(source).filter((t) => t.kind !== 'comment');
	const out: Array<{ start: number; end: number }> = [];
	for (let i = 0; i < tokens.length; i++) {
		const tok = tokens[i];
		if (tok.kind !== 'ident' && tok.kind !== 'quotedIdent') { continue; }
		if (unquoteMIdentifier(tok.text) !== targetName) { continue; }
		if (tokens[i - 1]?.text === '.' || tokens[i - 1]?.text === '[') { continue; }
		out.push({ start: tok.start, end: tok.end });
	}
	return out;
}

/**
 * Extracts a `#table({"Col1", ...}, {{val1, ...}, ...})` literal preview offline
 * when the query starts with or evaluates a literal `#table`.
 */
export function tryExtractLiteralTablePreview(formula: string): {
	columns: string[];
	rows: string[][];
} | undefined {
	const m = /#table\s*\(\s*\{([^}]*)\}\s*,\s*\{([\s\S]*?)\}\s*\)/i.exec(formula);
	if (!m) {
		return undefined;
	}
	const columns = [...m[1].matchAll(/"((?:""|[^"])*)"/g)].map((c) => c[1].replace(/""/g, '"'));
	if (columns.length === 0) {
		return undefined;
	}
	const rows: string[][] = [];
	for (const rowMatch of m[2].matchAll(/\{([^}]*)\}/g)) {
		const cells = rowMatch[1].split(',').map((c) => {
			const t = c.trim();
			if (t.startsWith('"') && t.endsWith('"')) {
				return t.slice(1, -1).replace(/""/g, '"');
			}
			return t;
		});
		rows.push(cells);
	}
	return { columns, rows };
}

/**
 * Cleanly formats a Power Query M formula, normalizing `let ... in ...`
 * indentation while preserving comments and string literals verbatim.
 */
export function formatMFormula(source: string): string {
	const steps = extractAppliedSteps(source);
	if (steps.length === 0) {
		return source.trim() + '\r\n';
	}
	const tokens = tokenizeM(source).filter((t) => t.kind !== 'comment');
	const inTok = findLastToken(tokens, (t) => t.kind === 'keyword' && t.text === 'in');
	const resultExpr = inTok ? source.slice(inTok.end).trim() : formatMIdentifier(steps[steps.length - 1].name);
	const lines = steps.map((s, idx) => {
		const comma = idx < steps.length - 1 ? ',' : '';
		return `    ${formatMIdentifier(s.name)} = ${s.expression.trim()}${comma}`;
	});
	return `let\r\n${lines.join('\r\n')}\r\nin\r\n    ${resultExpr}\r\n`;
}
