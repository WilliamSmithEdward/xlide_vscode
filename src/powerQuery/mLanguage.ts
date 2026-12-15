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
	let bracketDepth = 0;

	for (let i = 0; i < tokens.length; i++) {
		const tok = tokens[i];
		if (tok.text in pairs) {
			if (tok.text === '[') { bracketDepth++; }
			delimStack.push({ open: tok.text, expected: pairs[tok.text], start: tok.start, end: tok.end });
		} else if (closers.has(tok.text)) {
			if (tok.text === ']' && bracketDepth > 0) { bracketDepth--; }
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
		} else if (tok.kind === 'keyword' && tok.text === 'let' && bracketDepth === 0 && tokens[i - 1]?.text !== '.') {
			letStack.push(tok);
		} else if (tok.kind === 'keyword' && tok.text === 'in' && bracketDepth === 0 && tokens[i - 1]?.text !== '.') {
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

	// 2b. Empty `let in ...` check & duplicate record literal keys `[A = 1, A = 2]`
	for (let i = 0; i < tokens.length; i++) {
		const tok = tokens[i];
		if (tok.kind === 'keyword' && tok.text === 'let' && tokens[i + 1]?.kind === 'keyword' && tokens[i + 1].text === 'in') {
			diagnostics.push({
				code: 'pq-empty-let',
				severity: 'error',
				message: `'let' expression must contain at least one variable binding before 'in'.`,
				start: tok.start,
				end: tokens[i + 1].end,
			});
		}
		if (tok.text === '[') {
			checkDuplicateRecordKeys(tokens, i, diagnostics);
		}
		if (tok.kind === 'operator' && tok.text === '/' && tokens[i + 1]?.kind === 'number') {
			const numVal = Number(tokens[i + 1].text);
			if (numVal === 0) {
				diagnostics.push({
					code: 'pq-division-by-zero',
					severity: 'warning',
					message: `Division by literal zero produces Infinity or NaN in Power Query M.`,
					start: tok.start,
					end: tokens[i + 1].end,
				});
			}
		}
	}

	// 3. Duplicate step names, cyclic step references, query-folding hints, and unused steps
	const steps = extractAppliedSteps(source);
	if (steps.length > 0) {
		const seen = new Map<string, PowerQueryStep>();
		const stepNameSet = new Set<string>();
		for (const step of steps) {
			stepNameSet.add(step.name);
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

		// Build per-step local dependency map (excluding `@Name` explicit recursion) for cycle & folding checks
		const stepDeps = new Map<string, Set<string>>();
		const bufferedSteps: Array<{ index: number; step: PowerQueryStep; wrapsSort: boolean }> = [];
		const reportedBuffers = new Set<string>();
		const dependsOn = (fromName: string, targetName: string): boolean => {
			const visited = new Set<string>();
			const stack = [...(stepDeps.get(fromName) ?? [])];
			while (stack.length > 0) {
				const curr = stack.pop()!;
				if (curr === targetName) { return true; }
				if (visited.has(curr)) { continue; }
				visited.add(curr);
				for (const d of stepDeps.get(curr) ?? []) { stack.push(d); }
			}
			return false;
		};
		const stepRefsList: Array<ReadonlySet<string>> = [];
		for (let s = 0; s < steps.length; s++) {
			const step = steps[s];
			const stepTokens = tokenizeM(step.expression).filter((t) => t.kind !== 'comment');
			const refs = new Set<string>();
			collectReferencedIdentifiersFromTokens(stepTokens, refs, /* skipAtRecursive */ true);
			stepRefsList.push(refs);
			const localDeps = new Set<string>();
			for (const r of refs) {
				if (stepNameSet.has(r)) { localDeps.add(r); }
			}
			stepDeps.set(step.name, localDeps);

			const hasCall = (ns: string, members: readonly string[]): boolean => {
				for (let ti = 0; ti < stepTokens.length - 3; ti++) {
					if (
						stepTokens[ti].kind === 'ident'
						&& stepTokens[ti].text === ns
						&& stepTokens[ti + 1].text === '.'
						&& stepTokens[ti + 2].kind === 'ident'
						&& members.includes(stepTokens[ti + 2].text)
						&& stepTokens[ti + 3].text === '('
					) {
						return true;
					}
				}
				return false;
			};

			if (hasCall('Table', ['Buffer'])) {
				bufferedSteps.push({
					index: s,
					step,
					wrapsSort: hasCall('Table', ['Sort']),
				});
			} else if (bufferedSteps.length > 0) {
				const isFoldableOp = hasCall('Table', ['SelectRows', 'Sort', 'Group', 'FuzzyGroup', 'FirstN', 'Skip']);
				const isDistinct = hasCall('Table', ['Distinct']);
				if (isFoldableOp || isDistinct) {
					for (const buf of bufferedSteps) {
						if (reportedBuffers.has(buf.step.name)) { continue; }
						// Allow the standard Microsoft deduplication idiom `Table.Buffer(Table.Sort(...))` before `Table.Distinct`
						if (isDistinct && !isFoldableOp && buf.wrapsSort) { continue; }
						if (dependsOn(step.name, buf.step.name)) {
							reportedBuffers.add(buf.step.name);
							diagnostics.push({
								code: 'pq-table-buffer-early',
								severity: 'warning',
								message: `Step '${buf.step.name}' calls Table.Buffer before '${step.name}', which breaks query folding and forces full table materialization.`,
								start: buf.step.startOffset,
								end: buf.step.startOffset + buf.step.rawName.length,
							});
						}
					}
				}
			}
		}
		detectCyclicSteps(steps, stepDeps, diagnostics);

		// Check if each non-result step is referenced anywhere in subsequent steps or in `in` (single backwards O(N) pass)
		const inTok = findTopLevelMatchingIn(tokens);
		const afterIn = inTok ? source.slice(inTok.end) : '';
		const referencedLater = new Set<string>();
		collectReferencedIdentifiers(afterIn, referencedLater);
		const unusedDiags: MDiagnostic[] = [];
		for (let s = steps.length - 1; s >= 0; s--) {
			const step = steps[s];
			if (!step.isResult && !referencedLater.has(step.name)) {
				unusedDiags.push({
					code: 'pq-unused-step',
					severity: 'info',
					message: `Step '${step.name}' is never referenced by a later step or the 'in' result.`,
					start: step.startOffset,
					end: step.startOffset + step.rawName.length,
				});
			}
			for (const ref of stepRefsList[s]) {
				referencedLater.add(ref);
			}
		}
		for (let i = unusedDiags.length - 1; i >= 0; i--) {
			diagnostics.push(unusedDiags[i]);
		}
	}

	// 4. Known standard-library namespace member, argument count, and semantic static analysis checks
	for (let i = 0; i < tokens.length; i++) {
		const tok = tokens[i];
		if (
			tok.kind === 'ident'
			&& tokens[i - 1]?.text !== '.'
			&& tokens[i - 1]?.text !== '['
			&& tokens[i + 1]?.text === '.'
			&& tokens[i + 2]?.kind === 'ident'
			&& tokens[i + 3]?.text !== '='
		) {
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
					checkCallSemantics(tokens, i, i + 3, fullName, diagnostics);
				}
			}
		} else if (tok.kind === 'intrinsic' && tokens[i + 1]?.text === '(') {
			const entry = M_STDLIB_BY_NAME.get(tok.text);
			if (entry && entry.kind === 'intrinsic') {
				checkCallArgCount(tokens, i + 1, entry, diagnostics);
				if (tok.text.toLowerCase() === '#table') {
					checkHashTableDuplicateColumns(tokens, i + 1, diagnostics);
				}
			}
		} else if (tok.kind === 'keyword' && tok.text === 'each' && tokens[i - 1]?.text !== '.' && tokens[i - 1]?.text !== '[') {
			checkExpensiveCountInEach(tokens, i, diagnostics);
		}
	}

	return diagnostics;
}

export interface PowerQueryGraphCycle {
	queryName: string;
	cycle: string[];
	message: string;
}

/**
 * Detects cyclic query dependencies across a workbook's Power Queries
 * (for example `A -> B -> A`).
 */
export function analyzePowerQueryGraph(
	queries: ReadonlyArray<{ name: string; dependencies: readonly string[] }>,
): PowerQueryGraphCycle[] {
	const adj = new Map<string, string[]>();
	const canonical = new Map<string, string>();
	for (const q of queries) {
		canonical.set(q.name.toLowerCase(), q.name);
		adj.set(q.name.toLowerCase(), [...q.dependencies]);
	}
	const reported = new Set<string>();
	const knownAcyclic = new Set<string>();
	const cycles: PowerQueryGraphCycle[] = [];

	for (const q of queries) {
		const startKey = q.name.toLowerCase();
		if (knownAcyclic.has(startKey) || reported.has(startKey)) { continue; }
		const stack: string[] = [q.name];
		const inStack = new Set<string>([startKey]);
		const visited = new Set<string>();
		let sawAnyCycle = false;
		const frames: Array<{ key: string; deps: string[]; idx: number }> = [
			{ key: startKey, deps: adj.get(startKey) ?? [], idx: 0 },
		];
		while (frames.length > 0) {
			const top = frames[frames.length - 1];
			if (top.idx >= top.deps.length) {
				frames.pop();
				inStack.delete(top.key);
				if (frames.length > 0) {
					stack.pop();
				}
				continue;
			}
			const dep = top.deps[top.idx++];
			const depKey = dep.toLowerCase();
			if (depKey === startKey) {
				sawAnyCycle = true;
				const cyclePath = [...stack, q.name];
				if (!reported.has(startKey)) {
					reported.add(startKey);
					cycles.push({
						queryName: q.name,
						cycle: cyclePath,
						message: `Cyclic query dependency detected: ${cyclePath.join(' -> ')}.`,
					});
				}
				break;
			}
			if (inStack.has(depKey)) {
				sawAnyCycle = true;
				continue;
			}
			if (!visited.has(depKey) && !knownAcyclic.has(depKey) && adj.has(depKey)) {
				visited.add(depKey);
				inStack.add(depKey);
				stack.push(canonical.get(depKey) ?? dep);
				frames.push({ key: depKey, deps: adj.get(depKey) ?? [], idx: 0 });
			}
		}
		if (!sawAnyCycle) {
			knownAcyclic.add(startKey);
			for (const v of visited) { knownAcyclic.add(v); }
		}
	}
	return cycles;
}

function checkDuplicateRecordKeys(
	tokens: readonly MToken[],
	openBracketIdx: number,
	diagnostics: MDiagnostic[],
): void {
	const seen = new Set<string>();
	let depth = 0;
	let letDepth = 0;
	for (let i = openBracketIdx; i < tokens.length; i++) {
		const tok = tokens[i];
		if (tok.text === '[' || tok.text === '(' || tok.text === '{') {
			depth++;
			continue;
		}
		if (tok.text === ']' || tok.text === ')' || tok.text === '}') {
			depth--;
			if (depth === 0) { break; }
			continue;
		}
		if (depth === 1 && tok.kind === 'keyword' && tok.text === 'let' && tokens[i - 1]?.text !== '.') {
			letDepth++;
			continue;
		}
		if (depth === 1 && tok.kind === 'keyword' && tok.text === 'in' && tokens[i - 1]?.text !== '.') {
			if (letDepth > 0) { letDepth--; }
			continue;
		}
		if (depth === 1 && letDepth === 0 && (tok.kind === 'ident' || tok.kind === 'quotedIdent') && tokens[i + 1]?.text === '=') {
			const prev = tokens[i - 1]?.text;
			if (prev === '[' || prev === ',') {
				const key = unquoteMIdentifier(tok.text);
				if (seen.has(key)) {
					diagnostics.push({
						code: 'pq-duplicate-record-key',
						severity: 'error',
						message: `Duplicate record field '${key}' in record literal.`,
						start: tok.start,
						end: tok.end,
					});
				} else {
					seen.add(key);
				}
			}
		}
	}
}

function detectCyclicSteps(
	steps: readonly PowerQueryStep[],
	stepDeps: ReadonlyMap<string, ReadonlySet<string>>,
	diagnostics: MDiagnostic[],
): void {
	const stepByName = new Map(steps.map((s) => [s.name, s]));
	const reported = new Set<string>();
	const knownAcyclic = new Set<string>();
	for (const step of steps) {
		if (reported.has(step.name) || knownAcyclic.has(step.name)) { continue; }
		const visited = new Set<string>();
		const inStack = new Set<string>([step.name]);
		const path: string[] = [step.name];
		let sawAnyCycle = false;
		const frames: Array<{ curr: string; deps: string[]; idx: number }> = [
			{ curr: step.name, deps: [...(stepDeps.get(step.name) ?? [])], idx: 0 },
		];
		while (frames.length > 0) {
			const top = frames[frames.length - 1];
			if (top.idx >= top.deps.length) {
				frames.pop();
				inStack.delete(top.curr);
				if (frames.length > 0) {
					path.pop();
				}
				continue;
			}
			const next = top.deps[top.idx++];
			if (next === step.name) {
				sawAnyCycle = true;
				const cycle = [...path, step.name];
				reported.add(step.name);
				diagnostics.push({
					code: 'pq-cyclic-step',
					severity: 'error',
					message: next === top.curr
						? `Step '${step.name}' references itself without '@${step.name}', causing a cyclic reference error at runtime.`
						: `Cyclic step dependency detected: ${cycle.join(' -> ')}.`,
					start: step.startOffset,
					end: step.startOffset + step.rawName.length,
				});
				break;
			}
			if (inStack.has(next)) {
				sawAnyCycle = true;
				continue;
			}
			if (!visited.has(next) && !knownAcyclic.has(next) && stepByName.has(next)) {
				visited.add(next);
				inStack.add(next);
				path.push(next);
				frames.push({ curr: next, deps: [...(stepDeps.get(next) ?? [])], idx: 0 });
			}
		}
		if (!sawAnyCycle) {
			knownAcyclic.add(step.name);
			for (const v of visited) { knownAcyclic.add(v); }
		}
	}
}

function checkHashTableDuplicateColumns(
	tokens: readonly MToken[],
	openParenIdx: number,
	diagnostics: MDiagnostic[],
): void {
	if (tokens[openParenIdx + 1]?.text !== '{') { return; }
	const colsClose = findMatchingBrace(tokens, openParenIdx + 1);
	if (colsClose < 0) { return; }
	const seenExact = new Set<string>();
	for (let i = openParenIdx + 2; i < colsClose; i++) {
		const tok = tokens[i];
		if (tok.kind !== 'string') { continue; }
		const col = unquoteMString(tok.text);
		if (seenExact.has(col)) {
			diagnostics.push({
				code: 'pq-duplicate-table-column',
				severity: 'error',
				message: `Duplicate column name '${col}' in #table literal.`,
				start: tok.start,
				end: tok.end,
			});
		} else {
			seenExact.add(col);
		}
	}
}

function checkCallSemantics(
	tokens: readonly MToken[],
	calleeStartIdx: number,
	openParenIdx: number,
	fullName: string,
	diagnostics: MDiagnostic[],
): void {
	// Find matching ')' for the call
	let depth = 0;
	let closeIdx = -1;
	for (let i = openParenIdx; i < tokens.length; i++) {
		const t = tokens[i].text;
		if (t === '(' || t === '[' || t === '{') { depth++; }
		else if (t === ')' || t === ']' || t === '}') {
			depth--;
			if (depth === 0) { closeIdx = i; break; }
		}
	}
	if (closeIdx < 0) { return; }

	// 1. Web.Contents("https://..." & ...) dynamic URL concatenation warning (at any paren nesting in 1st arg)
	if (fullName === 'Web.Contents') {
		let d = 0;
		for (let i = openParenIdx + 1; i < closeIdx; i++) {
			const t = tokens[i].text;
			if (t === '(' || t === '[' || t === '{') { d++; }
			else if (t === ')' || t === ']' || t === '}') { d--; }
			else if (d === 0 && t === ',') { break; } // end of 1st arg
			else if (t === '&') {
				diagnostics.push({
					code: 'pq-web-contents-dynamic-url',
					severity: 'warning',
					message: `Web.Contents uses dynamic URL concatenation ('&'). Prefer a static base URL with [RelativePath = ..., Query = ...] options for refresh compatibility.`,
					start: tokens[calleeStartIdx].start,
					end: tokens[closeIdx].end,
				});
				break;
			}
		}
		return;
	}

	// 2. Hardcoded local user path in File.Contents / Folder.Files
	if (fullName === 'File.Contents' || fullName === 'Folder.Files' || fullName === 'Folder.Contents') {
		const firstArg = tokens[openParenIdx + 1];
		if (firstArg?.kind === 'string' && /^[A-Za-z]:\\Users\\/i.test(unquoteMString(firstArg.text))) {
			diagnostics.push({
				code: 'pq-hardcoded-local-path',
				severity: 'info',
				message: `Hardcoded user-profile path in ${fullName}. Consider using a Power Query Parameter so the workbook stays portable across machines.`,
				start: firstArg.start,
				end: firstArg.end,
			});
		}
		return;
	}

	// 3. Duplicate target column names in Table.RenameColumns(src, {{"Old1", "New"}, {"Old2", "New"}})
	if (fullName === 'Table.RenameColumns') {
		// Advance past the 1st top-level comma so we only inspect the 2nd argument (the rename pairs)
		let d = 0;
		let secondArgStart = -1;
		for (let i = openParenIdx + 1; i < closeIdx; i++) {
			const t = tokens[i].text;
			if (t === '(' || t === '[' || t === '{') { d++; }
			else if (t === ')' || t === ']' || t === '}') { d--; }
			else if (d === 0 && t === ',') { secondArgStart = i + 1; break; }
		}
		if (secondArgStart < 0) { return; }
		const seenTargets = new Set<string>();
		let d2 = 0;
		for (let i = secondArgStart; i < closeIdx - 3; i++) {
			const t = tokens[i].text;
			if (t === '(' || t === '[' || t === '{') { d2++; }
			else if (t === ')' || t === ']' || t === '}') { d2--; }
			else if (d2 === 0 && t === ',') { break; } // end of 2nd arg
			if (
				tokens[i].text === '{'
				&& tokens[i + 1]?.kind === 'string'
				&& tokens[i + 2]?.text === ','
				&& tokens[i + 3]?.kind === 'string'
			) {
				const target = unquoteMString(tokens[i + 3].text);
				if (seenTargets.has(target)) {
					diagnostics.push({
						code: 'pq-duplicate-table-column',
						severity: 'error',
						message: `Duplicate target column name '${target}' in Table.RenameColumns.`,
						start: tokens[i + 3].start,
						end: tokens[i + 3].end,
					});
				} else {
					seenTargets.add(target);
				}
			}
		}
	}
}

function checkExpensiveCountInEach(
	tokens: readonly MToken[],
	eachIdx: number,
	diagnostics: MDiagnostic[],
): void {
	let depth = 0;
	let letDepth = 0;
	for (let i = eachIdx + 1; i < tokens.length; i++) {
		const tok = tokens[i];
		if (tok.text === '(' || tok.text === '[' || tok.text === '{') { depth++; continue; }
		if (tok.text === ')' || tok.text === ']' || tok.text === '}') {
			if (depth === 0) { break; }
			depth--;
			continue;
		}
		if (tok.kind === 'keyword' && tok.text === 'let' && tokens[i - 1]?.text !== '.') {
			letDepth++;
			continue;
		}
		if (tok.kind === 'keyword' && tok.text === 'in' && tokens[i - 1]?.text !== '.') {
			if (letDepth > 0) {
				letDepth--;
				continue;
			}
			if (depth === 0) { break; }
		}
		if (depth === 0 && letDepth === 0 && tok.text === ',') {
			break;
		}
		if (
			tok.kind === 'ident'
			&& (tok.text === 'Table' || tok.text === 'List')
			&& tokens[i + 1]?.text === '.'
			&& tokens[i + 2]?.kind === 'ident'
			&& (tokens[i + 2].text === 'RowCount' || tokens[i + 2].text === 'Count')
			&& tokens[i + 3]?.text === '('
		) {
			// Suppress idiomatic per-group / per-row counts: `Table.RowCount(_)`, `List.Count([Col])`, `List.Count(_[Col])`
			const arg0 = tokens[i + 4];
			const arg1 = tokens[i + 5];
			const isRowScopedArg =
				(arg0?.text === '_' && (arg1?.text === ')' || arg1?.text === '['))
				|| arg0?.text === '[';
			if (isRowScopedArg) {
				continue;
			}
			const fullName = `${tok.text}.${tokens[i + 2].text}`;
			diagnostics.push({
				code: 'pq-count-in-each',
				severity: 'warning',
				message: `Calling '${fullName}' inside an 'each' row expression can cause O(N^2) evaluation. Precompute counts in a prior step when possible.`,
				start: tok.start,
				end: tokens[i + 2].end,
			});
			return;
		}
	}
}

function findTopLevelMatchingIn(tokens: readonly MToken[]): MToken | undefined {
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

function computeNonReferenceIndices(tokens: readonly MToken[]): Set<number> {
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

function collectReferencedIdentifiersFromTokens(
	tokens: readonly MToken[],
	out: Set<string>,
	skipAtRecursive = false,
): void {
	const skip = computeNonReferenceIndices(tokens);
	for (let i = 0; i < tokens.length; i++) {
		if (skip.has(i)) { continue; }
		if (skipAtRecursive && tokens[i - 1]?.text === '@') { continue; }
		const tok = tokens[i];
		if (tok.kind !== 'ident' && tok.kind !== 'quotedIdent') { continue; }
		out.add(unquoteMIdentifier(tok.text));
	}
}

function collectReferencedIdentifiers(
	expression: string,
	out: Set<string>,
	skipAtRecursive = false,
): void {
	const tokens = tokenizeM(expression).filter((t) => t.kind !== 'comment');
	collectReferencedIdentifiersFromTokens(tokens, out, skipAtRecursive);
}

function checkCallArgCount(
	tokens: readonly MToken[],
	openParenIdx: number,
	entry: MLibraryEntry,
	diagnostics: MDiagnostic[],
): void {
	let depth = 0;
	let bracketDepth = 0;
	let letDepth = 0;
	let argCount = 0;
	let hasTokenInArg = false;
	let closeIdx = -1;
	for (let i = openParenIdx; i < tokens.length; i++) {
		const tok = tokens[i];
		const t = tok.text;
		if (t === '(' || t === '[' || t === '{') {
			if (t === '[') { bracketDepth++; }
			depth++;
			if (depth > 1) { hasTokenInArg = true; }
		} else if (t === ')' || t === ']' || t === '}') {
			if (t === ']' && bracketDepth > 0) { bracketDepth--; }
			depth--;
			if (depth === 0) {
				if (hasTokenInArg) { argCount++; }
				closeIdx = i;
				break;
			}
			hasTokenInArg = true;
		} else if (tok.kind === 'keyword' && t === 'let' && bracketDepth === 0 && tokens[i - 1]?.text !== '.') {
			letDepth++;
			hasTokenInArg = true;
		} else if (tok.kind === 'keyword' && t === 'in' && bracketDepth === 0 && tokens[i - 1]?.text !== '.') {
			if (letDepth > 0) { letDepth--; }
			hasTokenInArg = true;
		} else if (t === ',' && depth === 1 && letDepth === 0) {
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
	const stack: Array<{ openIdx: number; kind: 'delim' | 'let'; commaCount: number }> = [];
	let bracketDepth = 0;
	for (let i = 0; i < tokens.length; i++) {
		const tok = tokens[i];
		const t = tok.text;
		if (t === '(' || t === '[' || t === '{') {
			if (t === '[') { bracketDepth++; }
			stack.push({ openIdx: i, kind: 'delim', commaCount: 0 });
		} else if (t === ')' || t === ']' || t === '}') {
			if (t === ']' && bracketDepth > 0) { bracketDepth--; }
			while (stack.length > 0 && stack[stack.length - 1].kind === 'let') {
				stack.pop();
			}
			stack.pop();
		} else if (tok.kind === 'keyword' && t === 'let' && bracketDepth === 0 && tokens[i - 1]?.text !== '.') {
			stack.push({ openIdx: i, kind: 'let', commaCount: 0 });
		} else if (tok.kind === 'keyword' && t === 'in' && bracketDepth === 0 && tokens[i - 1]?.text !== '.') {
			if (stack.length > 0 && stack[stack.length - 1].kind === 'let') {
				stack.pop();
			}
		} else if (t === ',' && stack.length > 0) {
			stack[stack.length - 1].commaCount++;
		}
	}
	for (let s = stack.length - 1; s >= 0; s--) {
		const frame = stack[s];
		if (frame.kind !== 'delim' || tokens[frame.openIdx].text !== '(') { continue; }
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
	const skip = computeNonReferenceIndices(tokens);
	const out: Array<{ start: number; end: number }> = [];
	for (let i = 0; i < tokens.length; i++) {
		if (skip.has(i)) { continue; }
		const tok = tokens[i];
		if (tok.kind !== 'ident' && tok.kind !== 'quotedIdent') { continue; }
		if (unquoteMIdentifier(tok.text) !== targetName) { continue; }
		out.push({ start: tok.start, end: tok.end });
	}
	return out;
}

function unquoteMString(raw: string): string {
	const t = raw.trim();
	if (t.length >= 2 && t.startsWith('"') && t.endsWith('"')) {
		return t.slice(1, -1).replace(/""/g, '"');
	}
	return t;
}

function findMatchingBrace(tokens: readonly MToken[], openIdx: number): number {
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

/**
 * Extracts a `#table({"Col1", ...}, {{val1, ...}, ...})` literal preview offline
 * when the query starts with or evaluates a literal `#table`.
 */
export function tryExtractLiteralTablePreview(formula: string): {
	columns: string[];
	rows: string[][];
} | undefined {
	const tokens = tokenizeM(formula).filter((t) => t.kind !== 'comment');
	for (let i = 0; i < tokens.length; i++) {
		if (tokens[i].kind !== 'intrinsic' || tokens[i].text.toLowerCase() !== '#table') { continue; }
		if (tokens[i + 1]?.text !== '(' || tokens[i + 2]?.text !== '{') { continue; }
		const colsClose = findMatchingBrace(tokens, i + 2);
		if (colsClose < 0) { continue; }
		const columns: string[] = [];
		for (let c = i + 3; c < colsClose; c++) {
			if (tokens[c].kind === 'string') {
				columns.push(unquoteMString(tokens[c].text));
			}
		}
		if (columns.length === 0) { continue; }
		if (tokens[colsClose + 1]?.text !== ',' || tokens[colsClose + 2]?.text !== '{') { continue; }
		const rowsOpen = colsClose + 2;
		const rowsClose = findMatchingBrace(tokens, rowsOpen);
		if (rowsClose < 0) { continue; }

		const rows: string[][] = [];
		let r = rowsOpen + 1;
		while (r < rowsClose) {
			if (tokens[r].text !== '{') {
				r++;
				continue;
			}
			const rowEnd = findMatchingBrace(tokens, r);
			if (rowEnd < 0 || rowEnd >= rowsClose) { break; }
			const cells: string[] = [];
			let cellStart = tokens[r].end;
			let nested = 0;
			let hasTokens = false;
			for (let k = r + 1; k < rowEnd; k++) {
				const tk = tokens[k];
				if (tk.text === '(' || tk.text === '[' || tk.text === '{') {
					nested++;
					hasTokens = true;
				} else if (tk.text === ')' || tk.text === ']' || tk.text === '}') {
					nested = Math.max(0, nested - 1);
					hasTokens = true;
				} else if (tk.text === ',' && nested === 0) {
					cells.push(unquoteMString(formula.slice(cellStart, tk.start)));
					cellStart = tk.end;
					hasTokens = false;
				} else {
					hasTokens = true;
				}
			}
			if (hasTokens || cells.length > 0) {
				cells.push(unquoteMString(formula.slice(cellStart, tokens[rowEnd].start)));
			}
			rows.push(cells);
			r = rowEnd + 1;
		}
		return { columns, rows };
	}
	return undefined;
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
	const allTokens = tokenizeM(source);
	const tokens = allTokens.filter((t) => t.kind !== 'comment');
	const inTok = findTopLevelMatchingIn(tokens);
	if (!inTok) {
		return source.trim() + '\r\n';
	}
	const resultExpr = source.slice(inTok.end).trim() || formatMIdentifier(steps[steps.length - 1].name);
	const comments = allTokens.filter((t) => t.kind === 'comment');

	// Helper to collect standalone comments within [rangeStart, rangeEnd)
	const commentsInRange = (rangeStart: number, rangeEnd: number): string[] =>
		comments
			.filter((c) => c.start >= rangeStart && c.end <= rangeEnd)
			.map((c) => c.text.trim());

	const lines: string[] = [];
	const leading = commentsInRange(0, tokens[0].start);
	for (const c of leading) {
		lines.push(c);
	}
	lines.push('let');

	let prevBoundary = tokens[0].end;
	for (let idx = 0; idx < steps.length; idx++) {
		const s = steps[idx];
		for (const c of commentsInRange(prevBoundary, s.startOffset)) {
			lines.push(`    ${c}`);
		}
		const comma = idx < steps.length - 1 ? ',' : '';
		const exprTrimmed = s.expression.trim();
		let suffix = comma;
		if (comma) {
			const exprTokens = tokenizeM(exprTrimmed);
			const lastTok = exprTokens[exprTokens.length - 1];
			if (lastTok?.kind === 'comment' && lastTok.text.startsWith('//')) {
				suffix = '\r\n    ,';
			}
		}
		lines.push(`    ${formatMIdentifier(s.name)} = ${exprTrimmed}${suffix}`);
		prevBoundary = s.endOffset;
	}
	for (const c of commentsInRange(prevBoundary, inTok.start)) {
		lines.push(`    ${c}`);
	}
	lines.push('in');
	lines.push(`    ${resultExpr}`);
	return lines.join('\r\n') + '\r\n';
}

export interface MFoldingRangeSpec {
	startLine: number;
	endLine: number;
	kind?: 'comment';
}

export function computeMFoldingRanges(source: string, precomputedTokens?: MToken[]): MFoldingRangeSpec[] {
	const tokens = precomputedTokens ?? tokenizeM(source);
	const lineStarts: number[] = [0];
	for (let i = 0; i < source.length; i++) {
		if (source.charCodeAt(i) === 10) {
			lineStarts.push(i + 1);
		}
	}
	const lineOf = (offset: number): number => {
		let lo = 0;
		let hi = lineStarts.length - 1;
		while (lo <= hi) {
			const mid = (lo + hi) >> 1;
			if (lineStarts[mid] <= offset) { lo = mid + 1; } else { hi = mid - 1; }
		}
		return Math.max(0, hi);
	};

	const ranges: MFoldingRangeSpec[] = [];
	const letStack: number[] = [];
	const openStack: Array<{ close: string; line: number }> = [];
	const closeMap: Record<string, string> = { '(': ')', '[': ']', '{': '}' };

	for (const tok of tokens) {
		if (tok.kind === 'comment') {
			if (tok.text.startsWith('/*')) {
				const sLine = lineOf(tok.start);
				const eLine = lineOf(Math.max(tok.start, tok.end - 1));
				if (eLine > sLine) {
					ranges.push({ startLine: sLine, endLine: eLine, kind: 'comment' });
				}
			}
			continue;
		}
		if (tok.kind === 'keyword' && tok.text === 'let') {
			letStack.push(lineOf(tok.start));
		} else if (tok.kind === 'keyword' && tok.text === 'in') {
			const startLine = letStack.pop();
			if (startLine !== undefined) {
				const endLine = lineOf(tok.start) - 1;
				if (endLine > startLine) {
					ranges.push({ startLine, endLine });
				}
			}
		} else if (tok.kind === 'punct' && closeMap[tok.text]) {
			openStack.push({ close: closeMap[tok.text], line: lineOf(tok.start) });
		} else if (tok.kind === 'punct' && (tok.text === ')' || tok.text === ']' || tok.text === '}')) {
			for (let i = openStack.length - 1; i >= 0; i--) {
				if (openStack[i].close === tok.text) {
					const startLine = openStack[i].line;
					openStack.splice(i);
					const endLine = lineOf(tok.start) - 1;
					if (endLine > startLine) {
						ranges.push({ startLine, endLine });
					}
					break;
				}
			}
		}
	}
	return ranges;
}
