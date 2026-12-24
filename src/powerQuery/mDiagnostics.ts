// Power Query M formula diagnostics and query dependency-graph cycle analysis.
//
// Zero `vscode` dependency so it is fast, deterministic, and unit-testable.

import {
	extractAppliedSteps,
	unquoteMIdentifier,
	type PowerQueryStep,
} from '../vba/powerQuery/sectionParser';
import {
	M_STDLIB_BY_NAME,
	M_STDLIB_BY_NAMESPACE,
	type MLibraryEntry,
} from './mStdLib';
import { t } from '../analyzer/i18n';
import {
	computeNonReferenceIndices,
	findMatchingBrace,
	findTopLevelMatchingIn,
	tokenizeM,
	unquoteMString,
	type MToken,
} from './mLexer';

export interface MDiagnostic {
	code: string;
	severity: 'error' | 'warning' | 'info';
	message: string;
	start: number;
	end: number;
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
			? t('pq.diag.unterminatedBlockComment')
			: tok.kind === 'quotedIdent'
				? t('pq.diag.unterminatedQuotedIdentifier')
				: t('pq.diag.unterminatedStringLiteral');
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
					message: t('pq.diag.unexpectedToken', { token: tok.text }),
					start: tok.start,
					end: tok.end,
				});
			} else if (top.expected !== tok.text) {
				diagnostics.push({
					code: 'pq-mismatched-delimiter',
					severity: 'error',
					message: t('pq.diag.mismatchedDelimiter', { expected: top.expected, open: top.open, actual: tok.text }),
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
					message: t('pq.diag.unexpectedIn'),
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
						message: t('pq.diag.trailingCommaBeforeIn'),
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
			message: t('pq.diag.unclosedDelimiter', { open: unclosed.open, expected: unclosed.expected }),
			start: unclosed.start,
			end: unclosed.end,
		});
	}
	for (const unclosedLet of letStack) {
		diagnostics.push({
			code: 'pq-unclosed-let',
			severity: 'error',
			message: t('pq.diag.letMissingIn'),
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
				message: t('pq.diag.letEmptyBindings'),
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
					message: t('pq.diag.divisionByZero'),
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
					message: t('pq.diag.duplicateStepName', { name: step.name }),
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
								message: t('pq.diag.tableBufferBeforeStep', { bufferStep: buf.step.name, step: step.name }),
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
					message: t('pq.diag.unusedStep', { name: step.name }),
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
							? t('pq.diag.unknownStdlibMemberWithSuggestion', { fullName, suggestion })
							: t('pq.diag.unknownStdlibMember', { fullName }),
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
						message: t('pq.diag.cyclicQueryDependency', { cycle: cyclePath.join(' -> ') }),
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
						message: t('pq.diag.duplicateRecordField', { field: key }),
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
						? t('pq.diag.selfReferencingStep', { name: step.name })
						: t('pq.diag.cyclicStepDependency', { cycle: cycle.join(' -> ') }),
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
				message: t('pq.diag.duplicateTableColumn', { column: col }),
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
			const tokText = tokens[i].text;
			if (tokText === '(' || tokText === '[' || tokText === '{') { d++; }
			else if (tokText === ')' || tokText === ']' || tokText === '}') { d--; }
			else if (d === 0 && tokText === ',') { break; } // end of 1st arg
			else if (tokText === '&') {
				diagnostics.push({
					code: 'pq-web-contents-dynamic-url',
					severity: 'warning',
					message: t('pq.diag.dynamicWebContentsUrl'),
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
				message: t('pq.diag.hardcodedUserProfilePath', { fullName }),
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
			const tokText = tokens[i].text;
			if (tokText === '(' || tokText === '[' || tokText === '{') { d2++; }
			else if (tokText === ')' || tokText === ']' || tokText === '}') { d2--; }
			else if (d2 === 0 && tokText === ',') { break; } // end of 2nd arg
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
						message: t('pq.diag.duplicateRenameTargetColumn', { target }),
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
				message: t('pq.diag.expensiveCallInEach', { fullName }),
				start: tok.start,
				end: tokens[i + 2].end,
			});
			return;
		}
	}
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
			message: t('pq.diag.argumentCountMismatch', { name: entry.name, expected, actual: argCount }),
			start: tokens[openParenIdx].start,
			end: tokens[closeIdx].end,
		});
	}
}
