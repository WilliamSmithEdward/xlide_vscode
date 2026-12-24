// Pure TypeScript Power Query M call-context resolver, column-name inference,
// symbol references, table preview extraction, formatter, and folding ranges.
// Also re-exports the lexer (`mLexer.ts`) and diagnostics (`mDiagnostics.ts`)
// so callers continue importing the full surface from `./mLanguage`.
//
// Zero `vscode` dependency so it is fast, deterministic, and unit-testable.

import {
	extractAppliedSteps,
	formatMIdentifier,
	unquoteMIdentifier,
} from '../vba/powerQuery/sectionParser';
import {
	M_STDLIB_BY_NAME,
	type MLibraryEntry,
} from './mStdLib';
import {
	computeNonReferenceIndices,
	findMatchingBrace,
	findTopLevelMatchingIn,
	tokenizeM,
	unquoteMString,
	type MToken,
} from './mLexer';

export { tokenizeM, type MToken } from './mLexer';
export {
	analyzeMFormula,
	analyzePowerQueryGraph,
	type PowerQueryGraphCycle,
} from './mDiagnostics';

export interface MCallContext {
	calleeName: string;
	entry?: MLibraryEntry;
	activeParameter: number;
	openParenOffset: number;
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
