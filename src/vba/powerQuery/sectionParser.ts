// Power Query M Section1.m parser, serializer, applied-step extractor,
// step editor, and query dependency analyzer.
//
// Pure TypeScript, zero Node dependencies (runs in both desktop and web builds).

export interface PowerQueryStep {
	/** Unquoted step name (e.g. `Filtered Rows`). */
	name: string;
	/** Raw identifier as written in M (e.g. `#"Filtered Rows"` or `Source`). */
	rawName: string;
	/** Right-hand side expression of the step. */
	expression: string;
	/** 0-based start offset of the step binding within the query formula. */
	startOffset: number;
	/** 0-based end offset of the step binding within the query formula. */
	endOffset: number;
	/** 0-based line number of the step name within the query formula. */
	line: number;
	/** Inferred category for UI icons (source, filter, transform, join, group, sort, type, column, other). */
	category: PowerQueryStepCategory;
	/** True when this step is referenced as the final `in` result of the `let` block. */
	isResult: boolean;
}

export type PowerQueryStepCategory =
	| 'source'
	| 'filter'
	| 'transform'
	| 'column'
	| 'type'
	| 'sort'
	| 'group'
	| 'join'
	| 'pivot'
	| 'other';

export interface ParsedSectionQuery {
	/** Unquoted query name (e.g. `Sales Data`). */
	name: string;
	/** Raw identifier as written in Section1.m (e.g. `#"Sales Data"` or `SalesData`). */
	rawName: string;
	/** True for `shared` section members (all user-visible Excel queries). */
	shared: boolean;
	/** The query's M formula expression (without `shared Name =` or trailing `;`). */
	formula: string;
	/** Optional description from leading `[ Description = "..." ]` metadata record. */
	description?: string;
	/** Optional leading metadata record raw text (excluding trailing whitespace). */
	metadataRaw?: string;
	/** True if the formula carries `meta [IsParameterQuery=true, ...]`. */
	isParameter: boolean;
	/** True if the formula is a function definition `(...) => ...`. */
	isFunction: boolean;
}

export interface ParsedSectionDocument {
	sectionName: string;
	sectionMetadataRaw?: string;
	queries: ParsedSectionQuery[];
}

const M_KEYWORDS = new Set([
	'and', 'as', 'each', 'else', 'error', 'false', 'if', 'in', 'is', 'let',
	'meta', 'not', 'null', 'or', 'otherwise', 'section', 'shared', 'then',
	'true', 'try', 'type', 'optional', 'nullable',
]);

/** Returns true if `name` can be written as a bare M identifier without `#"..."`. */
export function isBareMIdentifier(name: string): boolean {
	if (!name || M_KEYWORDS.has(name.toLowerCase())) {
		return false;
	}
	return /^[A-Za-z_][A-Za-z0-9_]*$/.test(name);
}

/** Formats a query or step identifier for M source (`#"..."` when needed). */
export function formatMIdentifier(name: string): string {
	if (isBareMIdentifier(name)) {
		return name;
	}
	return `#"${name.replace(/"/g, '""')}"`;
}

/** Unquotes a raw M identifier (`#"My Step"` -> `My Step`, `Source` -> `Source`). */
export function unquoteMIdentifier(raw: string): string {
	const trimmed = raw.trim();
	if (trimmed.startsWith('#"') && trimmed.endsWith('"') && trimmed.length >= 3) {
		return trimmed.slice(2, -1).replace(/""/g, '"');
	}
	return trimmed;
}

/** Formats an M string literal, escaping `#(`, quotes, and control characters. */
export function formatMString(value: string): string {
	const escaped = value
		.replace(/#\(/g, '#(#)(')
		.replace(/"/g, '""')
		.replace(/\r/g, '#(cr)')
		.replace(/\n/g, '#(lf)')
		.replace(/\t/g, '#(tab)');
	return `"${escaped}"`;
}

interface ScanToken {
	kind: 'ident' | 'quotedIdent' | 'string' | 'number' | 'punct' | 'comment';
	text: string;
	start: number;
	end: number;
}

/** Lightweight M scanner that preserves exact byte/char offsets and handles comments, strings, and `#"..."`. */
function scanMTokens(source: string): ScanToken[] {
	const out: ScanToken[] = [];
	let i = 0;
	const n = source.length;
	while (i < n) {
		const ch = source[i];
		// Whitespace
		if (ch === ' ' || ch === '\t' || ch === '\r' || ch === '\n') {
			i++;
			continue;
		}
		// Line comment
		if (ch === '/' && source[i + 1] === '/') {
			const start = i;
			i += 2;
			while (i < n && source[i] !== '\n' && source[i] !== '\r') { i++; }
			out.push({ kind: 'comment', text: source.slice(start, i), start, end: i });
			continue;
		}
		// Block comment
		if (ch === '/' && source[i + 1] === '*') {
			const start = i;
			i += 2;
			while (i < n && !(source[i] === '*' && source[i + 1] === '/')) { i++; }
			if (i < n) { i += 2; }
			out.push({ kind: 'comment', text: source.slice(start, i), start, end: i });
			continue;
		}
		// Quoted identifier #"..."
		if (ch === '#' && source[i + 1] === '"') {
			const start = i;
			i += 2;
			while (i < n) {
				if (source[i] === '"') {
					if (source[i + 1] === '"') {
						i += 2;
						continue;
					}
					i++;
					break;
				}
				i++;
			}
			out.push({ kind: 'quotedIdent', text: source.slice(start, i), start, end: i });
			continue;
		}
		// String literal "..."
		if (ch === '"') {
			const start = i;
			i++;
			while (i < n) {
				if (source[i] === '"') {
					if (source[i + 1] === '"') {
						i += 2;
						continue;
					}
					i++;
					break;
				}
				i++;
			}
			out.push({ kind: 'string', text: source.slice(start, i), start, end: i });
			continue;
		}
		// Intrinsic keyword like #table, #date, #shared
		if (ch === '#' && i + 1 < n && /[A-Za-z_]/.test(source[i + 1])) {
			const start = i;
			i += 2;
			while (i < n && /[A-Za-z0-9_]/.test(source[i])) { i++; }
			out.push({ kind: 'ident', text: source.slice(start, i), start, end: i });
			continue;
		}
		// Identifier (note: M allows dots inside generalized identifiers in some contexts,
		// but splitting on `.` keeps namespace/member resolution clean).
		if (/[A-Za-z_]/.test(ch)) {
			const start = i;
			i++;
			while (i < n && /[A-Za-z0-9_]/.test(source[i])) { i++; }
			out.push({ kind: 'ident', text: source.slice(start, i), start, end: i });
			continue;
		}
		// Number
		if (/[0-9]/.test(ch)) {
			const start = i;
			i++;
			while (i < n && /[0-9A-Fa-fxX._eE+-]/.test(source[i])) {
				if ((source[i] === '+' || source[i] === '-') && !/[eE]/.test(source[i - 1])) {
					break;
				}
				if (source[i] === '.' && source[i + 1] === '.') {
					break;
				}
				i++;
			}
			out.push({ kind: 'number', text: source.slice(start, i), start, end: i });
			continue;
		}
		// Two-char punctuation
		const two = source.slice(i, i + 2);
		if (two === '=>' || two === '..' || two === '??' || two === '<>' || two === '<=' || two === '>=') {
			out.push({ kind: 'punct', text: two, start: i, end: i + 2 });
			i += 2;
			continue;
		}
		out.push({ kind: 'punct', text: ch, start: i, end: i + 1 });
		i++;
	}
	return out;
}

function parseDescriptionFromMetadata(metaText: string): string | undefined {
	const m = /Description\s*=\s*"((?:""|[^"])*)"/i.exec(metaText);
	return m ? m[1].replace(/""/g, '"') : undefined;
}

function isFunctionFormula(formula: string): boolean {
	const tokens = scanMTokens(formula).filter((t) => t.kind !== 'comment');
	if (tokens.length < 3 || tokens[0].text !== '(') {
		return false;
	}
	let depth = 0;
	for (let i = 0; i < tokens.length; i++) {
		if (tokens[i].text === '(') { depth++; }
		else if (tokens[i].text === ')') {
			depth--;
			if (depth === 0) {
				// Look for `=>` directly after `)` or after `as <type>`
				for (let j = i + 1; j < Math.min(tokens.length, i + 8); j++) {
					if (tokens[j].text === '=>') { return true; }
					if (tokens[j].text === '=' || tokens[j].text === ';') { return false; }
				}
				return false;
			}
		}
	}
	return false;
}

function isParameterFormula(formula: string): boolean {
	return /\bmeta\s*\[\s*[^\]]*\bIsParameterQuery\s*=\s*true\b/i.test(formula);
}

/**
 * Parses `Formulas/Section1.m` into its section name and list of queries.
 */
export function parseSection1(source: string): ParsedSectionDocument {
	const cleaned = source.replace(/^\uFEFF/, '');
	const tokens = scanMTokens(cleaned).filter((t) => t.kind !== 'comment');
	let idx = 0;
	let sectionName = 'Section1';
	let sectionMetadataRaw: string | undefined;

	// Optional leading section metadata `[ ... ]`
	if (tokens[idx]?.text === '[') {
		const metaStart = tokens[idx].start;
		const afterMeta = skipBalanced(tokens, idx, '[', ']');
		const metaEnd = tokens[afterMeta - 1]?.end ?? metaStart;
		sectionMetadataRaw = cleaned.slice(metaStart, metaEnd);
		idx = afterMeta;
	}
	if (tokens[idx]?.kind === 'ident' && tokens[idx].text === 'section') {
		idx++;
		if (tokens[idx] && (tokens[idx].kind === 'ident' || tokens[idx].kind === 'quotedIdent')) {
			sectionName = unquoteMIdentifier(tokens[idx].text);
			idx++;
		}
		if (tokens[idx]?.text === ';') {
			idx++;
		}
	}

	const queries: ParsedSectionQuery[] = [];
	while (idx < tokens.length) {
		let metadataRaw: string | undefined;
		let description: string | undefined;
		if (tokens[idx]?.text === '[') {
			const metaStart = tokens[idx].start;
			const afterMeta = skipBalanced(tokens, idx, '[', ']');
			const metaEnd = tokens[afterMeta - 1]?.end ?? metaStart;
			metadataRaw = cleaned.slice(metaStart, metaEnd);
			description = parseDescriptionFromMetadata(metadataRaw);
			idx = afterMeta;
		}
		let shared = false;
		if (tokens[idx]?.kind === 'ident' && tokens[idx].text === 'shared') {
			shared = true;
			idx++;
		}
		const nameTok = tokens[idx];
		if (!nameTok || (nameTok.kind !== 'ident' && nameTok.kind !== 'quotedIdent')) {
			idx++;
			continue;
		}
		idx++;
		if (tokens[idx]?.text !== '=') {
			continue;
		}
		const eqTok = tokens[idx];
		idx++;

		// Scan expression until top-level `;` (depth 0 for (), [], {}, let..in)
		const exprStart = tokens[idx]?.start ?? eqTok.end;
		let depth = 0;
		let exprEnd = cleaned.length;
		while (idx < tokens.length) {
			const t = tokens[idx];
			if (t.text === '(' || t.text === '[' || t.text === '{') {
				depth++;
			} else if (t.text === ')' || t.text === ']' || t.text === '}') {
				if (depth > 0) { depth--; }
			} else if (t.text === ';' && depth === 0) {
				exprEnd = t.start;
				idx++;
				break;
			}
			idx++;
		}
		const formula = cleaned.slice(exprStart, exprEnd).trim();
		const rawName = nameTok.text;
		const name = unquoteMIdentifier(rawName);
		queries.push({
			name,
			rawName,
			shared,
			formula,
			...(description !== undefined ? { description } : {}),
			...(metadataRaw !== undefined ? { metadataRaw } : {}),
			isParameter: isParameterFormula(formula),
			isFunction: isFunctionFormula(formula),
		});
	}

	return {
		sectionName,
		...(sectionMetadataRaw !== undefined ? { sectionMetadataRaw } : {}),
		queries,
	};
}

function skipBalanced(tokens: readonly ScanToken[], startIdx: number, open: string, close: string): number {
	let depth = 0;
	let i = startIdx;
	while (i < tokens.length) {
		if (tokens[i].text === open) { depth++; }
		else if (tokens[i].text === close) {
			depth--;
			if (depth === 0) { return i + 1; }
		}
		i++;
	}
	return i;
}

function mergeDescriptionIntoMetadata(metadataRaw: string | undefined, description: string | undefined): string | undefined {
	const hasDesc = description !== undefined && description.length > 0;
	if (!metadataRaw) {
		return hasDesc ? `[ Description = ${formatMString(description)} ]` : undefined;
	}
	const descPattern = /(\bDescription\s*=\s*"(?:""|[^"])*")/i;
	if (hasDesc) {
		if (descPattern.test(metadataRaw)) {
			return metadataRaw.replace(descPattern, () => `Description = ${formatMString(description)}`);
		}
		const trimmed = metadataRaw.trim();
		if (trimmed.startsWith('[') && trimmed.endsWith(']')) {
			const inner = trimmed.slice(1, -1).trim();
			return inner ? `[ Description = ${formatMString(description)}, ${inner} ]` : `[ Description = ${formatMString(description)} ]`;
		}
		return `[ Description = ${formatMString(description)} ]`;
	}
	// Clearing description while keeping any other metadata fields intact.
	const trimmed = metadataRaw.trim();
	if (!trimmed.startsWith('[') || !trimmed.endsWith(']')) {
		return undefined;
	}
	const inner = trimmed.slice(1, -1)
		.replace(/\bDescription\s*=\s*"(?:""|[^"])*"\s*,?/i, '')
		.replace(/,\s*$/, '')
		.trim();
	return inner ? `[ ${inner} ]` : undefined;
}

/**
 * Serializes a list of queries back to a valid `Formulas/Section1.m` document.
 */
export function serializeSection1(
	queries: readonly ParsedSectionQuery[],
	sectionName = 'Section1',
	sectionMetadataRaw?: string,
): string {
	const header = sectionMetadataRaw
		? `${sectionMetadataRaw}\r\nsection ${formatMIdentifier(sectionName)};`
		: `section ${formatMIdentifier(sectionName)};`;
	const blocks: string[] = [header];
	for (const q of queries) {
		const parts: string[] = [];
		const metaLine = mergeDescriptionIntoMetadata(q.metadataRaw, q.description);
		if (metaLine) {
			parts.push(metaLine);
		}
		const prefix = q.shared ? 'shared ' : '';
		const ident = formatMIdentifier(q.name);
		parts.push(`${prefix}${ident} = ${q.formula.trim()};`);
		blocks.push(parts.join('\r\n'));
	}
	return blocks.join('\r\n\r\n') + '\r\n';
}

function lineAtOffset(text: string, offset: number): number {
	let line = 0;
	for (let i = 0; i < offset && i < text.length; i++) {
		if (text[i] === '\n') { line++; }
	}
	return line;
}

export function classifyStepExpression(expr: string, index: number): PowerQueryStepCategory {
	const trimmed = expr.trim();
	if (index === 0 || /^(Excel|File|Folder|Web|OData|Sql|Access|SharePoint|Csv|Json|Xml|Html|Pdf|ActiveDirectory|AzureStorage)\.|^#table\b/i.test(trimmed)) {
		return 'source';
	}
	if (/^Table\.(SelectRows|Distinct|Skip|FirstN|LastN|Range|RemoveRows|RemoveFirstN|RemoveLastN|RemoveMatchingRows)/i.test(trimmed)) {
		return 'filter';
	}
	if (/^Table\.(TransformColumnTypes|ReplaceErrorValues)/i.test(trimmed)) {
		return 'type';
	}
	if (/^Table\.(AddColumn|AddIndexColumn|AddRankColumn|SelectColumns|RemoveColumns|RenameColumns|ReorderColumns|DuplicateColumn|SplitColumn|CombineColumns|PrefixColumns|ExpandTableColumn|ExpandRecordColumn|ExpandListColumn)/i.test(trimmed)) {
		return 'column';
	}
	if (/^Table\.Sort/i.test(trimmed)) {
		return 'sort';
	}
	if (/^Table\.(Group|FuzzyGroup)/i.test(trimmed)) {
		return 'group';
	}
	if (/^Table\.(NestedJoin|Join|FuzzyNestedJoin|FuzzyJoin|Combine)/i.test(trimmed)) {
		return 'join';
	}
	if (/^Table\.(Pivot|Unpivot|UnpivotOtherColumns|Transpose)/i.test(trimmed)) {
		return 'pivot';
	}
	if (/^(Table|List|Record|Text|Number|Date|DateTime|Duration)\./i.test(trimmed)) {
		return 'transform';
	}
	return 'other';
}

/**
 * Extracts the top-level `let ... in ...` applied steps from a query formula.
 * Returns an empty array if the formula is not a top-level `let ... in ...` expression.
 */
export function extractAppliedSteps(formula: string): PowerQueryStep[] {
	const tokens = scanMTokens(formula).filter((t) => t.kind !== 'comment');
	if (tokens.length === 0 || tokens[0].kind !== 'ident' || tokens[0].text !== 'let') {
		return [];
	}

	const rawSteps: Array<{
		name: string;
		rawName: string;
		expression: string;
		startOffset: number;
		endOffset: number;
		line: number;
	}> = [];

	let i = 1;
	let inIndex = -1;
	while (i < tokens.length) {
		const tok = tokens[i];
		if (tok.kind === 'ident' && tok.text === 'in') {
			inIndex = i;
			break;
		}
		if (tok.kind !== 'ident' && tok.kind !== 'quotedIdent') {
			return [];
		}
		const nameTok = tok;
		if (tokens[i + 1]?.text !== '=') {
			return [];
		}
		const exprStart = tokens[i + 2]?.start ?? tokens[i + 1].end;
		i += 2;

		let parenDepth = 0;
		let bracketDepth = 0;
		let braceDepth = 0;
		let letDepth = 0;
		let exprEnd = formula.length;

		while (i < tokens.length) {
			const t = tokens[i];
			if (t.text === '(') { parenDepth++; }
			else if (t.text === ')') { if (parenDepth > 0) { parenDepth--; } }
			else if (t.text === '[') { bracketDepth++; }
			else if (t.text === ']') { if (bracketDepth > 0) { bracketDepth--; } }
			else if (t.text === '{') { braceDepth++; }
			else if (t.text === '}') { if (braceDepth > 0) { braceDepth--; } }
			else if (t.kind === 'ident' && t.text === 'let' && bracketDepth === 0 && tokens[i - 1]?.text !== '.') { letDepth++; }
			else if (t.kind === 'ident' && t.text === 'in' && bracketDepth === 0 && tokens[i - 1]?.text !== '.') {
				if (letDepth > 0) {
					letDepth--;
				} else if (parenDepth === 0 && braceDepth === 0) {
					exprEnd = t.start;
					inIndex = i;
					break;
				}
			} else if (t.text === ',' && parenDepth === 0 && bracketDepth === 0 && braceDepth === 0 && letDepth === 0) {
				exprEnd = t.start;
				i++;
				break;
			}
			i++;
		}

		const expression = formula.slice(exprStart, exprEnd).trim();
		rawSteps.push({
			name: unquoteMIdentifier(nameTok.text),
			rawName: nameTok.text,
			expression,
			startOffset: nameTok.start,
			endOffset: exprEnd,
			line: lineAtOffset(formula, nameTok.start),
		});

		if (inIndex >= 0) {
			break;
		}
	}

	const resultExpr = inIndex >= 0 && tokens[inIndex + 1]
		? formula.slice(tokens[inIndex + 1].start).trim()
		: '';
	const resultName = resultExpr ? unquoteMIdentifier(resultExpr) : '';

	return rawSteps.map((step, idx) => ({
		...step,
		category: classifyStepExpression(step.expression, idx),
		isResult: step.name === resultName || (resultName === '' && idx === rawSteps.length - 1),
	}));
}

function endsWithLineComment(expr: string): boolean {
	let inString = false;
	let inBlockComment = false;
	let inLineComment = false;
	for (let i = 0; i < expr.length; i++) {
		const ch = expr[i];
		const next = expr[i + 1];
		if (inLineComment) {
			if (ch === '\r' || ch === '\n') { inLineComment = false; }
			continue;
		}
		if (inBlockComment) {
			if (ch === '*' && next === '/') { inBlockComment = false; i++; }
			continue;
		}
		if (inString) {
			if (ch === '"') {
				if (next === '"') { i++; }
				else { inString = false; }
			}
			continue;
		}
		if (ch === '"') { inString = true; }
		else if (ch === '/' && next === '*') { inBlockComment = true; i++; }
		else if (ch === '/' && next === '/') { inLineComment = true; i++; }
	}
	return inLineComment;
}

/** Rebuilds a `let ... in ...` formula from an ordered list of steps and result step name. */
export function buildLetFormula(
	steps: ReadonlyArray<{ name: string; expression: string }>,
	resultStepName?: string,
): string {
	if (steps.length === 0) {
		return 'let\r\n    Source = #table({}, {})\r\nin\r\n    Source';
	}
	const lines = steps.map((s, idx) => {
		const trimmed = s.expression.trim();
		const comma = idx < steps.length - 1
			? (endsWithLineComment(trimmed) ? '\r\n    ,' : ',')
			: '';
		return `    ${formatMIdentifier(s.name)} = ${trimmed}${comma}`;
	});
	const finalName = resultStepName && steps.some((s) => s.name === resultStepName)
		? resultStepName
		: steps[steps.length - 1].name;
	return `let\r\n${lines.join('\r\n')}\r\nin\r\n    ${formatMIdentifier(finalName)}`;
}

/**
 * Collects token indices of identifiers that are NOT value references:
 * - member accesses after `.`
 * - field accesses `[Field]` or record literal keys `[A = 1, B = 2]`
 * - lambda parameter declarations `(x, optional y as number) => ...`
 */
function nonReferenceTokenIndices(tokens: readonly ScanToken[]): Set<number> {
	const skip = new Set<number>();
	const nonComment: Array<{ tok: ScanToken; origIdx: number }> = [];
	for (let i = 0; i < tokens.length; i++) {
		if (tokens[i].kind !== 'comment') {
			nonComment.push({ tok: tokens[i], origIdx: i });
		}
	}

	let parenDepth = 0;
	let bracketDepth = 0;
	let braceDepth = 0;
	let letDepth = 0;
	const bracketFrames: Array<{ mode: 'fieldOrKey' | 'value'; parenDepth: number; braceDepth: number }> = [];
	const lambdaScopes: Array<{ names: Set<string>; parenDepth: number; bracketDepth: number; braceDepth: number; letDepth: number }> = [];

	for (let i = 0; i < nonComment.length; i++) {
		const { tok, origIdx } = nonComment[i];
		const prev = nonComment[i - 1]?.tok;
		const next = nonComment[i + 1]?.tok;

		if (tok.text === '(') {
			let depth = 0;
			let closeIdx = -1;
			for (let j = i; j < nonComment.length; j++) {
				if (nonComment[j].tok.text === '(') { depth++; }
				else if (nonComment[j].tok.text === ')') {
					depth--;
					if (depth === 0) { closeIdx = j; break; }
				}
			}
			if (closeIdx > i) {
				let isLambda = false;
				for (let j = closeIdx + 1; j < Math.min(nonComment.length, closeIdx + 8); j++) {
					const t = nonComment[j].tok.text;
					if (t === '=>') { isLambda = true; break; }
					if (t === '=' || t === ';' || t === ',' || t === ')') { break; }
				}
				if (isLambda) {
					const paramNames = new Set<string>();
					let pDepth = 0;
					let expectParamName = true;
					for (let j = i + 1; j < closeIdx; j++) {
						const pt = nonComment[j].tok;
						if (pt.text === '(' || pt.text === '[' || pt.text === '{') { pDepth++; expectParamName = false; }
						else if (pt.text === ')' || pt.text === ']' || pt.text === '}') { pDepth--; }
						else if (pDepth === 0 && pt.text === ',') { expectParamName = true; }
						else if (pDepth === 0 && expectParamName) {
							if (pt.kind === 'ident' && pt.text === 'optional') { continue; }
							if (pt.kind === 'ident' || pt.kind === 'quotedIdent') {
								skip.add(nonComment[j].origIdx);
								paramNames.add(unquoteMIdentifier(pt.text));
								expectParamName = false;
							}
						}
					}
					if (paramNames.size > 0) {
						lambdaScopes.push({ names: paramNames, parenDepth, bracketDepth, braceDepth, letDepth });
					}
				}
			}
			parenDepth++;
			continue;
		}
		if (tok.text === ')') {
			parenDepth = Math.max(0, parenDepth - 1);
			while (lambdaScopes.length > 0 && parenDepth < lambdaScopes[lambdaScopes.length - 1].parenDepth) {
				lambdaScopes.pop();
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
			while (lambdaScopes.length > 0 && bracketDepth < lambdaScopes[lambdaScopes.length - 1].bracketDepth) {
				lambdaScopes.pop();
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
			while (lambdaScopes.length > 0 && braceDepth < lambdaScopes[lambdaScopes.length - 1].braceDepth) {
				lambdaScopes.pop();
			}
			continue;
		}
		if (tok.kind === 'ident' && tok.text === 'let' && bracketDepth === 0 && prev?.text !== '.') {
			letDepth++;
			continue;
		}
		if (tok.kind === 'ident' && tok.text === 'in' && bracketDepth === 0 && prev?.text !== '.') {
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

		if (tok.kind === 'ident' || tok.kind === 'quotedIdent') {
			// Member access `.Member` or bracketed field / record key (`[Order Date]`, `[Line Total = 1]`)
			const topFrame = bracketFrames[bracketFrames.length - 1];
			const inBracketFieldOrKey = !!topFrame && topFrame.mode === 'fieldOrKey' && parenDepth === topFrame.parenDepth && braceDepth === topFrame.braceDepth;
			if (prev?.text === '.' || prev?.text === '[' || inBracketFieldOrKey) {
				skip.add(origIdx);
				continue;
			}
			// Record literal field key `[A = 1, B = 2]` fallback
			if (bracketDepth > 0 && next?.text === '=' && (prev?.text === '[' || prev?.text === ',')) {
				skip.add(origIdx);
				continue;
			}
			const name = unquoteMIdentifier(tok.text);
			for (let s = lambdaScopes.length - 1; s >= 0; s--) {
				if (lambdaScopes[s].names.has(name)) {
					skip.add(origIdx);
					break;
				}
			}
		}
	}
	return skip;
}

/**
 * Replaces references to `oldName` with `newName` in an M expression, skipping
 * strings, comments, member accesses after `.`, bracketed field accesses `[...]`,
 * record literal keys `[A = 1, B = 2]`, and shadowed lambda parameters.
 */
export function renameIdentifierInMExpression(expression: string, oldName: string, newName: string): string {
	const tokens = scanMTokens(expression);
	const skip = nonReferenceTokenIndices(tokens);
	const replacement = formatMIdentifier(newName);
	const edits: Array<{ start: number; end: number; text: string }> = [];

	for (let i = 0; i < tokens.length; i++) {
		const tok = tokens[i];
		if (tok.kind !== 'ident' && tok.kind !== 'quotedIdent') {
			continue;
		}
		if (skip.has(i) || unquoteMIdentifier(tok.text) !== oldName) {
			continue;
		}
		edits.push({ start: tok.start, end: tok.end, text: replacement });
	}

	if (edits.length === 0) {
		return expression;
	}
	let out = expression;
	for (let i = edits.length - 1; i >= 0; i--) {
		const e = edits[i];
		out = out.slice(0, e.start) + e.text + out.slice(e.end);
	}
	return out;
}

/**
 * Finds which sibling queries in `allQueryNames` are referenced by `formula`,
 * ignoring local `let` step names, record keys, member accesses, and lambda
 * parameters that shadow a query name.
 */
export function extractQueryDependencies(
	formula: string,
	selfName: string,
	allQueryNames: readonly string[],
): string[] {
	const localSteps = new Set(extractAppliedSteps(formula).map((s) => s.name));
	const tokens = scanMTokens(formula);
	const skip = nonReferenceTokenIndices(tokens);
	const candidates = new Map<string, string>();
	for (const q of allQueryNames) {
		if (q !== selfName && !localSteps.has(q)) {
			candidates.set(q, q);
		}
	}
	if (candidates.size === 0) {
		return [];
	}
	const found = new Set<string>();
	for (let i = 0; i < tokens.length; i++) {
		const tok = tokens[i];
		if (tok.kind !== 'ident' && tok.kind !== 'quotedIdent') {
			continue;
		}
		if (skip.has(i)) {
			continue;
		}
		const name = unquoteMIdentifier(tok.text);
		if (candidates.has(name)) {
			found.add(name);
		}
	}
	return [...found];
}
