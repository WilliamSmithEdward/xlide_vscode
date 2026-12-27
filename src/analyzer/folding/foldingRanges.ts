// Fold ranges for a module: the blocks the parser reads, each #If to its #End If,
// and the arms inside them, whatever the code's indentation (issue #1576). VS Code
// drops its own indentation folding once a provider answers, so the folds indentation
// gives are kept wherever no block claims the line or crosses them: a run of continued
// lines, a VB6 designer header, or a block still being typed.
//
// A block folds from its header to its closer, as End Sub does. An arm folds up to the
// line before the next arm or the closer, which stay visible. A block that is not
// closed has no range of its own.

import { parseModule } from '../parser/parseModule';
import type { BodyNode, ConditionalDirectiveNode, ModuleNode, Span } from '../parser/nodes';

/** Zero-based first and last line of a fold. */
export interface VbaFoldingRange {
	start: number;
	end: number;
	kind?: 'region';
}

/** A closed custom foldable VBA region (`'@Region` / `'@End Region`, `'#region` / `'#endregion`, or `Rem` aliases). */
export interface VbaRegion {
	/** Display label written after `'@Region` / `'#region` (optional leading `:` stripped), or `''` when unnamed. */
	label: string;
	/** 0-based inclusive start line. */
	startLine: number;
	/** 0-based inclusive end line. */
	endLine: number;
	/** 0-based character offset of the opening directive marker on `startLine`. */
	startOffset: number;
	/** 0-based character offset of the end of `startLine` (before any line break). */
	headerEndOffset: number;
	/** 0-based character offset of the end of `endLine` (before any line break). */
	endOffset: number;
	/** 0-based nesting depth strictly against closed enclosing regions. */
	depth: number;
}

/** Which range stays where two cross: explicit regions over blocks, blocks over #If arms, arms over indentation. */
const Rank = { Indentation: 0, Directive: 1, Block: 2, Region: 3 } as const;
type Rank = (typeof Rank)[keyof typeof Rank];

interface Candidate extends VbaFoldingRange {
	rank: Rank;
	dropped?: boolean;
}

/** Spaces a tab advances to, for reading indentation: VS Code's default tab size. */
const TAB_SIZE = 4;
const CASE_ARM = /^Case\b/i;
const POSSIBLE_REGION_LINE = /^[ \t]*(?:'(?!'')|Rem[ \t])/i;
const AT_REGION_OPEN = /^[ \t]*(?:'(?!'')|Rem(?=[ \t]))[ \t]*@Region(?=$|[^A-Za-z0-9_])(.*)$/i;
const AT_REGION_CLOSE = /^[ \t]*(?:'(?!'')|Rem(?=[ \t]))[ \t]*@End[ \t]*Region(?=$|[^A-Za-z0-9_])/i;
const HASH_REGION_OPEN = /^[ \t]*(?:'(?!'')|Rem(?=[ \t]))[ \t]*#region(?=$|[^A-Za-z0-9_])(.*)$/i;
const HASH_REGION_CLOSE = /^[ \t]*(?:'(?!'')|Rem(?=[ \t]))[ \t]*#end[ \t]*region(?=$|[^A-Za-z0-9_])/i;

/** True when `line` opens a custom foldable VBA region (`'@Region`, `'#region`, or `Rem` equivalents). */
export function isVbaRegionStart(line: string): boolean {
	if (!POSSIBLE_REGION_LINE.test(line)) { return false; }
	return AT_REGION_OPEN.test(line) || HASH_REGION_OPEN.test(line);
}

/** True when `line` closes a custom foldable VBA region (`'@End Region`, `'@EndRegion`, `'#endregion`, `'#end region`, or `Rem` equivalents). */
export function isVbaRegionEnd(line: string): boolean {
	if (!POSSIBLE_REGION_LINE.test(line)) { return false; }
	return AT_REGION_CLOSE.test(line) || HASH_REGION_CLOSE.test(line);
}

function cleanRegionLabel(rawRest: string | undefined): string {
	const trimmed = (rawRest ?? '').trim();
	return trimmed.startsWith(':') ? trimmed.slice(1).trim() : trimmed;
}

function lineTextEndOffset(source: string, lineStarts: readonly number[], lineIndex: number): number {
	const nextStart = lineIndex + 1 < lineStarts.length ? lineStarts[lineIndex + 1] : source.length;
	let end = nextStart;
	if (end > lineStarts[lineIndex] && source.charCodeAt(end - 1) === 10) { end--; }
	if (end > lineStarts[lineIndex] && source.charCodeAt(end - 1) === 13) { end--; }
	return end;
}

/**
 * Extracts all closed custom VBA regions in source order with their label, 0-based line/offset
 * spans, and 0-based nesting depth. Unclosed regions are ignored and never inflate the depth of
 * closed inner regions. Uses the same style-matched pairing as `vbaFoldingRanges`.
 */
export function extractVbaRegions(source: string): VbaRegion[] {
	const lineStarts = lineStartOffsets(source);
	const lines = source.split(/\r\n|\r|\n/);
	const open: Array<{ line: number; style: RegionStyle; label: string }> = [];
	const completed: VbaRegion[] = [];

	const close = (style: RegionStyle, endLine: number): void => {
		for (let i = open.length - 1; i >= 0; i--) {
			if (open[i].style === style) {
				const entry = open[i];
				open.length = i;
				if (endLine > entry.line) {
					const rawLine = lines[entry.line] ?? '';
					const leading = /^[ \t]*/.exec(rawLine)?.[0].length ?? 0;
					completed.push({
						label: entry.label,
						startLine: entry.line,
						endLine,
						startOffset: lineStarts[entry.line] + leading,
						headerEndOffset: lineTextEndOffset(source, lineStarts, entry.line),
						endOffset: lineTextEndOffset(source, lineStarts, endLine),
						depth: 0,
					});
				}
				return;
			}
		}
	};

	for (let index = 0; index < lines.length; index++) {
		const line = lines[index];
		if (!POSSIBLE_REGION_LINE.test(line)) { continue; }
		const atOpen = AT_REGION_OPEN.exec(line);
		if (atOpen) {
			open.push({ line: index, style: 'at', label: cleanRegionLabel(atOpen[1]) });
			continue;
		}
		const hashOpen = HASH_REGION_OPEN.exec(line);
		if (hashOpen) {
			open.push({ line: index, style: 'hash', label: cleanRegionLabel(hashOpen[1]) });
			continue;
		}
		if (AT_REGION_CLOSE.test(line)) {
			close('at', index);
		} else if (HASH_REGION_CLOSE.test(line)) {
			close('hash', index);
		}
	}

	completed.sort((a, b) => a.startLine - b.startLine || b.endLine - a.endLine);
	const ancestors: VbaRegion[] = [];
	for (const region of completed) {
		while (ancestors.length > 0 && ancestors[ancestors.length - 1].endLine < region.startLine) {
			ancestors.pop();
		}
		region.depth = ancestors.length;
		ancestors.push(region);
	}
	return completed;
}

/**
 * The fold ranges of a module, nested and sorted by first line.
 * `analysisSource` is what the parser reads, with the same lines as `text`.
 */
export function vbaFoldingRanges(analysisSource: string, text: string = analysisSource): VbaFoldingRange[] {
	const lineStarts = lineStartOffsets(analysisSource);
	const candidates = blockRanges(parseModule(analysisSource), analysisSource, lineStarts);
	const lines = text.split(/\r\n|\r|\n/);
	for (const range of regionRanges(lines)) {
		candidates.push(range);
	}
	for (const range of indentationRanges(lines)) {
		candidates.push(range);
	}
	return nestedRanges(candidates);
}

function lineStartOffsets(source: string): number[] {
	const starts = [0];
	for (let i = 0; i < source.length; i++) {
		const code = source.charCodeAt(i);
		if (code === 10 || (code === 13 && source.charCodeAt(i + 1) !== 10)) {
			starts.push(i + 1);
		}
	}
	return starts;
}

function lineAt(lineStarts: readonly number[], offset: number): number {
	let lo = 0;
	let hi = lineStarts.length - 1;
	while (lo < hi) {
		const mid = (lo + hi + 1) >> 1;
		if (lineStarts[mid] <= offset) { lo = mid; } else { hi = mid - 1; }
	}
	return lo;
}

function blockRanges(module: ModuleNode, source: string, lineStarts: readonly number[]): Candidate[] {
	const ranges: Candidate[] = [];
	const firstLine = (span: Span): number => lineAt(lineStarts, span.start);
	const lastLine = (span: Span): number => {
		let end = Math.min(span.end, source.length) - 1;
		while (end > span.start && /\s/.test(source[end])) { end--; }
		return lineAt(lineStarts, end);
	};
	const add = (start: number, end: number, rank: Rank = Rank.Block): void => {
		if (end > start) { ranges.push({ start, end, rank }); }
	};
	// Each arm's first line, then the closer's line: an arm runs up to the line before the next.
	const addArms = (arms: readonly number[], closer: number): void => {
		arms.forEach((arm, i) => add(arm, (i + 1 < arms.length ? arms[i + 1] : closer) - 1));
	};
	const directives: ConditionalDirectiveNode[] = [];

	const walkBody = (body: readonly BodyNode[]): void => {
		for (const node of body) {
			switch (node.kind) {
				case 'ConditionalDirective':
					directives.push(node);
					break;
				case 'IfBlock':
					if (node.closed) {
						add(firstLine(node.span), lastLine(node.span));
						addArms(node.branches.slice(1).map((arm) => firstLine(arm.headerSpan)), lastLine(node.span));
					}
					walkBody(node.body);
					break;
				case 'SelectBlock':
					if (node.closed) {
						add(firstLine(node.span), lastLine(node.span));
						addArms(
							node.body.flatMap((arm) => (arm.kind === 'Statement' && CASE_ARM.test(arm.raw) ? [firstLine(arm.span)] : [])),
							lastLine(node.span),
						);
					}
					walkBody(node.body);
					break;
				case 'ForBlock':
				case 'DoBlock':
				case 'WhileBlock':
				case 'WithBlock':
					if (node.closed) { add(firstLine(node.span), lastLine(node.span)); }
					walkBody(node.body);
					break;
				default:
					break;
			}
		}
	};

	for (const member of module.members) {
		switch (member.kind) {
			case 'ConditionalDirective':
				directives.push(member);
				break;
			case 'Procedure':
				if (member.closed) { add(firstLine(member.span), lastLine(member.span)); }
				walkBody(member.body);
				break;
			case 'Type':
			case 'Enum':
				if (member.closed) { add(firstLine(member.span), lastLine(member.span)); }
				directives.push(...(member.directives ?? []));
				break;
			default:
				break;
		}
	}

	addDirectiveRanges(directives, firstLine, (start, end) => add(start, end, Rank.Directive));
	return ranges;
}

/** Each #If to its #End If, and each #ElseIf and #Else up to the line before the next. */
function addDirectiveRanges(
	directives: ConditionalDirectiveNode[],
	firstLine: (span: Span) => number,
	add: (start: number, end: number) => void,
): void {
	const open: number[][] = [];
	directives.sort((a, b) => a.span.start - b.span.start);
	for (const directive of directives) {
		const line = firstLine(directive.span);
		switch (directive.directiveKind) {
			case 'If':
				open.push([line]);
				break;
			case 'ElseIf':
			case 'Else': {
				const arms = open.at(-1);
				if (arms) {
					if (arms.length > 1) { add(arms[arms.length - 1], line - 1); }
					arms.push(line);
				}
				break;
			}
			case 'EndIf': {
				const arms = open.pop();
				if (arms) {
					if (arms.length > 1) { add(arms[arms.length - 1], line - 1); }
					add(arms[0], line);
				}
				break;
			}
			default:
				break;
		}
	}
}

type RegionStyle = 'at' | 'hash';

/** Explicit comment region markers (`'@Region` / `'@End Region`, `'@EndRegion`, `'#region` / `'#endregion`, `'#end region`, and `Rem` equivalents). */
function regionRanges(lines: readonly string[]): Candidate[] {
	const ranges: Candidate[] = [];
	const open: Array<{ line: number; style: RegionStyle }> = [];
	for (let index = 0; index < lines.length; index++) {
		const line = lines[index];
		if (!POSSIBLE_REGION_LINE.test(line)) { continue; }
		if (AT_REGION_OPEN.test(line)) {
			open.push({ line: index, style: 'at' });
		} else if (HASH_REGION_OPEN.test(line)) {
			open.push({ line: index, style: 'hash' });
		} else if (AT_REGION_CLOSE.test(line)) {
			closeRegion(open, 'at', index, ranges);
		} else if (HASH_REGION_CLOSE.test(line)) {
			closeRegion(open, 'hash', index, ranges);
		}
	}
	return ranges;
}

function closeRegion(
	open: Array<{ line: number; style: RegionStyle }>,
	style: RegionStyle,
	endLine: number,
	ranges: Candidate[],
): void {
	for (let i = open.length - 1; i >= 0; i--) {
		if (open[i].style === style) {
			const startLine = open[i].line;
			open.length = i;
			if (endLine > startLine) {
				ranges.push({ start: startLine, end: endLine, rank: Rank.Region, kind: 'region' });
			}
			return;
		}
	}
}

/** VS Code's indentation folds: a line with deeper lines under it, up to the next line no deeper than it. */
function indentationRanges(lines: readonly string[]): Candidate[] {
	const ranges: Candidate[] = [];
	const open: Array<{ line: number; indent: number; deeper: boolean }> = [];
	lines.forEach((line, index) => {
		const indent = indentOf(line);
		if (indent === undefined) { return; }
		while (open.length > 0 && open[open.length - 1].indent >= indent) {
			const closed = open.pop()!;
			if (closed.deeper) { ranges.push({ start: closed.line, end: index - 1, rank: Rank.Indentation }); }
		}
		if (open.length > 0) { open[open.length - 1].deeper = true; }
		open.push({ line: index, indent, deeper: false });
	});
	for (const left of open) {
		if (left.deeper) { ranges.push({ start: left.line, end: lines.length - 1, rank: Rank.Indentation }); }
	}
	return ranges;
}

/** The width of a line's leading blanks, or undefined for a blank line. */
function indentOf(line: string): number | undefined {
	let width = 0;
	for (let i = 0; i < line.length; i++) {
		const code = line.charCodeAt(i);
		if (code === 32) {
			width++;
		} else if (code === 9) {
			width += TAB_SIZE - (width % TAB_SIZE);
		} else {
			return width;
		}
	}
	return undefined;
}

/** One range per first line, properly nested. Where two cross, the higher rank stays, then the first. */
function nestedRanges(candidates: Candidate[]): VbaFoldingRange[] {
	candidates.sort((a, b) => a.start - b.start || b.rank - a.rank || b.end - a.end);
	const stack: Candidate[] = [];
	for (const range of candidates) {
		while (stack.length > 0 && stack[stack.length - 1].end < range.start) { stack.pop(); }
		while (stack.length > 0 && !range.dropped && (range.end > stack[stack.length - 1].end || range.start === stack[stack.length - 1].start)) {
			const top = stack[stack.length - 1];
			if (range.rank > top.rank && range.start !== top.start) {
				top.dropped = true;
				stack.pop();
			} else {
				range.dropped = true;
			}
		}
		if (!range.dropped) { stack.push(range); }
	}
	return candidates
		.filter((range) => !range.dropped)
		.map(({ start, end, kind }) => (kind ? { start, end, kind } : { start, end }));
}
