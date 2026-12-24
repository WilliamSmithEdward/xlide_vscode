// East-Asian-width-aware alignment of `As` keywords across consecutive VBA
// variable/constant declaration lines (xlide_vbide #468/#505).
//
// Pure TypeScript: no `vscode` or Node dependencies.

import { tokenize } from '../lexer/tokenize';
import { tokenWord } from '../lexer/tokenHelpers';

const DECLARATION_LEAD_KEYWORDS = new Set(['dim', 'private', 'public', 'const', 'static']);
const NON_VARIABLE_FOLLOWERS = new Set(['sub', 'function', 'property', 'declare', 'event', 'type', 'enum']);

/**
 * Returns the visual monospace column width of `text`, counting East Asian
 * Wide and Fullwidth characters (CJK ideographs, Hiragana, Katakana, Hangul,
 * fullwidth forms) as width 2, combining/zero-width marks as width 0, and
 * ASCII / narrow characters as width 1.
 */
export function displayWidth(text: string): number {
	let width = 0;
	for (const ch of text) {
		const cp = ch.codePointAt(0);
		if (cp === undefined) {
			continue;
		}
		if (isZeroWidthCodePoint(cp)) {
			continue;
		}
		width += isWideCodePoint(cp) ? 2 : 1;
	}
	return width;
}

function isZeroWidthCodePoint(cp: number): boolean {
	return (
		(cp >= 0x0300 && cp <= 0x036f) ||
		(cp >= 0x1ab0 && cp <= 0x1aff) ||
		(cp >= 0x1dc0 && cp <= 0x1dff) ||
		(cp >= 0x200b && cp <= 0x200f) ||
		(cp >= 0x20d0 && cp <= 0x20ff) ||
		(cp >= 0xfe20 && cp <= 0xfe2f) ||
		cp === 0xfeff
	);
}

function isWideCodePoint(cp: number): boolean {
	return (
		(cp >= 0x1100 && cp <= 0x115f) ||
		cp === 0x2329 ||
		cp === 0x232a ||
		(cp >= 0x2e80 && cp <= 0xa4cf && cp !== 0x303f) ||
		(cp >= 0xa960 && cp <= 0xa97f) ||
		(cp >= 0xac00 && cp <= 0xd7a3) ||
		(cp >= 0xf900 && cp <= 0xfaff) ||
		(cp >= 0xfe10 && cp <= 0xfe19) ||
		(cp >= 0xfe30 && cp <= 0xfe6f) ||
		(cp >= 0xff00 && cp <= 0xff60) ||
		(cp >= 0xffe0 && cp <= 0xffe6) ||
		(cp >= 0x20000 && cp <= 0x3fffd)
	);
}

interface AlignableDeclaration {
	lineIndex: number;
	indent: string;
	prefixBeforeAs: string;
	prefixWidth: number;
	fromAsOnward: string;
}

function endsWithLineContinuation(line: string): boolean {
	return /[ \t]+_[ \t]*$/.test(line);
}

function parseAlignableDeclaration(line: string, lineIndex: number): AlignableDeclaration | undefined {
	if (endsWithLineContinuation(line)) {
		return undefined;
	}
	const tokens = tokenize(line).filter((tok) => tok.kind !== 'newline');
	if (tokens.length < 4) {
		return undefined;
	}
	const headWord = tokenWord(tokens[0]);
	if (!DECLARATION_LEAD_KEYWORDS.has(headWord)) {
		return undefined;
	}

	let idx = 1;
	// Allow `Private Const`, `Public Const`, `Private WithEvents`, `Public WithEvents`, `Dim WithEvents`.
	if (headWord === 'private' || headWord === 'public') {
		const second = tokenWord(tokens[idx]);
		if (NON_VARIABLE_FOLLOWERS.has(second)) {
			return undefined;
		}
		if (second === 'const' || second === 'withevents') {
			idx++;
		}
	} else if (headWord === 'dim' && tokenWord(tokens[idx]) === 'withevents') {
		idx++;
	}

	const nameTok = tokens[idx];
	if (!nameTok || (nameTok.kind !== 'identifier' && nameTok.kind !== 'keyword' && nameTok.kind !== 'bracketedIdentifier')) {
		return undefined;
	}

	let depth = 0;
	let asTokenIndex = -1;
	for (let i = idx + 1; i < tokens.length; i++) {
		const tok = tokens[i];
		if (tok.kind === 'comment') {
			break;
		}
		if (tok.kind === 'colon' && depth === 0) {
			// Multiple statements on one line: leave untouched.
			return undefined;
		}
		if (tok.rawText === '(') {
			depth++;
			continue;
		}
		if (tok.rawText === ')') {
			depth = Math.max(0, depth - 1);
			continue;
		}
		if (depth > 0) {
			continue;
		}
		if (tok.kind === 'punctuation' && tok.rawText === ',') {
			// Multi-declarator line (`Dim a As Long, b As String`): skip.
			return undefined;
		}
		if (asTokenIndex < 0 && tokenWord(tok) === 'as') {
			asTokenIndex = i;
		}
	}

	if (asTokenIndex < 0) {
		return undefined;
	}

	const asTok = tokens[asTokenIndex];
	const indent = line.slice(0, tokens[0].character);
	const prefixBeforeAs = line.slice(0, asTok.character).replace(/[ \t]+$/, '');
	const fromAsOnward = line.slice(asTok.character);

	return {
		lineIndex,
		indent,
		prefixBeforeAs,
		prefixWidth: displayWidth(prefixBeforeAs),
		fromAsOnward,
	};
}

function flushGroup(lines: string[], group: AlignableDeclaration[]): void {
	if (group.length < 2) {
		group.length = 0;
		return;
	}
	let maxPrefixWidth = 0;
	for (const item of group) {
		if (item.prefixWidth > maxPrefixWidth) {
			maxPrefixWidth = item.prefixWidth;
		}
	}
	for (const item of group) {
		const pad = maxPrefixWidth - item.prefixWidth + 1;
		lines[item.lineIndex] = item.prefixBeforeAs + ' '.repeat(pad) + item.fromAsOnward;
	}
	group.length = 0;
}

/**
 * Aligns `As` keywords across consecutive single-declaration lines
 * (`Dim`, `Private`, `Public`, `Const`, `Static`) sharing the same indentation,
 * using visual East Asian display width so CJK identifiers line up accurately.
 */
export function alignAsKeywordsInSource(source: string): string {
	const lines = source.split(/\r\n|\r|\n/);
	const eols = source.match(/\r\n|\r|\n/g) ?? [];
	const group: AlignableDeclaration[] = [];
	let prevContinued = false;

	for (let i = 0; i < lines.length; i++) {
		const line = lines[i];
		const isContinuedFromAbove = prevContinued;
		prevContinued = endsWithLineContinuation(line);
		if (isContinuedFromAbove) {
			flushGroup(lines, group);
			continue;
		}
		const parsed = parseAlignableDeclaration(line, i);
		if (!parsed) {
			flushGroup(lines, group);
			continue;
		}
		if (group.length > 0 && group[0].indent !== parsed.indent) {
			flushGroup(lines, group);
		}
		group.push(parsed);
	}
	flushGroup(lines, group);

	return lines.map((line, i) => line + (eols[i] ?? '')).join('');
}
