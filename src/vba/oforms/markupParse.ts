// Parser for XLIDE form markup (`src/vba/oforms/markup.ts`).

import { unescapeAttr } from './markupSchema';

export interface MarkupElement {
	tag: string;
	attrs: Map<string, string>;
	children: MarkupElement[];
	line: number;
}

export class FormMarkupError extends Error {
	constructor(readonly line: number, message: string) {
		super(`line ${line}: ${message}`);
	}
}

/** Parses the whole document; any error throws and nothing applies. */
const MAX_MARKUP_DEPTH = 128;

export function parseFormMarkup(text: string): MarkupElement {
	const tokens = tokenize(text);
	let index = 0;
	const parseElement = (depth: number): MarkupElement => {
		const open = tokens[index];
		if (!open || open.kind !== 'open') {
			throw new FormMarkupError(open?.line ?? 1, 'expected an element');
		}
		if (depth > MAX_MARKUP_DEPTH) {
			throw new FormMarkupError(open.line, `markup nesting exceeds maximum depth (${MAX_MARKUP_DEPTH})`);
		}
		index++;
		const el: MarkupElement = { tag: open.tag, attrs: open.attrs, children: [], line: open.line };
		if (open.selfClosed) { return el; }
		for (;;) {
			const next = tokens[index];
			if (!next) {
				throw new FormMarkupError(open.line, `<${open.tag}> is never closed`);
			}
			if (next.kind === 'close') {
				if (next.tag.toLowerCase() !== open.tag.toLowerCase()) {
					throw new FormMarkupError(next.line, `</${next.tag}> closes <${open.tag}>`);
				}
				index++;
				return el;
			}
			el.children.push(parseElement(depth + 1));
		}
	};
	const root = parseElement(0);
	if (index !== tokens.length) {
		throw new FormMarkupError(tokens[index].line, 'content after the closing </Form>');
	}
	if (root.tag.toLowerCase() !== 'form') {
		throw new FormMarkupError(root.line, `the root element must be <Form>, not <${root.tag}>`);
	}
	return root;
}

type Token =
	| { kind: 'open'; tag: string; attrs: Map<string, string>; selfClosed: boolean; line: number }
	| { kind: 'close'; tag: string; line: number };

function tokenize(text: string): Token[] {
	const tokens: Token[] = [];
	let pos = 0;
	let line = 1;
	const bump = (upTo: number): void => {
		for (let i = pos; i < upTo; i++) {
			if (text[i] === '\n') { line++; }
		}
		pos = upTo;
	};
	for (;;) {
		const lt = text.indexOf('<', pos);
		if (lt < 0) {
			const rest = text.slice(pos).trim();
			if (rest.length) { throw new FormMarkupError(line, `unexpected text: ${rest.slice(0, 40)}`); }
			return tokens;
		}
		const between = text.slice(pos, lt).trim();
		if (between.length) { throw new FormMarkupError(line, `unexpected text: ${between.slice(0, 40)}`); }
		bump(lt);
		if (text.startsWith('<!--', pos)) {
			const end = text.indexOf('-->', pos);
			if (end < 0) { throw new FormMarkupError(line, 'unterminated comment'); }
			bump(end + 3);
			continue;
		}
		if (text[pos + 1] === '/') {
			const gt = text.indexOf('>', pos);
			if (gt < 0) { throw new FormMarkupError(line, 'unterminated closing tag'); }
			const tag = text.slice(pos + 2, gt).trim();
			tokens.push({ kind: 'close', tag, line });
			bump(gt + 1);
			continue;
		}
		const startLine = line;
		const { tag, attrs, selfClosed, end } = readOpenTag(text, pos, startLine, bump);
		tokens.push({ kind: 'open', tag, attrs, selfClosed, line: startLine });
		bump(end);
	}
}

function readOpenTag(
	text: string,
	start: number,
	line: number,
	_bump: (n: number) => void,
): { tag: string; attrs: Map<string, string>; selfClosed: boolean; end: number } {
	let i = start + 1;
	const nameMatch = /^[A-Za-z][\w.]*/.exec(text.slice(i));
	if (!nameMatch) { throw new FormMarkupError(line, 'expected an element name after <'); }
	const tag = nameMatch[0];
	i += tag.length;
	const attrs = new Map<string, string>();
	for (;;) {
		while (i < text.length && /\s/.test(text[i])) { i++; }
		if (i >= text.length) { throw new FormMarkupError(line, `<${tag}> is never closed`); }
		if (text[i] === '>') { return { tag, attrs, selfClosed: false, end: i + 1 }; }
		if (text[i] === '/' && text[i + 1] === '>') { return { tag, attrs, selfClosed: true, end: i + 2 }; }
		const attrMatch = /^[A-Za-z][\w.]*/.exec(text.slice(i));
		if (!attrMatch) { throw new FormMarkupError(line, `cannot read an attribute in <${tag}>`); }
		const name = attrMatch[0];
		i += name.length;
		while (i < text.length && /\s/.test(text[i])) { i++; }
		if (text[i] !== '=') {
			throw new FormMarkupError(line, `${name} needs ="value" - every value is quoted`);
		}
		i++;
		while (i < text.length && /\s/.test(text[i])) { i++; }
		if (text[i] !== '"') {
			throw new FormMarkupError(line, `${name} needs a QUOTED value`);
		}
		const close = text.indexOf('"', i + 1);
		if (close < 0) { throw new FormMarkupError(line, `${name}'s value is never closed`); }
		if (attrs.has(name)) { throw new FormMarkupError(line, `${name} appears twice in <${tag}>`); }
		attrs.set(name, unescapeAttr(text.slice(i + 1, close)));
		i = close + 1;
	}
}
