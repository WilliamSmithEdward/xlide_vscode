// The text shape of a VBA module, shared by every container that holds one:
// the hidden header (a class preamble or a form's designer block, then the
// `Attribute VB_*` lines), the visible body, and the procedure scan the
// explorer lists from. Workbook modules and VB6 module files are the same
// text here; only where the bytes live differs.

const ATTR_LINE_RE = /^Attribute\s+VB_/i;
// \p{L}, not \w: VBA identifiers may use any locale letter (a Russian
// project legitimately declares `Sub Proverka()` in Cyrillic), and the
// ASCII-only \w made such procedures vanish from the explorer tree. \p{M}
// after the first character because Thai and Devanagari build a letter from
// a base plus a combining mark, and stopping at the mark made those
// procedures vanish the same way.
const PROC_RE =
	/^[ \t]*((?:(?:Public|Private|Friend|Static)\s+)*)(Sub|Function|Property\s+(?:Get|Let|Set))\s+([\p{L}_][\p{L}\p{M}\p{N}_]*)\s*[(\r\n]/gimu;

export type MemberVisibility = 'Public' | 'Private' | 'Friend';

export interface ProcedureEntry {
	name: string;
	kind: string;
	line: number;
	visibility?: MemberVisibility;
}

function visibilityFromModifiers(modifiers: string | undefined, defaultVisibility: MemberVisibility): MemberVisibility {
	if (!modifiers) {
		return defaultVisibility;
	}
	if (/\bprivate\b/i.test(modifiers)) {
		return 'Private';
	}
	if (/\bfriend\b/i.test(modifiers)) {
		return 'Friend';
	}
	if (/\b(?:public|global)\b/i.test(modifiers)) {
		return 'Public';
	}
	return defaultVisibility;
}

/**
 * Split module source into (hidden header, visible body) exactly as the editor
 * surface expects: the VERSION/BEGIN/END class preamble plus the contiguous run
 * of `Attribute VB_*` lines are hidden; the body has leading blank lines removed.
 */
export function splitVbaSource(source: string): { header: string; body: string } {
	const clean = source.startsWith('\uFEFF') ? source.slice(1) : source;
	const lines = clean.split(/(?<=\n)/); // keep line endings
	let i = 0;
	let probe = 0;
	while (probe < lines.length && lines[probe].trim() === '') {
		probe++;
	}
	if (probe < lines.length && /^\s*VERSION\s+\d/i.test(lines[probe])) {
		i = probe + 1;
		// VB6 forms may declare `Object = "{guid}#..."; "x.ocx"` lines between
		// VERSION and Begin; skip those and blank lines before the block.
		while (i < lines.length && (lines[i].trim() === '' || /^\s*Object\s*=/i.test(lines[i]))) {
			i++;
		}
		// A class preamble opens with a bare BEGIN; a form's designer block
		// opens with `Begin {GUID} Name` and can NEST further Begin blocks for
		// its controls. Both are one balanced block, walked by depth - without
		// this, importing a .frm spliced the designer text into the code module.
		const opener = i < lines.length ? lines[i].replace(/[\r\n]+$/, '').trim() : '';
		if (/^BEGIN\b/i.test(opener)) {
			let depth = 1;
			i++;
			while (i < lines.length && depth > 0) {
				const line = lines[i].replace(/[\r\n]+$/, '').trim();
				if (/^Begin\b/i.test(line)) {
					depth++;
				} else if (/^End$/i.test(line)) {
					depth--;
				}
				i++;
			}
		}
	}
	while (i < lines.length && ATTR_LINE_RE.test(lines[i])) {
		i++;
	}
	return {
		header: lines.slice(0, i).join(''),
		body: lines.slice(i).join('').replace(/^[\r\n]+/, ''),
	};
}

/**
 * The end offset of the block a file opens with when it is a designer or
 * class preamble: `VERSION n`, any `Object = "{guid}#..."; "x.ocx"` lines a
 * VB6 form lists for the controls it references, then `Begin`/`BEGIN` ...
 * `End`/`END`, nested once per control. `BeginProperty` ... `EndProperty`
 * blocks inside it are property groups (a Font), not nesting, and pass
 * through. Zero when the file opens with no such block, or the block never
 * closes - in which case nothing is treated as header, because hiding code
 * is worse than showing a header.
 */
export function designerHeaderEnd(text: string): number {
	if (!/^\s*VERSION\s+\d/i.test(text.slice(0, 64))) {
		return 0;
	}
	const lines = text.split(/(?<=\n)/);
	let i = 0;
	while (i < lines.length && lines[i].trim() === '') {
		i++;
	}
	if (i >= lines.length || !/^\s*VERSION\s+\d/i.test(lines[i])) {
		return 0;
	}
	i++;
	while (i < lines.length && (lines[i].trim() === '' || /^\s*Object\s*=/i.test(lines[i]))) {
		i++;
	}
	if (i >= lines.length || !/^\s*Begin\b/i.test(lines[i])) {
		return 0;
	}
	let depth = 0;
	let offset = lines.slice(0, i).reduce((sum, line) => sum + line.length, 0);
	for (; i < lines.length; i++) {
		const line = lines[i];
		offset += line.length;
		if (/^\s*Begin\b/i.test(line)) {
			depth++;
		} else if (/^\s*End\s*$/i.test(line)) {
			depth--;
			if (depth === 0) {
				return offset;
			}
		}
	}
	return 0;
}

/**
 * The text with its designer or class preamble turned to spaces, line
 * breaks kept: the parser sees VBA only, and every offset is still the
 * file's own.
 */
export function blankDesignerHeader(text: string): string {
	const end = designerHeaderEnd(text);
	if (end === 0) {
		return text;
	}
	return text.slice(0, end).replace(/[^\r\n]/g, ' ') + text.slice(end);
}

export function joinVbaSource(header: string, body: string): string {
	if (!header) { return body; }
	return `${header.replace(/[\r\n]+$/, '')}\r\n${body}`;
}

const EDITABLE_CLASS_HEADER_ATTRIBUTES: Readonly<Record<string, string>> = {
	vb_globalnamespace: 'VB_GlobalNameSpace',
	vb_creatable: 'VB_Creatable',
	vb_predeclaredid: 'VB_PredeclaredId',
	vb_exposed: 'VB_Exposed',
	vb_description: 'VB_Description',
};

const EDITABLE_STANDARD_HEADER_ATTRIBUTES: Readonly<Record<string, string>> = {
	vb_description: 'VB_Description',
};

const HEADER_ATTR_RE = /^(\s*Attribute\s+)(VB_[A-Za-z_]+)(\s*=\s*)(.*?)(\r?\n)?$/i;

export const CLASS_BASE_CLSID = '0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}';

/**
 * Returns true when a raw binary CFB class module stream contains an exported
 * `.cls` `VERSION 1.0 CLASS / BEGIN ... END` preamble (which VBE displays as
 * visible broken code lines inside the module editor).
 */
export function hasPollutedBinaryClassHeader(source: string): boolean {
	const { header } = splitVbaSource(source);
	return /^\s*VERSION\s+\d/im.test(header);
}

/**
 * Normalizes a normal class module's binary stream header by stripping any
 * stray exported `.cls` `VERSION ... / BEGIN ... END` preamble and ensuring
 * `VB_Name`, `VB_Base`, `VB_TemplateDerived`, and `VB_Customizable` are
 * present while preserving all existing user attributes.
 */
export function sanitizeBinaryClassHeader(header: string, moduleName: string): string {
	const clean = header.startsWith('\uFEFF') ? header.slice(1) : header;
	const eol = !clean.includes('\r\n') && clean.includes('\n') ? '\n' : '\r\n';
	const attrLines: string[] = [];
	const seen = new Set<string>();
	for (const rawLine of clean.split(/(?<=\n)/)) {
		const match = HEADER_ATTR_RE.exec(rawLine);
		if (!match) {
			continue;
		}
		const lower = match[2].toLowerCase();
		const line = rawLine.endsWith('\n') ? rawLine : `${rawLine}${eol}`;
		attrLines.push(line);
		seen.add(lower);
	}
	if (!seen.has('vb_name')) {
		attrLines.unshift(`Attribute VB_Name = "${moduleName}"${eol}`);
		seen.add('vb_name');
	}
	if (!seen.has('vb_base')) {
		const nameIdx = attrLines.findIndex((line) => /^\s*Attribute\s+VB_Name\s*=/i.test(line));
		const insertAt = nameIdx >= 0 ? nameIdx + 1 : 0;
		attrLines.splice(insertAt, 0, `Attribute VB_Base = "${CLASS_BASE_CLSID}"${eol}`);
		seen.add('vb_base');
	}
	const defaults: ReadonlyArray<[string, string, string]> = [
		['vb_globalnamespace', 'VB_GlobalNameSpace', 'False'],
		['vb_creatable', 'VB_Creatable', 'False'],
		['vb_predeclaredid', 'VB_PredeclaredId', 'False'],
		['vb_exposed', 'VB_Exposed', 'False'],
		['vb_templatederived', 'VB_TemplateDerived', 'False'],
		['vb_customizable', 'VB_Customizable', 'False'],
	];
	for (const [lower, canonical, value] of defaults) {
		if (!seen.has(lower)) {
			attrLines.push(`Attribute ${canonical} = ${value}${eol}`);
		}
	}
	return attrLines.join('');
}

export function isModuleExposed(source: string): boolean {
	return attributeValue(source, 'VB_Exposed').toLowerCase() === 'true';
}

/**
 * Merges user-editable module-level `Attribute VB_*` lines from an incoming
 * exported file header into the project's target header for normal `class` or
 * `standard` modules. Structural/host attributes (`VB_Name`, `VB_Base`,
 * `VB_TemplateDerived`, `VB_Customizable`) are never overwritten, and callers
 * should never apply this to `document` or `userform` modules.
 */
export function mergeEditableModuleHeaderAttributes(
	targetHeader: string,
	incomingHeader: string,
	moduleType: 'standard' | 'class',
): string {
	if (!incomingHeader) {
		return targetHeader;
	}
	const allowed = moduleType === 'class'
		? EDITABLE_CLASS_HEADER_ATTRIBUTES
		: EDITABLE_STANDARD_HEADER_ATTRIBUTES;
	const incoming = new Map<string, { canonical: string; value: string }>();
	for (const line of incomingHeader.split(/(?<=\n)/)) {
		const match = HEADER_ATTR_RE.exec(line);
		if (!match) {
			continue;
		}
		const lower = match[2].toLowerCase();
		const canonical = allowed[lower];
		if (!canonical) {
			continue;
		}
		incoming.set(lower, { canonical, value: match[4].trim() });
	}
	if (incoming.size === 0) {
		return targetHeader;
	}

	const eol = !targetHeader.includes('\r\n') && targetHeader.includes('\n') ? '\n' : '\r\n';
	const lines = targetHeader ? targetHeader.split(/(?<=\n)/) : [];
	const updated = new Set<string>();
	for (let i = 0; i < lines.length; i++) {
		const match = HEADER_ATTR_RE.exec(lines[i]);
		if (!match) {
			continue;
		}
		const lower = match[2].toLowerCase();
		const replacement = incoming.get(lower);
		if (!replacement) {
			continue;
		}
		const ending = match[5] ?? eol;
		lines[i] = `${match[1]}${match[2]}${match[3]}${replacement.value}${ending}`;
		updated.add(lower);
	}

	const toAppend: string[] = [];
	for (const [lower, entry] of incoming) {
		if (!updated.has(lower)) {
			toAppend.push(`Attribute ${entry.canonical} = ${entry.value}${eol}`);
		}
	}
	if (toAppend.length === 0) {
		return lines.join('');
	}
	if (lines.length > 0 && !lines[lines.length - 1].endsWith('\n')) {
		lines[lines.length - 1] += eol;
	}
	return lines.join('') + toAppend.join('');
}

/**
 * The value of an `Attribute VB_*` header line.
 *
 * Both spellings count. The VBE quotes a string value (`VB_Name = "Ticket"`)
 * and leaves a boolean bare (`VB_PredeclaredId = True`), and reading only the
 * quoted form made every boolean attribute answer the empty string - which
 * silently disabled the document-module fallback in the classifier, whose
 * whole job is to recognise a host module by `PredeclaredId` and `Exposed`
 * both being True.
 */
export function attributeValue(source: string, attribute: string): string {
	const re = new RegExp(`^\\s*Attribute\\s+${attribute}\\s*=\\s*(?:"([^"]*)"|([^\\r\\n]*))`, 'im');
	const match = re.exec(source);
	return (match?.[1] ?? match?.[2] ?? '').trim();
}

/**
 * The procedures a module body declares, with 1-based lines. Line numbers
 * come from one forward pass: counting them per match with
 * `body.slice(0, m.index).split('\n')` re-walked the module from the start
 * every time - quadratic, and on a 26,000-line class it made expanding the
 * module in the explorer cost about 370 ms of which 1.5 ms was the search.
 * Matches arrive in increasing order, so each character is counted once.
 */
export function listProcedures(body: string): ProcedureEntry[] {
	const out: ProcedureEntry[] = [];
	PROC_RE.lastIndex = 0;
	let m: RegExpExecArray | null;
	let scanned = 0;
	let line = 1;
	while ((m = PROC_RE.exec(body)) !== null) {
		for (; scanned < m.index; scanned += 1) {
			if (body.charCodeAt(scanned) === 10) {
				line += 1;
			}
		}
		out.push({
			name: m[3],
			kind: m[2].replace(/\s+/g, ' ').trim(),
			line,
			visibility: visibilityFromModifiers(m[1], 'Public'),
		});
	}
	return out;
}

// An Enum or Type block's opening line. The name ends the statement: a
// comment may follow, nothing else, so `Type = 1` and `End Type` are not one.
const TYPE_DECL_RE =
	/^[ \t]*(?:(Public|Private)[ \t]+)?(Enum|Type)[ \t]+([\p{L}_][\p{L}\p{M}\p{N}_]*)[ \t]*(?='|\r|\n|$)/gimu;

// Module-level Const declaration (in the declarations section, before the first
// procedure). Supports Public/Private/Global/bare Const and comma-separated
// declarators on the same line (e.g. `Public Const A = 1, B As Long = 2`).
const CONST_LINE_RE =
	/^[ \t]*(?:(Public|Private|Global)[ \t]+)?Const[ \t]+(.+)$/imu;
const CONST_NAME_RE =
	/^[ \t]*([\p{L}_][\p{L}\p{M}\p{N}_]*)[$%&!#@^]?(?:[ \t]+As[ \t]+[^=,']+)?[ \t]*=/iu;

/** Splits a Const declarator list at top-level commas, stopping at a comment `'`. */
function splitConstDeclarators(rest: string): string[] {
	const parts: string[] = [];
	let start = 0;
	let inString = false;
	let depth = 0;
	for (let i = 0; i < rest.length; i += 1) {
		const ch = rest[i];
		if (inString) {
			if (ch === '"') {
				if (rest[i + 1] === '"') {
					i += 1;
				} else {
					inString = false;
				}
			}
			continue;
		}
		if (ch === '"') {
			inString = true;
		} else if (ch === "'") {
			parts.push(rest.slice(start, i));
			return parts;
		} else if (ch === '(') {
			depth += 1;
		} else if (ch === ')' && depth > 0) {
			depth -= 1;
		} else if (ch === ',' && depth === 0) {
			parts.push(rest.slice(start, i));
			start = i + 1;
		}
	}
	parts.push(rest.slice(start));
	return parts;
}

/**
 * The procedures a module body declares, with its module-level Constants,
 * Enums and Types (kind `Const`, `Enum` or `Type`), in the order they appear:
 * the members the explorer lists under a module (issues #1341, #1784).
 */
export function listModuleMembers(body: string): ProcedureEntry[] {
	const out = listProcedures(body);
	const firstProcLine = out.length > 0 ? out[0].line : Infinity;

	// Scan module-level Const declarations in the declarations section (before
	// the first procedure) so local Const statements inside procedures stay out.
	const lines = body.split(/\r?\n/);
	const maxDeclLine = Math.min(lines.length, firstProcLine - 1);
	for (let i = 0; i < maxDeclLine; i += 1) {
		const match = CONST_LINE_RE.exec(lines[i]);
		if (!match) {
			continue;
		}
		const visibility = visibilityFromModifiers(match[1], 'Private');
		for (const declarator of splitConstDeclarators(match[2])) {
			const nameMatch = CONST_NAME_RE.exec(declarator);
			if (nameMatch) {
				out.push({ name: nameMatch[1], kind: 'Const', line: i + 1, visibility });
			}
		}
	}

	TYPE_DECL_RE.lastIndex = 0;
	let m: RegExpExecArray | null;
	let scanned = 0;
	let line = 1;
	while ((m = TYPE_DECL_RE.exec(body)) !== null) {
		for (; scanned < m.index; scanned += 1) {
			if (body.charCodeAt(scanned) === 10) {
				line += 1;
			}
		}
		out.push({
			name: m[3],
			kind: m[2].toLowerCase() === 'enum' ? 'Enum' : 'Type',
			line,
			visibility: visibilityFromModifiers(m[1], 'Public'),
		});
	}
	return out.sort((left, right) => left.line - right.line);
}
