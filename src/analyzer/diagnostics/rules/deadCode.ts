// Dead code: declarations nothing reads, private procedures nothing calls,
// statements nothing can reach, and named line labels nothing jumps to.
//
// Every finding here is a structural fact about the module's own text, not a
// guess about how it runs, and each one stops at the point where the text can
// no longer prove it:
//
//   - A local or module-private variable is "unused" when no token in its
//     scope names it, and "never read" when every token that does is a plain
//     assignment to it. Passing it to a procedure counts as a read (ByRef may
//     fill it), so does indexing it, a member access on it, a `For` loop over
//     it, and any mention inside an inactive `#If` arm.
//   - Only Private procedures are reported as uncalled. A Public one may be
//     wired to a button, a shape, the ribbon, a hotkey, `OnTime` or
//     `Application.Run` in a file XLIDE cannot see, so its silence proves
//     nothing. A Private one can only be reached from its own module - or by
//     name in a string, which is why every string literal in the project is
//     searched too. Event handlers, procedures with member attributes, and
//     procedures marked `'@EntryPoint` are never reported: the host calls
//     those.
//   - Code after `Exit Sub`, `Exit Function`, `Exit Property`, `Exit Do`,
//     `Exit For`, `GoTo`, `Resume`, `Return` or `End` in the same block is
//     unreachable until a label, a line number, a `Case` or a `#If` gives the
//     flow somewhere to land.
//   - Only named line labels (`Done:`) are reported as unused when no `GoTo`,
//     `GoSub`, `Resume`, `On Error GoTo`, `On ... GoTo`, or `On ... GoSub` in
//     the same procedure targets them (including inactive `#If` arms). Numeric
//     line numbers are left alone because they may serve `Erl` error-line
//     reporting or implicit `If ... Then/Else <line>` jumps.

import type { VbaToken } from '../../lexer/tokenKinds';
import { tokenizeCached } from '../../lexer/tokenize';
import { firstTokenAtOrAfter, identifierWords } from '../../lexer/tokenHelpers';
import type {
	BodyNode,
	LeafStatementNode,
	ModuleNode,
	ProcedureNode,
	Span,
	VariableGroupNode,
} from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { classifyReferenceKinds } from '../../references/referenceKinds';
import type { ModuleSymbolKind } from '../../symbols/symbolModel';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { eventHandlerProcedureForName } from '../../completion/eventHandlers';
import type { PushFn } from '../analysisContext';
import { procedureSymbolFor, statementTokens } from '../analysisContext';
import { t } from '../../i18n';
import {
	activeModuleMembers,
	declaredNameSpan,
	forEachVariableGroup,
	isInactiveNode,
	tokenText,
} from '../walker';
import { detectEol, wholeLineSpan, lineStartAt, lineStartAtAnyBreak, lineEndAtOrAfter, leadingWhitespace } from '../../../vbaSourceScan';
import { attachedCommentsStart } from '../../docs/docComment';
import {
	collectProcedureLabelDeclarations,
	collectProcedureLabelReferences,
	type VbaProcedureLabel,
} from '../../flow/procedureLabels';

interface TrackedDeclaration {
	name: string;
	lower: string;
	nameSpan: Span;
	group: VariableGroupNode;
	scope: 'local' | 'module';
}

export interface DeadCodeReference {
	offset: number;
	/**
	 * Read by construction: a `For`/`For Each` control variable is read by
	 * the loop itself, and `x(i) = v` reads the array it stores into.
	 */
	readByForm: boolean;
}

// ------------------------------------------------------------ unused names

/**
 * Locals nothing uses, module-private variables and constants nothing uses,
 * and variables whose only mentions assign to them.
 */
export function checkUnusedDeclarations(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	procedureFilter?: (member: ProcedureNode) => boolean,
): void {
	const tokens = tokenizeCached(source);
	const attributed = new Set<number>();
	for (const symbol of symbols.all) {
		if (symbol.attributes && symbol.attributes.length > 0) {
			attributed.add(symbol.nameSpan.start);
		}
	}

	const members = activeModuleMembers(mod, activity);
	const procedures = members.filter((member): member is ProcedureNode => member.kind === 'Procedure');

	// Module-level declarations that only this module can name.
	const moduleLevel: TrackedDeclaration[] = [];
	for (const member of members) {
		if (member.kind !== 'VariableGroup' || member.withEvents || !isModulePrivate(member)) {
			continue;
		}
		for (const decl of member.declarations) {
			if (!decl.nameSpan || attributed.has(decl.nameSpan.start)) {
				continue;
			}
			moduleLevel.push({ name: decl.name, lower: decl.name.toLowerCase(), nameSpan: decl.nameSpan, group: member, scope: 'module' });
		}
	}

	// Procedures whose parameters or locals shadow a module-level name: a
	// mention inside them binds to the shadow, not the module variable.
	const shadowing = new Map<string, Span[]>();
	for (const proc of procedures) {
		const names = new Set<string>();
		for (const param of proc.params) {
			names.add(param.name.toLowerCase());
		}
		forEachVariableGroup(proc.body, (group) => {
			for (const decl of group.declarations) {
				names.add(decl.name.toLowerCase());
			}
		}, activity);
		for (const lower of names) {
			const spans = shadowing.get(lower) ?? [];
			spans.push(proc.span);
			shadowing.set(lower, spans);
		}
	}

	// One pass over the token stream serves every scope: the module-level
	// names see the whole module, each procedure's locals see its own span.
	// Reference kinds are then classified in one walk as well, so the cost
	// stays linear in module size however many procedures it has.
	// sites: where the scope's names are declared, in every arm of an #If. A
	// name declared in both arms and never used is unused, and the arm that
	// does not compile is no assignment to it (issue #1726).
	const scopes: Array<{ from: number; to: number; declarations: TrackedDeclaration[]; sites: Set<number> }> = [];
	const sitesOf = (groups: readonly VariableGroupNode[]) => new Set(groups.flatMap((group) => group.declarations.flatMap((decl) => (decl.nameSpan ? [decl.nameSpan.start] : []))));
	if (moduleLevel.length > 0) {
		const groups = activeModuleMembers(mod, undefined).filter((member): member is VariableGroupNode => member.kind === 'VariableGroup');
		scopes.push({ from: 0, to: source.length, declarations: moduleLevel, sites: sitesOf(groups) });
	}
	for (const proc of procedures) {
		const locals: TrackedDeclaration[] = [];
		if (procedureFilter && !procedureFilter(proc)) { continue; }
		forEachVariableGroup(proc.body, (group) => {
			for (const decl of group.declarations) {
				if (!decl.nameSpan || attributed.has(decl.nameSpan.start)) {
					continue;
				}
				locals.push({ name: decl.name, lower: decl.name.toLowerCase(), nameSpan: decl.nameSpan, group, scope: 'local' });
			}
		}, activity);
		if (locals.length > 0) {
			const groups: VariableGroupNode[] = [];
			forEachVariableGroup(proc.body, (group) => { groups.push(group); });
			scopes.push({ from: proc.span.start, to: proc.span.end, declarations: locals, sites: sitesOf(groups) });
		}
	}
	if (scopes.length === 0) {
		return;
	}

	const referencesByScope = scopes.map((scope) => collectReferences(
		tokens,
		scope.from,
		scope.to,
		scope.sites,
		new Set(scope.declarations.map((decl) => decl.lower)),
	));
	const allOffsets: number[] = [];
	for (let i = 0; i < scopes.length; i++) {
		// Constants only need to know whether a mention exists. Classifying
		// every unrelated identifier (and every constant use) rebuilt reference
		// facts for the whole class on every live edit.
		for (const decl of scopes[i].declarations) {
			if (decl.group.isConst) { continue; }
			const list = referencesByScope[i].get(decl.lower) ?? [];
			for (const ref of list) {
				allOffsets.push(ref.offset);
			}
		}
	}
	const kinds = classifyReferenceKinds(source, allOffsets);

	scopes.forEach((scope, index) => {
		const references = referencesByScope[index];
		for (const decl of scope.declarations) {
			let own = references.get(decl.lower) ?? [];
			if (decl.scope === 'module') {
				const shadows = shadowing.get(decl.lower) ?? [];
				own = own.filter((ref) => !shadows.some((span) => ref.offset >= span.start && ref.offset < span.end));
			}
			report(source, decl, own, kinds, push);
		}
	});
}

function isModulePrivate(group: VariableGroupNode): boolean {
	const modifier = group.modifier.toLowerCase();
	if (modifier === 'private' || modifier === 'dim') {
		return true;
	}
	// A bare `Const` at module level is private by default (MS-VBAL 5.2.3.2).
	return group.isConst && modifier === '';
}

function report(
	source: string,
	decl: TrackedDeclaration,
	references: DeadCodeReference[],
	kinds: ReadonlyMap<number, 'read' | 'write' | 'readwrite'>,
	push: PushFn,
): void {
	if (references.length === 0) {
		const message = decl.group.isConst
			? t('vba.diag.unusedConstant', { name: decl.name })
			: decl.scope === 'module'
				? t('vba.diag.unusedModuleVariable', { name: decl.name })
				: t('vba.diag.unusedLocalVariable', { name: decl.name });
		push(
			'unusedVariable',
			message,
			decl.nameSpan,
			{ removeDeclaration: removeDeclarationData(source, decl) },
		);
		return;
	}
	if (decl.group.isConst) {
		return;
	}
	const everWritten = references.some((ref) => kinds.get(ref.offset) === 'write' && !ref.readByForm);
	const everRead = references.some((ref) => ref.readByForm || kinds.get(ref.offset) !== 'write');
	if (everWritten && !everRead) {
		push(
			'variableNeverRead',
			t('vba.diag.variableNeverRead', { name: decl.name }),
			decl.nameSpan,
		);
	}
}

/**
 * Every mention of a name within [from, to) that could bind to a variable:
 * not a member name, not a named-argument name, not a declaration site.
 * Keyed by lowercased name.
 */
function collectReferences(
	tokens: readonly VbaToken[],
	from: number,
	to: number,
	declared: ReadonlySet<number>,
	names: ReadonlySet<string>,
): Map<string, DeadCodeReference[]> {
	const out = new Map<string, DeadCodeReference[]>();
	const first = firstTokenAtOrAfter(tokens, from);
	let prev: VbaToken | undefined = tokens[first - 1];
	let prev2: VbaToken | undefined = tokens[first - 2];
	for (let i = first; i < tokens.length; i++) {
		const token = tokens[i];
		if (token.start >= to) {
			break;
		}
		const isName = token.kind === 'identifier' || token.kind === 'keyword';
		if (isName && !declared.has(token.start) && !isMemberName(prev) && !isNamedArgument(tokens[i + 1])) {
			const lower = tokenText(token);
			if (!names.has(lower)) {
				// Still advance the previous tokens: an unrelated name can precede
				// a member access or a For Each control variable.
				prev2 = prev;
				prev = token;
				continue;
			}
			const next = tokens[i + 1];
			const readByForm = tokenText(prev) === 'for'
				|| (tokenText(prev) === 'each' && tokenText(prev2) === 'for')
				|| (!!next && next.kind === 'punctuation' && next.rawText === '(');
			const list = out.get(lower) ?? [];
			list.push({ offset: token.start, readByForm });
			out.set(lower, list);
		}
		if (token.kind !== 'comment') {
			prev2 = prev;
			prev = token;
		}
	}
	return out;
}

export function isMemberName(prev: VbaToken | undefined): boolean {
	return !!prev && ((prev.kind === 'punctuation' && prev.rawText === '.')
		|| (prev.kind === 'operator' && prev.rawText === '!'));
}

export function isNamedArgument(next: VbaToken | undefined): boolean {
	return !!next && next.kind === 'operator' && next.rawText === ':=';
}

/**
 * The edit that removes one declaration: its whole line when it stands
 * alone there, else its own name (and separator) from a `Dim a, b` list.
 * Absent when the statement shares its line with something else.
 */
function removeDeclarationData(
	source: string,
	decl: TrackedDeclaration,
): { variableName: string; edit: { span: Span; newText: string } } | undefined {
	const group = decl.group;
	const { start: lineStart, end: lineEnd } = wholeLineSpan(source, group.span);
	const lineText = source.slice(lineStart, lineEnd);
	if (group.declarations.length === 1) {
		// Only the declaration (and perhaps a comment) on its line.
		const statementText = source.slice(group.span.start, group.span.end);
		const rest = lineText.replace(statementText, '').replace(/\r?\n$/, '').trim();
		if (rest !== '' && !rest.startsWith("'")) {
			return undefined;
		}
		if (source.slice(group.span.start, group.span.end).includes('\n')) {
			return undefined;
		}
		// A module variable's doc comment goes with it; left behind, it would
		// document the declaration that came next.
		const start = decl.scope === 'module' ? attachedCommentsStart(source, group.span.start) : lineStart;
		return { variableName: decl.name, edit: { span: { start, end: lineEnd }, newText: '' } };
	}
	const index = group.declarations.findIndex((d) => d.nameSpan?.start === decl.nameSpan.start);
	if (index < 0) {
		return undefined;
	}
	const own = group.declarations[index];
	if (index < group.declarations.length - 1) {
		const next = group.declarations[index + 1];
		return { variableName: decl.name, edit: { span: { start: own.span.start, end: next.span.start }, newText: '' } };
	}
	const previous = group.declarations[index - 1];
	return { variableName: decl.name, edit: { span: { start: previous.span.end, end: own.span.end }, newText: '' } };
}

// ---------------------------------------------------- uncalled procedures

const AUTO_MACRO = /^auto_(open|close|activate|deactivate|exec|new|add|remove)$/i;
const HOST_CALLED_ANNOTATION = /^\s*'[ \t]*@(?:entrypoint|excelhotkey|defaultmember|enumerator|testmethod|ignoretest|moduleinitialize|modulecleanup|testinitialize|testcleanup|xlide-test(?:-(?:skip|xfail))?)(?=$|\s|\()/i;
const BLANK_OR_COMMENT = /^\s*(?:'|Rem\b|$)/i;

/** Private procedures no token in the module and no string in the project names. */
export function checkUnusedPrivateProcedures(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	moduleKind: ModuleSymbolKind,
	activity: ConditionalActivityTracker | undefined,
	projectStringLiteralWords: ReadonlySet<string> | undefined,
	push: PushFn,
): void {
	const members = activeModuleMembers(mod, activity);
	const candidates = members.filter((member): member is ProcedureNode =>
		member.kind === 'Procedure'
		&& member.modifiers.some((modifier) => modifier.toLowerCase() === 'private')
		&& !!member.nameSpan
		&& !hasMemberAttribute(source, member, symbols)
		&& !isHostCalled(member.name, moduleKind)
		&& !hasEntryPointAnnotation(source, member.span.start),
	);
	if (candidates.length === 0) {
		return;
	}
	const tokens = tokenizeCached(source);
	const declarationSites = new Set<number>();
	for (const member of mod.members) {
		if (member.kind === 'Procedure' && member.nameSpan) {
			declarationSites.add(member.nameSpan.start);
		}
	}
	// Every mention of a name, by offset: a Function assigning its own return
	// value names itself, and a procedure calling only itself is still dead,
	// so mentions inside the procedure's own body do not count for it.
	const mentions = new Map<string, number[]>();
	const candidateNames = new Set(candidates.map(proc => proc.name.toLowerCase()));
	const ownStringWords = new Set<string>();
	const stringWords: ReadonlySet<string> = projectStringLiteralWords ?? ownStringWords;
	for (const token of tokens) {
		if ((token.kind === 'identifier' || token.kind === 'keyword') && !declarationSites.has(token.start)) {
			const lower = tokenText(token);
			if (!candidateNames.has(lower)) { continue; }
			const offsets = mentions.get(lower) ?? [];
			offsets.push(token.start);
			mentions.set(lower, offsets);
		} else if (token.kind === 'stringLiteral' && !projectStringLiteralWords) {
			for (const word of identifierWords(token.rawText)) {
				ownStringWords.add(word);
			}
		}
	}
	for (const proc of candidates) {
		const lower = proc.name.toLowerCase();
		const outside = (mentions.get(lower) ?? []).some((offset) => offset < proc.span.start || offset >= proc.span.end);
		if (outside || stringWords.has(lower)) {
			continue;
		}
		const kind = proc.procKind === 'Sub' ? 'Sub' : proc.procKind === 'Function' ? 'Function' : 'Property';
		push(
			'unusedProcedure',
			kind === 'Property'
				? t('vba.diag.unusedPrivateProperty', { name: proc.name })
				: t('vba.diag.unusedPrivateProcedure', { kind, name: proc.name }),
			declaredNameSpan(source, proc.span, proc.name),
			{
				markEntryPoint: markEntryPointData(source, proc),
				removeProcedure: removeProcedureData(source, proc),
			},
		);
	}
}

/**
 * Whether a procedure carries an `Attribute` line: a hotkey, a description,
 * a default member. An exported module writes the line inside the procedure
 * under its header; the symbol table attaches one written after it.
 */
function hasMemberAttribute(
	source: string,
	proc: ProcedureNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
): boolean {
	if (proc.attributes && proc.attributes.length > 0) {
		return true;
	}
	const symbol = procedureSymbolFor(symbols, proc);
	if (symbol?.attributes && symbol.attributes.length > 0) {
		return true;
	}
	return proc.body.some((node) =>
		node.kind === 'Statement' && /^\s*Attribute\b/i.test(source.slice(node.span.start, node.span.end)),
	);
}

/**
 * Whether the host, not code, calls a procedure by this name: an event
 * handler (`Worksheet_Change`, `CommandButton1_Click`, `Class_Initialize`,
 * an interface member `IFoo_Bar`) in an object module, or an `Auto_Open`
 * style macro in a standard one.
 */
function isHostCalled(name: string, moduleKind: ModuleSymbolKind): boolean {
	if (eventHandlerProcedureForName(name)) {
		return true;
	}
	if (moduleKind === 'standard') {
		return AUTO_MACRO.test(name);
	}
	return name.includes('_');
}

/**
 * Whether a Rubberduck host-entry annotation (`'@EntryPoint`, `'@ExcelHotkey`,
 * `'@DefaultMember`, or `'@Enumerator`) sits in the comment and blank lines
 * directly above the procedure header (matching how member annotations bind,
 * so stacked annotations like `'@Description` or doc comments between the
 * annotation and the procedure still attach).
 */
export function hasEntryPointAnnotation(source: string, procStart: number): boolean {
	let lineStart = lineStartAt(source, procStart);
	while (lineStart > 0) {
		const prevEnd = lineStart - 1;
		const prevStart = lineStartAt(source, prevEnd);
		const line = source.slice(prevStart, prevEnd).replace(/\r$/, '');
		if (HOST_CALLED_ANNOTATION.test(line)) {
			return true;
		}
		if (!BLANK_OR_COMMENT.test(line)) {
			return false;
		}
		lineStart = prevStart;
	}
	return false;
}

function markEntryPointData(
	source: string,
	proc: ProcedureNode,
): { procedureName: string; edit: { span: Span; newText: string } } {
	const lineStart = lineStartAt(source, proc.span.start);
	const lineEnd = lineEndAtOrAfter(source, lineStart);
	const indent = leadingWhitespace(source.slice(lineStart, lineEnd));
	const eol = detectEol(source);
	return {
		procedureName: proc.name,
		edit: {
			span: { start: lineStart, end: lineStart },
			newText: `${indent}'@EntryPoint${eol}`,
		},
	};
}

function removeProcedureData(
	source: string,
	proc: ProcedureNode,
): { procedureName: string; edit: { span: Span; newText: string } } {
	const start = attachedCommentsStart(source, proc.span.start);
	const end = wholeLineSpan(source, proc.span).end;
	return {
		procedureName: proc.name,
		edit: {
			span: { start, end },
			newText: '',
		},
	};
}

// ------------------------------------------------------- unreachable code

interface Terminator {
	text: string;
}

/** Bound a dead range to its statements, retaining live boundary text and comments. */
function unreachableRemovalEdit(source: string, dead: Span): { span: Span; newText: string } {
	const first = lineStartAtAnyBreak(source, dead.start), last = lineEndAtOrAfter(source, dead.end);
	const before = source.slice(first, dead.start), after = source.slice(dead.end, last);
	const breakAt = (at: number): string => source[at] === '\r' ? (source[at + 1] === '\n' ? '\r\n' : '\r') : source[at] === '\n' ? '\n' : '';
	let start = dead.start, end = dead.end;
	if (!before.trim() && !after.trim()) {
		start = first; end = last + breakAt(last).length;
	} else {
		const following = /^[ \t]*:/.exec(after), preceding = /:[ \t]*$/.exec(before);
		if (following) { end += following[0].length; }
		else if (preceding) { start = first + preceding.index; }
		if (!before.trim()) { start = first; }
	}
	let newText = '';
	const text = source.slice(dead.start, dead.end);
	if (text.includes("'") || /\brem\b/i.test(text)) {
		const tokens = tokenizeCached(source);
		for (let i = firstTokenAtOrAfter(tokens, dead.start); i < tokens.length && tokens[i].start < dead.end; i++) {
			const token = tokens[i];
			if (token.kind !== 'comment') { continue; }
			const lineStart = lineStartAtAnyBreak(source, token.start);
			const prefix = source.slice(lineStart, token.start);
			if (!newText && before.trim() && lineStart > first) { newText += breakAt(lineEndAtOrAfter(source, dead.start)); }
			if (lineStart > first || !before.trim()) {
				if (prefix.trim()) { newText += leadingWhitespace(prefix); }
			}
			newText += (token.leadingTrivia ?? []).filter(trivia => trivia.kind === 'whitespace').map(trivia => trivia.text).join('') + token.rawText;
			const ending = breakAt(token.end);
			if (token.end + ending.length <= end) { newText += ending; }
		}
	}
	if (before.trim() && after.trim() && lineStartAtAnyBreak(source, dead.end) > first && !/[\r\n]$/.test(newText)) {
		newText += breakAt(lineEndAtOrAfter(source, dead.start));
	}
	return { span: { start, end }, newText };
}

/** Statements after an unconditional exit in the same block, until a landing point. */
export function checkUnreachableCode(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	procedureFilter?: (member: ProcedureNode) => boolean,
): void {
	let resumeRuns = false;
	const landingPointCache = new Map<BodyNode, boolean>();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		if (procedureFilter && !procedureFilter(member)) { continue; }
		// Under On Error Resume Next a Resume with no error pending raises 20,
		// which is skipped, so the next line runs (issue #446, measured in
		// Excel 16.0).
		resumeRuns = /\bon\s+(?:local\s+)?error\s+resume\s+next\b/i.test(source.slice(member.span.start, member.span.end));
		walkBody(member.body);
	}

	function walkBody(body: BodyNode[]): void {
		let terminator: Terminator | undefined;
		let dead: Span | undefined;
		// A Dim, Static or Const is not run: it names the variable for the
		// whole procedure, so code after it still compiles with it. The fix
		// must not delete one (issue #466, measured in Excel 16.0).
		const declarations: Span[] = [];
		let declaresInside = false;
		const report = (): void => {
			if (dead && terminator) {
				const edit = unreachableRemovalEdit(source, dead);
				const keeps = declaresInside || declarations.some((decl) => decl.start < edit.span.end && decl.end > edit.span.start);
				push(
					'unreachableCode',
					t('vba.diag.unreachableCode', { terminator: terminator.text }),
					dead,
					keeps ? undefined : { removeUnreachableCode: { edit } },
				);
			}
			dead = undefined;
			declaresInside = false;
		};
		const flush = (): void => {
			report();
			terminator = undefined;
		};
		for (const node of body) {
			if (isInactiveNode(activity, node)) {
				continue;
			}
			if (node.kind === 'ConditionalDirective') {
				flush();
				continue;
			}
			if (terminator && isDeclaration(source, node)) {
				report();
				declarations.push(node.span);
				continue;
			}
			if (isLeafStatement(node) && node.singleLineIfTail) {
				// It runs only with its single-line If's branch (MS-VBAL 5.4.2.9):
				// an Exit there ends nothing, and it is dead when its If is.
				if (terminator) {
					dead = dead ? { start: dead.start, end: node.span.end } : { start: node.span.start, end: node.span.end };
				}
				continue;
			}
			if (isLeafStatement(node)) {
				const toks = statementTokens(source, node.span);
				if (isLandingPoint(source, node, toks)) {
					flush();
					const after = tokensAfterLineNumber(toks);
					const exit = terminalStatement(after, resumeRuns);
					if (exit) {
						terminator = exit;
					}
					continue;
				}
				if (terminator) {
					dead = dead ? { start: dead.start, end: node.span.end } : { start: node.span.start, end: node.span.end };
					continue;
				}
				const exit = terminalStatement(toks, resumeRuns);
				if (exit) {
					terminator = exit;
				}
				continue;
			}
			// A block node.
			if (terminator) {
				if (blockHasLandingPoint(source, node, landingPointCache)) {
					flush();
					walkBlock(node);
					continue;
				}
				dead = dead ? { start: dead.start, end: node.span.end } : { start: node.span.start, end: node.span.end };
				declaresInside ||= blockDeclares(source, node);
				continue;
			}
			walkBlock(node);
		}
		flush();
	}

	function walkBlock(node: BodyNode): void {
		if (node.kind === 'IfBlock') {
			for (const branch of node.branches) {
				walkBody(branch.body);
			}
			return;
		}
		if ('body' in node && Array.isArray(node.body)) {
			walkBody(node.body);
		}
	}
}

function isNamedLabelLanding(source: string, node: LeafStatementNode, toks: readonly VbaToken[]): boolean {
	if (node.kind !== 'Statement') {
		return false;
	}
	const labelTokens = (toks.length === 1 && (toks[0].kind === 'identifier' || toks[0].kind === 'keyword'))
		|| (toks.length === 2 && (toks[0].kind === 'identifier' || toks[0].kind === 'keyword')
			&& '$%&!#@^'.includes(toks[1].rawText) && toks[1].start === toks[0].end);
	return labelTokens && /^[ \t]*:/.test(source.slice(node.span.end, node.span.end + 40));
}

/** A label, a line number, or a `Case` arm: somewhere control can arrive. */
function isLandingPoint(source: string, node: LeafStatementNode, toks: readonly VbaToken[]): boolean {
	if (toks.length === 0) {
		return false;
	}
	if (toks[0].kind === 'integerLiteral') {
		return true;
	}
	if (isNamedLabelLanding(source, node, toks)) {
		return true;
	}
	const head = tokenText(toks[0]);
	return head === 'case' || head === 'else' || head === 'elseif';
}

function tokensAfterLineNumber(toks: readonly VbaToken[]): readonly VbaToken[] {
	return toks.length > 0 && toks[0].kind === 'integerLiteral' ? toks.slice(1) : toks;
}

function terminalStatement(toks: readonly VbaToken[], resumeRuns = false): Terminator | undefined {
	if (toks.length === 0) {
		return undefined;
	}
	const head = tokenText(toks[0]);
	const second = tokenText(toks[1]);
	if (head === 'exit' && (second === 'sub' || second === 'function' || second === 'property'
		|| second === 'do' || second === 'for')) {
		return { text: `Exit ${toks[1].canonicalText ?? toks[1].rawText}` };
	}
	if (head === 'goto' && toks.length >= 2) {
		return { text: `GoTo ${toks[1].rawText}` };
	}
	if (head === 'resume' && !resumeRuns) {
		return { text: toks.length === 1 ? 'Resume' : `Resume ${toks[1].canonicalText ?? toks[1].rawText}` };
	}
	if (head === 'end' && toks.length === 1) {
		return { text: 'End' };
	}
	if (head === 'return' && toks.length === 1) {
		return { text: 'Return' };
	}
	return undefined;
}

/** A Dim, Static or Const statement. */
function isDeclaration(source: string, node: BodyNode): boolean {
	if (node.kind === 'VariableGroup') {
		return true;
	}
	if (!isLeafStatement(node)) {
		return false;
	}
	const head = tokenText(tokensAfterLineNumber(statementTokens(source, node.span))[0]);
	return head === 'dim' || head === 'static' || head === 'const';
}

/** Whether a block holds a declaration at any depth. */
function blockDeclares(source: string, node: BodyNode): boolean {
	const bodies: BodyNode[][] = node.kind === 'IfBlock'
		? node.branches.map((branch) => branch.body)
		: 'body' in node && Array.isArray(node.body) ? [node.body] : [];
	return bodies.some((body) => body.some((child) => isDeclaration(source, child) || blockDeclares(source, child)));
}

function blockHasLandingPoint(source: string, node: BodyNode, cache?: Map<BodyNode, boolean>): boolean {
	if (cache?.has(node)) {
		return cache.get(node)!;
	}
	const bodies: BodyNode[][] = [];
	if (node.kind === 'IfBlock') {
		bodies.push(...node.branches.map((branch) => branch.body));
	} else if ('body' in node && Array.isArray(node.body)) {
		bodies.push(node.body);
	}
	let found = false;
	outer: for (const body of bodies) {
		for (const child of body) {
			if (isLeafStatement(child)) {
				const toks = statementTokens(source, child.span);
				if (toks.length > 0 && toks[0].kind === 'integerLiteral') {
					found = true;
					break outer;
				}
				if (isNamedLabelLanding(source, child, toks)) {
					found = true;
					break outer;
				}
			} else if (child.kind === 'ConditionalDirective') {
				found = true;
				break outer;
			} else if (blockHasLandingPoint(source, child, cache)) {
				found = true;
				break outer;
			}
		}
	}
	cache?.set(node, found);
	return found;
}

// ----------------------------------------------------------- unused labels

/**
 * Named procedure-local line labels that no branch or error-handling statement
 * in the same procedure targets. Numeric line numbers are skipped because they
 * may exist for `Erl` reporting or implicit `If ... Then/Else <line>` jumps.
 */
export function checkUnusedLabels(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	procedureFilter?: (member: ProcedureNode) => boolean,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		if (procedureFilter && !procedureFilter(member)) {
			continue;
		}
		const declarations = collectProcedureLabelDeclarations(source, member, activity)
			.filter((label) => label.kind === 'name');
		if (declarations.length === 0) {
			continue;
		}
		// Collect references across all #If arms so a target used in another
		// build (e.g. `#If Mac Then`) is not falsely flagged, while references
		// in a mutually exclusive arm of the same `#If` chain do not count.
		const refSpansByKey = new Map<string, Span[]>();
		for (const ref of collectProcedureLabelReferences(source, member, undefined)) {
			if (ref.kind !== 'name') {
				continue;
			}
			const list = refSpansByKey.get(ref.key);
			if (list) {
				list.push(ref.span);
			} else {
				refSpansByKey.set(ref.key, [ref.span]);
			}
		}
		const seen = new Map<string, Span[]>();
		for (const label of declarations) {
			const refs = refSpansByKey.get(label.key);
			if (refs && refs.some((refSpan) => !activity?.mutuallyExclusive(label.span, refSpan))) {
				continue;
			}
			const earlier = seen.get(label.key);
			if (earlier) {
				const duplicate = earlier.some((prior) => !activity?.mutuallyExclusive(prior, label.span));
				earlier.push(label.span);
				if (duplicate) {
					continue;
				}
			} else {
				seen.set(label.key, [label.span]);
			}
			const span = labelSpanWithColon(source, label);
			const removeLabel = removeLabelData(source, label, span);
			push(
				'unusedLabel',
				t('vba.diag.unusedLabel', { name: label.text }),
				span,
				removeLabel ? { removeLabel } : undefined,
			);
		}
	}
}

/** Widens a named label's span to include its optional type suffix and colon (`Done:`, `L1$:`). */
function labelSpanWithColon(source: string, label: VbaProcedureLabel): Span {
	let i = label.span.end;
	if (i < source.length && /^[%&!#@$^]$/.test(source[i])) {
		i += 1;
	}
	while (i < source.length && (source[i] === ' ' || source[i] === '\t')) {
		i += 1;
	}
	if (source[i] === ':') {
		return { start: label.span.start, end: i + 1 };
	}
	return label.span;
}

/**
 * The edit that removes one unused named label: its whole line when it stands
 * alone, or just the label prefix/suffix when it shares a line with a line
 * number, statement, or comment. Absent when followed directly by a line
 * continuation (`Done: _`).
 */
function removeLabelData(
	source: string,
	label: VbaProcedureLabel,
	span: Span,
): { labelName: string; edit: { span: Span; newText: string } } | undefined {
	if (source[span.end - 1] !== ':') {
		return undefined;
	}
	const lineStart = lineStartAtAnyBreak(source, span.start);
	const lineEnd = lineEndAtOrAfter(source, span.end);
	const before = source.slice(lineStart, span.start);
	const after = source.slice(span.end, lineEnd);
	if (/^[ \t]*_[ \t]*$/.test(after)) {
		return undefined;
	}
	if (before.trim() === '' && after.trim() === '') {
		return {
			labelName: label.text,
			edit: { span: wholeLineSpan(source, span), newText: '' },
		};
	}
	if (after.trim() === '') {
		// Preceded on the same line (for example `10 Done:`): preserve the leading line number.
		const leadingSpaces = /[ \t]*$/.exec(before)?.[0].length ?? 0;
		return {
			labelName: label.text,
			edit: { span: { start: span.start - leadingSpaces, end: lineEnd }, newText: '' },
		};
	}
	// Followed by a statement or comment on the same line (`Done: Exit Sub`, `10 Done: Exit Sub`).
	const trailingSpaces = /^[ \t]*/.exec(after)?.[0].length ?? 0;
	return {
		labelName: label.text,
		edit: { span: { start: span.start, end: span.end + trailingSpaces }, newText: '' },
	};
}
