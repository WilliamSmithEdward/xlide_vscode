// Identifier completion resolver.
//
// At a statement/expression position where a bare identifier is being typed
// (not after a member-access `.` and not in an `As <type>` position), this
// offers the "existing objects" available to reference here: host-injected
// globals (ThisWorkbook, ActiveSheet, Application, ...), worksheet/document
// code names, and the user's own in-scope declarations (parameters, locals,
// module-level variables/constants, procedures, enums, types).
//
// Pure analyzer code: depends only on the lexer, the symbol builder, and the
// host model. See docs/xlide_vba_language_service_roadmap.md (Phase 6).

import { tokenize } from '../lexer/tokenize';
import type { VbaToken } from '../lexer/tokenKinds';
import { isTypeSuffixOf, matchParenFrom, tokensWithoutLeadingLineNumber } from '../lexer/tokenHelpers';
import { completionLineCursorContext } from './cursorContext';
import { VBA_CODE_FENCE } from '../../languageIds';
import { HostObjectModel } from '../host/excelObjectModel';
import {
	bareTypeName,
	getHostConstants,
	getHostGlobalMembers,
	getHostGlobals,
	getHostType,
	hostDisplayName,
} from '../host/hostModel';
import {
	VBA_RUNTIME_CONSTANTS,
	VBA_RUNTIME_FUNCTIONS,
	VBA_RUNTIME_OBJECTS,
	runtimeAllowsExplicitCall,
	type VbaRuntimeConstant,
	type VbaRuntimeFunction,
	type VbaRuntimeObject,
	type VbaRuntimeParam,
} from '../runtime/vbaRuntime';
import { editorModuleSymbols } from '../symbols/editorModuleSymbols';
import {
	ModuleSymbolKind,
	type ModuleSymbols,
	VbaProcedureSignature,
	VbaProjectClassMembers,
	VbaSymbol,
	procedureDeclarationSignature,
	procedureSignatureFromSymbol,
	procedureKindKeyword,
	isProcedureKind,
} from '../symbols/symbolModel';
import { hasDocContent, renderDocMarkdown } from '../docs/docModel';
import { localizedMemberKind, t } from '../i18n';
import { vbaRuntimeDescription } from '../runtime/vbaRuntimeDocs';
import {
	STATEMENT_KEYWORDS,
	isExplicitCallTargetCompletionContext,
	isIdentLike,
} from '../call/callContext';

export { callableCompletionShouldInsertParens } from '../call/callContext';

/** Origin of an identifier completion (drives the icon shown in the editor). */
export type IdentifierCompletionKind =
	| 'global'
	| 'codeName'
	| 'variable'
	| 'parameter'
	| 'constant'
	| 'value'
	| 'procedure'
	| 'module'
	| 'enum'
	| 'enumMember'
	| 'type'
	| 'runtime';

/** A single identifier-completion result. */
export interface IdentifierCompletion {
	name: string;
	kind: IdentifierCompletionKind;
	detail: string;
	documentation?: string;
	/** Explicit insertion behavior when the origin kind alone cannot distinguish methods from objects. */
	callable?: boolean;
	/** Source enum declaration owning this member, including its module. */
	enumOwner?: string;
}

/** Project/module facts the identifier resolver needs from outside the source. */
export interface IdentifierCompletionContext {
	/** Canonical worksheet/document code names of the workbook project. */
	codeNames?: string[];
	/**
	 * Lowercased code name -> qualified host type ("thisdocument" ->
	 * "Word.Document"), for origin labels. Absent entries keep the historical
	 * Excel assumption that a bare code name is a worksheet (issue #28).
	 */
	codeNameTypes?: Record<string, string>;
	/** Source-backed standard modules available as module-qualified receivers. */
	projectMemberSurfaces?: readonly VbaProjectClassMembers[];
	/** Exported project procedures/Declares visible as bare calls from this module. */
	projectProcedures?: readonly VbaProcedureSignature[];
	/** Source-backed project declarations visible as bare identifiers from this module. */
	projectSymbols?: readonly VbaSymbol[];
	/** Name of the module being edited (for in-scope symbol resolution). */
	moduleName?: string;
	/** Workbook-project role of the module being edited. */
	moduleKind?: ModuleSymbolKind;
	/** Qualified host type that `Me` denotes inside the current object module. */
	meType?: string;
	/** Include host-injected globals (default true). */
	includeGlobals?: boolean;
	/** Include built-in VBA runtime functions (default true). */
	includeRuntime?: boolean;
	/** Host object model to resolve against. Defaults to the Excel model. */
	model?: HostObjectModel;
}

// Trailing type-suffix characters are ASCII, but the name before them is not:
// an identifier completion named in Cyrillic or Thai was dropped from the list.
const IDENT_RE = /^[\p{L}_][\p{L}\p{M}\p{N}_]*[$%&!#@^]?$/u;

/**
 * Keywords after which the user is naming a NEW declaration rather than
 * referencing an existing object; suggesting existing identifiers there is
 * wrong (MS-VBAL 5.2/5.3 declarations).
 */
const DECLARATION_INTRODUCERS = new Set([
	'dim',
	'const',
	'redim',
	'static',
	'public',
	'private',
	'friend',
	'global',
	'withevents',
	'sub',
	'function',
	'property',
	'type',
	'enum',
	'declare',
	'event',
]);

/** Keywords whose operand is a label or line number. */
const LABEL_KEYWORDS = new Set(['goto', 'gosub', 'resume']);

interface ValueLiteralSpec {
	readonly name: string;
	readonly detail: () => string;
	readonly doc?: () => string;
}

/**
 * MS-VBAL 3.3.5.2 literal-identifiers (True, False, Nothing, Empty, Null)
 * offered as value completions in expression and argument positions.
 */
const VALUE_LITERALS: readonly ValueLiteralSpec[] = [
	{ name: 'True', detail: () => t('vba.completion.booleanLiteral') },
	{ name: 'False', detail: () => t('vba.completion.booleanLiteral') },
	{
		name: 'Empty',
		detail: () => t('vba.completion.emptyLiteral'),
		doc: () => t('vba.completion.emptyLiteralDoc'),
	},
	{
		name: 'Null',
		detail: () => t('vba.completion.nullLiteral'),
		doc: () => t('vba.completion.nullLiteralDoc'),
	},
	{
		name: 'Nothing',
		detail: () => t('vba.completion.nothingLiteral'),
		doc: () => t('vba.completion.nothingLiteralDoc'),
	},
];

const VALUE_LITERAL_KEYWORDS = new Set([
	'if',
	'elseif',
	'case',
	'while',
	'until',
	'not',
	'and',
	'or',
	'xor',
	'eqv',
	'imp',
	'mod',
	'like',
	'to',
	'step',
]);

const NON_CALL_BARE_CALLEES = new Set([
	...STATEMENT_KEYWORDS,
	'true',
	'false',
	'empty',
	'null',
	'nothing',
	'me',
	'debug',
	'byval',
	'byref',
	'optional',
	'paramarray',
	'preserve',
	'each',
	'as',
	'new',
	'typeof',
	'addressof',
	'on',
	'option',
	'explicit',
	'base',
	'compare',
	'binary',
	'text',
]);

/**
 * Resolves the identifier completions available at `offset`. Returns an empty
 * array when the cursor is in a member-access position (after `.`), a type
 * position (after `As`/`New`), a declaration-name position, or inside a string.
 */
export function resolveIdentifierCompletions(
	source: string,
	offset: number,
	ctx: IdentifierCompletionContext = {},
): IdentifierCompletion[] {
	return createIdentifierCompletionResolver(source, ctx)(offset);
}

/**
 * Resolves several positions against one source/context snapshot. Symbol
 * construction is lazy and reused for unchanged source/module identity.
 */
export function createIdentifierCompletionResolver(
	source: string,
	ctx: IdentifierCompletionContext = {},
): (offset: number) => IdentifierCompletion[] {
	let symbols: ModuleSymbols | undefined;
	const getSymbols = (): ModuleSymbols => symbols ??= editorModuleSymbols(
		ctx.moduleName ?? 'Module',
		ctx.moduleKind ?? 'standard',
		source,
	);
	return (offset) => identifierCompletionsAt(source, offset, ctx, getSymbols);
}

function identifierCompletionsAt(
	source: string,
	offset: number,
	ctx: IdentifierCompletionContext,
	getSymbols: () => ModuleSymbols,
): IdentifierCompletion[] {
	// Every grammar gate below is bounded by a logical newline or colon.
	// Copying the full module prefix here made ordinary casing/identifier
	// checks near the end of a large class pay for all preceding statements.
	// A line break ends the statement, so the row below `Dim`, `As`, `x.` or
	// `t =` is a statement start, as it is to the VBE (#1527).
	const cursor = completionLineCursorContext(source, offset);
	const tokens = cursor.significantTokens;

	// Identify the partial identifier being typed (if any) and the token that
	// immediately precedes it. A word the caret has moved past (`Call `) is
	// that preceding token, not the start of the name.
	let last = tokens.length - 1;
	let partial = '';
	if (isTypeSuffixOf(tokens[last], tokens[last - 1])) {
		last -= 1; // `total$` is one finished word
	}
	if (last >= 0 && tokens[last] === cursor.partialToken) {
		partial = tokens[last].rawText;
		last -= 1;
	} else if (last >= 0 && tokens[last].kind === 'newline') {
		// Statement start: offer everything.
		last -= 1;
	} else if (last >= 0 && isFinishedWord(tokens[last])) {
		if (finishedWordEndsList(tokens, last, cursor.statementStart)) {
			return [];
		}
	} else if (last >= 0) {
		// After an operator/paren/comma/etc. - a fresh expression position.
		// Leave `last` pointing at that token for the context check below.
	}

	const before = last >= 0 ? tokens[last] : undefined;
	if (before) {
		if (before.rawText === '.') {
			return []; // member-access position
		}
		if (isIdentLike(before)) {
			const lower = before.rawText.toLowerCase();
			if (lower === 'as' || lower === 'new') {
				return []; // type position
			}
			if (DECLARATION_INTRODUCERS.has(lower)) {
				return []; // naming a new declaration
			}
		}
	}

	const lowerPartial = partial.toLowerCase();
	const explicitCallTargetContext = isExplicitCallTargetCompletionContext(tokens, last);
	const out: IdentifierCompletion[] = [];
	const seen = new Set<string>();
	const add: AddFn = (name, kind, detail, documentation, callable, enumOwner): void => {
		if (!name || !IDENT_RE.test(name)) {
			return;
		}
		const key = name.toLowerCase();
		if (seen.has(key) || !key.startsWith(lowerPartial)) {
			return;
		}
		seen.add(key);
		// Formatting is paid only for rows that survive prefix and shadowing checks.
		out.push({
			name, kind, ...(callable === undefined ? {} : { callable }),
			...(enumOwner === undefined ? {} : { enumOwner }),
			detail: typeof detail === 'function' ? detail() : detail,
			documentation: typeof documentation === 'function' ? documentation() : documentation,
		});
	};

	const statementPrefix = statementPrefixBeforeCursor(tokens, last, cursor.statementStart);

	if (isValueLiteralCompletionContext(tokens, last, statementPrefix)) {
		for (const literal of VALUE_LITERALS) {
			add(
				literal.name,
				'value',
				literal.detail,
				() => {
					const heading = `**${literal.detail()}**\n\n${VBA_CODE_FENCE}\n${literal.name}\n\`\`\``;
					return literal.doc ? `${heading}\n\n${literal.doc()}` : heading;
				},
			);
		}
	}

	if (ctx.moduleKind && ctx.moduleKind !== 'standard' && isMeCompletionContext(tokens, last, statementPrefix)) {
		const meDisplayType = ctx.meType ? bareTypeName(ctx.meType) : ctx.moduleName;
		add(
			'Me',
			'global',
			() => meDisplayType
				? t('vba.completion.objectOfType', { type: meDisplayType })
				: t('vba.completion.currentObjectInstance'),
			() => `**${t('vba.completion.currentObjectInstance')}**\n\n${VBA_CODE_FENCE}\nMe${meDisplayType ? ` As ${meDisplayType}` : ''}\n\`\`\``,
			false,
		);
	}

	addInScopeSymbols(offset, getSymbols, add);

	for (const name of ctx.codeNames ?? []) {
		add(name, 'codeName', () => t('vba.completion.objectOfType', { type: codeNameDisplayType(name, ctx) }));
	}

	addProjectModules(ctx.projectMemberSurfaces, add);
	addProjectProcedures(ctx.projectProcedures, add);
	addProjectSymbols(ctx.projectSymbols, add);

	if (ctx.includeGlobals !== false) {
		for (const g of getHostGlobals(ctx.model)) {
			const display = getHostType(g.type, ctx.model)?.displayName ?? g.type;
			add(g.name, 'global', () => t('vba.completion.objectOfType', { type: display }));
		}
		// Members of the host's hidden Global interface are callable bare -
		// Word's InchesToPoints, Excel's Union (issue #34). The injected
		// globals above win the shared names (add() keeps the first).
		const globalMemberHost = hostDisplayName(ctx.model);
		for (const member of getHostGlobalMembers(ctx.model)) {
			// Known, never proposed, as after a dot (issue #56): the library
			// hides `Assistant`, `ActiveDialog`, `AppLoadString`.
			if (member.hidden) {
				continue;
			}
			add(
				member.name,
				'global',
				() => hostGlobalMemberDetail(member, globalMemberHost),
				() => hasDocContent(member.doc) ? renderDocMarkdown(member.doc) : undefined,
				member.kind === 'method',
			);
		}
	}

	if (ctx.includeRuntime !== false) {
		for (const f of VBA_RUNTIME_FUNCTIONS) {
			if (explicitCallTargetContext && !runtimeAllowsExplicitCall(f)) {
				continue;
			}
			add(f.name, 'runtime', f.signature, () => runtimeDocumentation(f));
		}
		for (const object of VBA_RUNTIME_OBJECTS) {
			add(object.name, 'runtime', () => runtimeObjectDetail(object), () => runtimeObjectDocumentation(object), false);
		}
		if (lowerPartial.length >= 2) {
			for (const constant of VBA_RUNTIME_CONSTANTS) {
				add(
					constant.name,
					'constant',
					() => constantDetail(t('vba.completion.vbaConstant'), constant.type),
					() => runtimeConstantDocumentation(constant),
				);
			}
			const constantHost = hostDisplayName(ctx.model);
			for (const constant of getHostConstants(ctx.model)) {
				if (constant.hidden) {
					continue;
				}
				add(
					constant.name,
					'constant',
					() => constantDetail(t('vba.hover.hostConstant', { host: constantHost }), constant.type),
					() => hostConstantDocumentation(constantHost, constant),
				);
			}
		}
	}

	return out;
}

type AddFn = (
	name: string,
	kind: IdentifierCompletionKind,
	detail: string | (() => string),
	documentation?: string | (() => string | undefined),
	callable?: boolean,
	enumOwner?: string,
) => void;

/** Adds in-scope declared symbols (params/locals of the enclosing procedure plus
 *  module-level declarations) for the module being edited. */
function addInScopeSymbols(
	offset: number,
	getSymbols: () => ModuleSymbols,
	add: AddFn,
): void {
	let mod;
	try {
		mod = getSymbols();
	} catch {
		return;
	}

	const enclosing = mod.all.find(
		(s) =>
			isProcedureKind(s.kind) &&
			offset >= s.fullSpan.start &&
			offset <= s.fullSpan.end,
	);

	if (enclosing) {
		for (const child of enclosing.children ?? []) {
			addSymbol(child, add);
		}
		addReturnVariableSymbol(enclosing, add);
	}

	for (const child of mod.root.children ?? []) {
		addSymbol(child, add);
		// Enum members are referenceable by their bare name.
		if (child.kind === 'enum') {
			for (const member of child.children ?? []) {
				addSymbol(member, add);
			}
		}
	}
}

/** Closed bracketed names are words here, including when the lexer accepts an unfinished bracket. */
function isFinishedWord(token: VbaToken): boolean {
	return isIdentLike(token) || (token.kind === 'bracketedIdentifier' && token.rawText.endsWith(']'));
}

/**
 * Whether the word the caret has moved past leaves no expression to start:
 * a name being declared (`Dim first, second `, `Sub Test(ByVal value `), a
 * type name (`As Long `, `New Excel.Application `, `Implements Shape `,
 * `TypeOf x Is Range `) or a label (`GoTo `, `Resume Next `).
 */
function finishedWordEndsList(tokens: readonly VbaToken[], last: number, statementStart: number): boolean {
	// The statement, or the part of it after a single-line If's Then or Else.
	let first = last;
	while (first > 0 && tokens[first - 1].start >= statementStart && !/^(then|else)$/i.test(tokens[first - 1].rawText)) {
		first -= 1;
	}
	const statement = tokensWithoutLeadingLineNumber(tokens.slice(first, last + 1));
	if (DECLARATION_INTRODUCERS.has(statement[0].rawText.toLowerCase()) && inDeclaredNames(statement)) {
		return true;
	}
	let name = statement.length - 1;
	while (name >= 2 && statement[name - 1].rawText === '.' && isFinishedWord(statement[name - 2])) {
		name -= 2;
	}
	const word = statement[statement.length - 1].rawText.toLowerCase();
	const before = name > 0 && isIdentLike(statement[name - 1]) ? statement[name - 1].rawText.toLowerCase() : '';
	const typeOf = before === 'is' && isTypeOfOperand(statement, name - 1);
	return LABEL_KEYWORDS.has(word) || LABEL_KEYWORDS.has(before) || before === 'as' || before === 'new'
		|| word === 'implements' || before === 'implements' || typeOf;
}

/** Whether the `Is` at `is` belongs to a `TypeOf x Is` test, not an object comparison. */
function isTypeOfOperand(statement: readonly VbaToken[], is: number): boolean {
	let depth = 0;
	for (let i = is - 1; i >= 0; i -= 1) {
		const word = statement[i].rawText.toLowerCase();
		if (word === ')') {
			depth += 1;
		} else if (word === '(' && depth > 0) {
			depth -= 1;
		} else if (depth === 0 && word === 'typeof') {
			return true;
		} else if (depth === 0 && /^(and|or|xor|not|eqv|imp|is|then|\(|,|=)$/.test(word)) {
			return false;
		}
	}
	return false;
}

/**
 * Whether the last token of a declaration stands where names and types are
 * written: outside parentheses, or in a procedure's parameter list, and
 * before that item's `=`. Array bounds, a constant's value and a
 * parameter's default are expressions.
 */
function inDeclaredNames(statement: readonly VbaToken[]): boolean {
	const procedure = statement.some(token => /^(sub|function|property|declare|event)$/i.test(token.rawText));
	let depth = 0;
	let parameters = false;
	let value = false;
	for (const token of statement.slice(0, -1)) {
		if (token.rawText === '(') {
			depth += 1;
			if (procedure && depth === 1 && !parameters) {
				parameters = true;
				value = false;
			}
		} else if (token.rawText === ')') {
			depth -= 1;
			if (parameters && depth === 0) {
				value = false; // the parameter list ends; `As` its return type follows
			}
		} else if (depth === 0 || (parameters && depth === 1)) {
			if (token.rawText === ',') {
				value = false;
			} else if (token.rawText === '=') {
				value = true;
			}
		}
	}
	return !value && (depth === 0 || (parameters && depth === 1));
}

function isSingleLineIfBranchSeparator(tokens: readonly VbaToken[], index: number): boolean {
	const token = tokens[index];
	if (!token || !/^(then|else)$/i.test(token.rawText)) {
		return false;
	}
	const prevRaw = index > 0 ? tokens[index - 1].rawText : undefined;
	return prevRaw !== '.' && prevRaw !== '!';
}

function statementPrefixBeforeCursor(
	tokens: readonly VbaToken[],
	previousIndex: number,
	statementStart: number,
): readonly VbaToken[] {
	if (previousIndex < 0) {
		return [];
	}
	const before = tokens[previousIndex];
	if (!before || before.kind === 'newline' || before.kind === 'colon' || isSingleLineIfBranchSeparator(tokens, previousIndex)) {
		return [];
	}
	let first = previousIndex;
	while (
		first > 0 &&
		tokens[first - 1].start >= statementStart &&
		!isSingleLineIfBranchSeparator(tokens, first - 1)
	) {
		first -= 1;
	}
	return tokensWithoutLeadingLineNumber(tokens.slice(first, previousIndex + 1));
}

function inDeclaredNameBeforeCursor(statement: readonly VbaToken[]): boolean {
	if (statement.length === 0 || !DECLARATION_INTRODUCERS.has(statement[0].rawText.toLowerCase())) {
		return false;
	}
	const procedure = statement.some((token) => /^(sub|function|property|declare|event)$/i.test(token.rawText));
	let depth = 0;
	let parameters = false;
	let value = false;
	for (const token of statement) {
		if (token.rawText === '(') {
			depth += 1;
			if (procedure && depth === 1 && !parameters) {
				parameters = true;
				value = false;
			}
		} else if (token.rawText === ')') {
			depth -= 1;
			if (parameters && depth === 0) {
				value = false;
			}
		} else if (depth === 0 || (parameters && depth === 1)) {
			if (token.rawText === ',') {
				value = false;
			} else if (token.rawText === '=') {
				value = true;
			}
		}
	}
	return !value && (depth === 0 || (parameters && depth === 1));
}

function isParenlessCallCalleePrefix(statement: readonly VbaToken[]): boolean {
	if (statement.length === 0) {
		return false;
	}
	let i = 0;
	let isMember = false;
	if (statement[i].rawText === '.') {
		isMember = true;
		i += 1;
	}
	if (i >= statement.length || !isFinishedWord(statement[i])) {
		return false;
	}
	const headLower = statement[i].rawText.toLowerCase();
	if (!isMember && statement.length === 1) {
		return !NON_CALL_BARE_CALLEES.has(headLower);
	}
	if (!isMember && NON_CALL_BARE_CALLEES.has(headLower) && headLower !== 'me' && headLower !== 'debug') {
		return false;
	}
	i += 1;
	while (i < statement.length) {
		const tok = statement[i];
		if (tok.rawText === '(') {
			const close = matchParenFrom(statement, i);
			const nextRaw = close >= 0 ? statement[close + 1]?.rawText : undefined;
			if (close < 0 || (nextRaw !== '.' && nextRaw !== '!' && nextRaw !== '(')) {
				return false;
			}
			i = close + 1;
			continue;
		}
		if (tok.rawText === '.' || tok.rawText === '!') {
			const member = statement[i + 1];
			if (!member || !isFinishedWord(member)) {
				return false;
			}
			isMember = true;
			i += 2;
			continue;
		}
		return false;
	}
	return isMember;
}

function isValueLiteralCompletionContext(
	tokens: readonly ReturnType<typeof tokenize>[number][],
	previousIndex: number,
	statement: readonly VbaToken[],
): boolean {
	if (previousIndex < 0 || statement.length === 0) {
		return false;
	}
	const before = tokens[previousIndex];
	if (!before || before.kind === 'newline' || before.kind === 'colon') {
		return false;
	}
	if (inDeclaredNameBeforeCursor(statement)) {
		return false;
	}
	if (before.kind === 'operator') {
		return before.rawText !== '!';
	}
	if (before.kind === 'punctuation') {
		return before.rawText === ',' || before.rawText === '(' || before.rawText === ';';
	}
	if (isIdentLike(before)) {
		const lower = before.rawText.toLowerCase();
		if (lower === 'is') {
			const isCaseIs = statement.length === 2 && statement[0].rawText.toLowerCase() === 'case';
			return !isCaseIs && !isTypeOfOperand(statement, statement.length - 1);
		}
		if (VALUE_LITERAL_KEYWORDS.has(lower)) {
			return true;
		}
	}
	return isParenlessCallCalleePrefix(statement);
}

function isMeCompletionContext(
	tokens: readonly ReturnType<typeof tokenize>[number][],
	previousIndex: number,
	statement: readonly VbaToken[],
): boolean {
	if (previousIndex < 0 || statement.length === 0) {
		return true;
	}
	const before = tokens[previousIndex];
	if (!before || before.kind === 'newline' || before.kind === 'colon') {
		return true;
	}
	if (before.rawText === '!') {
		return false;
	}
	if (inDeclaredNameBeforeCursor(statement)) {
		return false;
	}
	if (isIdentLike(before)) {
		const lower = before.rawText.toLowerCase();
		if (LABEL_KEYWORDS.has(lower) || lower === 'implements') {
			return false;
		}
		if (lower === 'is' && isTypeOfOperand(statement, statement.length - 1)) {
			return false;
		}
	}
	return true;
}

function addProjectProcedures(
	procedures: readonly VbaProcedureSignature[] | undefined,
	add: AddFn,
): void {
	for (const procedure of procedures ?? []) {
		add(procedure.name, 'procedure',
			() => t('vba.completion.procedureInModule', {
				signature: procedureDeclarationSignature(procedure),
				moduleName: procedure.moduleName,
			}),
			() => projectProcedureDocumentation(procedure));
	}
}

function addProjectModules(
	surfaces: readonly VbaProjectClassMembers[] | undefined,
	add: AddFn,
): void {
	for (const surface of surfaces ?? []) {
		let detail: (() => string) | undefined;
		if (surface.kind === 'standardModule') {
			detail = () => t('vba.hover.standardModule');
		} else if (surface.kind === 'userform') {
			detail = () => t('vba.hover.userForm');
		} else if (surface.kind === 'class' && surface.predeclaredId === true) {
			detail = () => t('vba.completion.predeclaredClass');
		} else {
			continue;
		}
		const documentation = () => hasDocContent(surface.doc)
			? renderDocMarkdown(surface.doc)
			: undefined;
		add(surface.name, 'module', detail, documentation);
	}
}

function addProjectSymbols(
	symbols: readonly VbaSymbol[] | undefined,
	add: AddFn,
): void {
	for (const symbol of symbols ?? []) {
		addSymbol(symbol, add);
	}
}

function projectProcedureDocumentation(
	procedure: VbaProcedureSignature,
): string {
	const kind = procedure.external
		? `Declare ${procedureKindKeyword(procedure.kind)}`
		: procedureKindKeyword(procedure.kind);
	const lines = [
		t('vba.completion.projectProcedureHeading', { kind }),
		'',
		VBA_CODE_FENCE,
		procedureDeclarationSignature(procedure),
		'```',
		'',
		t('vba.completion.declaredInModule', { moduleName: procedure.moduleName }),
	];
	const doc = hasDocContent(procedure.doc)
		? renderDocMarkdown(procedure.doc)
		: undefined;
	if (doc) {
		lines.push('', doc);
	}
	return lines.join('\n');
}

function addReturnVariableSymbol(symbol: VbaSymbol, add: AddFn): void {
	if (symbol.kind !== 'function' && symbol.kind !== 'propertyGet') {
		return;
	}
	const documentation = () => hasDocContent(symbol.doc)
		? renderDocMarkdown(symbol.doc)
		: undefined;
	add(
		symbol.name,
		'variable',
		() => detailWithType(
			symbol.kind === 'propertyGet' ? t('vba.completion.propertyGetReturn') : t('vba.completion.functionReturn'),
			symbol.asType,
			symbol.isArray,
			symbol.arrayBounds,
		),
		documentation,
	);
}

function addSymbol(symbol: VbaSymbol, add: AddFn): void {
	const documentation = () => hasDocContent(symbol.doc)
		? renderDocMarkdown(symbol.doc)
		: undefined;
	switch (symbol.kind) {
		case 'parameter':
			add(symbol.name, 'parameter', () => detailWithType(t('vba.completion.parameter'), symbol.asType, symbol.isArray || symbol.paramArray, symbol.arrayBounds), documentation);
			return;
		case 'localVariable':
			add(symbol.name, 'variable', () => detailWithType(t('vba.completion.localVariable'), symbol.asType, symbol.isArray, symbol.arrayBounds), documentation);
			return;
		case 'moduleVariable':
			add(symbol.name, 'variable', () => detailWithType(t('vba.completion.moduleVariable'), symbol.asType, symbol.isArray, symbol.arrayBounds), documentation);
			return;
		case 'constant':
			add(symbol.name, 'constant', () => detailWithType(t('vba.completion.constant'), symbol.asType), documentation);
			return;
		case 'sub':
		case 'function':
		case 'declare': {
			add(symbol.name, 'procedure', () => {
				const signature = procedureSignatureFromSymbol(symbol);
				const fallback = symbol.kind === 'sub'
					? 'Sub'
					: symbol.kind === 'declare'
						? 'Declare'
						: detailWithType('Function', symbol.asType);
				return signature ? procedureDeclarationSignature(signature) : fallback;
			}, documentation);
			return;
		}
		case 'propertyGet':
			add(symbol.name, 'procedure', detailWithType('Property Get', symbol.asType, symbol.isArray), documentation);
			return;
		case 'propertyLet':
			add(symbol.name, 'procedure', 'Property Let', documentation);
			return;
		case 'propertySet':
			add(symbol.name, 'procedure', 'Property Set', documentation);
			return;
		case 'enum':
			add(symbol.name, 'enum', 'Enum', documentation, undefined, `${symbol.moduleName}.${symbol.name}`);
			return;
		case 'enumMember':
			add(
				symbol.name,
				'enumMember',
				() => symbol.containerName
					? t('vba.completion.containerMember', { container: symbol.containerName })
					: t('vba.completion.enumMember'),
				documentation,
				undefined,
				symbol.containerName ? `${symbol.moduleName}.${symbol.containerName}` : undefined,
			);
			return;
		case 'type':
			add(symbol.name, 'type', 'Type', documentation);
			return;
		default:
			return;
	}
}

function detailWithType(base: string, asType?: string, isArray?: boolean, arrayBounds?: string): string {
	const arraySuffix = isArray ? (arrayBounds ? `(${arrayBounds})` : '()') : '';
	if (asType) {
		// Avoid duplicating `()` if `asType` already ends with `()` (e.g. `Function F() As String()`).
		const hasTrailingParens = /\(\s*\)\s*$/.test(asType);
		return `${base} As ${hasTrailingParens ? asType : `${asType}${arraySuffix}`}`;
	}
	return arraySuffix ? `${base}${arraySuffix}` : base;
}

function runtimeDocumentation(fn: VbaRuntimeFunction): string {
	const description = vbaRuntimeDescription(fn.name);
	const lines = [
		`**${t('vba.hover.runtimeSymbol', { kind: localizedMemberKind(fn.kind) })}**`,
		'',
		VBA_CODE_FENCE,
		fn.signature,
		'```',
	];
	if (description) {
		lines.push('', description);
	}
	if (fn.params?.length) {
		lines.push('', t('vba.completion.parametersHeading'));
		for (const param of fn.params) {
			lines.push(`- ${runtimeParamDocumentation(param)}`);
		}
	}
	lines.push('', t('vba.completion.runtimeMetadataSource'));
	return lines.join('\n');
}

function constantDetail(base: string, type?: string): string {
	return type ? `${base} As ${type}` : base;
}

function runtimeConstantDocumentation(constant: VbaRuntimeConstant): string {
	const lines = [`**${t('vba.hover.runtimeConstant')}**`, '', VBA_CODE_FENCE, constantSignature(constant), '```'];
	lines.push('', t('vba.completion.runtimeMetadataSource'));
	return lines.join('\n');
}

function runtimeObjectDetail(object: VbaRuntimeObject): string {
	return `${t('vba.hover.runtimeObject')} As ${object.type.replace(/^VBA\./, '')}`;
}

function runtimeObjectDocumentation(object: VbaRuntimeObject): string {
	const displayType = object.type.replace(/^VBA\./, '');
	const lines = [`**${t('vba.hover.runtimeObject')}**`, '', VBA_CODE_FENCE, `${object.name} As ${displayType}`, '```'];
	lines.push('', t('vba.completion.runtimeMetadataSource'));
	return lines.join('\n');
}

function hostConstantDocumentation(
	host: string,
	constant: { name: string; type?: string; value?: string | number },
): string {
	const lines = [`**${t('vba.hover.hostConstant', { host })}**`, '', VBA_CODE_FENCE, constantSignature(constant), '```'];
	lines.push('', t('vba.completion.hostMetadataSource', { host }));
	return lines.join('\n');
}

/**
 * Detail line for a bare-callable Global interface member: the verified call
 * signature for a method that has one, the returned type for a property, the
 * host-labeled kind otherwise.
 */
function hostGlobalMemberDetail(
	member: { kind: string; returns?: string; signature?: string; declaredType?: string },
	host: string,
): string {
	if (member.kind === 'method') {
		return member.signature ?? t('vba.hover.hostMember', { host, kind: localizedMemberKind('method') });
	}
	if (member.returns) {
		return t('vba.completion.objectOfType', { type: bareTypeName(member.returns) });
	}
	// A property that chains nowhere still declares a type worth showing.
	return member.declaredType ? `As ${member.declaredType}` : t('vba.hover.hostMember', { host, kind: localizedMemberKind('property') });
}

/**
 * The short host type a code name denotes ("Workbook", "Document"), from the
 * caller-supplied code-name type map. Absent entries answer Worksheet, the
 * label every code name carried before the map existed.
 */
function codeNameDisplayType(name: string, ctx: IdentifierCompletionContext): string {
	const qualified = ctx.codeNameTypes?.[name.toLowerCase()];
	return qualified ? bareTypeName(qualified) : 'Worksheet';
}

export function constantSignature(constant: { name: string; type?: string; value?: string | number }): string {
	const type = constant.type ? ` As ${constant.type}` : '';
	const value = constant.value !== undefined ? ` = ${formatConstantValue(constant.value)}` : '';
	return `Const ${constant.name}${type}${value}`;
}

function formatConstantValue(value: string | number): string {
	return typeof value === 'string' ? JSON.stringify(value) : String(value);
}

function runtimeParamDocumentation(param: VbaRuntimeParam): string {
	const name = param.optional ? `[${param.name}]` : param.name;
	const suffix = param.paramArray ? ' ParamArray' : '';
	return param.type ? `\`${name}\` As \`${param.type}\`${suffix}` : `\`${name}\`${suffix}`;
}
