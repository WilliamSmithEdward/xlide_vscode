// Error-tolerant VBA parser producing the AST defined in nodes.ts.
//
// Verified against MS-VBAL.pdf, v20250520 (Release: May 20, 2025):
//   - 4.2     Modules
//   - 5.2.1   Option <option-directive>
//   - 3.4     Conditional Compilation Directives (#Const / #If / #ElseIf / #Else / #End If)
//   - 5.2.3   Module Variable Declarations (Dim/Private/Public/Global/Static)
//   - 5.2.3.3 User Defined Types (Type ... End Type)
//   - 5.2.3.4 Enumerations (Enum ... End Enum)
//   - 5.2.3.5 External Procedure Declarations (Declare)
//   - 5.2.4   Const Declarations
//   - 5.3.1   Procedure Declarations (Sub / Function)
//   - 5.3.2   Property Declarations (Property Get / Let / Set)
//   - 5.3.1.x Parameter Lists (Optional / ByVal / ByRef / ParamArray / As)
//   - 5.4.2   Conditional statements (If ... End If)
//   - 5.4.2.4 Select Case ... End Select
//   - 5.4.2.5 For / For Each ... Next
//   - 5.4.2.x Do ... Loop, While ... Wend, With ... End With
//
// Design notes:
//   * The parser works over LOGICAL STATEMENTS (MS-VBAL 3.3.1 EOS), so its
//     natural recovery points are exactly the newline/colon boundaries the
//     roadmap mandates. It never throws on malformed input.
//   * Block statements track an "open block" stack so a stray terminator is
//     reported instead of corrupting the tree, and an unclosed block yields a
//     "missing End X" diagnostic while still returning a node (Phase 3
//     acceptance criteria).
//   * Bodies do not yet build a full expression AST; non-declaration statements
//     are captured as StatementNode with their raw text. Expression parsing is
//     a later phase.

import { incrementalModuleParseFromCache } from './incrementalModuleParse';
import { rememberDirectiveFreeModule } from './moduleParseFacts';
import { VbaToken } from '../lexer/tokenKinds';
import { tokenizeCached } from '../lexer/tokenize';
import {
	colonDirectiveStarts,
	misplacedDirectiveStarts,
	remDirectiveStarts,
} from '../lexer/tokenHelpers';
import {
	AttributeNode,
	BodyNode,
	ConditionalDirectiveNode,
	EnumMemberNode,
	EnumNode,
	ModuleMember,
	ModuleNode,
	ParseDiagnostic,
	ParseSeverity,
	ProcedureHeader,
	ProcedureNode,
	ProcKind,
	Span,
	StatementNode,
	TypeFieldNode,
	TypeNode,
} from './nodes';
import {
	codeTokens,
	isCommentLine,
	LogicalStatement,
	splitLogicalStatements,
	StatementCursor,
	tokenWord,
} from './parserState';
import {
	closeDanglingBlockDirectives,
	isAlternativeProcedureHeader,
	isTypeFieldStatement,
	parseAttribute,
	parseDeclare,
	parseEvent,
	parseOption,
	parseProcedureHeader,
	parseTypeField,
	parseVariableGroup,
} from './parseDeclarations';
import {
	blockCloser,
	canonical,
	closerKind,
	codeTokensAfterLineNumber,
	detectModuleKind,
	directiveCondition,
	finishIfBlock,
	ifBranchMarker,
	isExportedProcedureAttribute,
	isModuleLevelStarter,
	isPropertyHeader,
	leadingModifierCount,
	makeBlockNode,
	makeStatement,
	nestedTypeOrEnumBlockKind,
	nextControlVariables,
	openerKind,
	parseAssignmentOrCall,
	startIfBranch,
	stripBrackets,
	tokenRangeRaw,
	tokenSpan,
	type BlockOpenerKind,
	type IfBranchBuilder,
} from './parseStatementHelpers';

/** Maps an expected-closer tag to its canonical label for diagnostics. */
const CLOSER_LABELS: Readonly<Record<string, string>> = {
	endif: 'End If',
	next: 'Next',
	loop: 'Loop',
	wend: 'Wend',
	endwith: 'End With',
	endselect: 'End Select',
	endsub: 'End Sub',
	endfunction: 'End Function',
	endproperty: 'End Property',
	endtype: 'End Type',
	endenum: 'End Enum',
};

/**
 * The closers that end a procedure, whichever kind it is. The VBE takes End
 * Sub, End Function and End Property for one another (oracle case
 * property_get_closed_with_end_function_compile), and vbaStructuralDiagnostics
 * warns about the mismatch as mismatched-end-keyword. Waiting for the exact
 * closer read every module-level line after it as part of the procedure.
 */
const PROCEDURE_CLOSERS: ReadonlySet<string> = new Set(['endsub', 'endfunction', 'endproperty']);

// Editor surfaces re-parse the same module text many times within one request.
// Keep immutable, value-keyed snapshots for eight recent modules in each tier.
// Short lookup snippets must not evict large editor snapshots: that discards
// both exact hits and the prefix/body reuse needed by the next small edit.
// The large-module budget remains eight; the extra tier holds only sources
// shorter than 4,096 characters. Callers must not mutate returned AST nodes.
const PARSE_CACHE_MAX = 8;
const PARSE_MODULE_MIN_LENGTH = 4096;
interface ParseCacheEntry {
	source: string;
	module: ModuleNode;
	hasDirectives: boolean;
}
const moduleParseCache: ParseCacheEntry[] = [];
const shortParseCache: ParseCacheEntry[] = [];

/** Parse VBA source text into a ModuleNode AST. Never throws. */
export function parseModule(source: string): ModuleNode {
	const parseCache = source.length >= PARSE_MODULE_MIN_LENGTH ? moduleParseCache : shortParseCache;
	for (let i = 0; i < parseCache.length; i += 1) {
		if (parseCache[i].source === source) {
			const hit = parseCache[i];
			// Adopt the caller's instance so later lookups settle on the pointer
			// rather than comparing the whole module again (issue #45).
			hit.source = source;
			if (i > 0) {
				parseCache.splice(i, 1);
				parseCache.unshift(hit);
			}
			return hit.module;
		}
	}
	// Attempt one compatible body snapshot. Broader edits retain main's safe
	// parser-prefix reuse, then parse the affected suffix with full recovery.
	const body = incrementalModuleParseFromCache(source, parseCache, parseModuleFreshForTests);
	let module = body?.module;
	let hasDirectives = body?.snapshot.hasDirectives ?? false;
	if (!module) {
		const tokens = tokenizeCached(source);
		const previous = source.length >= PARSE_MODULE_MIN_LENGTH
			? parseCache.find(entry => Math.abs(entry.source.length - source.length) <= 128)
			: undefined;
		const prefix = unchangedModulePrefix(source, tokens, previous);
		const remaining = prefix ? tokens.slice(prefix.tokenIndex) : tokens;
		module = new Parser(source, remaining).parse(prefix?.members);
		hasDirectives = remaining.some(token => token.kind === 'directive');
	}
	if (!hasDirectives) { rememberDirectiveFreeModule(module); }
	parseCache.unshift({ source, module, hasDirectives });
	if (parseCache.length > PARSE_CACHE_MAX) {
		parseCache.pop();
	}
	return module;
}

/** Uncached reference parser for differential validation of editor cache reuse. */
export function parseModuleFreshForTests(source: string): ModuleNode {
	return new Parser(source, tokenizeCached(source)).parse();
}

// Only complete logical lines before the first changed character/diagnostic
// can be reused. The old prefix has no conditional-directive state to carry
// into the new parse. Nodes and their absolute offsets stay unchanged.
function unchangedModulePrefix(
	source: string,
	tokens: readonly VbaToken[],
	previous: ParseCacheEntry | undefined,
): { members: ModuleMember[]; tokenIndex: number } | undefined {
	if (!previous || previous.hasDirectives) { return undefined; }
	const old = previous.source;
	const limit = Math.min(old.length, source.length);
	let common = 0;
	while (common < limit && old.charCodeAt(common) === source.charCodeAt(common)) { common++; }
	for (const diagnostic of previous.module.diagnostics) { common = Math.min(common, diagnostic.span.start); }
	if (common < 4096) { return undefined; }
	const members = previous.module.members;
	let count = 0;
	while (count < members.length && members[count].span.end <= common) { count++; }
	let lo = 0;
	let hi = tokens.length;
	while (lo < hi) {
		const mid = (lo + hi) >> 1;
		if (tokens[mid].end <= common) { lo = mid + 1; } else { hi = mid; }
	}
	// Walk backward once. A partial line with many colon-separated members
	// must not make us rescan that line separately for every candidate.
	for (let end = lo - 1; end >= 0 && count > 0; end--) {
		const newline = tokens[end];
		if (newline.kind !== 'newline') { continue; }
		while (count > 0 && members[count - 1].span.end > newline.end) { count--; }
		if (count === 0) { break; }
		if (members[count] && members[count].span.start < newline.end) { continue; }
		const member = members[count - 1];
		// A malformed/unclosed block can depend on the next header for recovery.
		if ('closed' in member && !member.closed) { count--; continue; }
		return { members: members.slice(0, count), tokenIndex: end + 1 };
	}
	return undefined;
}

class Parser {
	private readonly cursor: StatementCursor;
	private readonly diagnostics: ParseDiagnostic[] = [];
	/** Expected closers of the currently open blocks (innermost last). */
	private readonly openStack: string[] = [];
	/** Names a `Next i, j` left for the loops outside the one that consumed it. */
	private pendingNext: { names: { name: string; span: Span }[]; stmt: LogicalStatement } | undefined;
	/**
	 * Open `#If` chains, innermost last. Only one arm of a chain is compiled,
	 * so a block opener or closer an arm restates from arm 0 is not a second
	 * one (issue #130): `End If` written in both arms closes one block, and
	 * `If ... Then` written in both arms opens one.
	 */
	private directiveChains: { depthAtIf: number; arm: number; endHeight0: number }[] = [];
	/** The #If, #ElseIf, #Else and #End If lines holding a Rem (issue #1321), found once. */
	private remDirectiveStarts?: ReadonlySet<number>;
	/** The directive lines a statement colon follows (issue #1323), found once. */
	private colonDirectiveStarts?: ReadonlySet<number>;
	/** The directives that do not start their logical line (issue #1331), found once. */
	private misplacedDirectiveStarts?: ReadonlySet<number>;

	constructor(
		private readonly source: string,
		tokens: readonly VbaToken[],
	) {
		this.cursor = new StatementCursor(splitLogicalStatements(tokens));
	}

	parse(prefix: readonly ModuleMember[] = []): ModuleNode {
		const members: ModuleMember[] = [...prefix];
		while (!this.cursor.atEnd()) {
			const member = this.parseModuleMember();
			if (member) {
				members.push(member);
			}
		}
		const span: Span = {
			start: 0,
			end: this.source.length,
		};
		return {
			kind: 'Module',
			moduleKind: detectModuleKind(members),
			members,
			diagnostics: this.diagnostics,
			span,
		};
	}

	// -- Module level ------------------------------------------------------

	private parseModuleMember(): ModuleMember | undefined {
		const stmt = this.cursor.peek();
		if (!stmt) {
			return undefined;
		}
		const tokens = codeTokens(stmt);
		if (tokens.length === 0) {
			this.cursor.next();
			return undefined;
		}

		if (this.isAttribute(tokens)) {
			return parseAttribute(this.source, this.cursor.next()!, tokens);
		}
		if (this.isConditionalDirective(tokens)) {
			return this.parseConditionalDirective(this.cursor.next()!, tokens);
		}

		const modIndex = leadingModifierCount(tokens);
		const head = tokenWord(tokens[modIndex]);

		switch (head) {
			case 'option':
				return parseOption(this.cursor.next()!, tokens);
			case 'declare':
				return parseDeclare(this.source, this.cursor.next()!, tokens, modIndex);
			case 'event':
				return parseEvent(this.source, this.cursor.next()!, tokens, modIndex);
			case 'type':
				return this.parseTypeBlock(modIndex);
			case 'enum':
				return this.parseEnumBlock(modIndex);
			case 'sub':
			case 'function':
				return this.parseProcedure();
			case 'property':
				// `Property` is not reserved: `Property = 1` assigns a variable
				// of that name, and only `Property Get|Let|Set` opens a
				// procedure (issue #98).
				if (isPropertyHeader(tokens, modIndex)) {
					return this.parseProcedure();
				}
				return makeStatement(this.source, this.cursor.next()!);
			case 'const':
				return parseVariableGroup(this.source, this.cursor.next()!, tokens, modIndex, true);
			case 'dim':
				return parseVariableGroup(this.source, this.cursor.next()!, tokens, modIndex, false);
			default:
				// "Public Foo As Long": a module variable declared with only a
				// visibility modifier and no Dim keyword (MS-VBAL 5.2.3).
				if (modIndex > 0 && tokens[modIndex] !== undefined) {
					return parseVariableGroup(this.source, this.cursor.next()!, tokens, modIndex, false);
				}
				return makeStatement(this.source, this.cursor.next()!);
		}
	}

	private isAttribute(tokens: VbaToken[]): boolean {
		return tokens.length >= 1 && tokenWord(tokens[0]) === 'attribute';
	}

	private isConditionalDirective(tokens: VbaToken[]): boolean {
		return tokens[0]?.kind === 'directive';
	}

	private parseConditionalDirective(
		stmt: LogicalStatement,
		tokens: VbaToken[],
	): ConditionalDirectiveNode {
		const node = this.parseConditionalDirectiveNode(stmt, tokens);
		this.trackDirective(node.directiveKind);
		return node;
	}

	private trackDirective(kind: ConditionalDirectiveNode['directiveKind']): void {
		const depth = this.openStack.length;
		const top = this.directiveChains[this.directiveChains.length - 1];
		switch (kind) {
			case 'If':
				this.directiveChains.push({ depthAtIf: depth, arm: 0, endHeight0: depth });
				break;
			case 'ElseIf':
			case 'Else':
				if (top) {
					if (top.arm === 0) {
						top.endHeight0 = depth;
					}
					top.arm += 1;
				}
				break;
			case 'EndIf':
				this.directiveChains.pop();
				break;
			default:
				break;
		}
	}

	/** A closer in a later arm that would take the stack below where arm 0 ended restates arm 0's closer. */
	private restatesArmZeroCloser(): boolean {
		const top = this.directiveChains[this.directiveChains.length - 1];
		return top !== undefined && top.arm > 0 && this.openStack.length - 1 < top.endHeight0;
	}

	/** An opener in a later arm, at the height arm 0 ended on and of the kind arm 0 left open, restates it. */
	private restatesArmZeroOpener(opener: BlockOpenerKind): boolean {
		const top = this.directiveChains[this.directiveChains.length - 1];
		if (!top || top.arm === 0 || top.endHeight0 <= top.depthAtIf) {
			return false;
		}
		const height = this.openStack.length;
		return height === top.endHeight0 && this.openStack[height - 1] === blockCloser(opener);
	}

	private parseConditionalDirectiveNode(
		stmt: LogicalStatement,
		tokens: VbaToken[],
	): ConditionalDirectiveNode {
		// A directive line holding a Rem is no directive to the VBE (issue
		// #1321): an #If, #ElseIf, #Else or #End If one opens, continues and
		// closes nothing, and a #Const one defines nothing, even in a skipped
		// arm. So is any directive line a statement colon follows (issue #1323),
		// and a directive that does not start its logical line (issue #1331).
		this.remDirectiveStarts ??= remDirectiveStarts(this.source);
		this.colonDirectiveStarts ??= colonDirectiveStarts(this.source);
		this.misplacedDirectiveStarts ??= misplacedDirectiveStarts(this.source);
		const directiveWord = this.remDirectiveStarts.has(stmt.start) || this.colonDirectiveStarts.has(stmt.start)
			|| this.misplacedDirectiveStarts.has(stmt.start) ? '' : tokenWord(tokens[1]);
		const base = {
			kind: 'ConditionalDirective' as const,
			span: { start: stmt.start, end: stmt.end },
		};
		switch (directiveWord) {
			case 'const': {
				const nameToken = tokens[2];
				const eqIndex = tokens.findIndex((t, idx) => idx > 2 && t.rawText === '=');
				const value = eqIndex >= 0
					? tokenRangeRaw(this.source, tokens, eqIndex + 1, tokens.length)
					: {};
				return {
					...base,
					directiveKind: 'Const',
					name: nameToken ? stripBrackets(nameToken.rawText) : undefined,
					nameSpan: nameToken ? { start: nameToken.start, end: nameToken.end } : undefined,
					valueRaw: value.raw,
					valueSpan: value.span,
				};
			}
			case 'if': {
				const condition = directiveCondition(this.source, tokens, 2);
				return {
					...base,
					directiveKind: 'If',
					conditionRaw: condition.raw,
					conditionSpan: condition.span,
				};
			}
			case 'elseif': {
				const condition = directiveCondition(this.source, tokens, 2);
				return {
					...base,
					directiveKind: 'ElseIf',
					conditionRaw: condition.raw,
					conditionSpan: condition.span,
				};
			}
			case 'else':
				return {
					...base,
					directiveKind: 'Else',
				};
			case 'end':
				if (tokenWord(tokens[2]) === 'if') {
					return {
						...base,
						directiveKind: 'EndIf',
					};
				}
				break;
			case 'endif':
				return {
					...base,
					directiveKind: 'EndIf',
				};
		}
		const unknown = tokenRangeRaw(this.source, tokens, 1, tokens.length);
		return {
			...base,
			directiveKind: 'Unknown',
			conditionRaw: unknown.raw,
			conditionSpan: unknown.span,
		};
	}

	// -- Type / Enum -------------------------------------------------------

	private parseTypeBlock(modIndex: number): TypeNode {
		const head = this.cursor.next()!;
		const tokens = codeTokens(head);
		const visibility = modIndex > 0 ? canonical(tokens[0]) : undefined;
		const nameToken = tokens[modIndex + 1];
		const name = nameToken ? stripBrackets(nameToken.rawText) : '';
		const fields: TypeFieldNode[] = [];
		const directives: ConditionalDirectiveNode[] = [];
		let closed = false;
		let endStmt: LogicalStatement | undefined;
		while (!this.cursor.atEnd()) {
			const stmt = this.cursor.peek()!;
			if (closerKind(stmt) === 'endtype') {
				endStmt = this.cursor.next();
				closed = true;
				break;
			}
			if (isModuleLevelStarter(stmt) && !isTypeFieldStatement(stmt)) {
				break;
			}
			this.cursor.next();
			const ftokens = codeTokens(stmt);
			if (ftokens.length > 0) {
				if (this.isConditionalDirective(ftokens)) {
					directives.push(this.parseConditionalDirective(stmt, ftokens));
					continue;
				}
				fields.push(parseTypeField(this.source, stmt, ftokens));
			}
		}
		if (!closed) {
			this.diag(head, 'Type block is missing End Type.', 'error', 'MS-VBAL 5.2.3.3');
		} else if (endStmt) {
			closeDanglingBlockDirectives(directives, endStmt.start);
		}
		return {
			kind: 'Type',
			name,
			nameSpan: tokenSpan(nameToken),
			visibility,
			fields,
			...(directives.length > 0 ? { directives } : {}),
			closed,
			span: { start: head.start, end: (endStmt ?? head).end },
		};
	}

	private parseEnumBlock(modIndex: number): EnumNode {
		const head = this.cursor.next()!;
		const tokens = codeTokens(head);
		const visibility = modIndex > 0 ? canonical(tokens[0]) : undefined;
		const nameToken = tokens[modIndex + 1];
		const name = nameToken ? stripBrackets(nameToken.rawText) : '';
		const members: EnumMemberNode[] = [];
		const directives: ConditionalDirectiveNode[] = [];
		let closed = false;
		let endStmt: LogicalStatement | undefined;
		while (!this.cursor.atEnd()) {
			const stmt = this.cursor.peek()!;
			if (closerKind(stmt) === 'endenum') {
				endStmt = this.cursor.next();
				closed = true;
				break;
			}
			if (isModuleLevelStarter(stmt)) {
				break;
			}
			this.cursor.next();
			const mtokens = codeTokens(stmt);
			if (mtokens.length > 0) {
				if (this.isConditionalDirective(mtokens)) {
					directives.push(this.parseConditionalDirective(stmt, mtokens));
					continue;
				}
				const eqIndex = mtokens.findIndex((t) => t.rawText === '=');
				const valueRaw =
					eqIndex >= 0 && eqIndex + 1 < mtokens.length
						? this.source.slice(mtokens[eqIndex + 1].start, mtokens[mtokens.length - 1].end)
						: undefined;
				members.push({
					kind: 'EnumMember',
					name: stripBrackets(mtokens[0].rawText),
					nameSpan: tokenSpan(mtokens[0]),
					valueRaw,
					span: { start: stmt.start, end: stmt.end },
				});
			}
		}
		if (!closed) {
			this.diag(head, 'Enum block is missing End Enum.', 'error', 'MS-VBAL 5.2.3.4');
		} else if (endStmt) {
			closeDanglingBlockDirectives(directives, endStmt.start);
		}
		return {
			kind: 'Enum',
			name,
			nameSpan: tokenSpan(nameToken),
			visibility,
			members,
			...(directives.length > 0 ? { directives } : {}),
			closed,
			span: { start: head.start, end: (endStmt ?? head).end },
		};
	}

	// -- Procedures --------------------------------------------------------

	private parseProcedure(): ProcedureNode {
		const head = this.cursor.next()!;
		const header = parseProcedureHeader(this.source, head);
		const { procKind, name, modifiers, params, returnType, hasAsClause } = header;
		const alternativeHeaders: ProcedureHeader[] = [];

		const expected = this.procCloser(procKind);
		this.openStack.push(expected);
		const body: BodyNode[] = [];
		const attributes: AttributeNode[] = [];
		let closed = false;
		let endStmt: LogicalStatement | undefined;
		let sawConditionalDirective = false;
		// A member Attribute line stands right after the header, before any comment.
		let sawComment = false;
		while (!this.cursor.atEnd()) {
			const stmt = this.cursor.peek()!;
			if (isCommentLine(stmt)) {
				sawComment = true;
				this.cursor.next();
				continue;
			}
			const ck = closerKind(stmt);
			if (ck !== undefined && PROCEDURE_CLOSERS.has(ck)) {
				endStmt = this.cursor.next();
				closed = true;
				break;
			}
			const stmtTokens = codeTokens(stmt);
			if (this.isAttribute(stmtTokens)) {
				if (isExportedProcedureAttribute(this.source, stmt, stmtTokens, name, body.length === 0 && !sawComment)) {
					attributes.push(parseAttribute(this.source, this.cursor.next()!, stmtTokens));
					continue;
				}
				const item = this.parseBodyItem(stmt);
				if (item === undefined) {
					break;
				}
				body.push(item);
				continue;
			}
			const nestedModuleBlock = nestedTypeOrEnumBlockKind(stmt);
			if (nestedModuleBlock) {
				body.push(this.parseInvalidNestedModuleBlockStatement(nestedModuleBlock, [expected]));
				continue;
			}
			// Recovery: a new module-level construct means the End was forgotten.
			if (isModuleLevelStarter(stmt)) {
				if (
					sawConditionalDirective &&
					isAlternativeProcedureHeader(stmt, procKind, name)
				) {
					const { procKind: _kind, name: _name, ...alternative } = parseProcedureHeader(this.source, this.cursor.next()!);
					alternativeHeaders.push(alternative);
					continue;
				}
				break;
			}
			const item = this.parseBodyItem(stmt);
			if (item === undefined) {
				break;
			}
			if (item.kind === 'ConditionalDirective') {
				sawConditionalDirective = true;
			}
			body.push(item);
		}
		this.openStack.pop();
		if (!closed) {
			this.diag(
				head,
				`Procedure '${name}' is missing ${CLOSER_LABELS[expected]}.`,
				'error',
				'MS-VBAL 5.3.1',
			);
		}
		const lastBody = body[body.length - 1];
		const end = endStmt ? endStmt.end : lastBody ? lastBody.span.end : head.end;
		return {
			kind: 'Procedure',
			procKind,
			name,
			nameSpan: header.nameSpan,
			typeSuffix: header.typeSuffix,
			typeSuffixSpan: header.typeSuffixSpan,
			hasAsClause,
			modifiers,
			params,
			returnType,
			...(attributes.length > 0 ? { attributes } : {}),
			body,
			bodySpan: { start: attributes.at(-1)?.span.end ?? head.end, end: endStmt?.start ?? end },
			closed,
			span: { start: head.start, end },
			...(alternativeHeaders.length > 0 ? { alternativeHeaders } : {}),
		};
	}

	private procCloser(kind: ProcKind): string {
		if (kind === 'Function') {
			return 'endfunction';
		}
		if (kind === 'Sub') {
			return 'endsub';
		}
		return 'endproperty';
	}

	// -- Procedure body items / block statements ---------------------------

	/** Parse one statement inside a procedure/block body. */
	private parseBodyItem(stmt: LogicalStatement): BodyNode | undefined {
		const ck = closerKind(stmt);
		if (ck && this.restatesArmZeroCloser()) {
			// The closer arm 0 of the enclosing #If chain already used, written
			// again in this arm (issue #130): not a stray closer.
			this.cursor.next();
			return makeStatement(this.source, stmt);
		}
		if (ck) {
			const closesOpenProcedure = PROCEDURE_CLOSERS.has(ck)
				&& this.openStack.some((open) => PROCEDURE_CLOSERS.has(open));
			if (this.openStack.includes(ck) || closesOpenProcedure) {
				// Belongs to an ancestor block; stop and let it close.
				return undefined;
			}
			// A terminator with no matching open block.
			this.diag(
				stmt,
				`Unexpected '${CLOSER_LABELS[ck]}' without a matching opening block.`,
				'error',
				'MS-VBAL 5.4',
			);
			this.cursor.next();
			return makeStatement(this.source, stmt);
		}
		const opener = openerKind(stmt);
		if (opener && this.restatesArmZeroOpener(opener)) {
			// `If n = 2 Then` in the #Else arm of a chain whose #If arm opened
			// this block (issue #130): the same header, restated; the body that
			// follows belongs to the block arm 0 opened.
			this.cursor.next();
			return makeStatement(this.source, stmt);
		}
		if (opener) {
			return this.parseBlock(opener);
		}
		const tokens = codeTokensAfterLineNumber(stmt);
		if (this.isConditionalDirective(tokens)) {
			this.cursor.next();
			return this.parseConditionalDirective(stmt, tokens);
		}
		const head = tokenWord(tokens[0]);
		if (head === 'dim' || head === 'const' || head === 'static') {
			this.cursor.next();
			const modIndex = head === 'static' ? 1 : 0;
			return parseVariableGroup(this.source, stmt, tokens, modIndex, head === 'const');
		}
		const structured = parseAssignmentOrCall(stmt, tokens);
		if (structured) {
			this.cursor.next();
			if (stmt.singleLineIfTail) {
				structured.singleLineIfTail = true;
			}
			return structured;
		}
		this.cursor.next();
		return makeStatement(this.source, stmt);
	}

	private parseInvalidNestedModuleBlockStatement(
		kind: 'type' | 'enum',
		stopClosers: readonly string[],
	): StatementNode {
		const head = this.cursor.next()!;
		const expected = kind === 'type' ? 'endtype' : 'endenum';
		let end = head.end;
		while (!this.cursor.atEnd()) {
			const stmt = this.cursor.peek()!;
			const closer = closerKind(stmt);
			if (closer === expected) {
				end = this.cursor.next()!.end;
				break;
			}
			if (closer && stopClosers.includes(closer)) {
				break;
			}
			if (
				isModuleLevelStarter(stmt) &&
				!(kind === 'type' && isTypeFieldStatement(stmt))
			) {
				break;
			}
			end = this.cursor.next()!.end;
		}
		return {
			kind: 'Statement',
			raw: this.source.slice(head.start, end),
			span: { start: head.start, end },
		};
	}

	private parseBlock(opener: BlockOpenerKind): BodyNode {
		const head = this.cursor.next()!;
		if (this.openStack.length >= 256) {
			return makeStatement(this.source, head);
		}
		const expected = blockCloser(opener);
		this.openStack.push(expected);
		const body: BodyNode[] = [];
		// `If` blocks additionally accumulate structured arms (If/ElseIf/Else) so
		// flow-sensitive analysis can reason per branch; the flat `body` is kept
		// for the generic body walkers and block-balance diagnostics.
		const branches: IfBranchBuilder[] | null =
			opener === 'if' ? [startIfBranch(this.source, 'if', head)] : null;
		let closed = false;
		let endStmt: LogicalStatement | undefined;
		// `Next i, j` closes two loops at once (MS-VBAL 5.4.2.3): the inner
		// block consumed the statement and left the outer names here, so this
		// block is closed by the same statement and takes the next name.
		let nextOverride: { name: string; span: Span } | undefined;
		while (true) {
			if (expected === 'next' && this.pendingNext) {
				nextOverride = this.pendingNext.names.shift();
				endStmt = this.pendingNext.stmt;
				if (this.pendingNext.names.length === 0) {
					this.pendingNext = undefined;
				}
				closed = true;
				break;
			}
			// Only the loop directly outside takes a leftover name; any other
			// parent drops it, so a stray `Next i, j` closes nothing later.
			this.pendingNext = undefined;
			if (this.cursor.atEnd()) {
				break;
			}
			const stmt = this.cursor.peek()!;
			if (isCommentLine(stmt)) {
				this.cursor.next();
				continue;
			}
			const ck = closerKind(stmt);
			if (ck === expected && this.restatesArmZeroCloser()) {
				// `End If` in the #Else arm of a chain whose #If arm already
				// closed this block (issue #130): the same closer, restated.
				this.cursor.next();
				const restated = makeStatement(this.source, stmt);
				body.push(restated);
				branches?.[branches.length - 1].body.push(restated);
				continue;
			}
			if (ck === expected) {
				endStmt = this.cursor.next();
				closed = true;
				if (expected === 'next') {
					const names = nextControlVariables(endStmt);
					nextOverride = names[0];
					if (names.length > 1) {
						this.pendingNext = { names: names.slice(1), stmt: endStmt! };
					}
				}
				break;
			}
			const nestedModuleBlock = nestedTypeOrEnumBlockKind(stmt);
			if (nestedModuleBlock) {
				const node = this.parseInvalidNestedModuleBlockStatement(nestedModuleBlock, [expected]);
				body.push(node);
				branches?.[branches.length - 1].body.push(node);
				continue;
			}
			if (isModuleLevelStarter(stmt)) {
				break;
			}
			if (branches) {
				const marker = ifBranchMarker(stmt);
				if (marker) {
					this.cursor.next();
					body.push(makeStatement(this.source, stmt)); // keep the header line in the flat body
					branches.push(startIfBranch(this.source, marker, stmt));
					continue;
				}
			}
			const item = this.parseBodyItem(stmt);
			if (item === undefined) {
				break;
			}
			body.push(item);
			branches?.[branches.length - 1].body.push(item);
		}
		this.openStack.pop();
		if (!closed) {
			this.diag(
				head,
				`Block is missing ${CLOSER_LABELS[expected]}.`,
				'error',
				'MS-VBAL 5.4',
			);
		}
		const span: Span = { start: head.start, end: (endStmt ?? head).end };
		if (opener === 'if') {
			return finishIfBlock(branches ?? [startIfBranch(this.source, 'if', head)], body, closed, span);
		}
		return makeBlockNode(this.source, opener, body, closed, span, head, endStmt, nextOverride);
	}

	private diag(
		at: LogicalStatement,
		message: string,
		severity: ParseSeverity,
		specRef?: string,
	): void {
		this.diagnostics.push({
			span: { start: at.start, end: at.end },
			message,
			severity,
			specRef,
		});
	}
}
