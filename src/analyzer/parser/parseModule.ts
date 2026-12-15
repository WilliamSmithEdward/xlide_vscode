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
	matchParenFrom,
	colonDirectiveStarts,
	misplacedDirectiveStarts,
	remDirectiveStarts,
	splitTopLevelTokenGroups,
	tokensWithoutLeadingLineNumber,
} from '../lexer/tokenHelpers';
import {
	AssignmentNode,
	AttributeNode,
	BodyNode,
	CallNode,
	ConditionalDirectiveNode,
	DeclareNode,
	DoBlockNode,
	EventNode,
	EnumMemberNode,
	EnumNode,
	ExprNode,
	ForBlockNode,
	IfBlockNode,
	IfBranchNode,
	IndexExpr,
	ModuleKind,
	ModuleMember,
	ModuleNode,
	OptionNode,
	ParameterNode,
	ParseDiagnostic,
	ParseSeverity,
	ProcedureHeader,
	ProcedureNode,
	ProcKind,
	SelectBlockNode,
	Span,
	StatementNode,
	TypeFieldNode,
	TypeNode,
	VariableDeclNode,
	VariableGroupNode,
	WhileBlockNode,
	WithBlockNode,
} from './nodes';
import { ExprParseResult, parseExpression, parseParenlessArguments } from './parseExpression';
import {
	codeTokens,
	isCommentLine,
	isThenOrElseKeywordAt,
	LogicalStatement,
	splitLogicalStatements,
	StatementCursor,
	tokenWord,
} from './parserState';
import { parseFixedLengthStringType } from './fixedLengthString';
import {
	isTypeDeclarationSuffix,
	typeNameForDeclarationSuffix,
} from './typeDeclarationSuffix';

interface DeclaredNameInfo {
	name: string;
	nameSpan?: Span;
	nextIndex: number;
	typeSuffix?: string;
	typeSuffixSpan?: Span;
}

/** Mutable accumulator for one If-block arm while its body is being parsed. */
interface IfBranchBuilder {
	branchKind: 'if' | 'elseif' | 'else';
	condition: ExprNode | null;
	conditionRaw?: string;
	conditionSpan?: Span;
	headerSpan: Span;
	body: BodyNode[];
}

/** Visibility / sharing modifiers that may lead a declaration (MS-VBAL 5.2.3). */
const LEADING_MODIFIERS = new Set(['public', 'private', 'friend', 'global', 'static']);

/** Parameter mechanism markers (MS-VBAL 5.3.1.x). */
const PARAM_MARKERS = new Set(['optional', 'byval', 'byref', 'paramarray']);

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
			moduleKind: this.detectModuleKind(members),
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
			return this.parseAttribute(this.cursor.next()!, tokens);
		}
		if (this.isConditionalDirective(tokens)) {
			return this.parseConditionalDirective(this.cursor.next()!, tokens);
		}

		const modIndex = this.leadingModifierCount(tokens);
		const head = tokenWord(tokens[modIndex]);

		switch (head) {
			case 'option':
				return this.parseOption(this.cursor.next()!, tokens);
			case 'declare':
				return this.parseDeclare(this.cursor.next()!, tokens, modIndex);
			case 'event':
				return this.parseEvent(this.cursor.next()!, tokens, modIndex);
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
				return this.makeStatement(this.cursor.next()!);
			case 'const':
				return this.parseVariableGroup(this.cursor.next()!, tokens, modIndex, true);
			case 'dim':
				return this.parseVariableGroup(this.cursor.next()!, tokens, modIndex, false);
			default:
				// "Public Foo As Long": a module variable declared with only a
				// visibility modifier and no Dim keyword (MS-VBAL 5.2.3).
				if (modIndex > 0 && tokens[modIndex] !== undefined) {
					return this.parseVariableGroup(this.cursor.next()!, tokens, modIndex, false);
				}
				return this.makeStatement(this.cursor.next()!);
		}
	}

	private isAttribute(tokens: VbaToken[]): boolean {
		return tokens.length >= 1 && tokenWord(tokens[0]) === 'attribute';
	}

	private parseAttribute(stmt: LogicalStatement, tokens: VbaToken[]): AttributeNode {
		const eqIndex = tokens.findIndex((t) => t.rawText === '=');
		const nameStart = tokens[1];
		const nameEndIndex = eqIndex > 1 ? eqIndex - 1 : tokens.length - 1;
		const nameEnd = nameEndIndex >= 1 ? tokens[nameEndIndex] : undefined;
		const name =
			nameStart && nameEnd
				? tokens
					.slice(1, eqIndex > 1 ? eqIndex : tokens.length)
					.map((t) => t.rawText)
					.join('')
				: '';
		const valueRaw =
			eqIndex >= 0 && eqIndex + 1 < tokens.length
				? this.source.slice(tokens[eqIndex + 1].start, tokens[tokens.length - 1].end)
				: '';
		return {
			kind: 'Attribute',
			name,
			nameSpan: nameStart && nameEnd
				? { start: nameStart.start, end: nameEnd.end }
				: { start: stmt.start, end: stmt.start },
			valueRaw,
			span: { start: stmt.start, end: stmt.end },
		};
	}

	private parseOption(stmt: LogicalStatement, tokens: VbaToken[]): OptionNode {
		const optionText = tokens
			.slice(1)
			.map((t) => t.canonicalText ?? t.rawText)
			.join(' ');
		return {
			kind: 'Option',
			optionText,
			span: { start: stmt.start, end: stmt.end },
		};
	}

	private parseDeclare(
		stmt: LogicalStatement,
		tokens: VbaToken[],
		modIndex: number,
	): DeclareNode {
		const visibility = modIndex > 0 ? this.canonical(tokens[0]) : undefined;
		// Declare [PtrSafe] (Sub | Function) name ...
		const kindIndex = tokens.findIndex(
			(t) => tokenWord(t) === 'sub' || tokenWord(t) === 'function',
		);
		const isFunction = kindIndex >= 0 && tokenWord(tokens[kindIndex]) === 'function';
		const nameToken = kindIndex >= 0 ? tokens[kindIndex + 1] : undefined;
		const nameIndex = nameToken ? kindIndex + 1 : -1;
		const declaredName: DeclaredNameInfo = isFunction && nameIndex >= 0
			? this.parseDeclaredName(tokens, nameIndex, true)
			: {
				name: nameToken ? this.stripBrackets(nameToken.rawText) : '',
				nameSpan: this.tokenSpan(nameToken),
				nextIndex: nameIndex + 1,
			};
		const ptrSafe = kindIndex >= 0 && tokens
			.slice(modIndex + 1, kindIndex)
			.some((t) => tokenWord(t) === 'ptrsafe');
		const libIndex = nameIndex >= 0
			? tokens.findIndex((t, idx) => idx >= declaredName.nextIndex && tokenWord(t) === 'lib')
			: -1;
		const aliasIndex = nameIndex >= 0
			? tokens.findIndex((t, idx) => idx >= declaredName.nextIndex && tokenWord(t) === 'alias')
			: -1;
		const libName = libIndex >= 0 ? this.stringLiteralText(tokens[libIndex + 1]) : undefined;
		const aliasName = aliasIndex >= 0 ? this.stringLiteralText(tokens[aliasIndex + 1]) : undefined;

		let params: ParameterNode[] = [];
		let afterParen = declaredName.nextIndex;
		const lparen = nameIndex >= 0
			? tokens.findIndex((t, idx) => idx > nameIndex && t.rawText === '(')
			: -1;
		if (lparen >= 0) {
			const parsed = this.parseParamList(tokens, lparen);
			params = parsed.params;
			afterParen = parsed.closeIndex + 1;
		}

		let returnType: string | undefined;
		let hasAsClause = false;
		if (isFunction && tokens[afterParen] && tokenWord(tokens[afterParen]) === 'as') {
			hasAsClause = true;
			returnType = this.captureType(tokens, afterParen + 1);
		} else {
			returnType = typeNameForDeclarationSuffix(declaredName.typeSuffix);
		}
		return {
			kind: 'Declare',
			name: declaredName.name,
			nameSpan: declaredName.nameSpan,
			typeSuffix: declaredName.typeSuffix,
			typeSuffixSpan: declaredName.typeSuffixSpan,
			hasAsClause,
			isFunction,
			visibility,
			ptrSafe,
			libName,
			aliasName,
			params,
			returnType,
			span: { start: stmt.start, end: stmt.end },
		};
	}

	private parseEvent(
		stmt: LogicalStatement,
		tokens: VbaToken[],
		modIndex: number,
	): EventNode {
		const visibility = modIndex > 0 ? this.canonical(tokens[0]) : undefined;
		const nameToken = tokens[modIndex + 1];
		const name = nameToken ? this.stripBrackets(nameToken.rawText) : '';
		let params: ParameterNode[] = [];
		const lparen = nameToken
			? tokens.findIndex((t, idx) => idx > modIndex + 1 && t.rawText === '(')
			: -1;
		if (lparen >= 0) {
			params = this.parseParamList(tokens, lparen).params;
		}
		return {
			kind: 'Event',
			name,
			nameSpan: this.tokenSpan(nameToken),
			visibility,
			params,
			span: { start: stmt.start, end: stmt.end },
		};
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
	private restatesArmZeroOpener(opener: 'if' | 'for' | 'foreach' | 'do' | 'while' | 'with' | 'select'): boolean {
		const top = this.directiveChains[this.directiveChains.length - 1];
		if (!top || top.arm === 0 || top.endHeight0 <= top.depthAtIf) {
			return false;
		}
		const height = this.openStack.length;
		return height === top.endHeight0 && this.openStack[height - 1] === this.blockCloser(opener);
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
					? this.tokenRangeRaw(tokens, eqIndex + 1, tokens.length)
					: {};
				return {
					...base,
					directiveKind: 'Const',
					name: nameToken ? this.stripBrackets(nameToken.rawText) : undefined,
					nameSpan: nameToken ? { start: nameToken.start, end: nameToken.end } : undefined,
					valueRaw: value.raw,
					valueSpan: value.span,
				};
			}
			case 'if': {
				const condition = this.directiveCondition(tokens, 2);
				return {
					...base,
					directiveKind: 'If',
					conditionRaw: condition.raw,
					conditionSpan: condition.span,
				};
			}
			case 'elseif': {
				const condition = this.directiveCondition(tokens, 2);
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
		const unknown = this.tokenRangeRaw(tokens, 1, tokens.length);
		return {
			...base,
			directiveKind: 'Unknown',
			conditionRaw: unknown.raw,
			conditionSpan: unknown.span,
		};
	}

	/**
	 * Conditional-compilation activity is tracked by source offset, so a `#If`
	 * left unclosed inside an Enum/Type body would leak its inactive state past
	 * the block's closing `End` into the rest of the module. Balance the block by
	 * appending synthetic `#End If` directives at the boundary offset, scoping the
	 * body's directives to the body. A well-formed (balanced) body is unchanged.
	 */
	private closeDanglingBlockDirectives(
		directives: ConditionalDirectiveNode[],
		boundaryOffset: number,
	): void {
		let depth = 0;
		for (const directive of directives) {
			if (directive.directiveKind === 'If') {
				depth++;
			} else if (directive.directiveKind === 'EndIf') {
				depth = Math.max(0, depth - 1);
			}
		}
		for (let i = 0; i < depth; i++) {
			directives.push({
				kind: 'ConditionalDirective',
				directiveKind: 'EndIf',
				span: { start: boundaryOffset, end: boundaryOffset },
			});
		}
	}

	private parseVariableGroup(
		stmt: LogicalStatement,
		tokens: VbaToken[],
		modIndex: number,
		isConst: boolean,
	): VariableGroupNode {
		// Skip modifiers and the Dim/Const keyword (if present) to reach the names.
		let i = modIndex;
		const head = tokenWord(tokens[i]);
		const modifier = modIndex > 0 ? this.canonical(tokens[0]) : head === 'dim' ? 'Dim' : '';
		if (head === 'dim' || head === 'const') {
			i++;
		}
		// `Dim Shared a As Long`, and Private, Public or Global Shared at module
		// level, compile, Shared a leftover of older Basic that changes
		// nothing; `Static Shared`, `Dim Shared As Long` and `Private Shared
		// WithEvents` are errors (measured in Excel 16.0).
		if (!isConst && ['Dim', 'Private', 'Public', 'Global'].includes(modifier) && tokenWord(tokens[i]) === 'shared'
			&& tokens[i + 1] && tokenWord(tokens[i + 1]) !== 'as' && tokenWord(tokens[i + 1]) !== 'withevents') {
			i++;
		}
		let withEvents = false;
		if (tokenWord(tokens[i]) === 'withevents') {
			withEvents = true;
			i++;
		}
		const declarations = this.parseDeclaratorList(tokens, i, isConst);
		return {
			kind: 'VariableGroup',
			modifier,
			isConst,
			withEvents,
			declarations,
			span: { start: stmt.start, end: stmt.end },
		};
	}

	/** Parse a comma-separated declarator list: name[()][As type][= value], ... */
	private parseDeclaratorList(
		tokens: VbaToken[],
		from: number,
		isConst: boolean,
	): VariableDeclNode[] {
		const groups = this.splitTopLevelCommas(tokens, from, tokens.length);
		const declarations: VariableDeclNode[] = [];
		for (const group of groups) {
			if (group.length === 0) {
				continue;
			}
			declarations.push(this.parseDeclarator(group, isConst));
		}
		return declarations;
	}

	private parseDeclarator(group: VbaToken[], isConst: boolean): VariableDeclNode {
		let i = 0;
		const declaredName = this.parseDeclaredName(group, i, true);
		const name = declaredName.name;
		i = declaredName.nextIndex;
		let isArray = false;
		let arrayBounds: string | undefined;
		if (group[i] && group[i].rawText === '(') {
			isArray = true;
			const close = this.matchParen(group, i);
			if (group[close]?.rawText === ')') {
				const bounds = this.source.slice(group[i].end, group[close].start).trim();
				arrayBounds = bounds || undefined;
			}
			i = close + 1;
		}
		let isNew = false;
		let asType: string | undefined;
		let fixedLength: string | undefined;
		let hasAsClause = false;
		if (group[i] && tokenWord(group[i]) === 'as') {
			hasAsClause = true;
			i++;
			if (group[i] && tokenWord(group[i]) === 'new') {
				isNew = true;
				i++;
			}
			const type = this.captureDeclarationType(group, i, isConst ? '=' : undefined);
			asType = type.asType;
			fixedLength = type.fixedLength;
		} else {
			asType = typeNameForDeclarationSuffix(declaredName.typeSuffix);
		}
		let defaultRaw: string | undefined;
		const eq = group.findIndex((t) => t.rawText === '=');
		if (eq >= 0 && eq + 1 < group.length) {
			defaultRaw = this.source.slice(group[eq + 1].start, group[group.length - 1].end);
		}
		const first = group[0];
		const last = group[group.length - 1];
		return {
			kind: 'VariableDecl',
			name,
			nameSpan: declaredName.nameSpan,
			typeSuffix: declaredName.typeSuffix,
			typeSuffixSpan: declaredName.typeSuffixSpan,
			hasAsClause,
			asType,
			fixedLength,
			defaultRaw,
			isArray,
			arrayBounds,
			isNew,
			span: { start: first.start, end: last.end },
		};
	}

	// -- Type / Enum -------------------------------------------------------

	private parseTypeBlock(modIndex: number): TypeNode {
		const head = this.cursor.next()!;
		const tokens = codeTokens(head);
		const visibility = modIndex > 0 ? this.canonical(tokens[0]) : undefined;
		const nameToken = tokens[modIndex + 1];
		const name = nameToken ? this.stripBrackets(nameToken.rawText) : '';
		const fields: TypeFieldNode[] = [];
		const directives: ConditionalDirectiveNode[] = [];
		let closed = false;
		let endStmt: LogicalStatement | undefined;
		while (!this.cursor.atEnd()) {
			const stmt = this.cursor.peek()!;
			if (this.closerKind(stmt) === 'endtype') {
				endStmt = this.cursor.next();
				closed = true;
				break;
			}
			if (this.isModuleLevelStarter(stmt) && !this.isTypeFieldStatement(stmt)) {
				break;
			}
			this.cursor.next();
			const ftokens = codeTokens(stmt);
			if (ftokens.length > 0) {
				if (this.isConditionalDirective(ftokens)) {
					directives.push(this.parseConditionalDirective(stmt, ftokens));
					continue;
				}
				fields.push(this.parseTypeField(stmt, ftokens));
			}
		}
		if (!closed) {
			this.diag(head, 'Type block is missing End Type.', 'error', 'MS-VBAL 5.2.3.3');
		} else if (endStmt) {
			this.closeDanglingBlockDirectives(directives, endStmt.start);
		}
		return {
			kind: 'Type',
			name,
			nameSpan: this.tokenSpan(nameToken),
			visibility,
			fields,
			...(directives.length > 0 ? { directives } : {}),
			closed,
			span: { start: head.start, end: (endStmt ?? head).end },
		};
	}

	private parseTypeField(stmt: LogicalStatement, tokens: VbaToken[]): TypeFieldNode {
		const declaredName = this.parseDeclaredName(tokens, 0, true);
		const name = declaredName.name;
		let i = declaredName.nextIndex;
		let isArray = false;
		let arrayBounds: string | undefined;
		if (tokens[i] && tokens[i].rawText === '(') {
			isArray = true;
			const close = this.matchParen(tokens, i);
			if (tokens[close]?.rawText === ')') {
				const bounds = this.source.slice(tokens[i].end, tokens[close].start).trim();
				arrayBounds = bounds || undefined;
			}
			i = close + 1;
		}
		let asType: string | undefined;
		let fixedLength: string | undefined;
		let hasAsClause = false;
		if (tokens[i] && tokenWord(tokens[i]) === 'as') {
			hasAsClause = true;
			const type = this.captureDeclarationType(tokens, i + 1);
			asType = type.asType;
			fixedLength = type.fixedLength;
		} else {
			asType = typeNameForDeclarationSuffix(declaredName.typeSuffix);
		}
		return {
			kind: 'TypeField',
			name,
			nameSpan: declaredName.nameSpan,
			typeSuffix: declaredName.typeSuffix,
			typeSuffixSpan: declaredName.typeSuffixSpan,
			hasAsClause,
			asType,
			fixedLength,
			isArray,
			...(arrayBounds ? { arrayBounds } : {}),
			span: { start: stmt.start, end: stmt.end },
		};
	}

	private isTypeFieldStatement(stmt: LogicalStatement): boolean {
		const tokens = codeTokens(stmt);
		if (tokens.length === 0) {
			return false;
		}
		const first = tokenWord(tokens[0]);
		if (first === 'type' && tokenWord(tokens[1]) === 'as') {
			return true;
		}
		return tokens.some((token, index) => index > 0 && tokenWord(token) === 'as');
	}

	private parseEnumBlock(modIndex: number): EnumNode {
		const head = this.cursor.next()!;
		const tokens = codeTokens(head);
		const visibility = modIndex > 0 ? this.canonical(tokens[0]) : undefined;
		const nameToken = tokens[modIndex + 1];
		const name = nameToken ? this.stripBrackets(nameToken.rawText) : '';
		const members: EnumMemberNode[] = [];
		const directives: ConditionalDirectiveNode[] = [];
		let closed = false;
		let endStmt: LogicalStatement | undefined;
		while (!this.cursor.atEnd()) {
			const stmt = this.cursor.peek()!;
			if (this.closerKind(stmt) === 'endenum') {
				endStmt = this.cursor.next();
				closed = true;
				break;
			}
			if (this.isModuleLevelStarter(stmt)) {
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
					name: this.stripBrackets(mtokens[0].rawText),
					nameSpan: this.tokenSpan(mtokens[0]),
					valueRaw,
					span: { start: stmt.start, end: stmt.end },
				});
			}
		}
		if (!closed) {
			this.diag(head, 'Enum block is missing End Enum.', 'error', 'MS-VBAL 5.2.3.4');
		} else if (endStmt) {
			this.closeDanglingBlockDirectives(directives, endStmt.start);
		}
		return {
			kind: 'Enum',
			name,
			nameSpan: this.tokenSpan(nameToken),
			visibility,
			members,
			...(directives.length > 0 ? { directives } : {}),
			closed,
			span: { start: head.start, end: (endStmt ?? head).end },
		};
	}

	// -- Procedures --------------------------------------------------------

	/** A procedure's header line: its kind, its name and the signature it declares. */
	private parseProcedureHeader(head: LogicalStatement): ProcedureHeader & { procKind: ProcKind; name: string } {
		const tokens = codeTokens(head);
		const modIndex = this.leadingModifierCount(tokens);
		const modifiers = tokens.slice(0, modIndex).map((t) => this.canonical(t));

		let i = modIndex;
		const headWord = tokenWord(tokens[i]);
		let procKind: ProcKind;
		if (headWord === 'property') {
			i++;
			const accessor = tokenWord(tokens[i]);
			procKind =
				accessor === 'get'
					? 'PropertyGet'
					: accessor === 'set'
						? 'PropertySet'
						: 'PropertyLet';
			i++;
		} else if (headWord === 'function') {
			procKind = 'Function';
			i++;
		} else {
			procKind = 'Sub';
			i++;
		}

		const declaredName = this.parseDeclaredName(
			tokens,
			i,
			procKind === 'Function' || procKind === 'PropertyGet',
		);
		i = declaredName.nextIndex;

		let params: ParameterNode[] = [];
		let afterParen = i;
		if (tokens[i] && tokens[i].rawText === '(') {
			const parsed = this.parseParamList(tokens, i);
			params = parsed.params;
			afterParen = parsed.closeIndex + 1;
		}

		let returnType: string | undefined;
		let hasAsClause = false;
		if (tokens[afterParen] && tokenWord(tokens[afterParen]) === 'as') {
			hasAsClause = true;
			returnType = this.captureType(tokens, afterParen + 1);
		} else {
			returnType = typeNameForDeclarationSuffix(declaredName.typeSuffix);
		}
		return {
			procKind,
			name: declaredName.name,
			span: { start: head.start, end: head.end },
			nameSpan: declaredName.nameSpan,
			typeSuffix: declaredName.typeSuffix,
			typeSuffixSpan: declaredName.typeSuffixSpan,
			hasAsClause,
			modifiers,
			params,
			returnType,
		};
	}

	private parseProcedure(): ProcedureNode {
		const head = this.cursor.next()!;
		const header = this.parseProcedureHeader(head);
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
			const ck = this.closerKind(stmt);
			if (ck !== undefined && PROCEDURE_CLOSERS.has(ck)) {
				endStmt = this.cursor.next();
				closed = true;
				break;
			}
			const stmtTokens = codeTokens(stmt);
			if (this.isAttribute(stmtTokens)) {
				if (this.isExportedProcedureAttribute(stmt, stmtTokens, name, body.length === 0 && !sawComment)) {
					attributes.push(this.parseAttribute(this.cursor.next()!, stmtTokens));
					continue;
				}
				const item = this.parseBodyItem(stmt);
				if (item === undefined) {
					break;
				}
				body.push(item);
				continue;
			}
			const nestedModuleBlock = this.nestedTypeOrEnumBlockKind(stmt);
			if (nestedModuleBlock) {
				body.push(this.parseInvalidNestedModuleBlockStatement(nestedModuleBlock, [expected]));
				continue;
			}
			// Recovery: a new module-level construct means the End was forgotten.
			if (this.isModuleLevelStarter(stmt)) {
				if (
					sawConditionalDirective &&
					this.isAlternativeProcedureHeader(stmt, procKind, name)
				) {
					const { procKind: _kind, name: _name, ...alternative } = this.parseProcedureHeader(this.cursor.next()!);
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

	private isAlternativeProcedureHeader(
		stmt: LogicalStatement,
		currentKind: ProcKind,
		currentName: string,
	): boolean {
		const tokens = codeTokens(stmt);
		const modIndex = this.leadingModifierCount(tokens);
		let i = modIndex;
		const headWord = tokenWord(tokens[i]);
		let kind: ProcKind | undefined;
		if (headWord === 'property') {
			i++;
			const accessor = tokenWord(tokens[i]);
			kind =
				accessor === 'get'
					? 'PropertyGet'
					: accessor === 'set'
						? 'PropertySet'
						: accessor === 'let'
							? 'PropertyLet'
							: undefined;
			i++;
		} else if (headWord === 'function') {
			kind = 'Function';
			i++;
		} else if (headWord === 'sub') {
			kind = 'Sub';
			i++;
		}
		const nameToken = tokens[i];
		const name = nameToken ? this.stripBrackets(nameToken.rawText) : '';
		return kind === currentKind && name.toLowerCase() === currentName.toLowerCase();
	}

	private parseParamList(
		tokens: VbaToken[],
		lparen: number,
	): { params: ParameterNode[]; closeIndex: number } {
		const closeIndex = this.matchParen(tokens, lparen);
		const groups = this.splitTopLevelCommas(tokens, lparen + 1, closeIndex);
		const params = groups
			.filter((g) => g.length > 0)
			.map((g) => this.parseParam(g));
		return { params, closeIndex };
	}

	private parseParam(group: VbaToken[]): ParameterNode {
		let i = 0;
		let optional = false;
		let byVal = false;
		let byRef = false;
		let paramArray = false;
		while (group[i] && PARAM_MARKERS.has(tokenWord(group[i]))) {
			switch (tokenWord(group[i])) {
				case 'optional':
					optional = true;
					break;
				case 'byval':
					byVal = true;
					break;
				case 'byref':
					byRef = true;
					break;
				case 'paramarray':
					paramArray = true;
					break;
			}
			i++;
		}
		const declaredName = this.parseDeclaredName(group, i, true);
		const name = declaredName.name;
		i = declaredName.nextIndex;
		let isArray = false;
		if (group[i] && group[i].rawText === '(') {
			isArray = true;
			i = this.skipParens(group, i);
		}
		let asType: string | undefined;
		let hasAsClause = false;
		if (group[i] && tokenWord(group[i]) === 'as') {
			hasAsClause = true;
			i++;
			asType = this.captureType(group, i, '=');
		} else {
			asType = typeNameForDeclarationSuffix(declaredName.typeSuffix);
		}
		let defaultRaw: string | undefined;
		const eq = group.findIndex((t) => t.rawText === '=');
		if (eq >= 0 && eq + 1 < group.length) {
			defaultRaw = this.source.slice(group[eq + 1].start, group[group.length - 1].end);
		}
		const first = group[0];
		const last = group[group.length - 1];
		return {
			kind: 'Parameter',
			name,
			nameSpan: declaredName.nameSpan,
			typeSuffix: declaredName.typeSuffix,
			typeSuffixSpan: declaredName.typeSuffixSpan,
			hasAsClause,
			optional,
			byVal,
			byRef,
			paramArray,
			asType,
			isArray,
			defaultRaw,
			span: { start: first.start, end: last.end },
		};
	}

	// -- Procedure body items / block statements ---------------------------

	/** Parse one statement inside a procedure/block body. */
	private parseBodyItem(stmt: LogicalStatement): BodyNode | undefined {
		const ck = this.closerKind(stmt);
		if (ck && this.restatesArmZeroCloser()) {
			// The closer arm 0 of the enclosing #If chain already used, written
			// again in this arm (issue #130): not a stray closer.
			this.cursor.next();
			return this.makeStatement(stmt);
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
			return this.makeStatement(stmt);
		}
		const opener = this.openerKind(stmt);
		if (opener && this.restatesArmZeroOpener(opener)) {
			// `If n = 2 Then` in the #Else arm of a chain whose #If arm opened
			// this block (issue #130): the same header, restated; the body that
			// follows belongs to the block arm 0 opened.
			this.cursor.next();
			return this.makeStatement(stmt);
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
			return this.parseVariableGroup(stmt, tokens, modIndex, head === 'const');
		}
		const structured = this.parseAssignmentOrCall(stmt, tokens);
		if (structured) {
			this.cursor.next();
			if (stmt.singleLineIfTail) {
				structured.singleLineIfTail = true;
			}
			return structured;
		}
		this.cursor.next();
		return this.makeStatement(stmt);
	}

	/**
	 * Recognises a body statement as a structured assignment or call (MS-VBAL
	 * §5.4.3 / §5.4.2) using the §5.6 expression parser. Returns undefined to
	 * fall back to a raw StatementNode whenever the statement is not a clean,
	 * fully-modeled assignment/call - preserving every existing rule's input.
	 * `tokens` is the line-number-stripped code-token slice; the returned node's
	 * span covers the whole logical statement (parity with makeStatement).
	 */
	private parseAssignmentOrCall(
		stmt: LogicalStatement,
		tokens: VbaToken[],
	): AssignmentNode | CallNode | undefined {
		if (tokens.length === 0) {
			return undefined;
		}
		const span: Span = { start: stmt.start, end: stmt.end };

		// Optional leading Set / Let selects the assignment form.
		let lhsStart = 0;
		let isSet = false;
		let isLet = false;
		const head = tokenWord(tokens[0]);
		if (head === 'set') {
			isSet = true;
			lhsStart = 1;
		} else if (head === 'let') {
			isLet = true;
			lhsStart = 1;
		}

		// Assignment first: any top-level '=' is the assignment operator (never a
		// comparison, which only appears at paren depth > 0 or as <= >= <> :=).
		const eqIndex = topLevelEqualsIndex(tokens, lhsStart);
		if (eqIndex >= 0) {
			// Mid(...) = / Mid$(...) = is a dedicated statement form, not [Let] lhs = rhs.
			if (isMidStatementTarget(tokens, lhsStart)) {
				return undefined;
			}
			const lhs = parseExpression(tokens, lhsStart, eqIndex);
			if (!fullyConsumed(lhs, eqIndex)) {
				return undefined;
			}
			const rhs = parseExpression(tokens, eqIndex + 1, tokens.length);
			if (!fullyConsumed(rhs, tokens.length)) {
				return undefined;
			}
			return { kind: 'Assignment', isSet, isLet, lhs: lhs.expr, rhs: rhs.expr, span };
		}

		// A leading Set/Let with no '=' is a malformed assignment - leave it raw.
		if (lhsStart !== 0) {
			return undefined;
		}
		return this.parseCallStatement(tokens, span);
	}

	/** Recognises an explicit `Call` or implicit call statement (MS-VBAL §5.4.2). */
	private parseCallStatement(tokens: VbaToken[], span: Span): CallNode | undefined {
		let calleeStart = 0;
		let hasCallKeyword = false;
		if (tokenWord(tokens[0]) === 'call') {
			hasCallKeyword = true;
			calleeStart = 1;
		}
		const parsed = parseExpression(tokens, calleeStart, tokens.length);
		if (!parsed.expr || parsed.diagnostics.length > 0) {
			// Null or malformed (the expression parser reported an error) - leave raw.
			return undefined;
		}

		if (parsed.endIndex === tokens.length) {
			// The whole remainder is one expression.
			if (parsed.expr.exprKind === 'IndexExpr') {
				const idx = parsed.expr as IndexExpr;
				return { kind: 'Call', hasCallKeyword, callee: idx.callee, args: idx.args, span };
			}
			if (hasCallKeyword) {
				// `Call Foo` with no argument list.
				return { kind: 'Call', hasCallKeyword: true, callee: parsed.expr, args: [], span };
			}
			// A bare identifier / member chain with no args is ambiguous (a call
			// with no parens vs. a split-off label) - keep it raw.
			return undefined;
		}

		// Trailing tokens after the callee: parenless argument list (implicit only).
		if (hasCallKeyword) {
			// `Call Foo 1, 2` is the call-requires-parens error shape - leave raw.
			return undefined;
		}
		const args = parseParenlessArguments(tokens, parsed.endIndex, tokens.length);
		if (!args) {
			return undefined; // bang access or other unmodeled / malformed shape - leave raw
		}
		return { kind: 'Call', hasCallKeyword: false, callee: parsed.expr, args, span };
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
			const closer = this.closerKind(stmt);
			if (closer === expected) {
				end = this.cursor.next()!.end;
				break;
			}
			if (closer && stopClosers.includes(closer)) {
				break;
			}
			if (
				this.isModuleLevelStarter(stmt) &&
				!(kind === 'type' && this.isTypeFieldStatement(stmt))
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

	private parseBlock(
		opener: 'if' | 'for' | 'foreach' | 'do' | 'while' | 'with' | 'select',
	): BodyNode {
		const head = this.cursor.next()!;
		if (this.openStack.length >= 256) {
			return this.makeStatement(head);
		}
		const expected = this.blockCloser(opener);
		this.openStack.push(expected);
		const body: BodyNode[] = [];
		// `If` blocks additionally accumulate structured arms (If/ElseIf/Else) so
		// flow-sensitive analysis can reason per branch; the flat `body` is kept
		// for the generic body walkers and block-balance diagnostics.
		const branches: IfBranchBuilder[] | null =
			opener === 'if' ? [this.startIfBranch('if', head)] : null;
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
			const ck = this.closerKind(stmt);
			if (ck === expected && this.restatesArmZeroCloser()) {
				// `End If` in the #Else arm of a chain whose #If arm already
				// closed this block (issue #130): the same closer, restated.
				this.cursor.next();
				const restated = this.makeStatement(stmt);
				body.push(restated);
				branches?.[branches.length - 1].body.push(restated);
				continue;
			}
			if (ck === expected) {
				endStmt = this.cursor.next();
				closed = true;
				if (expected === 'next') {
					const names = this.nextControlVariables(endStmt);
					nextOverride = names[0];
					if (names.length > 1) {
						this.pendingNext = { names: names.slice(1), stmt: endStmt! };
					}
				}
				break;
			}
			const nestedModuleBlock = this.nestedTypeOrEnumBlockKind(stmt);
			if (nestedModuleBlock) {
				const node = this.parseInvalidNestedModuleBlockStatement(nestedModuleBlock, [expected]);
				body.push(node);
				branches?.[branches.length - 1].body.push(node);
				continue;
			}
			if (this.isModuleLevelStarter(stmt)) {
				break;
			}
			if (branches) {
				const marker = this.ifBranchMarker(stmt);
				if (marker) {
					this.cursor.next();
					body.push(this.makeStatement(stmt)); // keep the header line in the flat body
					branches.push(this.startIfBranch(marker, stmt));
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
			return this.finishIfBlock(branches ?? [this.startIfBranch('if', head)], body, closed, span);
		}
		return this.makeBlockNode(opener, body, closed, span, head, endStmt, nextOverride);
	}

	private makeBlockNode(
		opener: 'for' | 'foreach' | 'do' | 'while' | 'with' | 'select',
		body: BodyNode[],
		closed: boolean,
		span: Span,
		head: LogicalStatement,
		endStmt: LogicalStatement | undefined,
		nextOverride?: { name: string; span: Span },
	): BodyNode {
		switch (opener) {
			case 'for':
			case 'foreach': {
				const control = this.forControlVariable(opener, head);
				const source = opener === 'foreach' ? this.forEachSourceExpression(head) : undefined;
				const bounds = opener === 'for' && control ? forBoundExpressions(head) : [];
				const next = nextOverride ?? this.nextControlVariable(endStmt);
				return {
					kind: 'ForBlock',
					each: opener === 'foreach',
					...(control ? {
						controlVariable: control.name,
						controlVariableSpan: control.span,
					} : {}),
					...(source ? {
						sourceExpression: source.raw,
						sourceExpressionSpan: source.span,
					} : {}),
					...(bounds.length > 0 ? { boundExpressions: bounds } : {}),
					...(next ? {
						nextVariable: next.name,
						nextVariableSpan: next.span,
					} : {}),
					body,
					closed,
					span,
				} satisfies ForBlockNode;
			}
			case 'do':
				return { kind: 'DoBlock', body, closed, span } satisfies DoBlockNode;
			case 'while':
				return { kind: 'WhileBlock', body, closed, span } satisfies WhileBlockNode;
			case 'with':
				return { kind: 'WithBlock', body, closed, span } satisfies WithBlockNode;
			case 'select':
				return { kind: 'SelectBlock', body, closed, span } satisfies SelectBlockNode;
		}
	}

	/**
	 * Detects an `ElseIf`/`Else` arm header at the start of an `If` block body.
	 * Returns the arm kind, or undefined for an ordinary statement.
	 */
	private ifBranchMarker(stmt: LogicalStatement): 'elseif' | 'else' | undefined {
		const tokens = codeTokensAfterLineNumber(stmt);
		const head = tokenWord(tokens[0]);
		if (head === 'elseif') {
			return 'elseif';
		}
		// `Else If` (two tokens) is the same arm as `ElseIf`; a bare `Else` is the else arm.
		if (head === 'else') {
			return tokenWord(tokens[1]) === 'if' ? 'elseif' : 'else';
		}
		return undefined;
	}

	/** Begins an If-block arm, parsing the `If`/`ElseIf` entry condition. */
	private startIfBranch(
		branchKind: 'if' | 'elseif' | 'else',
		stmt: LogicalStatement,
	): IfBranchBuilder {
		const headerSpan: Span = { start: stmt.start, end: stmt.end };
		if (branchKind === 'else') {
			return { branchKind, condition: null, headerSpan, body: [] };
		}
		const cond = this.parseThenCondition(stmt, branchKind);
		return { branchKind, ...cond, headerSpan, body: [] };
	}

	/**
	 * Parses the condition between the `If`/`ElseIf` keyword(s) and the trailing
	 * `Then`. `condition` is set only when the expression parses cleanly and fully;
	 * `conditionRaw`/`conditionSpan` always reflect the source when present.
	 */
	private parseThenCondition(
		stmt: LogicalStatement,
		branchKind: 'if' | 'elseif',
	): { condition: ExprNode | null; conditionRaw?: string; conditionSpan?: Span } {
		const tokens = codeTokensAfterLineNumber(stmt);
		// `If`/`ElseIf` is one token; `Else If` is two. Condition starts after them.
		const condStart = branchKind === 'elseif' && tokenWord(tokens[0]) === 'else' ? 2 : 1;
		let thenIndex = -1;
		for (let i = tokens.length - 1; i >= condStart; i--) {
			if (tokens[i].kind === 'keyword' && isThenOrElseKeywordAt(tokens, i, 'then')) {
				thenIndex = i;
				break;
			}
		}
		const condEnd = thenIndex >= 0 ? thenIndex : tokens.length;
		if (condEnd <= condStart) {
			return { condition: null };
		}
		const result = parseExpression(tokens, condStart, condEnd);
		const conditionSpan: Span = { start: tokens[condStart].start, end: tokens[condEnd - 1].end };
		return {
			condition: fullyConsumed(result, condEnd) ? result.expr : null,
			conditionRaw: this.source.slice(conditionSpan.start, conditionSpan.end),
			conditionSpan,
		};
	}

	/** Finalizes If-block arms, computing each arm's span up to the next arm/End If. */
	private finishIfBlock(
		builders: IfBranchBuilder[],
		body: BodyNode[],
		closed: boolean,
		span: Span,
	): IfBlockNode {
		const branches: IfBranchNode[] = builders.map((builder, i) => {
			const end = builders[i + 1]?.headerSpan.start ?? span.end;
			return {
				kind: 'IfBranch',
				branchKind: builder.branchKind,
				condition: builder.condition,
				...(builder.conditionRaw !== undefined ? { conditionRaw: builder.conditionRaw } : {}),
				...(builder.conditionSpan ? { conditionSpan: builder.conditionSpan } : {}),
				body: builder.body,
				headerSpan: builder.headerSpan,
				span: { start: builder.headerSpan.start, end },
			} satisfies IfBranchNode;
		});
		return { kind: 'IfBlock', branches, body, closed, span };
	}

	private forControlVariable(
		opener: 'for' | 'foreach',
		stmt: LogicalStatement,
	): { name: string; span: Span } | undefined {
		const tokens = codeTokensAfterLineNumber(stmt);
		const index = opener === 'foreach' ? 2 : 1;
		const nameToken = tokens[index];
		const name = this.simpleNameFromToken(nameToken);
		if (!name) {
			return undefined;
		}
		// Optional adjacent type-declaration suffix: `For i% = 1 To 10`.
		const maybeSuffix = tokens[index + 1];
		const afterIndex = maybeSuffix && maybeSuffix.start === nameToken.end && /^[$%&!#@^]$/.test(maybeSuffix.rawText)
			? index + 2
			: index + 1;
		if (opener === 'foreach') {
			if (tokenWord(tokens[afterIndex]) !== 'in') {
				return undefined;
			}
		} else if (tokens[afterIndex]?.rawText !== '=') {
			return undefined;
		}
		return { name, span: { start: nameToken.start, end: nameToken.end } };
	}

	private forEachSourceExpression(
		stmt: LogicalStatement,
	): { raw: string; span: Span } | undefined {
		const tokens = codeTokensAfterLineNumber(stmt);
		const inIndex = tokenWord(tokens[3]) === 'in' ? 3 : -1;
		if (inIndex < 0 || inIndex + 1 >= tokens.length) {
			return undefined;
		}
		const first = tokens[inIndex + 1];
		const last = tokens[tokens.length - 1];
		return {
			raw: this.source.slice(first.start, last.end),
			span: { start: first.start, end: last.end },
		};
	}

	/** Every name a `Next a, b` lists, innermost loop first; empty for a bare `Next`. */
	private nextControlVariables(stmt: LogicalStatement | undefined): { name: string; span: Span }[] {
		if (!stmt) {
			return [];
		}
		const tokens = codeTokensAfterLineNumber(stmt);
		if (tokenWord(tokens[0]) !== 'next') {
			return [];
		}
		const out: { name: string; span: Span }[] = [];
		let i = 1;
		while (i < tokens.length) {
			const nameToken = tokens[i];
			const name = this.simpleNameFromToken(nameToken);
			if (!name) {
				return [];
			}
			let next = i + 1;
			if (tokens[next] && tokens[next].start === nameToken.end && /^[$%&!#@^]$/.test(tokens[next].rawText)) {
				next++;
			}
			if (tokens[next] && tokens[next].rawText !== ',') {
				return [];
			}
			out.push({ name, span: { start: nameToken.start, end: nameToken.end } });
			i = next + 1;
		}
		return out;
	}

	private nextControlVariable(
		stmt: LogicalStatement | undefined,
	): { name: string; span: Span } | undefined {
		if (!stmt) {
			return undefined;
		}
		const tokens = codeTokensAfterLineNumber(stmt);
		if (tokenWord(tokens[0]) !== 'next' || tokens.length !== 2) {
			return undefined;
		}
		const nameToken = tokens[1];
		const name = this.simpleNameFromToken(nameToken);
		return name ? { name, span: { start: nameToken.start, end: nameToken.end } } : undefined;
	}

	private simpleNameFromToken(token: VbaToken | undefined): string | undefined {
		if (!token) {
			return undefined;
		}
		if (token.kind === 'identifier' || token.kind === 'keyword') {
			return token.rawText;
		}
		if (token.kind === 'bracketedIdentifier') {
			return this.stripBrackets(token.rawText);
		}
		return undefined;
	}

	private blockCloser(
		opener: 'if' | 'for' | 'foreach' | 'do' | 'while' | 'with' | 'select',
	): string {
		switch (opener) {
			case 'if':
				return 'endif';
			case 'for':
			case 'foreach':
				return 'next';
			case 'do':
				return 'loop';
			case 'while':
				return 'wend';
			case 'with':
				return 'endwith';
			case 'select':
				return 'endselect';
		}
	}

	/** Detect a block-opening statement (MS-VBAL 5.4). */
	private openerKind(
		stmt: LogicalStatement,
	): 'if' | 'for' | 'foreach' | 'do' | 'while' | 'with' | 'select' | undefined {
		const tokens = codeTokensAfterLineNumber(stmt);
		const w0 = tokenWord(tokens[0]);
		switch (w0) {
			case 'if': {
				// Multi-line If only when "Then" ends the line (MS-VBAL 5.4.2.8).
				// A single-line "If x Then stmt" is not a block, and neither is
				// "If x Then:", whose colon opens its statement list (MS-VBAL
				// 5.4.2.9, issue #84). `d.Then` ends in a member (issue #1496).
				return isThenOrElseKeywordAt(tokens, tokens.length - 1, 'then') && !stmt.endedByColon ? 'if' : undefined;
			}
			case 'for':
				return tokenWord(tokens[1]) === 'each' ? 'foreach' : 'for';
			case 'do':
				return 'do';
			case 'while':
				return 'while';
			case 'with':
				return 'with';
			case 'select':
				return tokenWord(tokens[1]) === 'case' ? 'select' : undefined;
			default:
				return undefined;
		}
	}

	/** Detect a block-closing statement and return its expected-closer tag. */
	private closerKind(stmt: LogicalStatement): string | undefined {
		const tokens = codeTokensAfterLineNumber(stmt);
		const w0 = tokenWord(tokens[0]);
		if (w0 === 'next') {
			return 'next';
		}
		if (w0 === 'loop') {
			return 'loop';
		}
		if (w0 === 'wend') {
			return 'wend';
		}
		if (w0 === 'endif') {
			// MS-VBAL 5.4.2.8 closes a block If with `End If` or the one word
			// `EndIf`, which the VBE stores as `End If` (issue #88).
			return 'endif';
		}
		if (w0 === 'end') {
			// "End" alone (MS-VBAL 5.4.7) is a statement, not a block closer.
			const w1 = tokenWord(tokens[1]);
			switch (w1) {
				case 'if':
					return 'endif';
				case 'with':
					return 'endwith';
				case 'select':
					return 'endselect';
				case 'sub':
					return 'endsub';
				case 'function':
					return 'endfunction';
				case 'property':
					return 'endproperty';
				case 'type':
					return 'endtype';
				case 'enum':
					return 'endenum';
				default:
					return undefined;
			}
		}
		return undefined;
	}

	/** A statement that should only appear at module level (recovery boundary). */
	private nestedTypeOrEnumBlockKind(stmt: LogicalStatement): 'type' | 'enum' | undefined {
		const tokens = codeTokensAfterLineNumber(stmt);
		const modIndex = this.leadingModifierCount(tokens);
		const head = tokenWord(tokens[modIndex]);
		return head === 'type' || head === 'enum' ? head : undefined;
	}

	private isModuleLevelStarter(stmt: LogicalStatement): boolean {
		const tokens = codeTokens(stmt);
		const modIndex = this.leadingModifierCount(tokens);
		const head = tokenWord(tokens[modIndex]);
		switch (head) {
			case 'sub':
			case 'function':
			case 'type':
			case 'enum':
			case 'declare':
				return true;
			case 'property':
				// `Property = 1` inside a procedure assigns a variable named
				// Property; only `Property Get|Let|Set` starts a header (issue #98).
				return isPropertyHeader(tokens, modIndex);
			default:
				return tokenWord(tokens[0]) === 'attribute';
		}
	}

	private isExportedProcedureAttribute(
		stmt: LogicalStatement,
		tokens: VbaToken[],
		procedureName: string,
		inMemberMetadataSlot: boolean,
	): boolean {
		if (!this.startsAtPhysicalLineStart(stmt)) {
			return false;
		}
		if (!inMemberMetadataSlot) {
			return false;
		}
		const eqIndex = tokens.findIndex((t) => t.rawText === '=');
		if (eqIndex <= 1) {
			return false;
		}
		const attrName = tokens
			.slice(1, eqIndex)
			.map((token) => token.rawText)
			.join('');
		const dot = attrName.indexOf('.');
		if (dot <= 0) {
			return false;
		}
		const target = this.stripBrackets(attrName.slice(0, dot));
		const memberAttributeName = attrName.slice(dot + 1);
		// A shortcut key is a dotted name: Excel exports
		// `Attribute Name.VB_ProcData.VB_Invoke_Func = "k\n14"` (issue #186).
		return (
			target.toLowerCase() === procedureName.toLowerCase() &&
			/^VB_[A-Za-z0-9_]+(?:\.VB_[A-Za-z0-9_]+)*$/i.test(memberAttributeName)
		);
	}

	private startsAtPhysicalLineStart(stmt: LogicalStatement): boolean {
		const previousNewline = Math.max(
			this.source.lastIndexOf('\n', stmt.start - 1),
			this.source.lastIndexOf('\r', stmt.start - 1),
		);
		return stmt.start === previousNewline + 1;
	}

	// -- Token helpers -----------------------------------------------------

	private leadingModifierCount(tokens: VbaToken[]): number {
		let i = 0;
		while (tokens[i] && LEADING_MODIFIERS.has(tokenWord(tokens[i]))) {
			i++;
		}
		return i;
	}

	/** Split tokens[from, to) into comma-separated groups at paren depth 0. */
	private splitTopLevelCommas(tokens: VbaToken[], from: number, to: number): VbaToken[][] {
		return splitTopLevelTokenGroups(tokens, from, ',', to);
	}

	private directiveCondition(
		tokens: VbaToken[],
		from: number,
	): { raw?: string; span?: Span } {
		const to = tokenWord(tokens[tokens.length - 1]) === 'then'
			? tokens.length - 1
			: tokens.length;
		return this.tokenRangeRaw(tokens, from, to);
	}

	private tokenRangeRaw(
		tokens: VbaToken[],
		from: number,
		to: number,
	): { raw?: string; span?: Span } {
		if (from < 0 || from >= to || from >= tokens.length) {
			return {};
		}
		const startToken = tokens[from];
		const endToken = tokens[Math.min(to, tokens.length) - 1];
		if (!startToken || !endToken) {
			return {};
		}
		return {
			raw: this.source.slice(startToken.start, endToken.end),
			span: { start: startToken.start, end: endToken.end },
		};
	}

	/** Index of the matching ')', or the last token when unmatched. */
	private matchParen(tokens: VbaToken[], lparen: number): number {
		const close = matchParenFrom(tokens, lparen);
		return close >= 0 ? close : tokens.length - 1;
	}

	/** Index just past a parenthesized group starting at index i (on '('). */
	private skipParens(tokens: VbaToken[], i: number): number {
		return this.matchParen(tokens, i) + 1;
	}

	/** Capture a type expression starting at index i up to a terminator. */
	private captureType(tokens: VbaToken[], i: number, stopRaw?: string): string | undefined {
		if (!tokens[i]) {
			return undefined;
		}
		let depth = 0;
		let last = i;
		for (let j = i; j < tokens.length; j++) {
			const t = tokens[j];
			if (t.rawText === '(') {
				depth++;
			} else if (t.rawText === ')') {
				if (depth === 0) {
					break;
				}
				depth--;
			}
			if (depth === 0 && (t.rawText === ',' || (stopRaw && t.rawText === stopRaw))) {
				break;
			}
			last = j;
		}
		return this.source.slice(tokens[i].start, tokens[last].end);
	}

	private captureDeclarationType(
		tokens: VbaToken[],
		i: number,
		stopRaw?: string,
	): { asType?: string; fixedLength?: string } {
		const fixed = parseFixedLengthStringType(tokens, i);
		if (fixed) {
			return {
				asType: this.source.slice(tokens[i].start, tokens[i].end),
				fixedLength: this.source.slice(
					tokens[fixed.lengthIndex].start,
					tokens[fixed.lengthIndex].end,
				),
			};
		}
		return { asType: this.captureType(tokens, i, stopRaw) };
	}

	private canonical(token: VbaToken | undefined): string {
		if (!token) {
			return '';
		}
		return token.canonicalText ?? token.rawText;
	}

	private parseDeclaredName(
		tokens: VbaToken[],
		index: number,
		allowTypeSuffix: boolean,
	): DeclaredNameInfo {
		const nameToken = tokens[index];
		const name = nameToken ? this.stripBrackets(nameToken.rawText) : '';
		const nameSpan = this.tokenSpan(nameToken);
		const suffixToken = allowTypeSuffix ? tokens[index + 1] : undefined;
		if (
			nameToken &&
			suffixToken &&
			nameToken.end === suffixToken.start &&
			isTypeDeclarationSuffix(suffixToken.rawText)
		) {
			return {
				name,
				nameSpan,
				nextIndex: index + 2,
				typeSuffix: suffixToken.rawText,
				typeSuffixSpan: { start: suffixToken.start, end: suffixToken.end },
			};
		}
		return { name, nameSpan, nextIndex: index + 1 };
	}

	/** Span of one token, or undefined when the token is missing. */
	private tokenSpan(token: VbaToken | undefined): Span | undefined {
		return token ? { start: token.start, end: token.end } : undefined;
	}

	private stripBrackets(raw: string): string {
		if (raw.length >= 2 && raw.startsWith('[') && raw.endsWith(']')) {
			return raw.slice(1, -1);
		}
		return raw;
	}

	private stringLiteralText(token: VbaToken | undefined): string | undefined {
		if (!token || token.kind !== 'stringLiteral') {
			return undefined;
		}
		const raw = token.rawText;
		if (raw.length >= 2 && raw.startsWith('"') && raw.endsWith('"')) {
			return raw.slice(1, -1).replace(/""/g, '"');
		}
		return raw;
	}

	private makeStatement(stmt: LogicalStatement): StatementNode {
		const branches = this.singleLineIfBranchSpans(stmt);
		return {
			kind: 'Statement',
			raw: this.source.slice(stmt.start, stmt.end),
			span: { start: stmt.start, end: stmt.end },
			...(branches.length > 0 ? { singleLineIfBranches: branches } : {}),
			...(stmt.singleLineIfTail ? { singleLineIfTail: true } : {}),
		};
	}

	/**
	 * The statements a single-line `If` executes: what follows `Then`, and what
	 * follows `Else`. A block `If` ends at `Then` and yields none; its body is
	 * parsed as ordinary statements. Recorded here so a rule can reach them
	 * without re-tokenizing, and NOT walked globally: rules disagree about
	 * whether they read a statement structurally or scan its text, and a global
	 * visit double-reported the text-scanning ones (issue #46).
	 */
	private singleLineIfBranchSpans(stmt: LogicalStatement): Span[] {
		const tokens = codeTokensAfterLineNumber(stmt);
		if (tokenWord(tokens[0]) !== 'if') {
			return [];
		}
		// Each branch runs from the token after its Then or Else to the next
		// Then or Else keyword, which belongs to no branch: `If ok Then Beep
		// Else MsgBox "a"` calls Beep with no argument. A branch that is a
		// one-line If of its own, `Else If s Is Nothing Then Exit Sub`, keeps
		// its Then, as the rules that read it as an If need.
		const branches: { start: number; nestedIf: boolean; keyword: number }[] = [];
		const keywords: number[] = [];
		for (let i = 1; i < tokens.length; i += 1) {
			// A member named Then or Else, `d.Then`, starts no statement list.
			if (!isThenOrElseKeywordAt(tokens, i, 'then') && !isThenOrElseKeywordAt(tokens, i, 'else')) {
				continue;
			}
			keywords.push(tokens[i].start);
			const next = tokens[i + 1];
			if (next) {
				branches.push({ start: next.start, nestedIf: tokenWord(next) === 'if', keyword: keywords.length - 1 });
			}
		}
		return branches.map(({ start, nestedIf, keyword }, index) => ({
			start,
			end: nestedIf
				? (index + 1 < branches.length ? branches[index + 1].start : stmt.end)
				: (keyword + 1 < keywords.length ? keywords[keyword + 1] : stmt.end),
		}));
	}

	private detectModuleKind(members: ModuleMember[]): ModuleKind {
		for (const m of members) {
			if (m.kind === 'Attribute' && /^VB_(Exposed|Creatable|PredeclaredId)$/i.test(m.name)) {
				return 'class';
			}
		}
		return 'unknown';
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

/**
 * Whether `Property` at `index` opens a property procedure: only when Get, Let
 * or Set follows it. `Property` is a contextual word, not a reserved one, so
 * `Dim Property As Long` and `Property = 1` compile (issue #98, measured in
 * Excel 16.0), and a header is the only place the accessor word follows it.
 */
function isPropertyHeader(tokens: readonly VbaToken[], index: number): boolean {
	const accessor = tokenWord(tokens[index + 1]);
	return accessor === 'get' || accessor === 'let' || accessor === 'set';
}

function codeTokensAfterLineNumber(statement: LogicalStatement): VbaToken[] {
	return tokensWithoutLeadingLineNumber(codeTokens(statement));
}

/**
 * Index of the first `=` assignment operator at paren/bracket depth 0 at or
 * after `from`, or -1. A depth-0 `=` is the statement's assignment operator
 * (MS-VBAL 5.4.3); `<=`/`>=`/`<>`/`:=` are distinct tokens, and an `=` inside
 * parentheses is a comparison, so neither is matched.
 */
function topLevelEqualsIndex(tokens: readonly VbaToken[], from: number): number {
	let depth = 0;
	for (let i = from; i < tokens.length; i++) {
		const raw = tokens[i].rawText;
		if (raw === '(' || raw === '[') {
			depth++;
		} else if (raw === ')' || raw === ']') {
			depth--;
		} else if (depth === 0 && tokens[i].kind === 'operator' && raw === '=') {
			return i;
		}
	}
	return -1;
}

/**
 * True when the LHS beginning at `start` is `Mid(`/`Mid$(`/`MidB(`/`MidB$(` -
 * the dedicated Mid (and byte-variant MidB) replacement statement
 * (MS-VBAL 5.4.3.x), which is not a generic `[Let] lhs = rhs` assignment even
 * though it carries a top-level `=`.
 */
function isMidStatementTarget(tokens: readonly VbaToken[], start: number): boolean {
	const word = tokenWord(tokens[start]);
	if (word !== 'mid' && word !== 'midb') {
		return false;
	}
	const after = tokens[start + 1];
	if (after?.rawText === '(') {
		return true;
	}
	return after?.rawText === '$' && tokens[start + 2]?.rawText === '(';
}

/**
 * True when an expression parse cleanly consumed exactly tokens[..to): it
 * produced a non-null expression, stopped at the boundary, AND reported no
 * diagnostics. The diagnostic check matters because the §5.6 parser is
 * error-tolerant - on a dangling operator or unclosed paren it still consumes
 * the offending token(s) to the boundary, so endIndex alone would accept a
 * truncated operand. Requiring zero diagnostics keeps a malformed statement as
 * a raw StatementNode instead of a structured node hiding a parse error.
 */
/**
 * The start, end and Step values of `For i = start To end [Step step]`, each
 * that parses whole. `To` and `Step` are read at parenthesis depth 0 only.
 */
function forBoundExpressions(stmt: LogicalStatement): ExprNode[] {
	const tokens = codeTokensAfterLineNumber(stmt);
	const cuts: number[] = [];
	let depth = 0;
	for (let i = 3; i < tokens.length; i++) {
		const raw = tokens[i].rawText;
		depth += raw === '(' ? 1 : raw === ')' ? -1 : 0;
		const word = tokenWord(tokens[i]);
		if (depth === 0 && (word === (cuts.length === 0 ? 'to' : 'step'))) {
			cuts.push(i);
			if (cuts.length === 2) {
				break;
			}
		}
	}
	const bounds: ExprNode[] = [];
	let from = 3;
	for (const to of [...cuts, tokens.length]) {
		const result = parseExpression(tokens, from, to);
		if (from < to && fullyConsumed(result, to)) {
			bounds.push(result.expr);
		}
		from = to + 1;
	}
	return bounds;
}

function fullyConsumed(
	result: ExprParseResult,
	to: number,
): result is ExprParseResult & { expr: ExprNode } {
	return result.expr !== null && result.endIndex === to && result.diagnostics.length === 0;
}
