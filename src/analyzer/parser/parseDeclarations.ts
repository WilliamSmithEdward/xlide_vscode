import { VbaToken } from '../lexer/tokenKinds';
import {
	AttributeNode,
	ConditionalDirectiveNode,
	DeclareNode,
	EventNode,
	OptionNode,
	ParameterNode,
	ProcedureHeader,
	ProcKind,
	TypeFieldNode,
	VariableDeclNode,
	VariableGroupNode,
} from './nodes';
import { codeTokens, LogicalStatement, tokenWord } from './parserState';
import { typeNameForDeclarationSuffix } from './typeDeclarationSuffix';
import {
	canonical,
	captureDeclarationType,
	captureType,
	leadingModifierCount,
	matchParen,
	parseDeclaredName,
	skipParens,
	splitTopLevelCommas,
	stringLiteralText,
	stripBrackets,
	tokenSpan,
	type DeclaredNameInfo,
} from './parseStatementHelpers';

/** Parameter mechanism markers (MS-VBAL 5.3.1.x). */
const PARAM_MARKERS = new Set(['optional', 'byval', 'byref', 'paramarray']);

export function parseAttribute(
	source: string,
	stmt: LogicalStatement,
	tokens: VbaToken[],
): AttributeNode {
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
			? source.slice(tokens[eqIndex + 1].start, tokens[tokens.length - 1].end)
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

export function parseOption(stmt: LogicalStatement, tokens: VbaToken[]): OptionNode {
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

export function parseDeclare(
	source: string,
	stmt: LogicalStatement,
	tokens: VbaToken[],
	modIndex: number,
): DeclareNode {
	const visibility = modIndex > 0 ? canonical(tokens[0]) : undefined;
	// Declare [PtrSafe] (Sub | Function) name ...
	const kindIndex = tokens.findIndex(
		(t) => tokenWord(t) === 'sub' || tokenWord(t) === 'function',
	);
	const isFunction = kindIndex >= 0 && tokenWord(tokens[kindIndex]) === 'function';
	const nameToken = kindIndex >= 0 ? tokens[kindIndex + 1] : undefined;
	const nameIndex = nameToken ? kindIndex + 1 : -1;
	const declaredName: DeclaredNameInfo = isFunction && nameIndex >= 0
		? parseDeclaredName(tokens, nameIndex, true)
		: {
			name: nameToken ? stripBrackets(nameToken.rawText) : '',
			nameSpan: tokenSpan(nameToken),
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
	const libName = libIndex >= 0 ? stringLiteralText(tokens[libIndex + 1]) : undefined;
	const aliasName = aliasIndex >= 0 ? stringLiteralText(tokens[aliasIndex + 1]) : undefined;

	let params: ParameterNode[] = [];
	let afterParen = declaredName.nextIndex;
	const lparen = nameIndex >= 0
		? tokens.findIndex((t, idx) => idx > nameIndex && t.rawText === '(')
		: -1;
	if (lparen >= 0) {
		const parsed = parseParamList(source, tokens, lparen);
		params = parsed.params;
		afterParen = parsed.closeIndex + 1;
	}

	let returnType: string | undefined;
	let hasAsClause = false;
	if (isFunction && tokens[afterParen] && tokenWord(tokens[afterParen]) === 'as') {
		hasAsClause = true;
		returnType = captureType(source, tokens, afterParen + 1);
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

export function parseEvent(
	source: string,
	stmt: LogicalStatement,
	tokens: VbaToken[],
	modIndex: number,
): EventNode {
	const visibility = modIndex > 0 ? canonical(tokens[0]) : undefined;
	const nameToken = tokens[modIndex + 1];
	const name = nameToken ? stripBrackets(nameToken.rawText) : '';
	let params: ParameterNode[] = [];
	const lparen = nameToken
		? tokens.findIndex((t, idx) => idx > modIndex + 1 && t.rawText === '(')
		: -1;
	if (lparen >= 0) {
		params = parseParamList(source, tokens, lparen).params;
	}
	return {
		kind: 'Event',
		name,
		nameSpan: tokenSpan(nameToken),
		visibility,
		params,
		span: { start: stmt.start, end: stmt.end },
	};
}

/**
 * Conditional-compilation activity is tracked by source offset, so a `#If`
 * left unclosed inside an Enum/Type body would leak its inactive state past
 * the block's closing `End` into the rest of the module. Balance the block by
 * appending synthetic `#End If` directives at the boundary offset, scoping the
 * body's directives to the body. A well-formed (balanced) body is unchanged.
 */
export function closeDanglingBlockDirectives(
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

export function parseVariableGroup(
	source: string,
	stmt: LogicalStatement,
	tokens: VbaToken[],
	modIndex: number,
	isConst: boolean,
): VariableGroupNode {
	// Skip modifiers and the Dim/Const keyword (if present) to reach the names.
	let i = modIndex;
	const head = tokenWord(tokens[i]);
	const modifier = modIndex > 0 ? canonical(tokens[0]) : head === 'dim' ? 'Dim' : '';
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
	const declarations = parseDeclaratorList(source, tokens, i, isConst);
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
function parseDeclaratorList(
	source: string,
	tokens: VbaToken[],
	from: number,
	isConst: boolean,
): VariableDeclNode[] {
	const groups = splitTopLevelCommas(tokens, from, tokens.length);
	const declarations: VariableDeclNode[] = [];
	for (const group of groups) {
		if (group.length === 0) {
			continue;
		}
		declarations.push(parseDeclarator(source, group, isConst));
	}
	return declarations;
}

function parseDeclarator(source: string, group: VbaToken[], isConst: boolean): VariableDeclNode {
	let i = 0;
	const declaredName = parseDeclaredName(group, i, true);
	const name = declaredName.name;
	i = declaredName.nextIndex;
	let isArray = false;
	let arrayBounds: string | undefined;
	if (group[i] && group[i].rawText === '(') {
		isArray = true;
		const close = matchParen(group, i);
		if (group[close]?.rawText === ')') {
			const bounds = source.slice(group[i].end, group[close].start).trim();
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
		const type = captureDeclarationType(source, group, i, isConst ? '=' : undefined);
		asType = type.asType;
		fixedLength = type.fixedLength;
	} else {
		asType = typeNameForDeclarationSuffix(declaredName.typeSuffix);
	}
	let defaultRaw: string | undefined;
	const eq = group.findIndex((t) => t.rawText === '=');
	if (eq >= 0 && eq + 1 < group.length) {
		defaultRaw = source.slice(group[eq + 1].start, group[group.length - 1].end);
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

export function parseTypeField(
	source: string,
	stmt: LogicalStatement,
	tokens: VbaToken[],
): TypeFieldNode {
	const declaredName = parseDeclaredName(tokens, 0, true);
	const name = declaredName.name;
	let i = declaredName.nextIndex;
	let isArray = false;
	let arrayBounds: string | undefined;
	if (tokens[i] && tokens[i].rawText === '(') {
		isArray = true;
		const close = matchParen(tokens, i);
		if (tokens[close]?.rawText === ')') {
			const bounds = source.slice(tokens[i].end, tokens[close].start).trim();
			arrayBounds = bounds || undefined;
		}
		i = close + 1;
	}
	let asType: string | undefined;
	let fixedLength: string | undefined;
	let hasAsClause = false;
	if (tokens[i] && tokenWord(tokens[i]) === 'as') {
		hasAsClause = true;
		const type = captureDeclarationType(source, tokens, i + 1);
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

export function isTypeFieldStatement(stmt: LogicalStatement): boolean {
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

/** A procedure's header line: its kind, its name and the signature it declares. */
export function parseProcedureHeader(
	source: string,
	head: LogicalStatement,
): ProcedureHeader & { procKind: ProcKind; name: string } {
	const tokens = codeTokens(head);
	const modIndex = leadingModifierCount(tokens);
	const modifiers = tokens.slice(0, modIndex).map((t) => canonical(t));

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

	const declaredName = parseDeclaredName(
		tokens,
		i,
		procKind === 'Function' || procKind === 'PropertyGet',
	);
	i = declaredName.nextIndex;

	let params: ParameterNode[] = [];
	let afterParen = i;
	if (tokens[i] && tokens[i].rawText === '(') {
		const parsed = parseParamList(source, tokens, i);
		params = parsed.params;
		afterParen = parsed.closeIndex + 1;
	}

	let returnType: string | undefined;
	let hasAsClause = false;
	if (tokens[afterParen] && tokenWord(tokens[afterParen]) === 'as') {
		hasAsClause = true;
		returnType = captureType(source, tokens, afterParen + 1);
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

export function isAlternativeProcedureHeader(
	stmt: LogicalStatement,
	currentKind: ProcKind,
	currentName: string,
): boolean {
	const tokens = codeTokens(stmt);
	const modIndex = leadingModifierCount(tokens);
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
	const name = nameToken ? stripBrackets(nameToken.rawText) : '';
	return kind === currentKind && name.toLowerCase() === currentName.toLowerCase();
}

function parseParamList(
	source: string,
	tokens: VbaToken[],
	lparen: number,
): { params: ParameterNode[]; closeIndex: number } {
	const closeIndex = matchParen(tokens, lparen);
	const groups = splitTopLevelCommas(tokens, lparen + 1, closeIndex);
	const params = groups
		.filter((g) => g.length > 0)
		.map((g) => parseParam(source, g));
	return { params, closeIndex };
}

function parseParam(source: string, group: VbaToken[]): ParameterNode {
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
	const declaredName = parseDeclaredName(group, i, true);
	const name = declaredName.name;
	i = declaredName.nextIndex;
	let isArray = false;
	if (group[i] && group[i].rawText === '(') {
		isArray = true;
		i = skipParens(group, i);
	}
	let asType: string | undefined;
	let hasAsClause = false;
	if (group[i] && tokenWord(group[i]) === 'as') {
		hasAsClause = true;
		i++;
		asType = captureType(source, group, i, '=');
	} else {
		asType = typeNameForDeclarationSuffix(declaredName.typeSuffix);
	}
	let defaultRaw: string | undefined;
	const eq = group.findIndex((t) => t.rawText === '=');
	if (eq >= 0 && eq + 1 < group.length) {
		defaultRaw = source.slice(group[eq + 1].start, group[group.length - 1].end);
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
