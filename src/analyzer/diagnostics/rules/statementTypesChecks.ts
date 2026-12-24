// Statement-level and declaration-group checks for statementTypes rules.

import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, Span } from '../../parser/nodes';
import { resolveRuntimeFunction } from '../../runtime/vbaRuntime';
import type { VbaSymbol } from '../../symbols/symbolModel';
import { isFixedArrayField } from '../typeFields';
import { normalizeType, sourceIdentifierBinding } from '../typeInference';
import {
	absoluteSpan,
	isInactiveNode,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
} from '../walker';
import { uncheckedAggregateOperators } from './typeMembers';
import {
	category,
	functionReturnTypeNamed,
	isConstantName,
	midStatementOpen,
	SUFFIX_TYPES,
	udtCoercion,
	udtMismatch,
	variableNamed,
	variableRequired,
	type StatementTypesContext,
} from './statementTypesContext';
import { checkOperandTypes } from './statementTypesOperands';

/** Words that join two operands, so a user-defined type beside one is used as a value. */
const OPERATOR_WORDS = new Set(['and', 'or', 'xor', 'eqv', 'imp', 'mod', 'like', 'not', 'is']);

export function checkStatement(ctx: StatementTypesContext, procSym: VbaSymbol | undefined, span: Span): void {
	const toks = statementTokensAfterLeadingLabel(ctx.source, span);
	if (toks.length === 0) {
		return;
	}
	checkTypeSuffixes(ctx, procSym, toks, span);
	checkNamedArguments(ctx, procSym, toks, span);
	checkMidTarget(ctx, procSym, toks, span);
	checkOperandTypes(ctx, procSym, toks, span);
	const first = tokenText(toks[0]);
	if (first === 'return' && toks.length > 1 && toks[1].kind !== 'colon') {
		ctx.push(
			'returnWithValue',
			'Return takes no value in VBA: it goes back from a GoSub. Assign the function name instead. This is a VBE compile error: Syntax error.',
			{ start: span.start + toks[0].start, end: span.start + toks[toks.length - 1].end },
		);
		return;
	}
	const udtAt = (i: number): string | undefined => {
		const tok = toks[i];
		const name = tok ? tokenName(tok) : undefined;
		if (!name || toks[i - 1]?.rawText === '.' || toks[i + 1]?.rawText === '.' || toks[i + 1]?.rawText === '(') {
			return undefined;
		}
		return category(ctx, variableNamed(ctx, procSym, name)) === 'udt' ? name : undefined;
	};
	const at = (i: number): Span => absoluteSpan(span, toks[i]);

	if (first === 'set') {
		// Me always names this object: it can be a value, and a Let reaches its
		// default member, but nothing can Set it (measured in Excel 16.0). A
		// standard module has no Me, which me-outside-object-module reports.
		if (tokenText(toks[1]) === 'me' && toks[2]?.rawText === '=' && ctx.symbols.moduleKind !== 'standard') {
			ctx.push(
				'invalidAssignmentTarget',
				`'Me' always refers to this object and cannot be Set to another. This is a VBE compile error: Invalid use of Me keyword.`,
				at(1),
			);
			return;
		}
		const name = udtAt(1);
		if (name && toks[2]?.rawText === '=') {
			ctx.push(
				'setRequiresObject',
				`'${name}' is a user-defined type, not an object, so Set cannot assign it. This is a VBE compile error: Object required.`,
				at(1),
			);
		}
		return;
	}
	if (first === 'debug' && toks[1]?.rawText === '.' && tokenText(toks[2]) === 'print') {
		// The open parentheses around each token, by whether they hold the
		// arguments of a call. A Type is a value to Print, and so inside
		// grouping parentheses and as an array index, but an argument passes
		// by reference: `Debug.Print Len(t)`, `LenB(t)` and a user Function
		// taking the Type compile (measured in Excel 16.0). The innermost call
		// or index decides, with grouping between them transparent: in
		// `Len(a(t))` the Type is an index, `Len((t))` compiles. Through a
		// variable, `rec.a(t)` indexes a field and `c.Item(t)` coerces the Type
		// to a Variant, each refused; a module name or a project class's
		// variable before the dot may name a procedure that takes the Type.
		const throughValue = (dot: number): boolean => {
			const qualifier = toks[dot - 1] ? tokenName(toks[dot - 1]) : undefined;
			const variable = qualifier !== undefined && toks[dot - 2]?.rawText !== '.' ? variableNamed(ctx, procSym, qualifier) : undefined;
			return variable !== undefined && !ctx.classes.has((normalizeType(variable.asType) ?? '').replace(/^.*\./, ''));
		};
		const opens: Array<'call' | 'index' | 'group'> = [];
		for (let i = 3; i < toks.length; i++) {
			const raw = toks[i].rawText;
			if (raw === '(') {
				const before = toks[i - 1];
				const callee = i - 1 > 2 && before !== undefined ? tokenName(before) : undefined;
				const qualified = toks[i - 2]?.rawText === '.';
				opens.push(before?.rawText === ')' ? 'call'
					: callee === undefined ? 'group'
						: (qualified ? throughValue(i - 2) : variableNamed(ctx, procSym, callee)?.isArray) ? 'index' : 'call');
				continue;
			}
			if (raw === ')') {
				opens.pop();
				continue;
			}
			const name = udtAt(i);
			if (name && [...opens].reverse().find((open) => open !== 'group') !== 'call' && isArgumentBoundary(toks[i - 1]) && isArgumentBoundary(toks[i + 1])) {
				udtMismatch(ctx, name, at(i));
			}
		}
	}
	// `LSet n = 5` on a Long, `RSet a = b` on a Type (issue #451, measured
	// in Excel 16.0). LSet takes a String or a Type, and runs on a Variant;
	// RSet takes a String or a Variant only.
	if ((first === 'lset' || first === 'rset') && toks[2]?.rawText === '=') {
		const target = variableNamed(ctx, procSym, tokenName(toks[1]) ?? '');
		const kind = category(ctx, target);
		const refused = kind === 'number' || kind === 'boolean' || kind === 'date' || (first === 'rset' && kind === 'udt');
		if (target && refused && !target.isArray) {
			ctx.push(
				'lsetTypeMismatch',
				`'${toks[1].rawText}' is ${/^[aeiou]/i.test(target.asType ?? '') ? 'an' : 'a'} ${target.asType}, which ${toks[0].rawText} cannot fill. This is a VBE compile error: ${first === 'lset' ? 'LSet allowed only on strings and user-defined types' : 'RSet allowed only on strings'}.`,
				{ start: span.start + toks[0].start, end: span.start + toks[1].end },
			);
			return;
		}
	}
	if (first === 'lset' && toks.length === 4 && toks[2].rawText === '=') {
		checkLSet(ctx, procSym, toks, span);
		return;
	}
	checkMethodArguments(ctx, procSym, toks, span);
	if (first === 'msgbox') {
		const start = toks[1]?.rawText === '(' ? 2 : 1;
		const name = udtAt(start);
		if (name && isArgumentBoundary(toks[start + 1])) {
			udtCoercion(ctx, name, at(start));
		}
		return;
	}

	// `a = b`: the target and the value's kinds, when each is a bare name or a
	// literal.
	const eq = first === 'let' ? 2 : 1;
	if (toks[eq]?.rawText === '=' && toks.length === eq + 2 && tokenName(toks[eq - 1])) {
		const targetName = tokenName(toks[eq - 1])!;
		const target = variableNamed(ctx, procSym, targetName);
		const targetKind = category(ctx, target);
		const value = toks[eq + 1];
		const valueName = tokenName(value);
		const valueSymbol = valueName ? variableNamed(ctx, procSym, valueName) : undefined;
		const valueKind = category(ctx, valueSymbol);
		const literal = value.kind === 'stringLiteral' || value.kind === 'integerLiteral' || value.kind === 'floatLiteral' || value.kind === 'dateLiteral';
		if (targetKind === 'udt') {
			const otherType = valueKind === 'udt' && normalizeType(valueSymbol!.asType) !== normalizeType(target!.asType);
			if (literal || otherType || valueKind === 'number' || valueKind === 'string' || valueKind === 'boolean' || valueKind === 'date') {
				udtMismatch(ctx, targetName, at(eq - 1));
			}
		} else if (valueKind === 'udt') {
			if (targetKind === 'variant') {
				udtCoercion(ctx, valueName!, at(eq + 1));
			} else if (targetKind === 'number' || targetKind === 'string' || targetKind === 'boolean' || targetKind === 'date') {
				udtMismatch(ctx, valueName!, at(eq + 1));
			}
		}
		return;
	}

	// A user-defined type beside an operator is used as a value: `t + 1`,
	// `t = u` in an expression. The assignment's own `=` is not one, however
	// long its target: `parents(depth) = cInfo`, `.Items(0).Id = rec`.
	const assignmentEq = startsAssignment(toks) ? firstTopLevelEquals(toks) : -1;
	for (let i = 0; i < toks.length; i++) {
		const name = udtAt(i);
		if (!name) {
			continue;
		}
		const before = toks[i - 1];
		const after = toks[i + 1];
		const operatorBefore = !!before && i - 1 !== assignmentEq && isOperator(before);
		const operatorAfter = !!after && i + 1 !== assignmentEq && isOperator(after);
		if ((operatorBefore || operatorAfter) && !uncheckedAggregateOperators(toks, i - 1, operatorBefore, i + 1, operatorAfter)) {
			udtMismatch(ctx, name, at(i));
		}
	}
}

/**
 * Whether a statement is an assignment by its first token: a name, a
 * `.member`, Let, Set, or LSet and RSet, which copy one user-defined type
 * into another.
 */
function startsAssignment(toks: readonly VbaToken[]): boolean {
	const first = toks[0];
	if (!first) {
		return false;
	}
	const word = tokenText(first);
	return first.rawText === '.' || ['let', 'set', 'lset', 'rset'].includes(word)
		|| first.kind === 'identifier' || first.kind === 'bracketedIdentifier';
}

function firstTopLevelEquals(toks: readonly VbaToken[]): number {
	let depth = 0;
	for (let i = 0; i < toks.length; i++) {
		const raw = toks[i].rawText;
		depth += raw === '(' ? 1 : raw === ')' ? -1 : 0;
		if (depth === 0 && raw === '=') {
			return i;
		}
	}
	return -1;
}

function isOperator(tok: VbaToken): boolean {
	// `Item:=t` names an argument, which udt-variant-coercion reads.
	return tok.kind === 'operator' ? tok.rawText !== '.' && tok.rawText !== '!' && tok.rawText !== ':=' : OPERATOR_WORDS.has(tokenText(tok));
}

/**
 * `LSet a = b` between two Types (issue #253): refused when they differ and
 * either holds a member that is not of fixed size.
 */
function checkLSet(ctx: StatementTypesContext, procSym: VbaSymbol | undefined, toks: readonly VbaToken[], span: Span): void {
	const target = variableNamed(ctx, procSym, tokenName(toks[1]) ?? '');
	const value = variableNamed(ctx, procSym, tokenName(toks[3]) ?? '');
	const targetType = normalizeType(target?.asType);
	const valueType = normalizeType(value?.asType);
	if (category(ctx, target) !== 'udt' || category(ctx, value) !== 'udt' || !targetType || !valueType || targetType === valueType) {
		return;
	}
	const held = variableSizeMember(ctx, targetType, 0) ?? variableSizeMember(ctx, valueType, 0);
	if (!held) {
		return;
	}
	ctx.push(
		'lsetTypeMismatch',
		`LSet copies '${toks[3].rawText}' (${value!.asType}) into '${toks[1].rawText}' (${target!.asType}), two different user-defined types, and the member ${held}. LSet copies between two types only when every member is of fixed size. This is a VBE compile error: Type mismatch.`,
		{ start: span.start + toks[0].start, end: span.start + toks[3].end },
	);
}

/** A member of a module Type that is not of fixed size, described; undefined when every member is, or one is unknown. */
function variableSizeMember(ctx: StatementTypesContext, type: string, depth: number): string | undefined {
	if (ctx.variableSize.has(type)) {
		return ctx.variableSize.get(type);
	}
	const fields = ctx.types.get(type);
	if (!fields || depth > 8) {
		return undefined;
	}
	// Mark before recursing to break cyclic UDT references (`Type A: x As A`).
	ctx.variableSize.set(type, undefined);
	let result: string | undefined;
	for (const field of fields.values()) {
		const fieldType = normalizeType(field.type);
		if (field.isArray && !isFixedArrayField(field)) {
			result = `'${field.name}' is a dynamic array`;
			break;
		}
		if (!fieldType || fieldType === 'variant') {
			result = `'${field.name}' is a Variant`;
			break;
		}
		if (fieldType === 'string' && field.fixedLength === undefined) {
			result = `'${field.name}' is a variable-length String`;
			break;
		}
		if (ctx.types.has(fieldType)) {
			const nested = variableSizeMember(ctx, fieldType, depth + 1);
			if (nested) {
				result = nested;
				break;
			}
		} else if (fieldType === 'object' || fieldType === 'collection') {
			result = `'${field.name}' is an object`;
			break;
		}
	}
	ctx.variableSize.set(type, result);
	return result;
}

/** VBA's functions measured to refuse a user-defined type for their Variant parameter (issue #253). */
const VARIANT_FUNCTIONS: ReadonlySet<string> = new Set([
	'array', 'choose', 'cvar', 'format', 'iif', 'isarray', 'isdate', 'isempty', 'iserror', 'ismissing',
	'isnull', 'isnumeric', 'isobject', 'typename', 'vartype',
]);

/**
 * `VBA.TypeName(t)`: the qualified forms of VBA's functions refuse a Type as
 * the bare ones do; argument-shape-mismatch reads the bare ones.
 */
function checkQualifiedLibraryArguments(ctx: StatementTypesContext, procSym: VbaSymbol | undefined, toks: readonly VbaToken[], span: Span): void {
	for (let i = 0; i + 3 < toks.length; i++) {
		if (tokenText(toks[i]) !== 'vba' || toks[i - 1]?.rawText === '.' || toks[i + 1].rawText !== '.' || !VARIANT_FUNCTIONS.has(tokenText(toks[i + 2])) || toks[i + 3].rawText !== '(') {
			continue;
		}
		let depth = 0;
		for (let j = i + 4; j < toks.length; j++) {
			const raw = toks[j].rawText;
			if (raw === '(') {
				depth++;
			} else if (raw === ')') {
				if (depth-- === 0) {
					break;
				}
			} else if (depth === 0 && tokenName(toks[j]) && [',', '('].includes(toks[j - 1].rawText) && [',', ')'].includes(toks[j + 1]?.rawText ?? '')
				&& category(ctx, variableNamed(ctx, procSym, tokenName(toks[j])!)) === 'udt') {
				udtCoercion(ctx, toks[j].rawText, absoluteSpan(span, toks[j]));
			}
		}
	}
}

/**
 * `c.Add t`, `o.Add Item:=t`, `Call c.Add(t)`: a user-defined type passed to
 * a method of a Collection, an Object or a Variant (issue #253).
 */
function checkMethodArguments(ctx: StatementTypesContext, procSym: VbaSymbol | undefined, toks: readonly VbaToken[], span: Span): void {
	checkQualifiedLibraryArguments(ctx, procSym, toks, span);
	const at = tokenText(toks[0]) === 'call' ? 1 : 0;
	const receiver = tokenName(toks[at]) ? variableNamed(ctx, procSym, tokenName(toks[at])!) : undefined;
	const receiverType = normalizeType(receiver?.asType) ?? (ctx.untypedIsVariant ? 'variant' : undefined);
	if (!receiver || receiver.isArray || !['collection', 'object', 'variant'].includes(receiverType ?? '') || toks[at + 1]?.rawText !== '.' || !tokenName(toks[at + 2])) {
		return;
	}
	let start = at + 3;
	let end = toks.length;
	if (toks[start]?.rawText === '(' && toks[toks.length - 1]?.rawText === ')') {
		start++;
		end--;
	}
	let depth = 0;
	let slotStart = start;
	for (let i = start; i <= end; i++) {
		const raw = toks[i]?.rawText;
		if (i < end && raw !== ',') {
			depth += raw === '(' ? 1 : raw === ')' ? -1 : 0;
			continue;
		}
		if (depth > 0) {
			continue;
		}
		const slot = toks.slice(slotStart, i);
		slotStart = i + 1;
		const value = slot[1]?.rawText === ':=' ? slot.slice(2) : slot;
		const name = value.length === 1 ? tokenName(value[0]) : undefined;
		if (name && category(ctx, variableNamed(ctx, procSym, name)) === 'udt') {
			udtCoercion(ctx, name, absoluteSpan(span, value[0]));
		}
	}
}

/** Whether a token ends or begins a Print or MsgBox argument. */
function isArgumentBoundary(tok: VbaToken | undefined): boolean {
	return !tok || tok.rawText === ',' || tok.rawText === ';' || tok.rawText === ')' || tok.rawText === '(' || tok.kind === 'colon'
		|| tokenText(tok) === 'print';
}

/**
 * A Const whose value, or a Dim whose bounds, name a variable: "Constant
 * expression required". A ReDim is a statement and never reaches here.
 */
export function checkDeclarationGroup(
	ctx: StatementTypesContext,
	procSym: VbaSymbol | undefined,
	group: Extract<BodyNode, { kind: 'VariableGroup' }>,
): void {
	for (const decl of group.declarations) {
		if (isInactiveNode(ctx.activity, decl)) {
			continue;
		}
		const toks = statementTokens(ctx.source, decl.span);
		let read: VbaToken[] = [];
		if (group.isConst) {
			const eq = toks.findIndex((tok) => tok.rawText === '=');
			read = eq < 0 ? [] : toks.slice(eq + 1);
		} else {
			if (decl.fixedLength !== undefined) {
				// `Dim s As String * L` (issue #451, measured in Excel 16.0).
				const star = toks.findIndex((tok) => tok.rawText === '*');
				if (star >= 0) {
					read.push(...toks.slice(star + 1));
				}
			}
			if (decl.isArray && (decl.arrayBounds ?? '').trim() !== '') {
				const open = toks.findIndex((tok) => tok.rawText === '(');
				let depth = 0;
				for (let i = open; open >= 0 && i < toks.length; i++) {
					depth += toks[i].rawText === '(' ? 1 : toks[i].rawText === ')' ? -1 : 0;
					if (depth === 0) {
						read.push(...toks.slice(open + 1, i));
						break;
					}
				}
			}
		}
		for (let i = 0; i < read.length; i++) {
			const name = tokenName(read[i]);
			if (!name || read[i - 1]?.rawText === '.' || read[i + 1]?.rawText === '.' || read[i + 1]?.rawText === '(') {
				continue;
			}
			if (!variableNamed(ctx, procSym, name)) {
				continue;
			}
			ctx.push(
				group.isConst ? 'constValueNotConstant' : 'arrayBoundNotConstant',
				group.isConst
					? `Const '${decl.name}' takes its value from the variable '${name}'. This is a VBE compile error: Constant expression required.`
					: decl.fixedLength !== undefined
						? `The length of the fixed-length String '${decl.name}' names the variable '${name}'; it must be a constant. This is a VBE compile error: Constant expression required.`
						: `The bounds of '${decl.name}' name the variable '${name}'; a Dim needs constants there, and ReDim takes a variable. This is a VBE compile error: Constant expression required.`,
				absoluteSpan(decl.span, read[i]),
			);
		}
	}
}

/** `n% = 2` with n As Long: the character names another type than the declaration. */
function checkTypeSuffixes(ctx: StatementTypesContext, procSym: VbaSymbol | undefined, toks: readonly VbaToken[], span: Span): void {
	for (let i = 0; i + 1 < toks.length; i++) {
		const nameTok = toks[i];
		const suffixTok = toks[i + 1];
		const suffixType = SUFFIX_TYPES[suffixTok.rawText];
		const name = tokenName(nameTok);
		if (!suffixType || !name || suffixTok.start !== nameTok.end || toks[i - 1]?.rawText === '.') {
			continue;
		}
		// `rs!Field` is a member, not a suffix.
		const after = toks[i + 2];
		if (after && after.start === suffixTok.end && (tokenName(after) || after.kind === 'integerLiteral')) {
			continue;
		}
		// `L1$:` alone at the start of its statement is a label, not the variable.
		if (i === 0 && (toks.length === 2 || toks[2]?.kind === 'colon') && /^\s*:/.test(ctx.source.slice(span.start + suffixTok.end))) {
			continue;
		}
		const variable = variableNamed(ctx, procSym, name);
		if (!variable) {
			// `n = F&(1, 2)` with F a Function As Double, and `W$(1)` with W
			// one with no As clause (issue #1752, measured in Excel, Word,
			// PowerPoint and Access 16.0). `Left$` is VBA's own Left$ whatever
			// Left the project declares (issue #645).
			const vbaDollarFunction = suffixTok.rawText === '$' && resolveRuntimeFunction(`${name}$`) !== undefined;
			const returnsAs = vbaDollarFunction ? undefined : functionReturnTypeNamed(ctx, procSym, name);
			const returns = normalizeType(returnsAs);
			if (returns && returns !== suffixType) {
				ctx.push(
					'typeSuffixMismatch',
					`'${name}${suffixTok.rawText}' says ${suffixType}, but the Function '${name}' returns ${returnsAs}. This is a VBE compile error: Type-declaration character does not match declared data type.`,
					{ start: span.start + nameTok.start, end: span.start + suffixTok.end },
				);
			}
			continue;
		}
		if (variable.isArray) {
			continue;
		}
		const declared = normalizeType(variable.asType) ?? (ctx.untypedIsVariant ? 'variant' : undefined);
		if (!declared || declared === suffixType) {
			continue;
		}
		ctx.push(
			'typeSuffixMismatch',
			`'${name}${suffixTok.rawText}' says ${suffixType}, but '${name}' is declared ${variable.asType ?? 'Variant'}. This is a VBE compile error: Type-declaration character does not match declared data type.`,
			{ start: span.start + nameTok.start, end: span.start + suffixTok.end },
		);
	}
}

/** The functions that take no named arguments: the ones VBA compiles as keywords. */
const NO_NAMED_ARGUMENTS = new Set([
	'instr', 'instrb', 'len', 'lenb', 'strcomp', 'abs', 'int', 'fix', 'sgn',
	'cstr', 'cint', 'clng', 'cdbl', 'cbool', 'cdate', 'cvar', 'cbyte', 'ccur', 'csng', 'clnglng', 'clngptr',
]);

function checkNamedArguments(ctx: StatementTypesContext, procSym: VbaSymbol | undefined, toks: readonly VbaToken[], span: Span): void {
	for (let i = 0; i + 1 < toks.length; i++) {
		const name = tokenName(toks[i]);
		if (!name || !NO_NAMED_ARGUMENTS.has(name.toLowerCase()) || toks[i + 1].rawText !== '(' || toks[i - 1]?.rawText === '.') {
			continue;
		}
		// A project procedure of the same name takes named arguments like any other.
		const binding = sourceIdentifierBinding(ctx.symbols, procSym, ctx.projectVisibleSymbols, name, 'call');
		if (binding.scope !== 'unresolved') {
			continue;
		}
		let depth = 0;
		for (let j = i + 1; j < toks.length; j++) {
			depth += toks[j].rawText === '(' ? 1 : toks[j].rawText === ')' ? -1 : 0;
			if (depth === 0) {
				break;
			}
			if (depth === 1 && toks[j].rawText === ':=') {
				ctx.push(
					'namedArgumentNotAllowed',
					`${name} takes its arguments by position only. This is a VBE compile error: Syntax error.`,
					{ start: span.start + toks[j - 1].start, end: span.start + toks[j].end },
				);
				break;
			}
		}
	}
}

/** `Mid$(S, 1, 1) = "x"` with S a Const. */
function checkMidTarget(ctx: StatementTypesContext, procSym: VbaSymbol | undefined, toks: readonly VbaToken[], span: Span): void {
	const open = midStatementOpen(toks);
	if (open === undefined) {
		return;
	}
	const target = toks[open + 1];
	const name = target ? tokenName(target) : undefined;
	if (!name || toks[open + 2]?.rawText !== ',') {
		return;
	}
	let depth = 0;
	for (let j = open; j < toks.length; j++) {
		depth += toks[j].rawText === '(' ? 1 : toks[j].rawText === ')' ? -1 : 0;
		if (depth === 0) {
			if (toks[j + 1]?.rawText === '=' && isConstantName(ctx, procSym, name)) {
				variableRequired(ctx, name, absoluteSpan(span, target!));
			}
			return;
		}
	}
}
