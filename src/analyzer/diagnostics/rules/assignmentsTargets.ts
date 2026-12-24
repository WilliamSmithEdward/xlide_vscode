// Rule family: assignment target parsing, constant assignment checks, and getter arity helpers.

import { matchParenFrom } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { ProcedureNode, Span } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { VbaSymbol } from '../../symbols/symbolModel';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import { type CallableParamType, validateArity, splitArgSlots, moduleQualifierShadowed } from '../callExtraction';
import {
	createObjectDefaultQueries,
	isKnownScalarType,
	isMemberStatementChainThrough,
	normalizeType,
	sourceIdentifierBinding,
	sourceNameScopeFor,
} from '../typeInference';
import {
	bareAssignmentTarget,
	firstExecutableTokenIndex,
	setAssignmentTarget,
	statementAndBranchSpans,
	statementTokens,
	tokenName,
	tokenText,
	topLevelOperatorIndex,
	type ProcedureStatementVisitor,
} from '../walker';
import { t } from '../../i18n';

/**
 * Rule: assigning to a constant is illegal. High-confidence form only - the
 * left-hand side must be a bare identifier (no member access, no index) that
 * resolves to a Const declared at module level or in the enclosing procedure.
 */
/** A literal that can never be an object reference: a number, string, date, True or False. */
export function isScalarLiteralToken(tok: VbaToken): boolean {
	if (tok.kind === 'integerLiteral' || tok.kind === 'floatLiteral' || tok.kind === 'stringLiteral' || tok.kind === 'dateLiteral') {
		return true;
	}
	const word = tokenText(tok);
	return word === 'true' || word === 'false';
}

export function checkConstAssignment(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	push: PushFn,
): ProcedureStatementVisitor {
	return (member) => {
		const procSym = procedureSymbolFor(symbols, member);
		return (stmt) => {
			for (const span of statementAndBranchSpans(stmt)) {
				checkSpan(span);
			}
		};

		function checkSpan(span: Span): void {
			// `Set K = Nothing` assigns to the constant too (issue #255).
			const hit = bareAssignmentTarget(source, span) ?? setAssignmentTarget(source, span);
			if (!hit) {
				const call = scalarFunctionCallTarget(source, span, symbols, member, projectVisibleSymbols);
				if (call) {
					push('assignmentToProcedureName', call.message, call.nameSpan);
				}
				return;
			}
			const binding = sourceIdentifierBinding(
				symbols,
				procSym,
				projectVisibleSymbols,
				hit.name,
				'assignmentTarget',
			);
			if (binding.scope === 'ambiguous') {
				return;
			}
			// An Enum member is a constant too (issue #213): `eA = 2` is
			// "Assignment to constant not permitted".
			if (binding.definitions.some((definition) => definition.kind === 'constant' || definition.kind === 'enumMember')) {
				push(
					'constAssignment',
					t('vba.diag.assignments.cannotAssignToConstant', { name: hit.name }),
					hit.span,
				);
				return;
			}
			const target = procedureAssignmentTarget(binding.definitions, procSym);
			if (target) {
				push('assignmentToProcedureName', target(hit.name), hit.span);
			}
		}
	};
}

/**
 * Why a procedure's name cannot be assigned to from outside it, measured in
 * Excel 16.0 (issue #213): a Sub's is "Expected Function or variable", and a
 * Function's is "Function call on left-hand side of assignment must return
 * Variant or Object" when it returns a type of VBA's own. Inside the Function
 * the name is its return value and binds locally, so it never reaches here.
 */
/** The default member of a project class when it is a Property Get with no Property Let. */
export function readOnlyProjectDefault(type: string, projectClassNamed: ReturnType<typeof createObjectDefaultQueries>['projectClassNamed']): string | undefined {
	const lower = type.trim().split('.').pop()?.toLowerCase();
	const cls = lower ? projectClassNamed(lower) : undefined;
	const member = cls?.exhaustive === true ? cls.members.find((candidate) => candidate.defaultMember) : undefined;
	return member && member.kind === 'property' && !member.letAccessor && member.writable !== true ? member.name : undefined;
}

export function invalidGetterArgumentCount(source: string, name: string, span: Span, params: readonly CallableParamType[], tokens: VbaToken[], base: number): boolean {
	const split = tokens.length ? splitArgSlots(tokens,base) : {slots:[],spans:[]};
	let invalid = false;
	validateArity(source,{name,params:params.map(param => ({...param,optional:Boolean(param.optional),paramArray:Boolean(param.paramArray)}))},
		{name,nameSpan:span,slots:split.slots,slotSpans:split.spans,sliceStart:base},()=>{invalid=true;});
	return invalid;
}

/**
 * `F() = 2`, `Let F(1) = 2`, `Module2.F() = 2`: a call to a Function that
 * returns a type of VBA's own, on the left of an assignment. That is the
 * error, "Function call on left-hand side of assignment must return Variant
 * or Object", whether the call's arguments would fit or not; a Variant
 * result is assignable, and its arguments are then what is wrong (issue
 * #1414, measured in Excel, Word, PowerPoint and Access 16.0). A module name
 * a variable takes is that variable.
 */
export function scalarFunctionCallTarget(
	source: string,
	span: Span,
	symbols: ReturnType<typeof buildModuleSymbols>,
	member: ProcedureNode,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
): { nameSpan: Span; message: string } | undefined {
	const toks = statementTokens(source, span);
	let i = firstExecutableTokenIndex(toks);
	if (tokenText(toks[i]) === 'let') {
		i++;
	}
	let qualifier: string | undefined;
	if (tokenName(toks[i]) && toks[i + 1]?.rawText === '.' && tokenName(toks[i + 2])) {
		qualifier = tokenName(toks[i]);
		i += 2;
	}
	const name = tokenName(toks[i]);
	if (!name || toks[i + 1]?.rawText !== '(') {
		return undefined;
	}
	const close = matchParenFrom(toks, i + 1);
	if (close < 0 || toks[close + 1]?.rawText !== '=') {
		return undefined;
	}
	const procSym = procedureSymbolFor(symbols, member);
	const lower = name.toLowerCase();
	let definitions: readonly VbaSymbol[];
	if (qualifier) {
		if (moduleQualifierShadowed(qualifier, sourceNameScopeFor(symbols, member, projectVisibleSymbols))) {
			return undefined;
		}
		const module = qualifier.toLowerCase();
		definitions = module === symbols.moduleName.toLowerCase()
			? (symbols.root.children ?? []).filter((child) => child.name.toLowerCase() === lower)
			: (projectVisibleSymbols ?? []).filter((symbol) => symbol.moduleName.toLowerCase() === module && symbol.name.toLowerCase() === lower);
	} else {
		const binding = sourceIdentifierBinding(symbols, procSym, projectVisibleSymbols, name, 'assignmentTarget');
		if (binding.scope === 'ambiguous' || binding.scope === 'unresolved') {
			return undefined;
		}
		definitions = binding.definitions;
	}
	// A Sub given arguments on the left was not measured.
	if (definitions.length !== 1 || definitions[0].kind === 'sub') {
		return undefined;
	}
	const target = procedureAssignmentTarget(definitions, procSym);
	return target
		? { nameSpan: { start: span.start + toks[i].start, end: span.start + toks[i].end }, message: target(qualifier ? `${qualifier}.${name}` : name) }
		: undefined;
}

function procedureAssignmentTarget(
	definitions: readonly VbaSymbol[],
	procSym: VbaSymbol | undefined,
): ((name: string) => string) | undefined {
	if (definitions.length !== 1 || definitions[0] === procSym) {
		return undefined;
	}
	const [definition] = definitions;
	if (definition.kind === 'sub') {
		return (name) => `'${name}' is a Sub, which has no value to assign. This is a VBE compile error: Expected Function or variable.`;
	}
	const returns = normalizeType(definition.asType);
	// A Declare Function too (issue #254): `GetTickCount = 5`.
	const isFunction = definition.kind === 'function' || (definition.kind === 'declare' && definition.declareKind === 'Function');
	if (isFunction && returns && returns !== 'variant' && isKnownScalarType(returns) && !definition.isArray) {
		return (name) => `'${name}' is a Function returning ${definition.asType}, and a call cannot be assigned to. This is a VBE compile error: Function call on left-hand side of assignment must return Variant or Object.`;
	}
	return undefined;
}

export function memberAssignmentTarget(
	source: string,
	span: Span,
): {
	member: string;
	label: string;
	memberSpan: Span;
	valueTokens: VbaToken[];
	usesSet: boolean;
	/** True for `wb.Name() = x`: the member is given arguments. */
	withArguments: boolean;
	hasArguments: boolean;
	argumentTokens: VbaToken[];
} | undefined {
	const toks = statementTokens(source, span);
	let i = firstExecutableTokenIndex(toks);
	const usesSet = tokenText(toks[i]) === 'set';
	if (usesSet || tokenText(toks[i]) === 'let') {
		i++;
	}
	const eq = topLevelOperatorIndex(toks.slice(i), '=');
	if (eq < 0) {
		return undefined;
	}
	const equalsIndex = i + eq;
	const lhs = toks.slice(i, equalsIndex);
	if (lhs.length < 2) {
		return undefined;
	}
	// The member may be given arguments: `r.Address(False, False) = "B2"`.
	let memberIndex = lhs.length - 1;
	const withArguments = lhs[memberIndex].rawText === ')';
	if (withArguments) {
		let depth = 0;
		for (; memberIndex >= 0; memberIndex--) {
			const raw = lhs[memberIndex].rawText;
			depth += raw === ')' ? 1 : raw === '(' ? -1 : 0;
			if (depth === 0) {
				break;
			}
		}
		memberIndex--;
	}
	const memberTok = lhs[memberIndex];
	if (!memberTok || !tokenName(memberTok) || lhs[memberIndex - 1]?.rawText !== '.') {
		return undefined;
	}
	// A target is one receiver chain ending in the member. Anything else
	// before the `=` is another statement comparing the member: an ElseIf or
	// Case header, a single-line If's condition, a call given the comparison
	// (`Debug.Print w.Part = "a"`). ReDim's `ElseIf ReDimUI.SenderPart =
	// "plus" Then` compiles, and was reported as assigning to 'ElseIf
	// ReDimUI.SenderPart'.
	if (!isMemberStatementChainThrough(lhs, 0, memberIndex)) {
		return undefined;
	}
	if (lhs.some((tok) => tok.kind === 'operator' && tok.rawText === '=')) {
		return undefined;
	}
	return {
		member: tokenName(memberTok)!,
		label: source
			.slice(span.start + lhs[0].start, span.start + lhs[lhs.length - 1].end)
			.trim(),
		memberSpan: {
			start: span.start + memberTok.start,
			end: span.start + memberTok.end,
		},
		valueTokens: toks.slice(equalsIndex + 1),
		usesSet,
		withArguments,
		hasArguments: withArguments && lhs.length > memberIndex + 3,
		argumentTokens: withArguments ? lhs.slice(memberIndex+2,-1) : [],
	};
}
