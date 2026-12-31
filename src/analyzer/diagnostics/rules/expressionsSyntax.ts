// Rule family: unbalanced parentheses, call parentheses, and invalid expression syntax.

import { explicitCallStatementArgumentWithoutParens, explicitCallStatementTarget } from '../../call/callContext';
import { RELATIONAL_OPERATORS as CASE_COMPARISONS } from '../../lexer/tokenHelpers';
import { VBA_VALUE_TYPES as TYPEOF_VALUE_TYPES } from '../../runtime/vbaScalarAliases';
import { drawingFormAt } from '../drawingForms';
import type { MemberCompletionContext } from '../../completion/memberAccess';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { tokenizeCached } from '../../lexer/tokenize';
import { isDecimalLineNumber, relationalOperatorAt } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { BodyNode, Span } from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { resolveRuntimeFunction, runtimeAllowsExplicitCall } from '../../runtime/vbaRuntime';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { type VbaProcedureSignature, type VbaSymbol } from '../../symbols/symbolModel';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import { type CallableTypeSignature } from '../callExtraction';
import {
	callableTypeSignaturesFor,
	declaredTypeForSourceBinding,
	isKnownScalarType,
	normalizeType,
	runtimeCallableSourceShadowed,
	type SourceDeclaredTypeResolver,
	type SourceNameScope,
	sourceNameScopeFor,
	typeEnvironmentFor,
} from '../typeInference';
import { TYPEOF_KEYWORD_OPERANDS } from '../../runtime/vbaValueResults';
import { isLineLabelOnlyStatement } from './shared';
import { isDeclarationTypeNameToken } from './declarationsPlacement';
import {
	isInactiveNode,
	absoluteSpan,
	firstExecutableTokenIndex,
	matchParenFrom,
	statementAndBranchSpans,
	statementTokens,
	tokenName,
	tokenText,
	topLevelOperatorIndex,
	type ProcedureStatementVisitor,
} from '../walker';
import { blockHeaderStatements } from '../blockHeaders';
import { t } from '../../i18n';
import {
	implicitParenthesizedBareCallableCall,
	implicitParenthesizedMemberCall,
	implicitParenthesizedMultiArgCall,
	isNonAssignmentStatementLeader,
} from './expressionsCallParens';

/**
 * Rule: every parenthesis must be matched within its logical statement. VBA has
 * no cross-statement parentheses (a `(` is closed before the line ends unless a
 * `_` line-continuation joins the next physical line, which the lexer already
 * folds into trivia), so an open `(` left dangling at a statement boundary, or a
 * `)` with no matching `(`, is always the VBE "Expected: )" / "Syntax error".
 *
 * The scan walks the whole module's token stream, tracking paren depth and
 * resetting at each logical-statement boundary (a `newline` token or a depth-0
 * `:` statement separator). Only literal `(`/`)` punctuation tokens count -
 * parentheses inside strings, comments, date literals, and `[bracketed]` names
 * are distinct token kinds, so they can never create a false positive. At most
 * one diagnostic is reported per statement.
 */
export function checkUnbalancedParens(
	source: string,
	push: PushFn,
	activity?: ConditionalActivityTracker,
): void {
	// Text under an inactive `#If` arm is never compiled, and `#If False Then`
	// is a common place to park notes (issue #102).
	const toks = activity
		? tokenizeCached(source).filter((tok) => !activity.isInactive({ start: tok.start, end: tok.end }))
		: tokenizeCached(source);
	let depth = 0;
	const openOffsets: number[] = [];
	let flagged = false;

	const flush = (): void => {
		if (!flagged && depth > 0) {
			const off = openOffsets[0];
			push(
				'unbalancedParens',
				t('vba.diag.expressions.unbalancedParenthesesAIsMissing'),
				{ start: off, end: off + 1 },
			);
		}
		depth = 0;
		openOffsets.length = 0;
		flagged = false;
	};

	for (const tok of toks) {
		if (tok.kind === 'newline') {
			flush();
			continue;
		}
		if (tok.kind === 'colon' && depth === 0) {
			flush();
			continue;
		}
		if (tok.kind !== 'punctuation') {
			continue;
		}
		if (tok.rawText === '(') {
			depth++;
			openOffsets.push(tok.start);
		} else if (tok.rawText === ')') {
			if (depth === 0) {
				if (!flagged) {
					push(
						'unbalancedParens',
						t('vba.diag.expressions.unbalancedParenthesesAnUnexpectedWasFound'),
						{ start: tok.start, end: tok.end },
					);
					flagged = true;
				}
			} else {
				depth--;
				openOffsets.pop();
			}
		}
	}
	flush();
}

/**
 * Rule: a `Call` statement must wrap its arguments in parentheses. After the
 * `Call` keyword the callee chain (identifier, then any run of `.member` or
 * `(...)` groups) is consumed; any token left over is an unparenthesised
 * argument - the VBE "Expected: (" error. Unbalanced parentheses are left to the
 * dedicated rule.
 */
export function checkCallParens(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectProcedures: ReadonlyMap<string, readonly VbaProcedureSignature[]> | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	memberCtx: MemberCompletionContext,
	push: PushFn,
): ProcedureStatementVisitor {
	const moduleSignatures = callableTypeSignaturesFor(symbols, projectProcedures);
	return (member) => {
		const sourceNames = sourceNameScopeFor(symbols, member, projectVisibleSymbols);
		// A one-line If is one statement that carries others: each is a call
		// statement of its own (issue #1726).
		const check = (span: Span) => {
			const invalidCallTarget = invalidExplicitCallTarget(source, span, moduleSignatures, sourceNames);
			if (invalidCallTarget) {
				push(
					'invalidExplicitCallTarget',
					t('vba.diag.expressions.cannotBeUsedAsTheTarget', { name: invalidCallTarget.name }),
					invalidCallTarget.span,
				);
				return;
			}
			const at = explicitCallStatementArgumentWithoutParens(source, span);
			if (at) {
				push(
					'callRequiresParens',
					t('vba.diag.expressions.aCallStatementRequiresParenthesesAround'),
					at,
				);
			}
			const bare = implicitParenthesizedBareCallableCall(source, span, moduleSignatures, sourceNames);
			if (bare) {
				push(
					'callStatementForbidsParens',
					bareCallForbidsParensMessage(bare.name, moduleSignatures, sourceNames),
					bare.span,
				);
			}
			const multiArg = implicitParenthesizedMultiArgCall(source, span, moduleSignatures, sourceNames);
			// `Me.PSet (1, 1)` is a drawing method's point, no argument list.
			if (multiArg && !drawingFormAt(source, multiArg.span.start)) {
				push(
					'callStatementMultiArgParens',
					t('vba.diag.expressions.aStandaloneCallCannotEncloseMultiple', { name: multiArg.name }),
					multiArg.span,
				);
			}
			const implicit = implicitParenthesizedMemberCall(source, span, memberCtx);
			if (implicit) {
				push(
					'callStatementForbidsParens',
					t('vba.diag.expressions.standaloneZeroArgumentMemberCallsCannot'),
					implicit.span,
				);
			}
		};
		return (stmt) => {
			check(stmt.span);
			for (const branch of stmt.kind === 'Statement' ? stmt.singleLineIfBranches ?? [] : []) {
				check(branch);
			}
		};
	};
}

function bareCallForbidsParensMessage(
	name: string,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames: SourceNameScope | undefined,
): string {
	const runtime = !moduleSignatures.has(name.toLowerCase()) &&
		!runtimeCallableSourceShadowed(name, sourceNames)
		? resolveRuntimeFunction(name)
		: undefined;
	if (runtime && !runtimeAllowsExplicitCall(runtime)) {
		return t('vba.phrase.expressionsSyntax.runtimeCallForbidsParens', { name: runtime.name });
	}
	return t('vba.phrase.expressionsSyntax.procedureCallForbidsParens');
}

function invalidExplicitCallTarget(
	source: string,
	span: Span,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames: SourceNameScope | undefined,
): { name: string; span: Span } | undefined {
	const target = explicitCallStatementTarget(source, span);
	if (!target) {
		return undefined;
	}
	if (
		moduleSignatures.has(target.name.toLowerCase()) ||
		runtimeCallableSourceShadowed(target.name, sourceNames)
	) {
		return undefined;
	}
	const runtime = resolveRuntimeFunction(target.name);
	if (!runtime || runtimeAllowsExplicitCall(runtime)) {
		return undefined;
	}
	return { name: runtime.name, span: target.span };
}

export function checkInvalidExpressionSyntax(
	source: string,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	push: PushFn,
	activity?: ConditionalActivityTracker,
): ProcedureStatementVisitor {
	const checkOperands = (span: Span): boolean => {
		const missing = incompleteExpression(statementTokens(source, span), span.start);
		if (missing) {
			push('invalidExpressionSyntax', t('vba.diag.expressions.thisIsAVbeCompileError', { why: missing.why }), missing.span);
		}
		return missing !== undefined;
	};
	return (member) => {
		const env = typeEnvironmentFor(symbols, member);
		const procSym = procedureSymbolFor(symbols, member);
		// A block's own line holds expressions too, and the statement walk does
		// not reach it: `If n > Then`, `For i = 1 + To 3`, `Loop Until n >`
		// (issue #1732). An ElseIf or Case line is a statement of the walk.
		const checkHeader = (headerSpan: Span): void => {
			const headerToks = statementTokens(source, headerSpan);
			const incompleteMember = incompleteMemberAccess(source, headerSpan, {
				scalarTypes: env,
				resolveScalarType: (name) => declaredTypeForSourceBinding(
					symbols,
					procSym,
					projectVisibleSymbols,
					name,
					'memberReceiver',
				),
			});
			if (incompleteMember) {
				push(
					'invalidExpressionSyntax',
					t('vba.diag.controlFlow.incompleteMemberAccessTypeAMember'),
					incompleteMember.span,
				);
				return;
			}
			const badNew = malformedNew(headerToks, headerSpan.start);
			if (badNew) {
				push('invalidExpressionSyntax', t('vba.diag.expressions.thisIsAVbeCompileError', { why: badNew.why }), badNew.span);
				return;
			}
			const newArguments = newWithArgumentList(headerToks, headerSpan.start);
			if (newArguments) {
				push(
					'invalidExpressionSyntax',
					t('vba.diag.expressions.newTakesAClassNameAnd'),
					newArguments,
				);
				return;
			}
			const typeOf = malformedTypeOf(headerToks, headerSpan.start);
			if (typeOf) {
				push('invalidExpressionSyntax', t('vba.diag.expressions.thisIsAVbeCompileError', { why: typeOf.why }), typeOf.span);
				return;
			}
			const unsupportedQuestion = unsupportedQuestionMarkOperator(source, headerSpan);
			if (unsupportedQuestion) {
				push(
					'invalidExpressionSyntax',
					t('vba.diag.expressions.vbaDoesNotSupportTheConditional'),
					unsupportedQuestion.span,
				);
				return;
			}
			if (checkOperands(headerSpan)) {
				return;
			}
			const parenComma = commaInValueParens(source, headerToks, headerSpan.start);
			if (parenComma) {
				push('invalidExpressionSyntax', t('vba.diag.expressions.thisIsAVbeCompileError', { why: parenComma.why }), parenComma.span);
				return;
			}
			const hit = invalidOperatorSequence(source, headerSpan);
			if (hit) {
				push(
					'invalidExpressionSyntax',
					hit.message ?? t('vba.phrase.expressionsSyntax.invalidOperatorSequence', { text: hit.text }),
					hit.span,
				);
			}
		};
		const blockLines = (body: readonly BodyNode[]) => {
			for (const node of body) {
				if (isLeafStatement(node) || !('body' in node) || isInactiveNode(activity, node)) {
					continue;
				}
				if (node.kind === 'IfBlock' && node.branches[0]) {
					checkHeader(node.branches[0].headerSpan);
				}
				const { before, after } = blockHeaderStatements(source, node);
				for (const line of [before, after]) {
					if (line) {
						checkHeader(line.span);
					}
				}
				blockLines(node.body);
			}
		};
		blockLines(member.body);
		return (stmt) => {
			// `L1^:` is the label L1 with a type character, not a `^`, after a
			// line number too: `10 L1^:` (measured in Excel 16.0).
			const labelToks = statementTokens(source, stmt.span);
			if (isLineLabelOnlyStatement(source, stmt.span, labelToks)
				|| (isDecimalLineNumber(labelToks[0]) && isLineLabelOnlyStatement(source, stmt.span, labelToks.slice(1)))) {
				return;
			}
			const incompleteMember = incompleteMemberAccess(source, stmt.span, {
				scalarTypes: env,
				resolveScalarType: (name) => declaredTypeForSourceBinding(
					symbols,
					procSym,
					projectVisibleSymbols,
					name,
					'memberReceiver',
				),
			});
			if (incompleteMember) {
				push(
					'invalidExpressionSyntax',
					t('vba.diag.controlFlow.incompleteMemberAccessTypeAMember'),
					incompleteMember.span,
				);
				return;
			}
			const badNew = malformedNew(labelToks, stmt.span.start);
			if (badNew) {
				push('invalidExpressionSyntax', t('vba.diag.expressions.thisIsAVbeCompileError', { why: badNew.why }), badNew.span);
				return;
			}
			const newArguments = newWithArgumentList(labelToks, stmt.span.start);
			if (newArguments) {
				push(
					'invalidExpressionSyntax',
					t('vba.diag.expressions.newTakesAClassNameAnd'),
					newArguments,
				);
				return;
			}
			const typeOf = malformedTypeOf(labelToks, stmt.span.start);
			if (typeOf) {
				push('invalidExpressionSyntax', t('vba.diag.expressions.thisIsAVbeCompileError', { why: typeOf.why }), typeOf.span);
				return;
			}
			for (const span of statementAndBranchSpans(stmt)) {
				const value = incompleteAssignmentValue(statementTokens(source, span), span.start);
				if (value) {
					push('invalidExpressionSyntax', t('vba.diag.expressions.thisIsAVbeCompileError', { why: value.why }), value.span);
					return;
				}
			}
			const unsupportedQuestion = unsupportedQuestionMarkOperator(source, stmt.span);
			if (unsupportedQuestion) {
				push(
					'invalidExpressionSyntax',
					t('vba.diag.expressions.vbaDoesNotSupportTheConditional'),
					unsupportedQuestion.span,
				);
				return;
			}
			const hit = invalidOperatorSequence(source, stmt.span);
			if (hit) {
				push(
					'invalidExpressionSyntax',
					hit.message ?? t('vba.phrase.expressionsSyntax.invalidOperatorSequence', { text: hit.text }),
					hit.span,
				);
				return;
			}
			if (checkOperands(stmt.span)) {
				return;
			}
			const parenComma = commaInValueParens(source, labelToks, stmt.span.start);
			if (parenComma) {
				push('invalidExpressionSyntax', t('vba.diag.expressions.thisIsAVbeCompileError', { why: parenComma.why }), parenComma.span);
				return;
			}
			for (const span of statementAndBranchSpans(stmt)) {
				const juxtaposed = juxtaposedRhsValues(source, span, span !== stmt.span);
				if (juxtaposed) {
					push(
						'invalidExpressionSyntax',
						t('vba.diag.expressions.unexpectedAfterACompleteExpressionExpected', { juxtaposed: juxtaposed.text }),
						juxtaposed.span,
					);
					break;
				}
			}
		};
	};
}

/**
 * `Set o = New`, `If New Then`, `Set o = New 123`, `Set o = New (Collection)`:
 * New must be followed by a class name; missing or non-type-name operands are a
 * Syntax error (measured in Excel, Word, PowerPoint and Access 16.0). Member
 * accesses (`o.New`, `o!New`), named arguments (`New:=`), and `As New` clauses
 * are skipped; `New ()` is left to emptyParens.
 */
function malformedNew(toks: readonly VbaToken[], offset: number): { span: Span; why: string } | undefined {
	for (let i = 0; i < toks.length; i++) {
		const tok = toks[i];
		if (tok.kind !== 'keyword' || tokenText(tok) !== 'new') {
			continue;
		}
		if (tokenText(toks[i - 1]) === 'as' || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!' || toks[i + 1]?.rawText === ':=') {
			continue;
		}
		const next = toks[i + 1];
		if (!next || next.kind === 'colon' || next.rawText === ')' || next.rawText === ',' || next.rawText === ';'
			|| (next.kind === 'keyword' && EXPRESSION_ENDING_WORDS.has(tokenText(next)))) {
			return {
				span: { start: offset + tok.start, end: offset + tok.end },
				why: t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: tok.rawText }),
			};
		}
		if (next.rawText === '(' && toks[i + 2]?.rawText === ')') {
			continue;
		}
		if (!isDeclarationTypeNameToken(next)) {
			return {
				span: { start: offset + next.start, end: offset + next.end },
				why: t('vba.phrase.expressionsSyntax.newNeedsClassName', { token: next.rawText }),
			};
		}
	}
	return undefined;
}

/**
 * `Set o = New Class1()`, `New Collection()`, `New Excel.Application()`: New
 * is given a class, never an argument list, and the parentheses are a Syntax
 * error (issue #1413, measured in Excel, Word, PowerPoint and Access 16.0).
 * The span of the `(`, or undefined.
 */
function newWithArgumentList(toks: readonly VbaToken[], offset: number): Span | undefined {
	for (let i = 0; i < toks.length; i++) {
		if (tokenText(toks[i]) !== 'new' || tokenText(toks[i - 1]) === 'as'
			|| toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!' || toks[i + 1]?.rawText === ':=') {
			continue;
		}
		let j = i + 1;
		if (!tokenName(toks[j])) {
			continue;
		}
		while (toks[j + 1]?.rawText === '.' && tokenName(toks[j + 2])) {
			j += 2;
		}
		if (toks[j + 1]?.rawText === '(') {
			return { start: offset + toks[j + 1].start, end: offset + toks[j + 1].end };
		}
	}
	return undefined;
}

/**
 * An assignment whose value runs on past a comma, `n = 1, 2`,
 * `.Value = 1, 2`, `!Value = 1, 2`: a Syntax error, and so it is before an
 * inline Else (issue #1415, measured in Excel, Word, PowerPoint and Access
 * 16.0). Only a statement that is an assignment is read: a target of names,
 * `.` and `!` members and argument lists, then `=`. A Print list keeps its
 * commas. A value that ends at an operator, `n = 1 +`, is
 * incompleteExpression's.
 */
function incompleteAssignmentValue(toks: readonly VbaToken[], offset: number): { span: Span; why: string } | undefined {
	let i = firstExecutableTokenIndex(toks);
	const head = tokenText(toks[i]);
	if (head === 'let' || head === 'set') {
		i += 1;
	}
	if (toks[i]?.rawText === '.' || toks[i]?.rawText === '!') {
		i += 1;
	}
	if (!tokenName(toks[i]) || (toks[i].kind === 'keyword' && i === firstExecutableTokenIndex(toks) && toks[i + 1]?.rawText !== '=')) {
		return undefined;
	}
	i += 1;
	for (;;) {
		const raw = toks[i]?.rawText;
		if ((raw === '.' || raw === '!') && tokenName(toks[i + 1])) {
			i += 2;
		} else if (raw === '(') {
			const close = matchParenFrom(toks, i);
			if (close < 0) {
				return undefined;
			}
			i = close + 1;
		} else {
			break;
		}
	}
	if (toks[i]?.rawText !== '=' || i + 1 >= toks.length) {
		return undefined;
	}
	const value = toks.slice(i + 1).filter((tok) => tok.kind !== 'comment');
	let depth = 0;
	for (const tok of value) {
		depth += tok.rawText === '(' ? 1 : tok.rawText === ')' ? -1 : 0;
		if (depth === 0 && tok.rawText === ',') {
			return { span: { start: offset + tok.start, end: offset + tok.end }, why: t('vba.phrase.expressionsSyntax.assignmentCommaStartsNothing') };
		}
	}
	return undefined;
}


/**
 * `TypeOf (o) Is Collection`, with its operand in parentheses, and
 * `TypeOf o Is Long`, testing for a value type: both are Syntax errors
 * (issue #1415, measured in Excel, Word, PowerPoint and Access 16.0).
 */
const TYPEOF_LITERAL_KINDS: ReadonlySet<string> = new Set(['integerLiteral', 'floatLiteral', 'stringLiteral', 'dateLiteral']);
const TYPEOF_LITERAL_WORDS: ReadonlySet<string> = new Set(['true', 'false', 'nothing', 'null', 'empty']);

/**
 * `TypeOf 1 Is Collection`, `TypeOf -1`, `TypeOf Nothing`, and a bare
 * keyword-named function, `TypeOf CDbl(1)` or `TypeOf Len("x")`: each is a
 * Syntax error (issue #1416, measured in Excel, Word, PowerPoint and Access
 * 16.0). `TypeOf VBA.CDbl(1)` parses, and is a Type mismatch instead.
 */
function typeOfValueOperand(toks: readonly VbaToken[], at: number): { last: number; what: string } | undefined {
	const tok = toks[at];
	if (!tok) {
		return undefined;
	}
	if (TYPEOF_LITERAL_KINDS.has(tok.kind) || TYPEOF_LITERAL_WORDS.has(tokenText(tok))) {
		return { last: at, what: t('vba.phrase.expressionsSyntax.typeOfLiteral', { token: tok.rawText }) };
	}
	if (tok.rawText === '-' || tok.rawText === '+') {
		return { last: at, what: t('vba.phrase.expressionsSyntax.typeOfSignStartsValue', { token: tok.rawText }) };
	}
	const suffix = toks[at + 1]?.rawText === '$' && toks[at + 1].start === tok.end ? 1 : 0;
	const name = `${tokenText(tok)}${suffix ? '$' : ''}`;
	if (tok.kind === 'keyword' && TYPEOF_KEYWORD_OPERANDS.has(name)) {
		return { last: at + suffix, what: t('vba.phrase.expressionsSyntax.typeOfVbaKeywordFunction', { name: `${tok.rawText}${suffix ? '$' : ''}` }) };
	}
	return undefined;
}

const TYPEOF_END_WORDS: ReadonlySet<string> = new Set([
	'then', 'else', 'and', 'or', 'xor', 'eqv', 'imp', 'to', 'step', 'goto', 'gosub',
]);

function malformedTypeOf(toks: readonly VbaToken[], offset: number): { span: Span; why: string } | undefined {
	for (let i = 0; i < toks.length; i++) {
		const tok = toks[i];
		if (tok.kind !== 'keyword' || tokenText(tok) !== 'typeof') {
			continue;
		}
		if (toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!' || toks[i + 1]?.rawText === ':=') {
			continue;
		}
		const afterTypeOf = toks[i + 1];
		if (!afterTypeOf || afterTypeOf.kind === 'colon' || afterTypeOf.rawText === ')' || afterTypeOf.rawText === ',' || afterTypeOf.rawText === ';'
			|| (afterTypeOf.kind === 'keyword' && EXPRESSION_ENDING_WORDS.has(tokenText(afterTypeOf)))) {
			return {
				span: { start: offset + tok.start, end: offset + tok.end },
				why: t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: tok.rawText }),
			};
		}
		if (afterTypeOf.rawText === '(') {
			return { span: { start: offset + afterTypeOf.start, end: offset + afterTypeOf.end }, why: t('vba.phrase.expressionsSyntax.typeOfParenthesizedOperand') };
		}
		const operand = typeOfValueOperand(toks, i + 1);
		if (operand) {
			return { span: { start: offset + afterTypeOf.start, end: offset + toks[operand.last].end }, why: t('vba.phrase.expressionsSyntax.typeOfTestsObject', { what: operand.what }) };
		}
		let depth = 0;
		let isIndex = -1;
		for (let j = i + 1; j < toks.length; j++) {
			const raw = toks[j].rawText;
			if (raw === '(') {
				depth++;
				continue;
			}
			if (raw === ')') {
				if (depth === 0) {
					break;
				}
				depth--;
				continue;
			}
			if (depth !== 0) {
				continue;
			}
			if (toks[j].kind === 'colon' || raw === ',' || raw === ';') {
				break;
			}
			if (toks[j - 1]?.rawText !== '.' && toks[j - 1]?.rawText !== '!') {
				const word = tokenText(toks[j]);
				if (word === 'is') {
					isIndex = j;
					break;
				}
				if (toks[j].kind === 'keyword' && TYPEOF_END_WORDS.has(word)) {
					break;
				}
			}
		}
		if (isIndex < 0) {
			return {
				span: { start: offset + tok.start, end: offset + tok.end },
				why: t('vba.phrase.expressionsSyntax.typeOfNeedsIs'),
			};
		}
		const target = toks[isIndex + 1];
		if (!target || target.kind === 'colon' || target.rawText === ')' || target.rawText === ',' || target.rawText === ';'
			|| (target.kind === 'keyword' && EXPRESSION_ENDING_WORDS.has(tokenText(target)))) {
			// Leave `TypeOf o Is` / `TypeOf o Is Then` to incompleteExpression.
			continue;
		}
		if (target.rawText === '(' && toks[isIndex + 2]?.rawText === ')') {
			continue;
		}
		if (!isDeclarationTypeNameToken(target)) {
			return {
				span: { start: offset + target.start, end: offset + target.end },
				why: t('vba.phrase.expressionsSyntax.typeOfIsNeedsTypeName', { token: target.rawText }),
			};
		}
		if (TYPEOF_VALUE_TYPES.has(tokenText(target)) && toks[isIndex + 2]?.rawText !== '.') {
			return { span: { start: offset + target.start, end: offset + target.end }, why: t('vba.phrase.expressionsSyntax.typeOfTestsClass', { target: target.rawText }) };
		}
		for (let k = isIndex + 2; toks[k]?.rawText === '.'; k += 2) {
			const memberTok = toks[k + 1];
			if (!memberTok || memberTok.kind === 'colon' || memberTok.rawText === ')' || memberTok.rawText === ',' || memberTok.rawText === ';'
				|| (memberTok.kind === 'keyword' && TYPEOF_END_WORDS.has(tokenText(memberTok)))) {
				return {
					span: { start: offset + toks[k].start, end: offset + toks[k].end },
					why: t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: toks[k].rawText }),
				};
			}
			if (!isDeclarationTypeNameToken(memberTok)) {
				return {
					span: { start: offset + memberTok.start, end: offset + memberTok.end },
					why: t('vba.phrase.expressionsSyntax.typeOfIsNeedsTypeName', { token: memberTok.rawText }),
				};
			}
		}
	}
	return undefined;
}

const NON_UNARY_BINARY_OPERATORS = new Set([
	'*',
	'/',
	'\\',
	'^',
	'&',
	'=',
	'<',
	'>',
	'<=',
	'>=',
	'<>',
	':=',
	'like',
	'is',
	'and',
	'or',
	'xor',
	'eqv',
	'imp',
	'mod',
]);

/**
 * Whether the `&` at `index` is glued to a name before it, which makes it the
 * name's Long type-declaration character (`total&`) rather than the
 * concatenation operator. `s$`, `n%`, `x!`, `d#` and `c@` lex the same way;
 * only `&` doubles as an operator, so only it needs asking.
 */
function isGluedTypeSuffixAmpersand(toks: readonly VbaToken[], index: number): boolean {
	const tok = toks[index];
	const prev = toks[index - 1];
	return tok?.kind === 'operator' && tok.rawText === '&' && prev !== undefined
		&& prev.end === tok.start && tokenName(prev) !== undefined;
}

function invalidOperatorSequence(
	source: string,
	span: Span,
): { text: string; span: Span; message?: string } | undefined {
	const toks = statementTokens(source, span);
	// A Case statement's Is-comparison clause (MS-VBAL 5.4.2.10, `Case Is > 5`)
	// uses `Is` as grammar, not as the object-identity operator, so the
	// word-operator scan would mis-read `Is >` as an impossible operator run.
	// Case clauses are grammar, not value expressions; skip the whole statement
	// (the Select/Case rules own its structure).
	if (tokenText(toks[firstExecutableTokenIndex(toks)]) === 'case') {
		return undefined;
	}
	for (let i = 0; i < toks.length; i++) {
		// `Not` with nothing after it to negate: a line holding only `Not`, or
		// `x = Not` (issue #234, measured in Excel 16.0: Syntax error).
		if (tokenText(toks[i]) === 'not' && toks[i].kind === 'keyword' && (i === toks.length - 1 || toks[i + 1].kind === 'comment')) {
			return {
				text: toks[i].rawText,
				span: { start: span.start + toks[i].start, end: span.start + toks[i].end },
				message: t('vba.diag.expressions.notHasNothingAfterItTo'),
			};
		}
		// `o.Is`: a member spelled like an operator is a name.
		if (!isNonUnaryBinaryOperator(toks[i]) || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!') {
			continue;
		}
		// `total& = 3`: an `&` glued to the name before it is the Long
		// type-declaration character, not concatenation. The VBE reads it that
		// way whatever follows - `a& b` is a syntax error there, `a &b` is a
		// concatenation (issue #100, measured in Excel 16.0).
		if (isGluedTypeSuffixAmpersand(toks, i)) {
			continue;
		}
		// `x^=5` assigns the LongLong x^ (issue #369, measured in Excel 16.0);
		// elsewhere a glued `^` is the power operator, `a^2`.
		if (toks[i].rawText === '^' && i === firstExecutableTokenIndex(toks) + 1 && toks[i - 1].end === toks[i].start
			&& tokenName(toks[i - 1]) !== undefined && toks[i + 1]?.rawText === '=') {
			continue;
		}
		// `a < > b` is one relational operator written as two tokens (MS-VBAL
		// 5.6.9.5), and the VBE reads it as `a <> b` (issue #87).
		const operatorEnd = i + (relationalOperatorAt(toks, i)?.length ?? 1) - 1;
		let end = operatorEnd;
		while (isNonUnaryBinaryOperator(toks[end + 1])) {
			end++;
		}
		// `Debug.Print big^`: a `^` glued to the name it ends the statement
		// after is the name's LongLong type character (issue #1732).
		const typeCharacter = end === operatorEnd && toks[i].rawText === '^' && toks[i - 1]?.end === toks[i].start && tokenName(toks[i - 1]) !== undefined;
		if (end > operatorEnd || (operatorEnd === toks.length - 1 && !typeCharacter)) {
			const first = toks[i];
			const last = toks[end];
			return {
				text: source.slice(span.start + first.start, span.start + last.end),
				span: { start: span.start + first.start, end: span.start + last.end },
			};
		}
		i = operatorEnd;
	}
	return undefined;
}

/** The words that end an expression: nothing an operator can take as its operand. */
const EXPRESSION_ENDING_WORDS: ReadonlySet<string> = new Set(['then', 'to', 'else', 'goto', 'gosub']);

/** The words a condition, a value or a bound follows, so an operator next has no left operand. */
const EXPRESSION_OPENING_WORDS: ReadonlySet<string> = new Set(['if', 'elseif', 'while', 'until', 'case', 'to', 'then', 'else']);


/**
 * An expression with a part missing (issue #1732, measured in Excel, Word,
 * PowerPoint and Access 16.0, each a compile error):
 *
 * - an operator the expression ends after: `n = 1 +`, `If n > Then`,
 *   `n = (1 *)`, `Twice(1 +, 2)`, `For i = 1 + To 3`, `n = Twice(a:=)`;
 * - an operator an expression starts with or that directly follows unary `+`,
 *   `-`, or `Not`: `n = (* 1)`, `If > n Then`, `n = 1 + * 2`, `n = Not * 2`;
 * - `To` or a For's `Step` with no bound after it: `Case 1 To`;
 * - a line that tests or names nothing: `If Then`, `With`, `Select Case`,
 *   `Case`.
 *
 * `+`, `-` and `Not` take one operand, so they are read only for what
 * follows them. Left alone: a member named like an operator, `o.Is`; an `&`
 * or `^` glued to the name before it, which is its type character,
 * `Twice(total&)`; and a Case arm's own `Is` and the comparison it may start
 * with.
 */
export function incompleteExpression(all: readonly VbaToken[], offset: number): { span: Span; why: string } | undefined {
	const toks = all.filter((tok) => tok.kind !== 'comment');
	const first = firstExecutableTokenIndex(toks);
	if (first >= toks.length) {
		return undefined;
	}
	const head = tokenText(toks[first]);
	const isCase = head === 'case';
	const at = (tok: VbaToken, why: string) => ({ span: { start: offset + tok.start, end: offset + tok.end }, why });
	const second = toks[first + 1];
	if ((head === 'if' || head === 'elseif') && second?.kind === 'keyword' && tokenText(second) === 'then') {
		return at(toks[first], t('vba.phrase.expressionsSyntax.hasNoCondition', { token: toks[first].rawText }));
	}
	if ((head === 'with' || isCase) && toks[first].kind === 'keyword' && !second) {
		return at(toks[first], t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: toks[first].rawText }));
	}
	if (head === 'select' && tokenText(second) === 'case' && !toks[first + 2]) {
		return at(second, t('vba.phrase.expressionsSyntax.selectCaseNothingToTest'));
	}
	for (let i = first + 1; i < toks.length; i++) {
		const tok = toks[i];
		const prev = toks[i - 1];
		const word = tokenText(tok);
		const binary = isNonUnaryBinaryOperator(tok);
		const unary = tok.kind === 'operator' ? tok.rawText === '+' || tok.rawText === '-' : tok.kind === 'keyword' && word === 'not';
		// `To` and a For's `Step` take a bound as an operator takes an operand.
		const bound = (tok.kind === 'keyword' && word === 'to') || (word === 'step' && head === 'for');
		if ((!binary && !unary && !bound) || prev.rawText === '.' || prev.rawText === '!') {
			continue;
		}
		if ((tok.rawText === '&' || tok.rawText === '^') && prev.end === tok.start && tokenName(prev) !== undefined) {
			continue;
		}
		if (isCase && word === 'is') {
			continue;
		}
		const next = toks[i + 1];
		// A For that ends at its To or Step is the For rule's to report.
		if (bound && !next && head === 'for') {
			continue;
		}
		const nextWord = tokenText(next);
		if (!next || next.kind === 'colon' || next.rawText === ')' || next.rawText === ',' || next.rawText === ';'
			|| (next.kind === 'keyword' && EXPRESSION_ENDING_WORDS.has(nextWord)) || (nextWord === 'step' && head === 'for')) {
			return at(tok, t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: tok.rawText }));
		}
		// `o.Else = 1` / `o.Not = 1`: a member named like a keyword is a name.
		const before = toks[i - 2]?.rawText;
		const prevWord = before === '.' || before === '!' ? '' : tokenText(prev);
		const prevUnary = (prev.kind === 'operator' && (prev.rawText === '+' || prev.rawText === '-'))
			|| (prev.kind === 'keyword' && prevWord === 'not');
		if (!binary || (tok.rawText === ':=' && !prevUnary) || (isCase && CASE_COMPARISONS.has(tok.rawText) && !prevUnary)) {
			continue;
		}
		// `Const K = * 1`, `n = 1 + * 2`, `n = Not * 2`. `=<` and `=>` are one comparison to the VBE.
		if (prev.rawText === '(' || prev.rawText === ',' || prev.rawText === ';' || (prev.rawText === '=' && !CASE_COMPARISONS.has(tok.rawText))
			|| prevUnary
			|| (prev.kind === 'keyword' && EXPRESSION_OPENING_WORDS.has(prevWord)) || (prevWord === 'step' && head === 'for')) {
			return at(tok, t('vba.phrase.expressionsSyntax.hasNothingBeforeIt', { token: tok.rawText }));
		}
	}
	return undefined;
}

const VALUE_PAREN_OPENER_KEYWORDS: ReadonlySet<string> = new Set([
	'and', 'or', 'xor', 'eqv', 'imp', 'mod', 'like', 'is', 'not',
	'if', 'elseif', 'while', 'until', 'case', 'to', 'step', 'in', 'then', 'else',
]);

/**
 * A comma directly inside value-grouping parentheses, `n = (1, 2)` or
 * `Debug.Print (1, 2)`: Syntax error across all four Office hosts. Only checks
 * `(` preceded by an expression opener/operator (or `Debug.Print`), never calls
 * or array subscripts, and skips drawing forms like `o.Line (0, 0)-(10, 10)`.
 */
function commaInValueParens(
	source: string,
	all: readonly VbaToken[],
	offset: number,
): { span: Span; why: string } | undefined {
	const toks = all.filter((tok) => tok.kind !== 'comment');
	const first = firstExecutableTokenIndex(toks);
	if (first >= toks.length || tokenText(toks[first]) === 'redim') {
		return undefined;
	}
	for (let i = first; i < toks.length; i++) {
		if (toks[i].rawText !== '(') {
			continue;
		}
		const prev = toks[i - 1];
		if (!prev) {
			continue;
		}
		const prevBefore = toks[i - 2];
		// `F#(1, 2)`, `F&(1, 2)`, `F!(1, 2)`, `F^(1, 2)`: a type-declaration character
		// glued to a name is part of the callee/array name, not a binary operator.
		if (prevBefore && prevBefore.end === prev.start && tokenName(prevBefore) !== undefined && /^[$%&!#@^]$/.test(prev.rawText)) {
			continue;
		}
		const prevIsMember = prevBefore?.rawText === '.' || prevBefore?.rawText === '!';
		const isDebugPrint = prev.kind === 'keyword' && tokenText(prev) === 'print'
			&& prevBefore?.rawText === '.' && tokenText(toks[i - 3]) === 'debug';
		const isValueOpener = prev.kind === 'operator'
			|| prev.rawText === ',' || prev.rawText === ';' || prev.rawText === '(' || prev.kind === 'colon'
			|| (!prevIsMember && prev.kind === 'keyword' && VALUE_PAREN_OPENER_KEYWORDS.has(tokenText(prev)))
			|| isDebugPrint;
		if (!isValueOpener || (!isDebugPrint && drawingFormAt(source, offset + toks[i].start))) {
			continue;
		}
		const close = matchParenFrom(toks, i);
		if (close < 0) {
			continue;
		}
		let depth = 0;
		for (let j = i + 1; j < close; j++) {
			const raw = toks[j].rawText;
			if (raw === '(') {
				depth++;
			} else if (raw === ')' && depth > 0) {
				depth--;
			} else if (depth === 0 && raw === ',') {
				return {
					span: { start: offset + toks[j].start, end: offset + toks[j].end },
					why: t('vba.phrase.expressionsSyntax.commaInValueParens'),
				};
			}
		}
	}
	return undefined;
}

const JUXTAPOSABLE_VALUE_KINDS = new Set([
	'integerLiteral',
	'floatLiteral',
	'dateLiteral',
	'stringLiteral',
	'identifier',
	'bracketedIdentifier',
]);

const JUXTAPOSABLE_VALUE_KEYWORDS = new Set(['true', 'false', 'null', 'nothing', 'empty']);

function isJuxtaposableValueStart(tok: VbaToken | undefined): boolean {
	if (!tok) {
		return false;
	}
	return JUXTAPOSABLE_VALUE_KINDS.has(tok.kind)
		|| (tok.kind === 'keyword' && JUXTAPOSABLE_VALUE_KEYWORDS.has(tokenText(tok)));
}

function endsJuxtaposableValue(tok: VbaToken | undefined): boolean {
	if (!tok) {
		return false;
	}
	// A digit run glued to `&` lexes as a &-suffixed integer literal, but the
	// VBE can read that `&` as CONCATENATION - it does when the digits overflow
	// Long (VBE oracle suffix_long_amp_glued_concat_accepted: `s = 3000000000&"x"`
	// is accepted) - so a &-suffixed integer literal never provably ends a
	// value. The in-range form (`n = 5& 1`) is under-reported by design: a
	// missed diagnostic beats a false positive on the oracle-verified concat.
	if (tok.kind === 'integerLiteral' && tok.rawText.endsWith('&')) {
		return false;
	}
	return isJuxtaposableValueStart(tok) || tok.rawText === ')' || tok.rawText === ']';
}

/**
 * Detects two juxtaposed value expressions in an assignment RHS - a complete value
 * (literal / identifier / call / index) immediately followed by another value
 * starter with no operator between, e.g. `n = 1 n 1` or `n = 1 MsgBox("hello") 1`.
 * That is a VBE "Expected: end of statement" syntax error which the lenient parser
 * otherwise silently drops to a raw statement.
 *
 * Scoped to the TOP LEVEL of an assignment RHS (a top-level standalone `=` on a
 * statement that is not a non-assignment leader) so it cannot misfire on: implicit
 * call statements (`MsgBox x` - no `=`), a call written with a space (`Foo (x)` -
 * the next token is `(`, not a value start), jagged-array access (`arr(1)(2)` - `(`
 * again), a trailing type-suffix/operator (`Count&` - `&` is not a value start), or
 * anything inside parentheses (depth > 0 is skipped).
 */
function juxtaposedRhsValues(
	source: string,
	span: Span,
	nonIdentifierLeftOnly = false,
): { text: string; span: Span } | undefined {
	const toks = statementTokens(source, span);
	if (toks.length === 0 || isNonAssignmentStatementLeader(tokenText(toks[firstExecutableTokenIndex(toks)]))) {
		return undefined;
	}
	const eq = topLevelOperatorIndex(toks, '=');
	if (eq < 0) {
		return undefined;
	}
	const at = juxtaposedValueIndex(toks, eq + 1);
	if (at < 0) {
		return undefined;
	}
	if (nonIdentifierLeftOnly && toks[at - 1]?.kind === 'identifier') {
		return undefined;
	}
	return { text: toks[at].rawText, span: absoluteSpan(span, toks[at]) };
}

const LITERAL_JUXTAPOSABLE_KINDS = new Set([
	'integerLiteral',
	'floatLiteral',
	'dateLiteral',
	'stringLiteral',
]);

function isNonCallableLiteralValue(tok: VbaToken | undefined): boolean {
	if (!tok) {
		return false;
	}
	if (tok.kind === 'integerLiteral' && tok.rawText.endsWith('&')) {
		return false;
	}
	return LITERAL_JUXTAPOSABLE_KINDS.has(tok.kind)
		|| (tok.kind === 'keyword' && JUXTAPOSABLE_VALUE_KEYWORDS.has(tokenText(tok)));
}

/**
 * The index of a value that follows a complete value with no operator between,
 * `asdf qwer` or `1 n`, from `from` on at the top level; -1 when there is none.
 * A Const's value is read the same way (issue #234). A literal or value-only
 * keyword cannot be called or indexed either (`"a" ("b")`, `1 (2)`).
 */
export function juxtaposedValueIndex(toks: readonly VbaToken[], from: number): number {
	let depth = 0;
	for (let i = from; i + 1 < toks.length; i++) {
		const raw = toks[i].rawText;
		if (raw === '(' || raw === '[') {
			depth++;
			continue;
		}
		if (raw === ')' || raw === ']') {
			depth = depth > 0 ? depth - 1 : 0;
		}
		if (depth !== 0) {
			continue;
		}
		if (endsJuxtaposableValue(toks[i]) && isJuxtaposableValueStart(toks[i + 1])) {
			return i + 1;
		}
		if (toks[i + 1].rawText === '(' && isNonCallableLiteralValue(toks[i])) {
			return i + 1;
		}
	}
	return -1;
}

function unsupportedQuestionMarkOperator(
	source: string,
	span: Span,
): { span: Span } | undefined {
	const question = statementTokens(source, span).find(
		(tok) => tok.kind === 'operator' && tok.rawText === '?',
	);
	return question ? { span: absoluteSpan(span, question) } : undefined;
}

export function incompleteMemberAccess(
	source: string,
	span: Span,
	options: {
		includeLeadingDot?: boolean;
		scalarTypes?: ReadonlyMap<string, string>;
		resolveScalarType?: SourceDeclaredTypeResolver;
	} = {},
): { span: Span } | undefined {
	const toks = statementTokens(source, span);
	for (let i = 0; i < toks.length; i++) {
		const tok = toks[i];
		if (tok.rawText !== '.') {
			continue;
		}
		if (i === 0 && !options.includeLeadingDot) {
			continue;
		}
		const next = toks[i + 1];
		if (next && tokenName(next)) {
			continue;
		}
		const receiverName = i > 0 ? tokenName(toks[i - 1]) : undefined;
		if (receiverName) {
			const resolvedType = options.resolveScalarType?.(receiverName);
			const asType = resolvedType?.resolved
				? resolvedType.asType
				: options.scalarTypes?.get(receiverName.toLowerCase());
			const normalized = normalizeType(asType);
			if (normalized && isKnownScalarType(normalized)) {
				continue;
			}
		}
		return { span: absoluteSpan(span, tok) };
	}
	return undefined;
}

export function isNonUnaryBinaryOperator(tok: VbaToken | undefined): boolean {
	if (!tok) {
		return false;
	}
	// VBA word operators (And/Or/Xor/Eqv/Imp/Mod/Like/Is) lex as 'keyword'
	// tokens, so accept those alongside symbolic 'operator' tokens (e.g. ':=')
	// by matching on the lowercased text rather than the token kind.
	if (tok.kind !== 'operator' && tok.kind !== 'keyword') {
		return false;
	}
	return NON_UNARY_BINARY_OPERATORS.has(tokenText(tok));
}
