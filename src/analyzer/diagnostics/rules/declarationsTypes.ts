// Declaration-site rules: Dim initializers, declaration syntax, fixed-length strings, and As-type resolution.

import {
	isCreatableTypeCompletion,
	resolveTypeName,
	type TypeCompletionKind,
} from '../../completion/typeCompletion';
import {
	type ConditionalActivityTracker
} from '../../conditional/conditionalCompilation';
import { officeLibraryUnreferenced } from '../../host/hostModel';
import { libraryTypeNames } from '../../host/libraryTypeNames';
import { t } from '../../i18n';
import { isReservedIdentifier } from '../../lexer/keywordTable';
import { parseFixedLengthStringType } from '../../parser/fixedLengthString';
import type {
	ModuleNode,
	ParameterNode,
	ProcedureNode,
	Span,
	TypeFieldNode,
	VariableDeclNode,
	VariableGroupNode
} from '../../parser/nodes';
import { resolveRuntimeFunction } from '../../runtime/vbaRuntime';
import {
	collectTypeNameReferences,
	type TypeNameReferenceKind,
	typeReferenceLookupName,
} from '../../semantic/typeSemanticTokens';
import { referencedProjectNames,referencedProjectReached,type ReferencedProjectSurface } from '../../symbols/referencedProjects';
import {
	type AnalyzeModuleOptions,
	type PushFn
} from '../analysisContext';
import {
	collectBodyLiteralIntegerConstants,
	collectModuleLiteralIntegerConstants,
	resolveFixedLengthStringSize,
} from '../constExpr';
import {
	absoluteSpan,
	activeModuleMembers,
	blockHeaderLineSpan,
	forEachStatement,
	forEachVariableGroup,
	isInactiveNode,
	matchParenFrom,
	statementAndBranchSpans,
	statementTokens,
	tokenText
} from '../walker';
import {
	emptyOrDanglingCommaDeclarationHit,
	incompleteQualifiedTypeAt,
	malformedDimBoundsHit,
	malformedParameterListHit,
	missingAsTypeInSpan,
	missingDeclareReturnAsType,
	missingProcedureReturnAsType,
	missingRedimAsTypes,
	unexpectedBlockHeaderToken,
	unexpectedEventHeaderToken,
	type MissingAsTypeHit,
} from './declarationsMissingAs';
import { consumeDeclarationTypeName, containsSpan, isDeclarationTypeNameToken } from './declarationsPlacement';
import { parameterArrayAsTypeSyntaxHit } from './declarationsValues';
import { incompleteExpression,juxtaposedValueIndex } from './expressions';

/**
 * Rule: a variable declaration cannot include an inline initializer. VBA has no
 * VB.NET-style `Dim x As Long = 1`; the `= value` is a syntax error. `Const`
 * legitimately uses `=` and is skipped. Detection walks every non-Const
 * VariableGroup (module level and inside procedure bodies) and looks for a
 * top-level `=` operator in the group's source slice - a declaration list has no
 * other lawful place for a depth-0 `=`.
 */
export function checkDimInitializer(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const inspect = (group: VariableGroupNode): void => {
		if (group.isConst) {
			return; // Const requires `=`; not an error.
		}
		const at = topLevelAssignOffset(source, group.span);
		if (at !== undefined) {
			push(
				'dimInitializer',
				t('vba.diag.declarations.aVariableDeclarationCannotIncludeAn'),
				{ start: at, end: at + 1 },
			);
		}
	};
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup') {
			inspect(member);
		} else if (member.kind === 'Procedure') {
			forEachVariableGroup(member.body, inspect, activity);
		}
	}
}

/**
 * Rule: once a declaration's `As <type>` clause is complete, another token in
 * the same logical statement must be introduced by real declaration syntax
 * (`=`, `,`, `:`/newline, etc.). A bare identifier after a complete type name,
 * as in `Dim s As String junk`, is VBE Compile `Syntax error`.
 *
 * This rule is intentionally narrow. It validates the token shape around the
 * `As` clause only; broad unknown type-name resolution belongs to the
 * project-wide binder. Recognized fixed-length String suffixes are consumed by
 * the shared suffix parser before trailing-token detection; their literal size
 * bounds are checked by `checkFixedLengthStringBounds`.
 */
export function checkUnexpectedDeclarationTokens(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const inspect = (span: Span, allowEquals: boolean): void => {
		const hit = unexpectedTokenAfterDeclarationType(source, span, allowEquals);
		if (!hit) {
			return;
		}
		push(
			'unexpectedDeclarationToken',
			t('vba.diag.declarations.unexpectedTokenAfterACompleteDeclaration', { hit: hit.text }),
			hit.span,
		);
	};

	const reportMissingAs = (hit: MissingAsTypeHit | undefined): void => {
		if (!hit) {
			return;
		}
		push('unexpectedDeclarationToken', hit.message, hit.span);
	};

	// A declaration that is not `name [As type]` (issue #234, measured in
	// Excel 16.0): "Syntax error" in a procedure, "Expected: end of statement"
	// at module level.
	const inspectGroup = (group: VariableGroupNode, moduleLevelBeforeProcedure = false): void => {
		const groupError = moduleLevelBeforeProcedure
			? t('vba.vbeError.expectedEndOfStatement')
			: t('vba.vbeError.syntaxError');
		const exprError = moduleLevelBeforeProcedure
			? t('vba.phrase.declarationsTypes.expectedExpression')
			: t('vba.vbeError.syntaxError');
		const trailingDotError = moduleLevelBeforeProcedure
			? t('vba.phrase.malformedLines.expectedIdentifier')
			: t('vba.vbeError.syntaxError');
		reportMissingAs(emptyOrDanglingCommaDeclarationHit(source, group, trailingDotError));
		for (const decl of group.declarations) {
			inspect(decl.span, true);
			const junk = declarationJunk(source, decl.span, group.isConst === true, trailingDotError);
			if (junk) {
				push(
					'unexpectedDeclarationToken',
					junk.message ?? (junk.missing
						? t('vba.diag.addressOfUse.thisIsAVbeCompileError', { why: junk.why, error: junk.error ?? groupError })
						: t('vba.diag.declarations.unexpectedAfterThisIsAVbe', { junk: junk.text, name: decl.name, why: junk.why, arg: junk.error ?? groupError })),
					junk.span,
				);
			} else {
				const badBounds = !group.isConst ? malformedDimBoundsHit(source, decl.span, groupError) : undefined;
				if (badBounds) {
					reportMissingAs(badBounds);
				} else {
					inspectExpressions(decl.span, exprError);
				}
			}
		}
	};

	// A Const's value, an array's bound or an Optional's default that ends at
	// an operator or starts with one, `Const K = 1 +`, `Dim a(1 To 3 *)`
	// (issue #1732, measured in Excel, Word, PowerPoint and Access 16.0):
	// "Syntax error" in a procedure, "Expected: expression" at module level.
	const inspectExpressions = (span: Span, error: string): void => {
		const missing = incompleteExpression(statementTokens(source, span), span.start);
		if (missing) {
			push('unexpectedDeclarationToken', t('vba.diag.addressOfUse.thisIsAVbeCompileError', { why: missing.why, error }), missing.span);
		}
	};

	const firstProcedure = mod.members.find((m) => m.kind === 'Procedure');
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup') {
			// After a procedure the VBE says only "Syntax error".
			inspectGroup(member, !(firstProcedure && member.span.start > firstProcedure.span.start));
			continue;
		}
		if (member.kind === 'Type') {
			reportMissingAs(unexpectedBlockHeaderToken(source, member));
			const syntaxError = t('vba.vbeError.syntaxError');
			for (const field of member.fields) {
				inspectTypeField(source, field, inspect, reportMissingAs);
				reportMissingAs(malformedDimBoundsHit(source, field.span, syntaxError));
			}
			continue;
		}
		if (member.kind === 'Enum') {
			reportMissingAs(unexpectedBlockHeaderToken(source, member));
			const enumExprError = t('vba.phrase.declarationsTypes.expectedExpression');
			for (const enumMember of member.members) {
				if (isInactiveNode(activity, enumMember)) {
					continue;
				}
				const toks = statementTokens(source, enumMember.span);
				const eq = toks.findIndex((tok) => tok.rawText === '=');
				if (eq >= 0) {
					const missing = incompleteExpression(toks, enumMember.span.start);
					if (missing) {
						push('unexpectedDeclarationToken', t('vba.diag.addressOfUse.thisIsAVbeCompileError', { why: missing.why, error: enumExprError }), missing.span);
					} else {
						const jux = juxtaposedValueIndex(toks, eq + 1);
						if (jux >= 0) {
							push(
								'unexpectedDeclarationToken',
								t('vba.diag.expressions.unexpectedAfterACompleteExpressionExpected', { juxtaposed: toks[jux].rawText }),
								absoluteSpan(enumMember.span, toks[jux]),
							);
						}
					}
				}
			}
			continue;
		}
		if (member.kind === 'Declare') {
			reportMissingAs(malformedParameterListHit(source, member.span, member.nameSpan, member.typeSuffixSpan, true));
			for (const param of member.params) {
				inspectParameter(source, param, inspect, reportMissingAs);
			}
			reportMissingAs(missingDeclareReturnAsType(source, member));
			continue;
		}
		if (member.kind === 'Event') {
			reportMissingAs(malformedParameterListHit(source, member.span, member.nameSpan, undefined, false));
			for (const param of member.params) {
				inspectParameter(source, param, inspect, reportMissingAs);
			}
			reportMissingAs(unexpectedEventHeaderToken(source, member));
			continue;
		}
		if (member.kind === 'Procedure') {
			reportMissingAs(malformedParameterListHit(source, blockHeaderLineSpan(source, member.span), member.nameSpan, member.typeSuffixSpan, false));
			for (const param of member.params) {
				inspectParameter(source, param, inspect, reportMissingAs);
				const paramToks = statementTokens(source, param.span);
				const missing = incompleteExpression(paramToks, param.span.start);
				if (missing) {
					push('unexpectedDeclarationToken', t('vba.diag.addressOfUse.thisIsAVbeCompileError', { why: missing.why, error: t('vba.phrase.declarationsTypes.expectedExpression') }), missing.span);
				} else {
					const eq = paramToks.findIndex((tok) => tok.rawText === '=');
					const jux = eq >= 0 ? juxtaposedValueIndex(paramToks, eq + 1) : -1;
					if (jux >= 0) {
						push(
							'unexpectedDeclarationToken',
							t('vba.diag.expressions.unexpectedAfterACompleteExpressionExpected', { juxtaposed: paramToks[jux].rawText }),
							absoluteSpan(param.span, paramToks[jux]),
						);
					}
				}
			}
			reportMissingAs(missingProcedureReturnAsType(source, member));
			const fixedResult = fixedLengthStringResult(source, member);
			if (fixedResult) {
				push(
					'unexpectedDeclarationToken',
					t('vba.diag.declarations.aCannotReturnAFixedLength', { arg: member.procKind === 'PropertyGet' ? 'Property Get' : 'Function', name: member.name }),
					fixedResult,
				);
			}
			forEachVariableGroup(member.body, (group) => inspectGroup(group, false), activity);
			forEachStatement(member.body, (stmt) => {
				for (const span of statementAndBranchSpans(stmt)) {
					for (const hit of missingRedimAsTypes(source, span)) {
						reportMissingAs(hit);
					}
				}
			}, activity);
		}
	}
}

/**
 * `Function F As String * 3`, with or without its parentheses: no procedure
 * returns a fixed-length String, so the `*` is Expected: end of statement
 * (issue #1413, measured in Excel, Word, PowerPoint and Access 16.0). The
 * span of the `*`, or undefined.
 */
function fixedLengthStringResult(source: string, member: ProcedureNode): Span | undefined {
	if ((member.procKind !== 'Function' && member.procKind !== 'PropertyGet') || !member.nameSpan) {
		return undefined;
	}
	const header = blockHeaderLineSpan(source, member.span);
	const toks = statementTokens(source, header);
	let i = toks.findIndex((tok) => header.start + tok.start === member.nameSpan!.start);
	if (i < 0) {
		return undefined;
	}
	i += 1;
	if (toks[i] && member.typeSuffixSpan && header.start + toks[i].start === member.typeSuffixSpan.start) {
		i += 1;
	}
	if (toks[i]?.rawText === '(') {
		const close = matchParenFrom(toks, i);
		if (close < 0) {
			return undefined;
		}
		i = close + 1;
	}
	if (tokenText(toks[i]) !== 'as' || tokenText(toks[i + 1]) !== 'string' || toks[i + 2]?.rawText !== '*') {
		return undefined;
	}
	return { start: header.start + toks[i + 2].start, end: header.start + toks[i + 2].end };
}

type TypeDeclarationSuffixNode =
	| ParameterNode
	| ProcedureNode
	| TypeFieldNode
	| VariableDeclNode;

/**
 * Rule: several declaration forms reject a legacy type-declaration character on
 * the name (`name$`, `count&`, etc.) when the same declaration also has an
 * explicit `As` clause. Property Get declarations are VBE-verified controls and
 * stay quiet.
 */
export function checkTypeDeclarationCharacterAsClause(
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const report = (node: TypeDeclarationSuffixNode, label: string): void => {
		if (!node.typeSuffix || !node.hasAsClause) {
			return;
		}
		push(
			'typeDeclarationCharacterAsClause',
			t('vba.diag.declarations.combinesTypeDeclarationCharacterWithAn', { label, name: node.name, typeSuffix: node.typeSuffix }),
			node.typeSuffixSpan ?? node.span,
		);
	};

	const inspectGroup = (group: VariableGroupNode): void => {
		for (const decl of group.declarations) {
			report(decl, group.isConst ? t('vba.diag.declarations.constDeclaration') : t('vba.diag.declarations.declaration'));
		}
	};

	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup') {
			inspectGroup(member);
			continue;
		}
		if (member.kind === 'Type') {
			for (const field of member.fields) {
				report(field, t('vba.diag.declarations.typeField'));
			}
			continue;
		}
		if (member.kind === 'Declare') {
			for (const param of member.params) {
				report(param, t('vba.diag.declarations.parameter'));
			}
			continue;
		}
		if (member.kind === 'Procedure') {
			if (member.procKind === 'Function') {
				report(member, t('vba.diag.declarations.function'));
			}
			for (const param of member.params) {
				report(param, t('vba.diag.declarations.parameter'));
			}
			forEachVariableGroup(member.body, inspectGroup, activity);
		}
	}
}

const FIXED_LENGTH_STRING_MIN = 1;

const FIXED_LENGTH_STRING_MAX = 65526;

/**
 * Rule: fixed-length String sizes must be in VBE's accepted range when the
 * length is a decimal literal or a same-procedure/module Const/Enum member
 * whose value can be reduced to a deterministic integer expression. Broader
 * constant-expression semantics remain deferred.
 */
export function checkFixedLengthStringBounds(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	procedureFilter?: (member: ProcedureNode) => boolean,
): void {
	const moduleConstants = collectModuleLiteralIntegerConstants(mod, activity);
	const inspectDeclaration = (
		decl: VariableDeclNode | TypeFieldNode,
		constants: ReadonlyMap<string, number | undefined>,
	): void => {
		if (decl.fixedLength === undefined || isInactiveNode(activity, decl)) {
			return;
		}
		const value = resolveFixedLengthStringSize(decl.fixedLength, constants);
		if (value === undefined) {
			return;
		}
		if (value >= FIXED_LENGTH_STRING_MIN && value <= FIXED_LENGTH_STRING_MAX) {
			return;
		}
		push(
			'fixedLengthStringSize',
			t('vba.diag.declarations.fixedLengthStringSizeMustBe', { FIXED_LENGTH_STRING_MIN, FIXED_LENGTH_STRING_MAX, value }),
			fixedLengthStringLengthSpan(source, decl.span) ?? decl.span,
		);
	};

	const inspectGroup = (group: VariableGroupNode): void => {
		for (const decl of group.declarations) {
			inspectDeclaration(decl, moduleConstants);
		}
	};

	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure' && procedureFilter && !procedureFilter(member)) { continue; }
		if (member.kind === 'VariableGroup') {
			inspectGroup(member);
			continue;
		}
		if (member.kind === 'Type') {
			for (const field of member.fields) {
				inspectDeclaration(field, moduleConstants);
			}
			continue;
		}
		if (member.kind === 'Procedure') {
			const procedureConstants = new Map(moduleConstants);
			collectBodyLiteralIntegerConstants(member.body, procedureConstants, activity);
			forEachVariableGroup(
				member.body,
				(group) => {
					for (const decl of group.declarations) {
						inspectDeclaration(decl, procedureConstants);
					}
				},
				activity,
			);
		}
	}
}

function fixedLengthStringLengthSpan(source: string, span: Span): Span | undefined {
	const toks = statementTokens(source, span);
	const asIndex = toks.findIndex((t) => tokenText(t) === 'as');
	if (asIndex < 0) {
		return undefined;
	}
	let typeStart = asIndex + 1;
	if (tokenText(toks[typeStart]) === 'new') {
		typeStart++;
	}
	const fixed = parseFixedLengthStringType(toks, typeStart);
	const token = fixed ? toks[fixed.lengthIndex] : undefined;
	return token ? absoluteSpan(span, token) : undefined;
}

/**
 * What stands after a declared name where the VBE takes nothing: a second
 * word, `Dim asdf qwer`; no type name after As, `Private v As 123`; or a
 * second value in a Const, `Const K = asdf qwer` (issue #234). A complete
 * type followed by more is unexpectedTokenAfterDeclarationType's.
 */
function declarationJunk(
	source: string,
	span: Span,
	isConst: boolean,
	trailingDotError: string,
): { text: string; span: Span; why: string; error?: string; missing?: boolean; message?: string } | undefined {
	const toks = statementTokens(source, span);
	let i = tokenText(toks[0]) === 'withevents' ? 1 : 0;
	const name = toks[i];
	// A name that is no identifier, or runs on into what follows (`_name`,
	// `1value`, `user-name`), is the identifier rules' to report.
	if (!name || !isDeclarationTypeNameToken(name)) {
		return undefined;
	}
	i++;
	if (toks[i] && toks[i].start === name.end && /^[$%&!#@]$/.test(toks[i].rawText)) {
		i++;
	} else if (toks[i] && toks[i].start === name.end && toks[i].rawText !== '(') {
		return undefined;
	}
	if (toks[i]?.rawText === '(') {
		const close = matchParenFrom(toks, i);
		if (close < 0) {
			return undefined;
		}
		i = close + 1;
	}
	const next = toks[i];
	if (!next) {
		return undefined;
	}
	if (tokenText(next) === 'as') {
		const newTok = tokenText(toks[i + 1]) === 'new' ? toks[i + 1] : undefined;
		const typeIndex = newTok ? i + 2 : i + 1;
		const type = toks[typeIndex];
		if (!type) {
			const tail = newTok ?? next;
			return {
				text: tail.rawText,
				span: absoluteSpan(span, tail),
				why: t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: tail.rawText }),
				error: newTok || isConst
					? t('vba.vbeError.expectedTypeName')
					: t('vba.phrase.declarationsTypes.expectedNewOrTypeName'),
				missing: true,
			};
		}
		// `As (Long)` is "Syntax error" (issue #236).
		if (!isDeclarationTypeNameToken(type)) {
			return {
				text: type.rawText,
				span: absoluteSpan(span, type),
				why: t('vba.phrase.declarationsTypes.asNeedsTypeName'),
				error: type.rawText === '(' ? t('vba.vbeError.syntaxError') : t('vba.phrase.declarationsTypes.expectedNewOrTypeName'),
			};
		}
		const dotted = incompleteQualifiedTypeAt(toks, typeIndex, span.start, trailingDotError);
		if (dotted) {
			return { text: '.', span: dotted.span, why: '', message: dotted.message };
		}
		if (isConst) {
			let afterType = consumeDeclarationTypeName(toks, typeIndex);
			const fixed = parseFixedLengthStringType(toks, typeIndex);
			if (fixed && fixed.endIndex > afterType) {
				afterType = fixed.endIndex;
			}
			if (toks[afterType]?.rawText === '=') {
				const at = juxtaposedValueIndex(toks, afterType + 1);
				if (at >= 0) {
					return { text: toks[at].rawText, span: absoluteSpan(span, toks[at]), why: t('vba.phrase.declarationsTypes.constTakesOneValue') };
				}
			}
		}
		return undefined;
	}
	if (next.rawText === '=') {
		const at = isConst ? juxtaposedValueIndex(toks, i + 1) : -1;
		return at < 0 ? undefined : { text: toks[at].rawText, span: absoluteSpan(span, toks[at]), why: t('vba.phrase.declarationsTypes.constTakesOneValue') };
	}
	return { text: next.rawText, span: absoluteSpan(span, next), why: t('vba.phrase.declarationsTypes.declarationTakesAsOrNothing') };
}

function inspectTypeField(
	source: string,
	field: TypeFieldNode,
	inspect: (span: Span, allowEquals: boolean) => void,
	reportMissingAs: (hit: MissingAsTypeHit | undefined) => void,
): void {
	// Scan after the name: a member may be named As (`As As Long`).
	const slice = { start: field.nameSpan?.end ?? field.span.start, end: field.span.end };
	inspect(slice, false);
	reportMissingAs(missingAsTypeInSpan(source, slice, false));
}

function inspectParameter(
	source: string,
	param: ParameterNode,
	inspect: (span: Span, allowEquals: boolean) => void,
	reportMissingAs: (hit: MissingAsTypeHit | undefined) => void,
): void {
	if (parameterArrayAsTypeSyntaxHit(source, param)) {
		return;
	}
	inspect(param.span, true);
	const slice = { start: param.nameSpan?.end ?? param.span.start, end: param.span.end };
	reportMissingAs(missingAsTypeInSpan(source, slice, false));
}

function unexpectedTokenAfterDeclarationType(
	source: string,
	span: Span,
	allowEquals: boolean,
): { text: string; span: Span } | undefined {
	const toks = statementTokens(source, span);
	const asIndex = toks.findIndex((t) => tokenText(t) === 'as');
	if (asIndex < 0) {
		return undefined;
	}

	let i = asIndex + 1;
	if (tokenText(toks[i]) === 'new') {
		i++;
	}

	const typeStart = i;
	i = consumeDeclarationTypeName(toks, i);
	if (i === typeStart) {
		return undefined;
	}

	const fixedLengthString = parseFixedLengthStringType(toks, typeStart);
	if (fixedLengthString && fixedLengthString.endIndex > i) {
		i = fixedLengthString.endIndex;
	}

	const next = toks[i];
	if (!next) {
		return undefined;
	}
	if (allowEquals && next.kind === 'operator' && next.rawText === '=') {
		return undefined;
	}

	return {
		text: next.rawText,
		span: absoluteSpan(span, next),
	};
}

/** The Print statement's keywords, which no unqualified type name can be (issue #1413). */
const PRINT_LIST_KEYWORDS: ReadonlySet<string> = new Set(['tab', 'spc']);

/** The Scripting Runtime's types, which missing-library-reference judges (issue #349). */
const SCRIPTING_TYPE_NAMES: ReadonlySet<string> = new Set(['dictionary', 'filesystemobject', 'textstream']);

type TypeNameOptions = Pick<AnalyzeModuleOptions,
	'projectTypes' | 'projectClassMembers' | 'hostModel' | 'host' | 'referencedLibraries' | 'projectName'>;

/** VBA's standard modules, which its type library lists beside its classes and Enums. */
const VBA_MODULE_NAMES: ReadonlySet<string> = new Set([
	'_hiddenmodule', 'colorconstants', 'constants', 'conversion', 'datetime', 'filesystem', 'financial',
	'information', 'interaction', 'keycodeconstants', 'math', 'strings', 'systemcolorconstants',
]);

/** The libraries a project certainly has, lowercased: VBA, its host's own, and those its references name. */
function presentLibraries(opts: TypeNameOptions): string[] {
	return [...new Set(['vba', opts.hostModel?.hostName ?? opts.host ?? 'Excel', ...(opts.referencedLibraries ?? [])].map((library) => library.toLowerCase()))];
}

/**
 * The project's own types by name, lowercased: its classes, document
 * modules and UserForms, and every Type and Enum this module can name, its
 * own Private ones included.
 */
export function projectTypeNames(mod: ModuleNode, activity: ConditionalActivityTracker | undefined, opts: TypeNameOptions): Set<string> {
	return new Set([
		...(opts.projectTypes ?? []).map((type) => type.name),
		...(opts.projectClassMembers ?? []).filter((type) => type.kind !== 'standardModule').map((type) => type.name),
		...activeModuleMembers(mod, activity).filter((member) => member.kind === 'Type' || member.kind === 'Enum').map((member) => member.name),
	].map((name) => name.toLowerCase()));
}

/**
 * What a bare name is in the libraries the project has: a class or Enum
 * (`type`), one of VBA's modules, or undefined when none of them holds it.
 * The libraries are read in reference order, VBA first. Where the
 * references are not known, a type the host's model carries counts too.
 */
export function libraryTypeKind(name: string, opts: TypeNameOptions): 'type' | 'module' | undefined {
	const lower = name.toLowerCase();
	for (const library of presentLibraries(opts)) {
		if (libraryTypeNames(library)?.has(lower)) {
			return library === 'vba' && VBA_MODULE_NAMES.has(lower) ? 'module' : 'type';
		}
	}
	return opts.referencedLibraries === undefined && resolveTypeName(name, { model: opts.hostModel })?.kind === 'host' ? 'type' : undefined;
}

/** A member name straight after a type name: `.Count`, `.[Count]`. */
const MEMBER_AFTER_TYPE_RE = /^\.(?:\[[^\]\r\n]*\]|[A-Za-z_][A-Za-z0-9_]*)/;

/**
 * A name after a type where a type is named: `New Collection.Count`, `Dim c
 * As Collection.Count`, `New Excel.Application.Name` (issue #1720, measured
 * in Excel, Word, PowerPoint and Access 16.0). The VBE reads the whole
 * dotted name as the type, in a declaration, in `As New`, and in a New
 * expression wherever that stands:
 *
 * - after a class or Enum of a library the project has, `Collection.Count`,
 *   `VbMsgBoxResult.vbYes`, `stdole.StdFont.Name`: "Type mismatch";
 * - after one of VBA's modules, `Strings.Left`: "Automation type not
 *   supported in Visual Basic";
 * - after a type of the project, a class, a document module, a UserForm, a
 *   Type or an Enum, bare or behind the project's name: "User-defined type
 *   not defined".
 *
 * A name that qualifies types, a library, a project or a standard module,
 * is not judged here.
 */
function memberAfterTypeName(
	source: string,
	ref: { name: string; qualifier?: string; qualifierSpan?: Span; span: Span; fullSpan?: Span; kind: TypeNameReferenceKind },
	resolved: ReturnType<typeof resolveTypeName>,
	qualifierNames: ReadonlySet<string>,
	projectTypes: ReadonlySet<string>,
	opts: TypeNameOptions,
): { message: string; span: Span } | undefined {
	if (!ref.qualifier || ref.kind === 'typeOfIs' || ref.kind === 'implements') {
		return undefined;
	}
	const start = (ref.qualifierSpan ?? ref.fullSpan ?? ref.span).start;
	const end = Math.max(ref.span.end, ref.fullSpan?.end ?? 0);
	const mismatch = (typeName: string, to: number) => ({
		message: t('vba.diag.declarations.isAClassOrEnumOf', { typeName, text: source.slice(start, to) }),
		span: { start, end: to },
	});
	const undefinedType = (typeName: string, to: number) => ({
		message: t('vba.diag.declarations.isAModuleOrTypeOf', { typeName, text: source.slice(start, to) }),
		span: { start, end: to },
	});
	const qualifier = ref.qualifier.toLowerCase();
	// `Qualifier.Type.Member`: the reference is the type, and a name follows it.
	const member = MEMBER_AFTER_TYPE_RE.exec(source.slice(end, end + 260));
	if (member) {
		const name = ref.name.toLowerCase();
		const to = end + member[0].length;
		if (opts.projectName && qualifier === opts.projectName.toLowerCase() && projectTypes.has(name)) {
			return undefinedType(`${ref.qualifier}.${ref.name}`, to);
		}
		const inLibrary = presentLibraries(opts).includes(qualifier) && libraryTypeNames(qualifier)?.has(name) === true
			&& !(qualifier === 'vba' && VBA_MODULE_NAMES.has(name));
		return inLibrary || (opts.referencedLibraries === undefined && resolved?.kind === 'host')
			? mismatch(`${ref.qualifier}.${ref.name}`, to) : undefined;
	}
	// `Type.Member`: the qualifier is the type.
	if (resolved || qualifierNames.has(qualifier)) {
		return undefined;
	}
	if (projectTypes.has(qualifier)) {
		return undefinedType(ref.qualifier, end);
	}
	const kind = libraryTypeKind(ref.qualifier, opts);
	if (kind === 'module') {
		return {
			message: t('vba.diag.declarations.isAModuleOfTheVba', { qualifier: ref.qualifier, text: source.slice(start, end) }),
			span: { start, end },
		};
	}
	return kind === 'type' ? mismatch(ref.qualifier, end) : undefined;
}

export function checkInvalidAsTypeNames(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	opts: AnalyzeModuleOptions,
	push: PushFn,
): void {
	const withEventsNewDeclarationSpans = collectWithEventsDeclarationSpans(mod, activity, true);
	let selfReportingDeclarationSpans: Span[] | undefined;
	let variables: { hasInScope: (name: string, offset: number) => boolean } | undefined;
	let ownTypes: Set<string> | undefined;
	let standardModules: Set<string> | undefined;
	let qualifiedEnumTypes: Set<string> | undefined;
	let qualifierNames: Set<string> | undefined;
	let projectNames: Set<string> | undefined;
	let libraries: readonly (ReadonlySet<string> | undefined)[] | undefined;
	for (const ref of collectTypeNameReferences(source)) {
		if (activity?.isInactive(ref.span)) {
			continue;
		}
		// A standard module's name is no type, and it wins over another
		// module's Public Type, VBA's Collection and a host type of that name.
		// Only a Type or Enum of that name in this module itself, or a
		// qualified name, is the type. WithEvents says so itself (issue #1530),
		// and so does a Const, refused for any type VBA does not own (issue
		// #1553); both measured in Excel, Word, PowerPoint and Access 16.0.
		if (!ref.qualifier && (ref.kind === 'declaration' || ref.kind === 'newDeclaration')) {
			const lower = ref.name.toLowerCase();
			standardModules ??= new Set([
				...(opts.projectClassMembers ?? []).filter((type) => type.kind === 'standardModule').map((type) => type.name.toLowerCase()),
				...(opts.moduleKind === 'standard' && opts.moduleName ? [opts.moduleName.toLowerCase()] : []),
			]);
			ownTypes ??= activeTypeNames(mod, activity);
			if (standardModules.has(lower) && !ownTypes.has(lower)
				&& !(selfReportingDeclarationSpans ??= collectSelfReportingDeclarationSpans(mod, activity)).some((span) => containsSpan(span, ref.span))) {
				push('invalidAsTypeName', t('vba.diag.declarations.isAStandardModuleOfThis', { name: ref.name }), ref.span);
				continue;
			}
		}
		// VBA's standard modules (`Strings`, `Math`, `Constants`, `ColorConstants`, ...)
		// are modules of functions or constants, never data types. Bare `Constants`
		// is refused even in Excel because VBA precedes Excel in reference order;
		// `Excel.Constants` qualifies Excel's enum. A visible project type of the
		// same name shadows the bare VBA module (measured in Excel, Word, PowerPoint
		// and Access 16.0).
		if (
			(ref.kind === 'declaration' || ref.kind === 'newDeclaration' || ref.kind === 'newExpression') &&
			(!ref.qualifier || ref.qualifier.toLowerCase() === 'vba')
		) {
			const lower = ref.name.toLowerCase();
			if (VBA_MODULE_NAMES.has(lower)) {
				const shadowedByProject = ref.qualifier
					? (opts.projectTypes ?? []).some((type) => type.moduleName?.toLowerCase() === 'vba' && type.name.toLowerCase() === lower)
					: (projectNames ??= projectTypeNames(mod, activity, opts)).has(lower);
				const selfReporting = ref.kind !== 'newExpression'
					&& (selfReportingDeclarationSpans ??= collectSelfReportingDeclarationSpans(mod, activity)).some((span) => containsSpan(span, ref.span));
				if (!shadowedByProject && !selfReporting) {
					const baseEnd = Math.max(ref.span.end, ref.fullSpan?.end ?? 0);
					const trailing = ref.qualifier ? MEMBER_AFTER_TYPE_RE.exec(source.slice(baseEnd, baseEnd + 260)) : null;
					const start = ref.qualifier ? (ref.qualifierSpan ?? ref.fullSpan ?? ref.span).start : ref.span.start;
					const end = trailing ? baseEnd + trailing[0].length : baseEnd;
					push(
						'invalidAsTypeName',
						t('vba.diag.declarations.isAModuleOfTheVba', { qualifier: ref.name, text: source.slice(start, end) }),
						{ start, end },
					);
					continue;
				}
			}
		}
		const lookupName = typeReferenceLookupName(ref);
		if (ref.kind === 'declaration' && ref.qualifier && !qualifiedEnumTypes) {
			qualifiedEnumTypes = new Set((opts.projectTypes ?? []).filter(type => type.kind === 'enum' && type.moduleName)
				.map(type => `${type.moduleName}.${type.name}`.toLowerCase()));
			for (const member of activeModuleMembers(mod,activity)) {
				if (member.kind === 'Enum') { qualifiedEnumTypes.add(`${opts.moduleName ?? 'Module'}.${member.name}`.toLowerCase()); }
			}
		}
		const qualifiedSourceEnum = ref.kind === 'declaration' && ref.qualifier && qualifiedEnumTypes?.has(lookupName.toLowerCase());
		if (qualifiedSourceEnum && !resolveTypeName(lookupName, {model:opts.hostModel})) {
			push('invalidAsTypeName', t('vba.diag.declarations.qualifiesASourceEnumWithIts', { lookupName, name: ref.name }), ref.span);
			continue;
		}
		const resolved = resolveTypeName(lookupName, {
			projectTypes: opts.projectTypes,
			model: opts.hostModel,
		});
		if (resolved?.kind === 'ambiguous') {
			push(
				'invalidAsTypeName',
				t('vba.diag.declarations.isAmbiguousBecauseMultipleVisibleProject', { name: ref.name }),
				ref.span,
			);
			continue;
		}
		if (ref.qualifier) {
			qualifierNames ??= new Set([
				'vba', opts.hostModel?.hostName ?? opts.host ?? 'Excel', opts.projectName ?? '',
				...(opts.referencedLibraries ?? []), ...(opts.referencedProjects ?? []),
				...(opts.projectClassMembers ?? []).filter((type) => type.kind === 'standardModule').map((type) => type.name),
				...(opts.moduleKind === 'standard' && opts.moduleName ? [opts.moduleName] : []),
			].map((name) => name.toLowerCase()));
			const classUse = memberAfterTypeName(source, ref, resolved, qualifierNames, projectNames ??= projectTypeNames(mod, activity, opts), opts);
			if (classUse) {
				push('invalidAsTypeName', classUse.message, classUse.span);
				continue;
			}
		}
		// `Dim t As Tab` is a Syntax error even in Excel, whose library has a
		// Tab type: unqualified, the Print keyword wins (issue #1413, measured
		// in Excel, Word, PowerPoint and Access 16.0). Excel.Tab compiles.
		if (!ref.qualifier && PRINT_LIST_KEYWORDS.has(ref.name.toLowerCase())) {
			push(
				'invalidAsTypeName',
				t('vba.diag.declarations.isAKeywordOfThePrint', { name: ref.name }),
				ref.span,
			);
			continue;
		}
		// Office's types, FileDialog, CommandBar, MsoRGBType and the MsoTriState enum,
		// are in every host's model, but a project without the Office reference cannot
		// name them: an Access database until one is added (measured in Access
		// 16.0). `Office.FileDialog` is missing-library-reference's.
		if ((resolved?.kind === 'host' || resolved?.kind === 'enum' || (resolved?.kind === 'primitive' && resolved.moduleName?.toLowerCase() === 'office')) && !ref.qualifier
			&& officeLibraryUnreferenced(opts.referencedLibraries) && libraryTypeNames('office')?.has(ref.name.toLowerCase())
			&& !(opts.projectTypes ?? []).some((type) => type.name.toLowerCase() === ref.name.toLowerCase())
			&& !(ownTypes ??= activeTypeNames(mod, activity)).has(ref.name.toLowerCase())
			&& (libraries ??= referencedTypeNames(opts))?.every((names) => names !== undefined && !names.has(ref.name.toLowerCase()))) {
			push(
				'invalidAsTypeName',
				t('vba.diag.declarations.isATypeOfTheOffice', { name: ref.name }),
				ref.span,
			);
			continue;
		}
		if (
			resolved &&
			isNewTypeReference(ref.kind) &&
			!isCreatableTypeCompletion(resolved) &&
			resolved.kind !== 'host'
		) {
			if (
				ref.qualifier?.toLowerCase() === 'office' &&
				officeLibraryUnreferenced(opts.referencedLibraries)
			) {
				continue;
			}
			if (
				ref.kind === 'newDeclaration' &&
				withEventsNewDeclarationSpans.some((span) => containsSpan(span, ref.span))
			) {
				continue;
			}
			push(
				'invalidNewTypeName',
				t('vba.diag.declarations.isAndCannotBeUsedWith', { name: ref.name, type: typeKindLabelForNew(resolved.kind) }),
				ref.span,
			);
			continue;
		}
		if (resolved) {
			continue;
		}
		const referenced = referencedProjectType(ref, opts);
		// `New ProbeLibrary.Widget` and `New Widget`, an exposed class another
		// project can name but not create (issue #1602, measured in Excel, Word,
		// PowerPoint and Access 16.0). `WithEvents w As New` is the WithEvents rule's.
		if (referenced?.exposedClass && isNewTypeReference(ref.kind)
			&& !(ref.kind === 'newDeclaration' && withEventsNewDeclarationSpans.some((span) => containsSpan(span, ref.span)))) {
			push(
				'invalidNewTypeName',
				t('vba.diag.declarations.isAClassOfTheVba', { lookupName, name: referenced.project.name }),
				ref.span,
			);
			continue;
		}
		// `TypeOf o Is ProbeLibrary.Thing`, a class the project does not expose. A
		// declaration or New there is missing-library-reference's.
		if (ref.kind === 'typeOfIs' && ref.qualifier && referenced && !referenced.offered) {
			push(
				'invalidAsTypeName',
				t('vba.diag.declarations.isAVbaProjectThisProject', { name: referenced.project.name, name2: ref.name }),
				ref.span,
			);
			continue;
		}
		// A Private Type or Enum of another module, bare or qualified, and any
		// name qualified by a variable, are no type here (issue #490, measured
		// in Excel 16.0).
		if (opts.hiddenTypeNames?.has(lookupName.toLowerCase())) {
			push('invalidAsTypeName', t('vba.diag.declarations.isPrivateToTheModuleThat', { lookupName }), ref.span);
			continue;
		}
		if (ref.qualifier && (variables ??= declaredVariableScopes(mod, activity)).hasInScope(ref.qualifier.toLowerCase(), ref.span.start)) {
			push('invalidAsTypeName', t('vba.diag.declarations.isAVariableAndAVariable', { qualifier: ref.qualifier }), ref.span);
			continue;
		}
		const qualifiedLibraryType = ref.qualifier
			&& presentLibraries(opts).includes(ref.qualifier.toLowerCase())
			&& libraryTypeNames(ref.qualifier)?.has(ref.name.toLowerCase()) === true
			&& !(ref.qualifier.toLowerCase() === 'vba' && VBA_MODULE_NAMES.has(ref.name.toLowerCase()));
		if (isReservedIdentifier(ref.name) && !qualifiedLibraryType) {
			push(
				'invalidAsTypeName',
				t('vba.diag.declarations.isAReservedVbaIdentifierNot', { name: ref.name }),
				ref.span,
			);
			continue;
		}
		// A runtime function's name is no type of VBA's, but another library may
		// hold a type of that name: Shell32.Shell compiles with the reference
		// (issue #1413, measured in Excel, Word, PowerPoint and Access 16.0).
		if (resolveRuntimeFunction(ref.name) && (!ref.qualifier || ref.qualifier.toLowerCase() === 'vba')) {
			push(
				'invalidAsTypeName',
				t('vba.diag.declarations.isAVbaRuntimeFunctionNot', { name: ref.name }),
				ref.span,
			);
			continue;
		}
		if (opts.knownNonTypeNames?.has(ref.name.toLowerCase())) {
			push(
				'invalidAsTypeName',
				t('vba.diag.declarations.resolvesToAProjectDeclarationBut', { name: ref.name }),
				ref.span,
			);
			continue;
		}
		// No type of the project and none of a referenced library spells it,
		// where every library the project references is one whose names are
		// all known (issue #234, measured in Excel 16.0).
		// The Scripting Runtime's own types are missing-library-reference's, which
		// names the reference to add.
		libraries ??= referencedTypeNames(opts);
		ownTypes ??= activeTypeNames(mod, activity);
		if (!ref.qualifier && !SCRIPTING_TYPE_NAMES.has(ref.name.toLowerCase()) && !ownTypes.has(ref.name.toLowerCase()) && libraries !== undefined && libraries.length > 0 && libraries.every((names) => names !== undefined && !names.has(ref.name.toLowerCase()))) {
			push(
				'invalidAsTypeName',
				t('vba.diag.declarations.noTypeOfThisProjectAnd', { name: ref.name }),
				ref.span,
			);
		}
	}
}

/** The Types and Enums the module declares itself, lowercased. */
function activeTypeNames(mod: ModuleNode, activity: ConditionalActivityTracker | undefined): Set<string> {
	return new Set(activeModuleMembers(mod, activity).filter((member) => member.kind === 'Type' || member.kind === 'Enum').map((member) => member.name.toLowerCase()));
}

/**
 * The type names of each library the project references, undefined for one
 * XLIDE has not read; undefined in all where the references are not known.
 * The dir stream omits the implicit VBA and container-host libraries, which
 * still contribute types when only stdole and Office are recorded.
 */
function referencedTypeNames(opts: AnalyzeModuleOptions): readonly (ReadonlySet<string> | undefined)[] | undefined {
	if (opts.referencedLibraries === undefined) { return undefined; }
	return [...new Set(opts.referencedLibraries.length
		? ['VBA', opts.hostModel?.hostName ?? opts.host ?? 'Excel', ...opts.referencedLibraries] : opts.referencedLibraries)]
		.map((library) => readProjectTypeNames(library, opts.referencedProjectSurfaces) ?? libraryTypeNames(library));
}

/**
 * The referenced VBA project XLIDE read that a type reference reaches: the one
 * its qualifier names, or for a bare name the first in reference order that
 * offers it. `exposedClass` says the name is the class itself, not an Enum.
 */
function referencedProjectType(
	ref: { name: string; qualifier?: string },
	opts: AnalyzeModuleOptions,
): { project: ReferencedProjectSurface; offered: boolean; exposedClass: boolean } | undefined {
	const lower = ref.name.toLowerCase();
	const surfaces = opts.referencedProjectSurfaces;
	const project = ref.qualifier
		? surfaces?.find((surface) => surface.name.toLowerCase() === ref.qualifier!.toLowerCase())
		: referencedProjectReached(lower, surfaces, { libraries: opts.referencedLibraries, hostName: opts.hostModel?.hostName ?? opts.host ?? 'Excel' }, (names) => names.types.has(lower));
	if (!project) {
		return undefined;
	}
	const module = referencedProjectNames(project).types.get(lower);
	return { project, offered: module !== undefined, exposedClass: module?.kind === 'class' && module.name.toLowerCase() === lower };
}

/** The types a read referenced project offers, lowercased; undefined for any other library. */
function readProjectTypeNames(library: string, surfaces: readonly ReferencedProjectSurface[] | undefined): ReadonlySet<string> | undefined {
	const project = surfaces?.find((surface) => surface.name.toLowerCase() === library.toLowerCase());
	return project && new Set(referencedProjectNames(project).types.keys());
}

/** The variables the module declares, scoped to module level or their enclosing procedure, lowercased. */
function declaredVariableScopes(mod: ModuleNode, activity: ConditionalActivityTracker | undefined): { hasInScope: (name: string, offset: number) => boolean } {
	const moduleVars = new Set<string>();
	const procVars: Array<{ span: Span; names: Set<string> }> = [];
	const addTo = (target: Set<string>, group: VariableGroupNode): void => {
		if (!group.isConst) {
			for (const decl of group.declarations) {
				target.add(decl.name.toLowerCase());
			}
		}
	};
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup') {
			addTo(moduleVars, member);
		} else if (member.kind === 'Procedure') {
			const locals = new Set<string>();
			for (const param of member.params) {
				locals.add(param.name.toLowerCase());
			}
			forEachVariableGroup(member.body, (group) => addTo(locals, group), activity);
			if (locals.size > 0) {
				procVars.push({ span: member.span, names: locals });
			}
		}
	}
	return {
		hasInScope(name: string, offset: number): boolean {
			if (moduleVars.has(name)) {
				return true;
			}
			for (const proc of procVars) {
				if (offset >= proc.span.start && offset <= proc.span.end) {
					return proc.names.has(name);
				}
			}
			return false;
		},
	};
}

function collectWithEventsDeclarationSpans(
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	newOnly: boolean,
): Span[] {
	return collectDeclarationSpans(mod, activity, (group, decl) => group.withEvents && (decl.isNew || !newOnly));
}

/**
 * The WithEvents and Const declarations, whose own rules report a standard
 * module's name as their type (issues #1530 and #1553).
 */
function collectSelfReportingDeclarationSpans(
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
): Span[] {
	return collectDeclarationSpans(mod, activity, (group) => group.withEvents || group.isConst);
}

function collectDeclarationSpans(
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	include: (group: VariableGroupNode, decl: VariableDeclNode) => boolean,
): Span[] {
	const spans: Span[] = [];
	const inspect = (group: VariableGroupNode): void => {
		if (isInactiveNode(activity, group)) {
			return;
		}
		for (const decl of group.declarations) {
			if (include(group, decl)) {
				spans.push(decl.span);
			}
		}
	};
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup') {
			inspect(member);
			continue;
		}
		if (member.kind === 'Procedure') {
			forEachVariableGroup(member.body, inspect, activity);
		}
	}
	return spans;
}

/**
 * Returns the absolute offset of the first top-level `=` operator in the source
 * slice for `span`, or undefined. Parenthesised regions (array bounds, default
 * sub-expressions) are skipped so only a declaration-level `=` is reported.
 */
function topLevelAssignOffset(source: string, span: Span): number | undefined {
	const toks = statementTokens(source, span);
	let depth = 0;
	for (const t of toks) {
		const r = t.rawText;
		if (r === '(') {
			depth++;
		} else if (r === ')') {
			depth--;
		} else if (depth === 0 && t.kind === 'operator' && r === '=') {
			return span.start + t.start;
		}
	}
	return undefined;
}

function isNewTypeReference(kind: TypeNameReferenceKind): boolean {
	return kind === 'newExpression' || kind === 'newDeclaration';
}

function typeKindLabelForNew(kind: TypeCompletionKind): string {
	switch (kind) {
		case 'primitive':
			return t('vba.phrase.declarationsTypes.newKindPrimitive');
		case 'external':
			return t('vba.phrase.declarationsTypes.newKindExternal');
		case 'host':
			return t('vba.phrase.declarationsTypes.newKindHost');
		case 'document':
			return t('vba.phrase.declarationsTypes.newKindDocument');
		case 'enum':
			return t('vba.phrase.declarationsTypes.newKindEnum');
		case 'userType':
			return t('vba.phrase.declarationsTypes.newKindUserType');
		case 'ambiguous':
			return t('vba.phrase.declarationsTypes.newKindAmbiguous');
		case 'module':
			return t('vba.phrase.declarationsTypes.newKindModule');
		case 'class':
		case 'userform':
			return t('vba.phrase.declarationsTypes.newKindCreatable');
	}
}
