// Rule family: module-kind constraints (audit #0).
//
// Extracted verbatim from analyzeModule.ts: rules keyed to the containing
// module kind - object-module Public restrictions, Event/WithEvents/Friend/
// Implements placement, RaiseEvent targets, PtrSafe, and event-handler scope.

import {
	type EventHandlerDocumentType,
	eventHandlerDocumentTypeForContext,
	eventHandlerProcedureForName,
} from '../../completion/eventHandlers';
import {
	type ConditionalActivityTracker,
	type ConditionalCompilationEnvironment,
	hostWin64,
} from '../../conditional/conditionalCompilation';
import { parseVbaIntegerLiteral } from '../../constants/integerConstantExpression';
import { splitTopLevelTokenGroups } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import type {
	ModuleNode,
	ParameterNode,
	Span,
	VariableGroupNode,
} from '../../parser/nodes';
import type { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { ModuleSymbolKind, VbaProjectClassMembers } from '../../symbols/symbolModel';
import {
	isObjectModuleKind,
	procedureSymbolFor,
	type PushFn,
} from '../analysisContext';
import { isInvalidNumericString } from '../stringConversion';
import { isKnownScalarType, normalizeType, stringLiteralValue, typeEnvironmentFor } from '../typeInference';
import {
	absoluteSpan,
	activeModuleMembers,
	declaredNameSpan,
	firstTokenSpan,
	forEachProcedureBodyLine,
	forEachStatement,
	forEachVariableGroup,
	isInactiveNode,
	matchParenFrom,
	statementAndBranchSpans,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
	type ProcedureStatementVisitor,
} from '../walker';
import { t } from '../../i18n';
import { incompleteQualifiedTypeAt, unexpectedAfterHeaderHit } from './declarationsMissingAs';
import { consumeDeclarationTypeName, isDeclarationTypeNameToken } from './declarationsPlacement';

/**
 * Rule: object modules cannot expose certain public declarations as object
 * members. VBE reports one compile error family for public constants,
 * fixed-length strings, arrays, user-defined types, and Declare statements in
 * class/document/UserForm modules.
 */
export function checkObjectModulePublicMembers(
	source: string,
	mod: ModuleNode,
	moduleKind: ModuleSymbolKind,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	if (!isObjectModuleKind(moduleKind)) {
		return;
	}

	const report = (kind: string, span: Span, what = t('vba.phrase.moduleKind.publicKind', { kind })): void => {
		push(
			'objectModulePublicMember',
			t('vba.diag.moduleKind.areNotAllowedAsPublicMembers', { what }),
			span,
		);
	};

	// A Public variable of the module's own Private Type is refused the same
	// way, and so is any Global (issue #212, measured in a class module).
	const privateTypes = new Set<string>();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Type' && member.visibility?.toLowerCase() === 'private') {
			privateTypes.add(member.name.toLowerCase());
		}
	}

	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup' && member.modifier.toLowerCase() === 'global') {
			for (const decl of member.declarations) {
				const variables = t('vba.diag.moduleKind.variables');
				report(variables, declaredNameSpan(source, decl.span, decl.name), t('vba.phrase.moduleKind.globalKind', { kind: variables }));
			}
			continue;
		}
		if (member.kind === 'VariableGroup' && isPublicModifier(member.modifier)) {
			for (const decl of member.declarations) {
				const span = declaredNameSpan(source, decl.span, decl.name);
				if (member.isConst) {
					report(t('vba.diag.moduleKind.constants'), span);
				} else if (decl.isArray) {
					report(t('vba.diag.moduleKind.arrays'), span);
				} else if (decl.fixedLength !== undefined) {
					report(t('vba.diag.moduleKind.fixedLengthStrings'), span);
				} else if (decl.asType !== undefined && privateTypes.has(decl.asType.trim().toLowerCase())) {
					report(t('vba.diag.moduleKind.userDefinedTypes'), span);
				}
			}
			continue;
		}

		// With no scope keyword a Type or a Declare is Public, and refused the
		// same way (issue #490, measured in Excel 16.0).
		if (member.kind === 'Type' && (!member.visibility || isPublicModifier(member.visibility))) {
			report(t('vba.diag.moduleKind.userDefinedTypes'), declaredNameSpan(source, member.span, member.name));
			continue;
		}

		if (member.kind === 'Declare' && (!member.visibility || isPublicModifier(member.visibility))) {
			report(t('vba.diag.moduleKind.declareStatements'), declaredNameSpan(source, member.span, member.name));
		}
	}
}

/**
 * Rule: `Event` declarations are object-module declarations. Standard modules
 * can contain ordinary procedures that look like handlers, but not `Event`
 * declarations themselves.
 */
export function checkEventDeclarationModuleKind(
	source: string,
	mod: ModuleNode,
	moduleKind: ModuleSymbolKind,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	if (isObjectModuleKind(moduleKind)) {
		return;
	}
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Event') {
			continue;
		}
		push(
			'eventDeclarationModuleKind',
			t('vba.diag.moduleKind.eventDeclarationIsOnlyValidIn', { name: member.name }),
			declaredNameSpan(source, member.span, member.name),
		);
	}
}

/**
 * Rule: the `Me` keyword refers to the current object instance and is only valid
 * in class, document, or UserForm modules. In a standard module any use of `Me`
 * is a compile error ("Invalid use of Me keyword"). Oracle-verified
 * (`corpus_me_004_compile`). A `Me` that follows `.` is a member name, not the
 * keyword, and is left alone (no false positive).
 */
export function checkMeOutsideObjectModule(
	moduleKind: ModuleSymbolKind,
	source: string,
	push: PushFn,
): ProcedureStatementVisitor {
	if (isObjectModuleKind(moduleKind)) {
		// `Me` is valid in an object module - skip every procedure (no per-statement cost).
		return () => undefined;
	}
	return () => (stmt) => {
		const toks = statementTokens(source, stmt.span);
		for (let i = 0; i < toks.length; i++) {
			if (tokenText(toks[i]) !== 'me') {
				continue;
			}
			if (i > 0 && (toks[i - 1].rawText === '.' || toks[i - 1].rawText === '!')) {
				continue; // a member named Me, not the Me keyword
			}
			if (toks[i + 1]?.rawText === ':=') {
				continue; // a named argument label `Foo Me:=1`
			}
			push(
				'meOutsideObjectModule',
				t('vba.diag.moduleKind.meIsOnlyValidInA'),
				absoluteSpan(stmt.span, toks[i]),
			);
		}
	};
}

/**
 * Rule: `WithEvents` is a module-level object-module variable declarator. The
 * parser exposes the relevant settled facts directly: module kind, local vs
 * module declaration context, `As New`, and array declarators.
 */
export function checkWithEventsDeclarations(
	source: string,
	mod: ModuleNode,
	moduleKind: ModuleSymbolKind,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	projectClasses: readonly VbaProjectClassMembers[] = [],
): void {
	const report = (message: string, span: Span): void => {
		push('withEventsDeclaration', message, span);
	};
	// A project class whose member list is complete and holds no Event:
	// `WithEvents s As Plain` (issue #445, measured in Excel 16.0). A UserForm
	// or document module sources only the Events its code declares; its
	// controls and the host's own events do not count, so its code members
	// settle it (issue #1530, measured in Excel, Word, PowerPoint and Access
	// 16.0).
	const objectModuleWithoutEvents = (lower: string): boolean => {
		const type = projectClasses.find((candidate) => candidate.name.toLowerCase() === lower);
		const settled = type?.kind === 'class' ? type.exhaustive === true : type?.kind === 'userform' || type?.kind === 'document';
		return type !== undefined && settled && !type.members.some((member) => member.kind === 'event');
	};
	const inspect = (group: VariableGroupNode, insideProcedure: boolean): void => {
		if (!group.withEvents || isInactiveNode(activity, group)) {
			return;
		}
		for (const decl of group.declarations) {
			const nameSpan = declaredNameSpan(source, decl.span, decl.name);
			if (insideProcedure) {
				report(
					t('vba.diag.moduleKind.witheventsVariableMustBeDeclaredAt', { name: decl.name }),
					nameSpan,
				);
				continue;
			}
			if (!isObjectModuleKind(moduleKind)) {
				report(
					t('vba.diag.moduleKind.witheventsVariableIsOnlyValidIn', { name: decl.name }),
					nameSpan,
				);
				continue;
			}
			if (group.modifier.toLowerCase() === 'public') {
				report(
					t('vba.diag.moduleKind.witheventsVariableCannotBeDeclaredPublic', { name: decl.name }),
					nameSpan,
				);
			}
			if (decl.isNew) {
				report(
					t('vba.diag.moduleKind.witheventsVariableCannotBeDeclaredAs', { name: decl.name }),
					nameSpan,
				);
			}
			if (decl.isArray) {
				report(
					t('vba.diag.moduleKind.witheventsVariableCannotBeAnArray', { name: decl.name }),
					nameSpan,
				);
			}
			// The type must be a class that sources events. `As Object` is
			// refused outright ("Expected: identifier") and `As Collection`,
			// which has no events, with "Object does not source automation
			// events" (issue #124, measured in Excel 16.0). An intrinsic type
			// is no object at all. A host or project class is not judged here.
			const normalized = normalizeType(decl.asType);
			// `As Collection` is VBA's, unless the project has a Collection
			// of its own that declares an Event, which a WithEvents variable
			// can listen to. `As VBA.Collection` is always VBA's, in every
			// spelling the VBE reads as that name, and `[VBA.Collection]` is
			// one name no type has (issue #1493, measured in Excel, Word,
			// PowerPoint and Access 16.0).
			const parts = typeNameParts(decl.asType);
			const projectType = parts.length > 0 && parts[parts.length - 1] === 'collection'
				? projectClasses.find((candidate) => candidate.name.toLowerCase() === 'collection')
				: undefined;
			if (parts.length === 1 && parts[0] === 'vba.collection') {
				report(
					t('vba.diag.moduleKind.witheventsVariableIsDeclaredAsA', { name: decl.name, asType: decl.asType }),
					nameSpan,
				);
				continue;
			}
			if (parts.length === 2 && parts[0] === 'vba' && parts[1] === 'collection') {
				report(
					t('vba.diag.moduleKind.witheventsVariableIsDeclaredAsVba', { name: decl.name, asType: decl.asType }),
					nameSpan,
				);
				continue;
			}
			const standardModule = parts.length === 1
				? projectClasses.find((candidate) => candidate.kind === 'standardModule' && candidate.name.toLowerCase() === parts[0])
				: undefined;
			if (projectType?.kind === 'standardModule' || standardModule) {
				report(
					t('vba.diag.moduleKind.witheventsVariableIsDeclaredAsAnd', { name: decl.name, asType: decl.asType, name2: standardModule?.name ?? 'Collection' }),
					nameSpan,
				);
				continue;
			}
			const projectCollectionWithEvents = projectType !== undefined && projectType.members.some((member) => member.kind === 'event');
			if (normalized === 'object' || normalized === 'variant' || normalized === undefined) {
				report(
					t('vba.diag.moduleKind.witheventsVariableMustBeDeclaredAs', {
						name: decl.name,
						type: decl.asType ? `'${decl.asType}'` : t('vba.phrase.moduleKind.noType'),
					}),
					nameSpan,
				);
			} else if ((normalized === 'collection' && !projectCollectionWithEvents) || isKnownScalarType(normalized) || (parts.length === 1 && objectModuleWithoutEvents(parts[0]))) {
				report(
					t('vba.diag.moduleKind.witheventsVariableIsDeclaredAsWhich', { name: decl.name, asType: decl.asType }),
					nameSpan,
				);
			}
		}
	};

	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup') {
			inspect(member, false);
			continue;
		}
		if (member.kind === 'Procedure') {
			forEachVariableGroup(member.body, (group) => inspect(group, true), activity);
		}
	}
}

/**
 * A declared type's name as the VBE reads it, lowercased: line continuations
 * and spaces around the dots go, and each part loses its brackets, so
 * `[VBA] _` / `.Collection` is `vba`, `collection`. A name bracketed whole,
 * `[VBA.Collection]`, is one name with a dot in it.
 */
function typeNameParts(asType: string | undefined): string[] {
	const text = asType?.replace(/[ \t]*_[ \t]*\r?\n[ \t]*/g, '').trim();
	if (!text) {
		return [];
	}
	if (/^\[[^\]]*\]$/.test(text)) {
		return [text.slice(1, -1).trim().toLowerCase()];
	}
	return text.split(/\s*\.\s*/).map((part) => part.replace(/^\[(.*)\]$/, '$1').trim().toLowerCase());
}

/**
 * Rule: `Friend` is procedure visibility for object modules. It is not a
 * module-variable modifier and it is not valid for standard-module procedures.
 */
export function checkFriendDeclarations(
	source: string,
	mod: ModuleNode,
	moduleKind: ModuleSymbolKind,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure') {
			if (hasFriendModifier(member.modifiers) && !isObjectModuleKind(moduleKind)) {
				push(
					'friendDeclaration',
					t('vba.diag.moduleKind.friendProcedureIsOnlyValidIn', { name: member.name }),
					friendKeywordSpan(source, member.span),
				);
			}
			continue;
		}
		if (member.kind !== 'VariableGroup' || member.modifier.toLowerCase() !== 'friend') {
			continue;
		}
		push(
			'friendDeclaration',
			t('vba.diag.moduleKind.friendCanOnlyModifyProcedureDeclarations'),
			friendKeywordSpan(source, member.span),
		);
	}
}

function hasFriendModifier(modifiers: readonly string[]): boolean {
	return modifiers.some((modifier) => modifier.toLowerCase() === 'friend');
}

function friendKeywordSpan(source: string, span: Span): Span {
	const tok = statementTokensAfterLeadingLabel(source, span)
		.find((token) => tokenText(token) === 'friend');
	return tok ? absoluteSpan(span, tok) : firstTokenSpan(source, span);
}

/**
 * Rule: `Implements` is an object-module declaration-section statement. This
 * intentionally validates only placement/module-kind facts, leaving interface
 * member completeness to a later project-binder pass.
 */
export function checkImplementsStatementPlacement(
	source: string,
	mod: ModuleNode,
	moduleKind: ModuleSymbolKind,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	// Procedures above the Implements under test that could be compiled beside
	// it. One in the other arm of a `#If` chain never is (issues/58).
	const proceduresAbove: Span[] = [];
	const reportModuleKind = (hit: ImplementsStatementHit): void => {
		push(
			'implementsStatementPlacement',
			t('vba.diag.moduleKind.implementsStatementIsOnlyValidIn', { name: hit.name }),
			hit.span,
		);
	};
	const reportProcedurePlacement = (hit: ImplementsStatementHit): void => {
		push(
			'implementsStatementPlacement',
			t('vba.diag.moduleKind.implementsStatementMustAppearInThe', { name: hit.name }),
			hit.span,
		);
	};

	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure') {
			proceduresAbove.push(member.span);
			forEachStatement(member.body, (stmt) => {
				const hit = implementsStatementHit(source, stmt.span);
				if (hit) {
					reportProcedurePlacement(hit);
				}
			}, activity);
			continue;
		}
		if (member.kind !== 'Statement') {
			continue;
		}
		const hit = implementsStatementHit(source, member.span);
		if (!hit) {
			const malformed = malformedImplementsSyntax(source, member.span);
			if (malformed) {
				push('unexpectedDeclarationToken', malformed.message, malformed.span);
			}
			continue;
		}
		if (!isObjectModuleKind(moduleKind)) {
			reportModuleKind(hit);
			continue;
		}
		const compiledTogether = proceduresAbove.some(
			(prior) => !activity?.mutuallyExclusive(prior, member.span),
		);
		if (compiledTogether) {
			reportProcedurePlacement(hit);
			continue;
		}
		const malformed = malformedImplementsSyntax(source, member.span);
		if (malformed) {
			push('unexpectedDeclarationToken', malformed.message, malformed.span);
		}
	}
}

function malformedImplementsSyntax(
	source: string,
	span: Span,
): { span: Span; message: string } | undefined {
	const toks = statementTokensAfterLeadingLabel(source, span);
	if (tokenText(toks[0]) !== 'implements') {
		return undefined;
	}
	const expectedId = t('vba.phrase.malformedLines.expectedIdentifier');
	const first = toks[1];
	if (!first || first.kind === 'colon') {
		return {
			span: absoluteSpan(span, toks[0]),
			message: t('vba.diag.addressOfUse.thisIsAVbeCompileError', {
				why: t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: toks[0].rawText }),
				error: expectedId,
			}),
		};
	}
	if (!isDeclarationTypeNameToken(first)) {
		return {
			span: absoluteSpan(span, first),
			message: t('vba.diag.addressOfUse.thisIsAVbeCompileError', {
				why: t('vba.phrase.declarationsTypes.implementsNeedsInterface', { token: first.rawText }),
				error: expectedId,
			}),
		};
	}
	const dotted = incompleteQualifiedTypeAt(toks, 1, span.start, expectedId);
	if (dotted) {
		return dotted;
	}
	const afterName = consumeDeclarationTypeName(toks, 1);
	const trailing = toks[afterName];
	if (trailing && trailing.kind !== 'colon') {
		return unexpectedAfterHeaderHit(trailing, span.start);
	}
	return undefined;
}

interface ImplementsStatementHit {
	name: string;
	span: Span;
}

function implementsStatementHit(source: string, span: Span): ImplementsStatementHit | undefined {
	const toks = statementTokensAfterLeadingLabel(source, span);
	if (tokenText(toks[0]) !== 'implements') {
		return undefined;
	}
	const firstName = tokenName(toks[1]);
	if (!firstName) {
		return undefined;
	}
	let name = firstName;
	let endIndex = 1;
	while (toks[endIndex + 1]?.rawText === '.') {
		const part = tokenName(toks[endIndex + 2]);
		if (!part) {
			break;
		}
		name += `.${part}`;
		endIndex += 2;
	}
	return {
		name,
		span: {
			start: span.start + toks[1].start,
			end: span.start + toks[endIndex].end,
		},
	};
}

/**
 * Rule: `RaiseEvent` names an Event declared by the containing module, and
 * passes it one argument per parameter. Measured in Excel 16.0 (issue #213):
 * `RaiseEvent Changed(1, 2)` for `Event Changed(ByVal v As Long)` is "Wrong
 * number of arguments or invalid property assignment", and `RaiseEvent Ev`
 * for `Event Ev(ByVal a As Long)` is "Argument not optional". An Event takes
 * no Optional or ParamArray parameter, so the count is exact.
 */
export function checkRaiseEventTargets(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	moduleKind: ModuleSymbolKind = 'class',
): void {
	// The scan below lexes every physical line of every procedure, which is
	// wasted on the great majority of modules that never raise an event
	// (issue #139). A hit in a comment or string only means the scan runs.
	if (!/raiseevent/i.test(source)) {
		return;
	}
	const events = new Map<string, number | undefined>();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Event' && member.name) {
			const key = member.name.toLowerCase();
			const exact = member.params.every((param) => !param.optional && !param.paramArray);
			events.set(key, events.has(key) || !exact ? undefined : member.params.length);
		}
	}

	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		forEachStatement(member.body, (stmt) => {
			for (const span of statementAndBranchSpans(stmt)) {
				if (isObjectModuleKind(moduleKind)) {
					const toks = statementTokens(source, span);
					for (const segmentStart of statementSegmentStarts(toks)) {
						if (tokenText(toks[segmentStart]) !== 'raiseevent') {
							continue;
						}
						const next = toks[segmentStart + 1];
						if (!next || next.kind === 'colon') {
							push(
								'malformedStatement',
								t('vba.diag.fileStatements.thisIsAVbeCompileError', {
									what: t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: toks[segmentStart].rawText }),
									error: t('vba.vbeError.syntaxError'),
								}),
								absoluteSpan(span, toks[segmentStart]),
							);
						}
					}
				}
				for (const hit of raiseEventTargetHits(source, span)) {
					const key = hit.name.toLowerCase();
					if (events.has(key)) {
						const expected = events.get(key);
						if (expected !== undefined && hit.argumentCount !== undefined && hit.argumentCount !== expected) {
							push(
								'raiseEventArgumentCount',
								hit.argumentCount > expected
									? (expected === 1
										? t('vba.diag.moduleKind.eventTakesArgumentAndRaiseeventPassesSingle', { name: hit.name, argumentCount: hit.argumentCount })
										: t('vba.diag.moduleKind.eventTakesArgumentAndRaiseeventPasses', { name: hit.name, expected, argumentCount: hit.argumentCount }))
									: (expected === 1
										? t('vba.diag.moduleKind.eventTakesArgumentAndRaiseeventPasses2Single', { name: hit.name, argumentCount: hit.argumentCount })
										: t('vba.diag.moduleKind.eventTakesArgumentAndRaiseeventPasses2', { name: hit.name, expected, argumentCount: hit.argumentCount })),
								hit.span,
							);
						}
						continue;
					}
					push(
						'raiseEventUndeclaredEvent',
						t('vba.diag.moduleKind.eventIsNotDeclaredInThis', { name: hit.name }),
						hit.span,
					);
				}
			}
		}, activity);
	}
}

/** The whole-number ranges a ByVal Event parameter converts a literal to. */
const WHOLE_RANGES: Readonly<Record<string, [number, number]>> = {
	byte: [0, 255], integer: [-32768, 32767], long: [-2147483648, 2147483647],
};

/**
 * Rule: what a RaiseEvent passes its Event's parameters (issue #266,
 * measured in Excel 16.0):
 *
 *  - a named argument, `RaiseEvent Done(n:=1)`, is "Syntax error";
 *  - a variable of another type for a ByRef parameter, an Integer or a
 *    String for `n As Long`, is "ByRef argument type mismatch" (a literal,
 *    or the variable in parentheses, is a copy and compiles);
 *  - for a ByVal parameter of a number type, a string that is no number
 *    raises 13 and a whole number outside the type raises 6 at run time.
 */
export function checkRaiseEventArguments(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	if (!/raiseevent/i.test(source)) {
		return;
	}
	const events = new Map<string, ParameterNode[] | undefined>();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Event' && member.name) {
			const key = member.name.toLowerCase();
			events.set(key, events.has(key) ? undefined : member.params);
		}
	}
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		const env = typeEnvironmentFor(symbols, member);
		const procSym = procedureSymbolFor(symbols, member);
		forEachProcedureBodyLine(source, member, (lineSpan) => {
			if (activity?.isInactive(lineSpan)) {
				return;
			}
			const toks = statementTokens(source, lineSpan);
			for (const start of statementSegmentStarts(toks)) {
				const params = tokenText(toks[start]) === 'raiseevent' ? events.get(tokenName(toks[start + 1])?.toLowerCase() ?? '') : undefined;
				if (!params || toks[start + 2]?.rawText !== '(') {
					continue;
				}
				const close = matchParenFrom(toks, start + 2);
				const slots = close < 0 ? [] : splitTopLevelTokenGroups(toks.slice(start + 3, close).filter((tok) => tok.kind !== 'comment'), 0, ',');
				const eventName = toks[start + 1].rawText;
				slots.forEach((slot, k) => {
					const param = params[k];
					if (!param || slot.length === 0) {
						return;
					}
					const span = { start: lineSpan.start + slot[0].start, end: lineSpan.start + slot[slot.length - 1].end };
					if (slot[1]?.rawText === ':=') {
						push('malformedStatement', t('vba.diag.moduleKind.raiseeventPassesItsArgumentsByPosition', { token: slot[0].rawText }), span);
						return;
					}
					const expected = normalizeType(param.asType) ?? 'variant';
					if (!param.byVal && !param.isArray && slot.length === 1 && slot[0].kind === 'identifier' && expected !== 'variant') {
						const argLower = slot[0].rawText.toLowerCase();
						const isConstant = (procSym?.children ?? []).some((c) => c.kind === 'constant' && c.name.toLowerCase() === argLower)
							|| (symbols.root.children ?? []).some((c) => (c.kind === 'constant' || c.kind === 'enumMember') && c.name.toLowerCase() === argLower);
						if (isConstant) {
							return;
						}
						const actual = normalizeType(env.get(argLower));
						const sameByRef = actual === expected
							|| (actual === 'longlong' && expected === 'longptr')
							|| (actual === 'longptr' && expected === 'longlong');
						if (actual && actual !== 'variant' && !sameByRef && isKnownScalarType(actual) && isKnownScalarType(expected)) {
							push('byRefArgumentTypeMismatch', t('vba.diag.moduleKind.isDeclaredAsButParameterOf', { token: slot[0].rawText, arg: capitalized(actual), name: param.name, eventName, asType: param.asType }), span);
						}
						return;
					}
					const range = param.byVal ? WHOLE_RANGES[expected] : undefined;
					if (!range || slot.length > 2) {
						return;
					}
					if (slot.length === 1 && slot[0].kind === 'stringLiteral' && isInvalidNumericString(stringLiteralValue(slot[0].rawText))) {
						push('argumentTypeMismatch', t('vba.diag.moduleKind.argumentOfEventExpectsButGot', { name: param.name, eventName, asType: param.asType, token: slot[0].rawText }), span);
						return;
					}
					const negative = slot.length === 2 && slot[0].rawText === '-';
					const literal = slot[negative ? 1 : 0];
					const raw = literal?.kind === 'integerLiteral' && slot.length === (negative ? 2 : 1) ? parseVbaIntegerLiteral(literal.rawText) : undefined;
					const value = raw === undefined ? undefined : negative ? -raw : raw;
					if (value !== undefined && (value < range[0] || value > range[1])) {
						push('argumentTypeMismatch', t('vba.diag.moduleKind.argumentOfEventExpectsButGot2', { name: param.name, eventName, asType: param.asType, value }), span);
					}
				});
			}
		});
	}
}

function capitalized(type: string): string {
	return type.charAt(0).toUpperCase() + type.slice(1);
}

function raiseEventTargetHits(
	source: string,
	span: Span,
): Array<{ name: string; span: Span; argumentCount?: number }> {
	const toks = statementTokens(source, span);
	const hits: Array<{ name: string; span: Span; argumentCount?: number }> = [];
	// Each `:`-separated statement segment on the line may be its own RaiseEvent.
	for (const segmentStart of statementSegmentStarts(toks)) {
		if (tokenText(toks[segmentStart]) !== 'raiseevent') {
			continue;
		}
		const nameTok = toks[segmentStart + 1];
		const name = nameTok ? tokenName(nameTok) : undefined;
		if (!name) {
			continue;
		}
		hits.push({
			name,
			span: {
				start: span.start + nameTok.start,
				end: span.start + nameTok.end,
			},
			argumentCount: raiseEventArgumentCount(toks, segmentStart + 2),
		});
	}
	return hits;
}

/**
 * How many arguments a RaiseEvent passes, from the token after the event's
 * name: none when the segment ends there, else one per top-level comma group
 * inside the parentheses. Undefined when the list is not simply that.
 */
function raiseEventArgumentCount(toks: readonly VbaToken[], at: number): number | undefined {
	const next = toks[at];
	if (!next || next.kind === 'comment' || next.kind === 'colon' || next.kind === 'newline') {
		return 0;
	}
	if (next.rawText !== '(') {
		return undefined;
	}
	let depth = 0;
	let count = 0;
	let sawToken = false;
	for (let i = at; i < toks.length; i++) {
		const raw = toks[i].rawText;
		if (raw === '(') {
			depth++;
			if (depth === 1) {
				continue;
			}
		} else if (raw === ')') {
			depth--;
			if (depth === 0) {
				return sawToken ? count + 1 : 0;
			}
		} else if (depth === 1 && raw === ',') {
			count++;
			continue;
		}
		if (depth >= 1 && toks[i].kind !== 'comment') {
			sawToken = true;
		}
	}
	return undefined;
}

/**
 * Indices where each `:`-separated statement segment begins on a logical line.
 * The first segment skips a leading line-number or `Label:` prefix; subsequent
 * segments begin right after each top-level statement-separator colon. A colon
 * inside parentheses/brackets is not a separator.
 */
function statementSegmentStarts(toks: readonly VbaToken[]): number[] {
	if (toks.length === 0) {
		return [];
	}
	const starts: number[] = [];
	let depth = 0;
	let segmentStart = 0;
	// Skip a leading line-number or `Label:` on the first segment.
	if (toks.length > 1 && /^\d+$/.test(toks[0].rawText)) {
		segmentStart = 1;
	} else if (
		toks.length > 2 &&
		(toks[0].kind === 'identifier' || toks[0].kind === 'keyword') &&
		toks[1].rawText === ':'
	) {
		segmentStart = 2;
	}
	starts.push(segmentStart);
	for (let i = segmentStart; i < toks.length; i++) {
		const raw = toks[i].rawText;
		if (raw === '(' || raw === '[') {
			depth++;
		} else if (raw === ')' || raw === ']') {
			depth--;
		} else if (raw === ':' && depth === 0 && i + 1 < toks.length) {
			starts.push(i + 1);
		}
	}
	return starts;
}

/**
 * Rule: in 64-bit Office a Declare needs PtrSafe, "The code in this project
 * must be updated for use on 64-bit systems". Win64 is the host's, with the
 * default compiler constants merged in, so an active Declare is checked
 * unless the caller says the host's Win64 is off (issue #215, measured in
 * 64-bit Excel and Word). A project argument or a `#Const` Win64 does not
 * count (see hostWin64). VB6 has no PtrSafe and is never 64-bit.
 */
export function checkDeclarePtrSafeForWin64(
	source: string,
	mod: ModuleNode,
	conditionalCompilation: ConditionalCompilationEnvironment | undefined,
	host: string | undefined,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	if (host?.toLowerCase() === 'vb6') {
		return;
	}
	if (!conditionalValueTruthy(hostWin64(conditionalCompilation))) {
		return;
	}
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Declare' || member.ptrSafe) {
			continue;
		}
		push(
			'declareMissingPtrSafe',
			t('vba.diag.moduleKind.declareStatementMustIncludePtrsafeWhen', { name: member.name }),
			declaredNameSpan(source, member.span, member.name),
		);
	}
}

function conditionalValueTruthy(value: unknown): boolean {
	if (typeof value === 'boolean') {
		return value;
	}
	if (typeof value === 'number') {
		return value !== 0;
	}
	return typeof value === 'string' && value.length > 0;
}

export function checkEventHandlerModuleScope(
	source: string,
	mod: ModuleNode,
	moduleName: string,
	moduleKind: ModuleSymbolKind,
	documentType: EventHandlerDocumentType | undefined,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const actualDocumentType = eventHandlerDocumentTypeForContext({
		moduleName,
		moduleKind,
		documentType,
	});
	// A class, document or UserForm module can wire `Workbook_Open` etc. via
	// a `WithEvents Workbook As Excel.Workbook` field of the same name.
	const withEventsNames = new Set<string>();
	if (moduleKind !== 'standard') {
		for (const member of activeModuleMembers(mod, activity)) {
			if (member.kind !== 'VariableGroup' || member.isConst || !member.withEvents) {
				continue;
			}
			for (const decl of member.declarations) {
				if (!activity?.isInactive(decl.span)) {
					withEventsNames.add(decl.name.toLowerCase());
				}
			}
		}
	}
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure' || member.procKind !== 'Sub') {
			continue;
		}
		const event = eventHandlerProcedureForName(member.name);
		if (!event) {
			continue;
		}
		if (actualDocumentType === event.documentType) {
			continue;
		}
		const prefix = member.name.slice(0, member.name.indexOf('_')).toLowerCase();
		if (withEventsNames.has(prefix)) {
			continue;
		}
		const moduleDescription = describeModuleForEventHandler(moduleKind, actualDocumentType);
		push(
			'eventHandlerWrongModule',
			t('vba.diag.moduleKind.matchesAEventHandlerButThis', { name: event.name, owner: event.owner, moduleDescription }),
			declaredNameSpan(source, member.span, member.name),
		);
	}
}

function describeModuleForEventHandler(
	moduleKind: ModuleSymbolKind,
	documentType: EventHandlerDocumentType | undefined,
): string {
	if (moduleKind === 'document') {
		switch (documentType) {
			case 'workbook':
				return t('vba.phrase.moduleKind.workbookDocumentModule');
			case 'worksheet':
				return t('vba.phrase.moduleKind.worksheetDocumentModule');
			case 'chart':
				return t('vba.phrase.moduleKind.chartDocumentModule');
			case 'document':
				return t('vba.phrase.moduleKind.documentDocumentModule');
			case 'userform':
				return t('vba.phrase.moduleKind.userFormDocumentModule');
			default:
				return t('vba.phrase.moduleKind.unknownDocumentModule');
		}
	}
	switch (moduleKind) {
		case 'standard':
			return t('vba.phrase.moduleKind.standardModule');
		case 'class':
			return t('vba.phrase.moduleKind.classModule');
		case 'userform':
			return t('vba.phrase.moduleKind.userformModule');
	}
}

function isPublicModifier(value: string | undefined): boolean {
	return value?.toLowerCase() === 'public';
}
