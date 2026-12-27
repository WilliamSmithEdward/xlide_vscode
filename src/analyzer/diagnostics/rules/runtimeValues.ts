// Rule family: deterministic runtime argument/conversion values (audit #0).
//
// Extracted verbatim from analyzeModule.ts: constant arguments that are
// provably outside a runtime function's accepted range and conversions of
// provably invalid literals.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { HostObjectModel } from '../../host/excelObjectModel';
import {
	evaluateIntegerConstantExpression,
	type IntegerConstantLookup,
	resolveRawIntegerConstants,
} from '../../constants/integerConstantExpression';
import type { VbaToken } from '../../lexer/tokenKinds';
import { splitTopLevelTokenGroups } from '../../lexer/tokenHelpers';
import type {
	BodyNode,
	ModuleNode,
	Span,
} from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type {
	VbaProcedureSignature,
	VbaSymbol,
} from '../../symbols/symbolModel';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import { collectModuleLiteralIntegerConstants } from '../constExpr';
import { dateLiteralSerial } from '../../constants/dateLiteral';
import { knownArrayShapesAt, moduleOptionBase, redimShapesAt } from './arrays';
import { checkEachCounterPass, loopCountersAt } from '../loopCounters';
import { functionIntegerResult, knownFunctionResults } from '../functionResults';
import { straightLineAssignments } from '../straightLineValues';
import { foldKnownStringCalls, moduleCompare, parseDateLiteral, type KnownStringCallContext } from '../knownStringCalls';
import { bankersRound, isBareOrVbaQualifiedIntrinsicCall } from '../rules/shared';
import { fixedStringLength, moduleTypes } from '../typeFields';
import {
	callableTypeSignaturesFor,
	isKnownScalarType,
	knownLocalLiteralValuesAt,
	type KnownLocalValue,
	normalizeType,
	pickedValues,
	procedureIntegerConstantLookup,
	runtimeCallableSourceShadowed,
	sourceNameScopeFor,
	typeEnvironmentFor,
} from '../typeInference';
import {
	matchParenFrom,
	rawExpressionTokens,
	statementTokensAfterLeadingLabel,
	tokenName,
	tokenText,
	type ProcedureStatementVisitor,
} from '../walker';
import { runtimeStatementValueHits } from './runtimeValuesStatements';
import type { LocalDeclaration } from './runtimeValuesRelations';
import {
	runtimeArgumentValueHits,
	staticValueType,
	wholeNumberArguments,
} from './runtimeValuesSpecs';
import { checkRuntimeConversionValues } from './runtimeValuesConversion';
import { t } from '../../i18n';

export { checkRuntimeConversionValues, wholeNumberArguments };

const NO_COUNTER_VALUES: ReadonlyMap<string, number> = new Map();

/**
 * Rule: some runtime-library arguments have deterministic value bounds even
 * when the argument type itself is valid. This slice is VBE-oracle-backed for
 * integer bounds on selected string runtime functions, which compile but raise
 * Run-time error 5 when the value is outside the proven range.
 */
export function checkRuntimeArgumentValues(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectProcedures: ReadonlyMap<string, readonly VbaProcedureSignature[]> | undefined,
	projectIntegerConstants: ReadonlyMap<string, string | undefined> | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	hostModel?: HostObjectModel,
): ProcedureStatementVisitor {
	const moduleSignatures = callableTypeSignaturesFor(symbols, projectProcedures);
	const projectConstants = resolveRawIntegerConstants(projectIntegerConstants ?? new Map(), new Map());
	const moduleConstants = collectModuleLiteralIntegerConstants(mod, activity, projectConstants);
	const host = hostModel?.hostName?.toLowerCase();
	const compare = moduleCompare(source);
	const types = moduleTypes(source, mod, activity);
	return (member) => {
		const env = typeEnvironmentFor(symbols, member);
		const sourceNames = sourceNameScopeFor(symbols, member, projectVisibleSymbols);
		const constants = procedureIntegerConstantLookup(
			member, moduleConstants, symbols, projectVisibleSymbols, activity, hostModel,
		);
		// A local the procedure never assigns holds its default, and one whose
		// every assignment is one literal holds that (issue #118): `Asc(s)` with
		// s never assigned is Asc(""), and `Mid(s, 5, 1) = "x"` after s = "abc"
		// starts past the end.
		// Or the literal the last assignment before the statement stores
		// (issue #180).
		const valuesAt = knownLocalLiteralValuesAt(source, member, symbols, activity);
		let known: ReadonlyMap<string, KnownLocalValue> = new Map();
		// A local declared as a scalar, which `Join(n)` refuses (issue #239),
		// or as a fixed array, whose element type and dimensions Join reads.
		const locals = procedureSymbolFor(symbols, member)?.children ?? [];
		let shapesAt: ReturnType<typeof redimShapesAt> | undefined;
		let knownShapesAt: ReturnType<typeof knownArrayShapesAt> | undefined;
		let currentStmt: BodyNode | undefined;
		const declarationOf = (lower: string): LocalDeclaration | undefined => {
			const local = locals.find((child) => child.name.toLowerCase() === lower);
			if (local?.kind !== 'localVariable') {
				return undefined;
			}
			const type = normalizeType(local.asType);
			if (local.isArray && local.arrayBounds === undefined) {
				// A dynamic array may still be unallocated, which Join takes; one
				// a straight line has ReDim'd is judged as a fixed one (issue #342).
				const stmt = currentStmt;
				const shape = stmt && isLeafStatement(stmt)
					? (shapesAt ??= redimShapesAt(source, symbols, member, activity, moduleOptionBase(mod, activity))).get(stmt)?.get(lower)
					: undefined;
				return shape ? { asType: local.asType ?? 'Variant', dimensions: shape.dims.length } : undefined;
			}
			if (local.isArray) {
				return { asType: local.asType ?? 'Variant', dimensions: splitTopLevelTokenGroups(rawExpressionTokens(local.arrayBounds!), 0, ',').length };
			}
			if (type === undefined || type === 'variant') {
				// A Variant holding a block's `.Value` has two dimensions (issue #492).
				const shape = currentStmt && isLeafStatement(currentStmt) ? (knownShapesAt ??= knownArrayShapesAt(source, symbols, member, activity, moduleOptionBase(mod, activity)))(currentStmt).get(lower) : undefined;
				return shape && shape.dims.length > 1 ? { asType: 'Variant', dimensions: shape.dims.length } : undefined;
			}
			return isKnownScalarType(type) ? { asType: local.asType!, dimensions: 0 } : undefined;
		};
		const stringsFor = new Map<ReadonlyMap<string, KnownLocalValue>, { strings: ReadonlyMap<string, string>; lengths: ReadonlyMap<string, number> }>();
		const stringsAt = (values: ReadonlyMap<string, KnownLocalValue>): { strings: ReadonlyMap<string, string>; lengths: ReadonlyMap<string, number> } => {
			let out = stringsFor.get(values);
			if (!out) {
				out = {
					strings: pickedValues(values, (_lower, value) => (value.kind === 'string' && !value.contentMutated ? value.value as string : undefined)),
					lengths: pickedValues(values, (_lower, value) => (value.kind === 'string' ? (value.value as string).length : undefined)),
				};
				stringsFor.set(values, out);
			}
			return out;
		};
		let results: ReturnType<typeof knownFunctionResults> | undefined;
		// A loop counter bound to one pass's value (issue #200).
		let counterValues = NO_COUNTER_VALUES;
		const counters = loopCountersAt(source, member.body, activity);
		const lookup: IntegerConstantLookup = {
			get: (name) => {
				const counter = counterValues.size === 0 ? undefined : counterValues.get(name.toLowerCase());
				if (counter !== undefined) {
					return counter;
				}
				const constant = constants.get(name);
				if (constant !== undefined) {
					return constant;
				}
				const local = known.get(name.toLowerCase());
				if (local) {
					return local.kind === 'number' && Number.isInteger(local.value) ? (local.value as number) : undefined;
				}
				// A Date local a straight line has just set to a Date literal
				// passes its serial: Chr(d) with d = #1/2/2000# (issue #332).
				if (currentStmt && normalizeType(env.get(name.toLowerCase())) === 'date') {
					const held = (reaching ??= straightLineAssignments(source, member.body, activity)).get(currentStmt)?.get(name.toLowerCase())?.filter((tok) => tok.kind !== 'comment');
					if (held?.length === 1 && held[0].kind === 'dateLiteral') {
						return dateLiteralSerial(held[0].rawText);
					}
				}
				// `Mid(s, F())` with F a Function of the module returning 0 (issue #448).
				return functionIntegerResult(name, results ??= knownFunctionResults(source, mod, activity), member, symbols);
			},
		};
		// The locals a straight line has just set to Null (issue #364).
		let reaching: ReturnType<typeof straightLineAssignments> | undefined;
		return (stmt) => {
			known = valuesAt(stmt);
			currentStmt = stmt;
			const { strings: knownStrings, lengths: knownStringLengths } = stringsAt(known);
			// The argument's type; for a Variant local, the type of what a
			// straight line has just put in it.
			const valueType = (slot: readonly VbaToken[] | undefined): string | undefined => {
				// What a Variant holds gives its type; a typed local keeps its own:
				// `Dim a As Long: a = -0.5` holds 0, a Long (issue #664).
				const held = (lower: string): VbaToken[] | undefined =>
					(normalizeType(env.get(lower)) ?? 'variant') !== 'variant'
						? undefined
						: (reaching ??= straightLineAssignments(source, member.body, activity)).get(stmt)?.get(lower)?.filter((tok) => tok.kind !== 'comment');
				return staticValueType((slot ?? []).filter((tok) => tok.kind !== 'comment'), env, moduleSignatures, sourceNames, source, held);
			};
			const isNullSlot = (slot: readonly VbaToken[]): boolean => {
				const value = slot.filter((tok) => tok.kind !== 'comment');
				if (value.length !== 1) {
					return false;
				}
				if (tokenText(value[0]) === 'null') {
					return true;
				}
				const lower = tokenName(value[0])?.toLowerCase();
				const held = lower ? (reaching ??= straightLineAssignments(source, member.body, activity)).get(stmt)?.get(lower)?.filter((tok) => tok.kind !== 'comment') : undefined;
				return held?.length === 1 && tokenText(held[0]) === 'null';
			};
			// `Dim x As Double: x = -1.5: Chr(x)`: a local known to hold a number
			// that is not whole, or Empty, stands in as that literal (issue #332,
			// measured in Excel 16.0). A whole number already comes through the
			// lookup.
			const standIn = (slot: readonly VbaToken[]): readonly VbaToken[] => {
				const value = slot.filter((tok) => tok.kind !== 'comment');
				const lower = value.length === 1 ? tokenName(value[0])?.toLowerCase() : undefined;
				// `a = Empty` reads as the keyword, which the literal checks know.
				const reached = lower ? (reaching ??= straightLineAssignments(source, member.body, activity)).get(stmt)?.get(lower)?.filter((tok) => tok.kind !== 'comment') : undefined;
				if (reached?.length === 1 && tokenText(reached[0]) === 'empty') {
					return [{ ...value[0], kind: 'keyword', rawText: 'Empty' }];
				}
				const held = lower ? known.get(lower) : undefined;
				if (!held || held.contentMutated || held.kind !== 'number' || Number.isInteger(held.value)) {
					return slot;
				}
				// A whole-number type rounds what it is given, half to even:
				// `a = 2.5` with a a Long holds 2, `a = 1.5` holds 2 (issues #664
				// and #673, measured in Excel 16.0).
				const whole = ['byte', 'integer', 'long', 'longlong', 'longptr'].includes(normalizeType(env.get(lower ?? '')) ?? '');
				return literalTokensFor(whole ? bankersRound(held.value as number) : held.value as number, value[0]);
			};
			// A bound of Len(s) reads the length s has as the loop starts.
			const atomValue = (atom: { kind: string; name: string }, counter: { loopNode: BodyNode }): number | undefined =>
				atom.kind === 'len' ? stringsAt(valuesAt(counter.loopNode)).lengths.get(atom.name) : undefined;
			checkEachCounterPass(source, stmt.span, counters.get(stmt), atomValue, (values, report) => {
				counterValues = values;
				const stringCalls: KnownStringCallContext = {
					knownStrings,
					integerValue: (text) => evaluateIntegerConstantExpression(text, lookup),
					shadowed: (name) => runtimeCallableSourceShadowed(name, sourceNames),
					compare,
					// A Date or Variant local a straight line has just given a date literal (issue #559).
					dateOf: (lower) => {
						const held = (reaching ??= straightLineAssignments(source, member.body, activity)).get(stmt)?.get(lower)?.filter((tok) => tok.kind !== 'comment');
						const declared = normalizeType(env.get(lower));
						return held?.length === 1 && held[0].kind === 'dateLiteral' && (declared === 'date' || declared === 'variant') ? parseDateLiteral(held[0].rawText) : undefined;
					},
				};
				for (const hit of runtimeArgumentValueHits(source, stmt.span, moduleSignatures, env, lookup, stringCalls, sourceNames, host, declarationOf, isNullSlot, valueType, standIn)) {
					const raises = hit.error === 6 ? t('vba.phrase.runtimeValues.runtimeError6Code') : t('vba.vbeError.runtimeError5Code');
					report(
						'runtimeArgumentValue',
						hit.message ?? t('vba.phrase.runtimeValues.argumentIsRaisesError', { parameterName: hit.parameterName, displayName: hit.displayName, value: hit.value, raises }),
						hit.span,
					);
				}
				// A fixed-length string is always its declared length (issue #248).
				const fixedLengthOf = (slot: readonly VbaToken[]): number | undefined => fixedStringLength(slot, symbols, member, types, lookup);
				for (const hit of runtimeStatementValueHits(source, stmt.span, lookup, knownStringLengths, knownStrings, sourceNames, fixedLengthOf)) {
					report('runtimeArgumentValue', hit.message, hit.span);
				}
				for (const hit of dateDiffPastDateRange(source, stmt.span, stringCalls, lookup)) {
					report('runtimeConversionValue', hit.message, hit.span);
				}
			}, push);
			counterValues = NO_COUNTER_VALUES;
		};
	};
}

/** Literal tokens for a number, at the place of the token they stand in for: `-1.5` is `-` and `1.5`. */
function literalTokensFor(value: number, at: VbaToken): VbaToken[] {
	const magnitude = Math.abs(value);
	const literal: VbaToken = {
		...at,
		kind: Number.isInteger(magnitude) ? 'integerLiteral' : 'floatLiteral',
		rawText: String(magnitude).toUpperCase(),
	};
	return value < 0 ? [{ ...at, kind: 'operator', rawText: '-', end: at.start }, literal] : [literal];
}

/**
 * `CDate(DateDiff("s", #2/29/2000#, t))`: DateDiff gives a Variant, and CDate
 * of a Variant number past the date range raises 13, where a Long past it
 * raises 6 (issue #559, measured in Excel 16.0). The dates must be known.
 */
function dateDiffPastDateRange(
	source: string,
	span: Span,
	stringCalls: KnownStringCallContext,
	constants: IntegerConstantLookup,
): Array<{ message: string; span: Span }> {
	const toks = statementTokensAfterLeadingLabel(source, span);
	const out: Array<{ message: string; span: Span }> = [];
	for (let i = 0; i + 1 < toks.length; i++) {
		if (tokenText(toks[i]) !== 'cdate' || toks[i + 1].rawText !== '(' || !isBareOrVbaQualifiedIntrinsicCall(toks, i) || stringCalls.shadowed('cdate')) {
			continue;
		}
		const close = matchParenFrom(toks, i + 1);
		const arg = close > i + 2 ? toks.slice(i + 2, close) : [];
		if (!arg.some((tok, k) => tokenText(tok) === 'datediff' && arg[k + 1]?.rawText === '(')) {
			continue;
		}
		const folded = foldKnownStringCalls(arg, stringCalls);
		const value = folded === undefined ? undefined : evaluateIntegerConstantExpression(folded, constants);
		if (value === undefined || (value >= -657434 && value <= 2958465)) {
			continue;
		}
		out.push({
			message: t('vba.diag.runtimeValues.cdateCannotConvertTheVariantDatediff', { value }),
			span: { start: span.start + arg[0].start, end: span.start + arg[arg.length - 1].end },
		});
	}
	return out;
}
