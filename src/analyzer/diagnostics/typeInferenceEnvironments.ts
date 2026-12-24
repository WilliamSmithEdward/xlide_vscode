// Procedure type environments, declaration shapes, source name scopes, and constant lookups.

import type { HostObjectModel } from '../host/excelObjectModel';
import type { IntegerConstantLookup } from '../constants/integerConstantExpression';
import { resolveHostConstant, resolveHostGlobal, resolveHostGlobalMember } from '../host/hostModel';
import {
	resolveRuntimeConstant,
	resolveRuntimeFunction,
	resolveRuntimeObject,
} from '../runtime/vbaRuntime';
import type { ProcedureNode, Span } from '../parser/nodes';
import type { ConditionalActivityTracker } from '../conditional/conditionalCompilation';
import type { buildModuleSymbols } from '../symbols/buildModuleSymbols';
import { type VbaSymbol, isProcedureKind } from '../symbols/symbolModel';
import {
	resolveBareIdentifierBinding,
	sourceIdentifierNames,
	type BareIdentifierContext,
	type BareIdentifierResolution,
} from '../symbols/nameResolution';
import type { MemberCompletionContext } from '../completion/memberAccess';
import { procedureSymbolFor } from './analysisContext';
import type { InferredArgumentType } from './callExtraction';
import {
	collectBodyLiteralIntegerConstants,
	externalIntegerConstantValue,
	numericExternalConstantValue,
} from './constExpr';
import { rawExpressionTokens } from './walker';
import {
	type KnownLocalValue,
	LayeredMap,
	LayeredSet,
	defTypeOf,
	isNonCallableSymbol,
	moduleNonCallableSymbols,
	normalizeType,
	perProcedureCache,
	stringLiteralValue,
} from './typeInferencePrimitives';

// Per-procedure environments, memoized per pass (audit #5): every type rule
// used to rebuild these for each procedure it visited.
const TYPE_ENVIRONMENTS = new WeakMap<
	ReturnType<typeof buildModuleSymbols>,
	WeakMap<ProcedureNode, ReadonlyMap<string, string>>
>();
const DECLARATION_SHAPE_ENVIRONMENTS = new WeakMap<
	ReturnType<typeof buildModuleSymbols>,
	WeakMap<ProcedureNode, ReadonlyMap<string, DeclaredValueShape>>
>();
const SOURCE_NAME_SCOPES = new WeakMap<
	ReturnType<typeof buildModuleSymbols>,
	WeakMap<
		ProcedureNode,
		{ projectVisibleSymbols: readonly VbaSymbol[] | undefined; result: SourceNameScope }
	>
>();

// Module-level portion of the type environment, cached per symbols instance:
// environments are built per procedure, so re-walking (and re-lowercasing)
// every module-level declaration for each procedure is O(procedures x
// declarations) on large modules. Procedure entries overwrite module entries in
// the clone exactly as they did in the single-pass build.
const TYPE_ENV_MODULE_BASE = new WeakMap<ReturnType<typeof buildModuleSymbols>, Map<string, string>>();

function typeEnvModuleBase(symbols: ReturnType<typeof buildModuleSymbols>): Map<string, string> {
	const cached = TYPE_ENV_MODULE_BASE.get(symbols);
	if (cached) {
		return cached;
	}
	const base = new Map<string, string>();
	for (const sym of symbols.root.children ?? []) {
		const type = sym.asType ?? (sym.kind === 'moduleVariable' ? defTypeOf(symbols, sym.name) : undefined);
		if (type && !isProcedureKind(sym.kind)) {
			base.set(sym.name.toLowerCase(), type);
		}
	}
	TYPE_ENV_MODULE_BASE.set(symbols, base);
	return base;
}

/**
 * A symbol's declared value type, or its module's DefType for one declared
 * with no type; undefined is Variant. The implicit type is resolved only in
 * the module that owns the declaration.
 */
export function effectiveDeclaredValueType(symbols: ReturnType<typeof buildModuleSymbols>, symbol: VbaSymbol): string | undefined {
	if (symbol.asType || symbol.paramArray || symbol.moduleName.toLowerCase() !== symbols.moduleName.toLowerCase()) {
		return symbol.asType;
	}
	return symbol.kind === 'localVariable' || symbol.kind === 'parameter' || symbol.kind === 'moduleVariable'
		|| symbol.kind === 'function' || symbol.kind === 'propertyGet'
		? defTypeOf(symbols, symbol.name)
		: undefined;
}

export function typeEnvironmentFor(
	symbols: ReturnType<typeof buildModuleSymbols>,
	proc: ProcedureNode,
): ReadonlyMap<string, string> {
	const cache = perProcedureCache(TYPE_ENVIRONMENTS, symbols);
	const cached = cache.get(proc);
	if (cached) {
		return cached;
	}
	const own = new Map<string, string>();
	const procSym = procedureSymbolFor(symbols, proc);
	const returnType = returnAssignmentTypeFor(proc)
		?? ((proc.procKind === 'Function' || proc.procKind === 'PropertyGet') && !proc.typeSuffix ? defTypeOf(symbols, proc.name) : undefined);
	if (returnType) {
		own.set(proc.name.toLowerCase(), returnType);
	}
	for (const child of procSym?.children ?? []) {
		const type = effectiveDeclaredValueType(symbols, child);
		if (type) {
			own.set(child.name.toLowerCase(), type);
		}
	}
	// A name the procedure assigns with no declaration is a local the DefType
	// types (issue #285), unless it is a host global such as StatusBar or a
	// VBA function such as Mid.
	for (const name of symbols.implicitLocals?.get(proc.span.start) ?? []) {
		const type = defTypeOf(symbols, name);
		if (type && !own.has(name) && !resolveHostGlobal(name, undefined) && !resolveHostGlobalMember(name, undefined) && !resolveRuntimeFunction(name)) {
			own.set(name, type);
		}
	}
	const out = new LayeredMap(typeEnvModuleBase(symbols), own);
	cache.set(proc, out);
	return out;
}

export interface DeclaredValueShape {
	asType?: string;
	isArray: boolean;
	isFixedArray: boolean;
}

// Mirror of typeEnvModuleBase for declaration shapes. The shape objects are
// treated as read-only by every consumer, so clones share them safely.
const DECLARATION_SHAPE_MODULE_BASE = new WeakMap<
	ReturnType<typeof buildModuleSymbols>,
	Map<string, DeclaredValueShape>
>();

function declarationShapeModuleBase(
	symbols: ReturnType<typeof buildModuleSymbols>,
): Map<string, DeclaredValueShape> {
	const cached = DECLARATION_SHAPE_MODULE_BASE.get(symbols);
	if (cached) {
		return cached;
	}
	const base = new Map<string, DeclaredValueShape>();
	for (const sym of symbols.root.children ?? []) {
		if (isValueDeclarationSymbol(sym)) {
			base.set(sym.name.toLowerCase(), {
				asType: effectiveDeclaredValueType(symbols, sym),
				isArray: sym.isArray === true,
				isFixedArray: sym.arrayBounds !== undefined,
			});
		}
	}
	DECLARATION_SHAPE_MODULE_BASE.set(symbols, base);
	return base;
}

export function declarationShapeEnvironmentFor(
	symbols: ReturnType<typeof buildModuleSymbols>,
	proc: ProcedureNode,
): ReadonlyMap<string, DeclaredValueShape> {
	const cache = perProcedureCache(DECLARATION_SHAPE_ENVIRONMENTS, symbols);
	const cached = cache.get(proc);
	if (cached) {
		return cached;
	}
	const own = new Map<string, DeclaredValueShape>();
	const procSym = procedureSymbolFor(symbols, proc);
	const returnType = returnAssignmentTypeFor(proc)
		?? ((proc.procKind === 'Function' || proc.procKind === 'PropertyGet') && !proc.typeSuffix ? defTypeOf(symbols, proc.name) : undefined);
	if (returnType) {
		own.set(proc.name.toLowerCase(), {
			asType: returnType,
			isArray: returnAssignmentIsArray(proc),
			isFixedArray: false,
		});
	}
	for (const child of procSym?.children ?? []) {
		if (isValueDeclarationSymbol(child)) {
			own.set(child.name.toLowerCase(), {
				asType: effectiveDeclaredValueType(symbols, child),
				isArray: child.isArray === true,
				isFixedArray: child.arrayBounds !== undefined,
			});
		}
	}
	const out = new LayeredMap(declarationShapeModuleBase(symbols), own);
	cache.set(proc, out);
	return out;
}

function isValueDeclarationSymbol(sym: VbaSymbol): boolean {
	return (
		sym.kind === 'parameter' ||
		sym.kind === 'localVariable' ||
		sym.kind === 'moduleVariable' ||
		sym.kind === 'constant'
	);
}

export interface SourceDeclaredType {
	resolved: boolean;
	asType?: string;
	/** What the resolved binding is: a variable, a constant, a parameter, a procedure. */
	kind?: VbaSymbol['kind'];
	/** Whether the binding is an array, whose element type `asType` then is. */
	isArray?: boolean;
	/** A Const's value, when it is one string literal: `Const K = "abc"` (issue #255). */
	stringValue?: string;
}

/** The value of a Const that is one string literal, or undefined. */
export function constantStringValue(symbol: VbaSymbol): string | undefined {
	if (symbol.kind !== 'constant' || symbol.defaultRaw === undefined) {
		return undefined;
	}
	const toks = rawExpressionTokens(symbol.defaultRaw);
	return toks.length === 1 && toks[0].kind === 'stringLiteral' ? stringLiteralValue(toks[0].rawText) : undefined;
}

const MODULE_STRING_CONSTANTS = new WeakMap<ReturnType<typeof buildModuleSymbols>, ReadonlyMap<string, string>>();

/**
 * The String Consts a procedure sees, each one string literal, by lowercased
 * name (issue #255). A local or parameter of the same name hides a module's.
 */
export function stringConstantsInScope(symbols: ReturnType<typeof buildModuleSymbols>, proc: ProcedureNode): Map<string, string> {
	let module = MODULE_STRING_CONSTANTS.get(symbols);
	if (!module) {
		const constants = new Map<string, string>();
		for (const symbol of symbols.root.children ?? []) {
			const value = constantStringValue(symbol);
			if (value !== undefined) {
				constants.set(symbol.name.toLowerCase(), value);
			}
		}
		module = constants;
		MODULE_STRING_CONSTANTS.set(symbols, module);
	}
	// Keep the public result mutable without exposing the shared module table.
	const out = new Map(module);
	for (const symbol of procedureSymbolFor(symbols, proc)?.children ?? []) {
		const value = constantStringValue(symbol);
		if (value !== undefined) {
			out.set(symbol.name.toLowerCase(), value);
		} else {
			out.delete(symbol.name.toLowerCase());
		}
	}
	return out;
}

export type SourceDeclaredTypeResolver = (name: string) => SourceDeclaredType;
export type SourceQualifiedDeclaredTypeResolver = (qualifier: string, name: string) => SourceDeclaredType;

export interface SourceDeclaredShape {
	resolved: boolean;
	shape?: DeclaredValueShape;
}

export function declaredTypeForSourceBinding(
	symbols: ReturnType<typeof buildModuleSymbols>,
	procSym: VbaSymbol | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	name: string,
	context: BareIdentifierContext,
): SourceDeclaredType {
	const binding = sourceIdentifierBinding(
		symbols,
		procSym,
		projectVisibleSymbols,
		name,
		context,
	);
	if (binding.scope === 'unresolved' || binding.scope === 'ambiguous') {
		return { resolved: binding.scope === 'ambiguous' };
	}
	const typed = binding.definitions.find((definition) => effectiveDeclaredValueType(symbols, definition));
	return { resolved: true, asType: typed ? effectiveDeclaredValueType(symbols, typed) : undefined };
}

export function declaredValueTypeForSourceBinding(
	symbols: ReturnType<typeof buildModuleSymbols>,
	procSym: VbaSymbol | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	name: string,
): SourceDeclaredType {
	const binding = sourceIdentifierBinding(
		symbols,
		procSym,
		projectVisibleSymbols,
		name,
		'expression',
	);
	if (binding.scope === 'unresolved' || binding.scope === 'ambiguous') {
		return { resolved: binding.scope === 'ambiguous' };
	}
	const valueDefinitions = binding.definitions.filter(isValueDeclarationSymbol);
	if (valueDefinitions.length === 0) {
		return { resolved: false };
	}
	const typed = valueDefinitions.find((definition) => effectiveDeclaredValueType(symbols, definition));
	const chosen = typed ?? valueDefinitions[0];
	const stringValue = valueDefinitions.length === 1 ? constantStringValue(chosen) : undefined;
	return { resolved: true, asType: effectiveDeclaredValueType(symbols, chosen), kind: chosen.kind, isArray: chosen.isArray === true, ...(stringValue !== undefined ? { stringValue } : {}) };
}

export function declaredValueTypeForQualifiedSourceBinding(
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	qualifier: string,
	name: string,
): SourceDeclaredType {
	const qualifierLower = qualifier.toLowerCase();
	const nameLower = name.toLowerCase();
	const candidates = [
		...(symbols.moduleName.toLowerCase() === qualifierLower
			? symbols.root.children ?? []
			: []),
		...(projectVisibleSymbols ?? []).filter(
			(symbol) => symbol.moduleName.toLowerCase() === qualifierLower,
		),
	];
	if (candidates.length === 0) {
		return { resolved: false };
	}
	const matchingValues = candidates.filter(
		(symbol) =>
			symbol.name.toLowerCase() === nameLower &&
			isValueDeclarationSymbol(symbol),
	);
	if (matchingValues.length === 0) {
		return { resolved: true };
	}
	const typed = matchingValues.find((definition) => effectiveDeclaredValueType(symbols, definition));
	const chosen = typed ?? matchingValues[0];
	return {
		resolved: true,
		asType: effectiveDeclaredValueType(symbols, chosen),
		kind: chosen.kind,
		isArray: chosen.isArray === true,
	};
}

/**
 * The two lookups an expression-typing pass needs, closed over one procedure's
 * scope: a bare name's declared value type, and a `Qualifier.Name` member's.
 */
export function sourceBindingTypeResolvers(
	symbols: ReturnType<typeof buildModuleSymbols>,
	procSym: VbaSymbol | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
): {
	resolveExpressionType: (name: string) => SourceDeclaredType;
	resolveQualifiedExpressionType: (qualifier: string, name: string) => SourceDeclaredType;
} {
	return {
		resolveExpressionType: (name) =>
			declaredValueTypeForSourceBinding(symbols, procSym, projectVisibleSymbols, name),
		resolveQualifiedExpressionType: (qualifier, name) => {
			const qualified = declaredValueTypeForQualifiedSourceBinding(symbols, projectVisibleSymbols, qualifier, name);
			return qualified.resolved
				? qualified
				: typeFieldDeclaredType(symbols, procSym, projectVisibleSymbols, qualifier, name) ?? qualified;
		},
	};
}

/**
 * The declared type of a field of a user-defined type a variable holds:
 * `t.i` with `Dim t As T1` and `i As Integer` in T1 (issue #369). An array
 * field is left to the shape rules.
 */
export function typeFieldDeclaredType(
	symbols: ReturnType<typeof buildModuleSymbols>,
	procSym: VbaSymbol | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	variable: string,
	field: string,
): SourceDeclaredType | undefined {
	const holder = declaredValueTypeForSourceBinding(symbols, procSym, projectVisibleSymbols, variable);
	const typeName = holder.resolved ? holder.asType?.split('.').pop()?.trim().toLowerCase() : undefined;
	if (!typeName || holder.kind === 'constant') {
		return undefined;
	}
	const userType = [...(symbols.root.children ?? []), ...(projectVisibleSymbols ?? [])]
		.find((symbol) => symbol.kind === 'type' && symbol.name.toLowerCase() === typeName);
	const member = userType?.children?.find((child) => child.kind === 'typeField' && child.name.toLowerCase() === field.toLowerCase());
	return member && !member.isArray ? { resolved: true, asType: member.asType } : undefined;
}

export function declaredShapeForSourceBinding(
	symbols: ReturnType<typeof buildModuleSymbols>,
	procSym: VbaSymbol | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	name: string,
	context: BareIdentifierContext,
): SourceDeclaredShape {
	const binding = sourceIdentifierBinding(
		symbols,
		procSym,
		projectVisibleSymbols,
		name,
		context,
	);
	if (binding.scope === 'unresolved' || binding.scope === 'ambiguous') {
		return { resolved: binding.scope === 'ambiguous' };
	}
	const shaped = binding.definitions.find(
		(definition) => effectiveDeclaredValueType(symbols, definition) || definition.isArray === true,
	);
	return {
		resolved: true,
		shape: {
			asType: shaped ? effectiveDeclaredValueType(symbols, shaped) : undefined,
			isArray: shaped?.isArray === true,
			isFixedArray: shaped?.arrayBounds !== undefined,
		},
	};
}

export interface SourceNameScope {
	/**
	 * Non-callable names visible at the current expression/call site. These block
	 * bare callable resolution before same-module, project, or runtime signatures.
	 */
	callableShadows: { has(lowerName: string): boolean };
	/**
	 * Any source-backed identifier visible in the current procedure. These block
	 * runtime fallback once source/project callable signatures have not resolved.
	 */
	runtimeShadows: { has(lowerName: string): boolean };
	/**
	 * The variables a `Name.` receiver can mean instead of the module called
	 * Name: the procedure's locals and parameters and the current module's
	 * variables. See moduleQualifierShadowed.
	 */
	variableShadows: { has(lowerName: string): boolean };
}

export function sourceNameScopeFor(
	symbols: ReturnType<typeof buildModuleSymbols>,
	proc: ProcedureNode,
	projectVisibleSymbols?: readonly VbaSymbol[],
): SourceNameScope {
	const cache = perProcedureCache(SOURCE_NAME_SCOPES, symbols);
	const cached = cache.get(proc);
	if (cached && cached.projectVisibleSymbols === projectVisibleSymbols) {
		return cached.result;
	}
	const own = new Set<string>();
	const variables = new Set<string>();
	const procSym = procedureSymbolFor(symbols, proc);
	const runtimeShadows = sourceIdentifierNames({
		currentModule: symbols,
		enclosingProcedure: procSym,
		projectVisibleSymbols,
	});
	for (const child of procSym?.children ?? []) {
		const lower = child.name.toLowerCase();
		if (isNonCallableSymbol(child)) {
			own.add(lower);
		}
		if (child.kind === 'localVariable' || child.kind === 'parameter') {
			variables.add(lower);
		}
	}
	const moduleNonCallables = moduleNonCallableSymbols(symbols);
	const callableShadows = new LayeredSet(moduleNonCallables, own);
	for (const [lower, sym] of moduleNonCallables) {
		if (sym.kind === 'moduleVariable') {
			variables.add(lower);
		}
	}
	const result: SourceNameScope = { callableShadows, runtimeShadows, variableShadows: variables };
	cache.set(proc, { projectVisibleSymbols, result });
	return result;
}

export function sourceIdentifierBinding(
	symbols: ReturnType<typeof buildModuleSymbols>,
	procSym: VbaSymbol | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	name: string,
	context: BareIdentifierContext,
): BareIdentifierResolution {
	return resolveBareIdentifierBinding({
		currentModule: symbols,
		enclosingProcedure: procSym,
		projectVisibleSymbols,
		name,
		context,
	});
}

export function sourceIdentifierBound(
	symbols: ReturnType<typeof buildModuleSymbols>,
	procSym: VbaSymbol | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	name: string,
	context: BareIdentifierContext,
): boolean {
	return sourceIdentifierBinding(
		symbols,
		procSym,
		projectVisibleSymbols,
		name,
		context,
	).scope !== 'unresolved';
}

/**
 * The integer-constant lookup for one procedure: its own `Const`s over the
 * module's, resolved the way names resolve from inside that procedure.
 */
export function procedureIntegerConstantLookup(
	member: ProcedureNode,
	moduleConstants: ReadonlyMap<string, number | undefined>,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	activity: ConditionalActivityTracker | undefined,
	model?: HostObjectModel,
): IntegerConstantLookup {
	const own = new Map<string, number | undefined>();
	collectBodyLiteralIntegerConstants(member.body, own, activity);
	return scopedIntegerConstantLookup(
		own.size === 0 ? moduleConstants : new LayeredMap(moduleConstants, own),
		symbols,
		procedureSymbolFor(symbols, member),
		projectVisibleSymbols,
		model,
	);
}

/**
 * `constants`, then the whole-number value a local holds at the statement
 * (issue #238): `zz = 12` then `arr(zz)`, `zz = -1` then `ReDim a(zz)`.
 */
export function withKnownLocals(
	constants: IntegerConstantLookup,
	known: ReadonlyMap<string, KnownLocalValue>,
): IntegerConstantLookup {
	return {
		get: (name) => {
			const constant = constants.get(name);
			if (constant !== undefined) {
				return constant;
			}
			const local = known.get(name.toLowerCase());
			return local?.kind === 'number' && Number.isInteger(local.value) ? (local.value as number) : undefined;
		},
	};
}

export function scopedIntegerConstantLookup(
	constants: ReadonlyMap<string, number | undefined>,
	symbols: ReturnType<typeof buildModuleSymbols>,
	procSym: VbaSymbol | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	model?: HostObjectModel,
): IntegerConstantLookup {
	return {
		get(name: string): number | undefined {
			const key = name.toLowerCase();
			if (key.includes('.')) {
				if (constants.has(key)) {
					return constants.get(key);
				}
				return externalIntegerConstantValue(key, model);
			}
			const binding = sourceIdentifierBinding(
				symbols,
				procSym,
				projectVisibleSymbols,
				name,
				'expression',
			);
			if (binding.scope === 'unresolved') {
				if (constants.has(key)) {
					return constants.get(key);
				}
				return externalIntegerConstantValue(key, model);
			}
			if (
				binding.scope === 'ambiguous' ||
				binding.definitions.some((definition) => !isIntegerConstantBindingSymbol(definition))
			) {
				return undefined;
			}
			return constants.get(key);
		},
	};
}

export function inferBareExternalConstantExpressionType(
	name: string,
	span: Span,
	sourceNames?: SourceNameScope,
	model?: HostObjectModel,
): InferredArgumentType | undefined {
	if (runtimeCallableSourceShadowed(name, sourceNames)) {
		return undefined;
	}
	const candidates = [
		inferredExternalConstant(name, resolveRuntimeConstant(name)),
		inferredExternalConstant(name, resolveHostConstant(name, model)),
	].filter((candidate): candidate is InferredArgumentType => candidate !== undefined);
	if (candidates.length !== 1) {
		return undefined;
	}
	return { ...candidates[0], span };
}

export function inferBareExternalObjectExpressionType(
	name: string,
	span: Span,
	sourceNames?: SourceNameScope,
	memberCtx?: MemberCompletionContext,
): InferredArgumentType | undefined {
	if (runtimeCallableSourceShadowed(name, sourceNames)) {
		return undefined;
	}
	const hostType = resolveHostGlobal(name, memberCtx?.model);
	if (hostType) {
		return { type: hostType, label: `${name} As ${hostType}`, span };
	}
	const runtimeObject = resolveRuntimeObject(name);
	if (runtimeObject) {
		return { type: runtimeObject.type, label: `${name} As ${runtimeObject.type}`, span };
	}
	return undefined;
}

const HOST_CONSTANT_QUALIFIERS = new Set(['excel', 'word', 'powerpoint', 'access', 'office']);

export function inferQualifiedExternalConstantExpressionType(
	qualifier: string,
	name: string,
	span: Span,
	model?: HostObjectModel,
): InferredArgumentType | undefined {
	const lower = qualifier.toLowerCase();
	if (lower === 'vba') {
		const inferred = inferredExternalConstant(`${qualifier}.${name}`, resolveRuntimeConstant(name));
		return inferred ? { ...inferred, span } : undefined;
	}
	// Resolved against the CURRENT host's model: `Word.wdRed` answers in a
	// Word module, misses in an Excel one (issue #24).
	if (HOST_CONSTANT_QUALIFIERS.has(lower)) {
		const inferred = inferredExternalConstant(`${qualifier}.${name}`, resolveHostConstant(name, model));
		return inferred ? { ...inferred, span } : undefined;
	}
	return undefined;
}

function inferredExternalConstant(
	displayName: string,
	constant: { type?: string; value?: string | number } | undefined,
): InferredArgumentType | undefined {
	if (!constant) {
		return undefined;
	}
	const declaredType = constant.type;
	const normalizedDeclared = normalizeType(declaredType);
	const numericValue = numericExternalConstantValue(constant.value);
	if (numericValue !== undefined) {
		return {
			type: 'Long',
			label: `${displayName} As ${declaredType ?? 'Long'}`,
			span: { start: 0, end: 0 },
			numericValue,
			numericText: displayName,
			// Mark this as a named-constant origin so overflow diagnostics phrase
			// it as a constant value rather than a "numeric literal".
			numericConstantName: displayName,
		};
	}
	if (normalizedDeclared === 'string') {
		return {
			type: 'String',
			label: `${displayName} As ${declaredType ?? 'String'}`,
			span: { start: 0, end: 0 },
		};
	}
	return undefined;
}

function isIntegerConstantBindingSymbol(symbol: VbaSymbol): boolean {
	return symbol.kind === 'constant' || symbol.kind === 'enumMember';
}

export function bareCallableSourceShadowed(
	name: string,
	sourceNames: SourceNameScope | undefined,
): boolean {
	return sourceNames?.callableShadows.has(name.toLowerCase()) === true;
}

export function runtimeCallableSourceShadowed(
	name: string,
	sourceNames: SourceNameScope | undefined,
): boolean {
	// A Public Function InStr compiles, and `InStr(0, "abc", "a")` still calls
	// VBA's, which raises 5 (issue #280, measured in Excel 16.0).
	const lower = name.toLowerCase();
	return lower !== 'instr' && sourceNames?.runtimeShadows.has(lower) === true;
}

export function returnAssignmentTypeFor(proc: ProcedureNode): string | undefined {
	return (proc.procKind === 'Function' || proc.procKind === 'PropertyGet')
		? proc.returnType
		: undefined;
}

function returnAssignmentIsArray(proc: ProcedureNode): boolean {
	return /\(\s*\)\s*$/i.test(returnAssignmentTypeFor(proc) ?? '');
}
