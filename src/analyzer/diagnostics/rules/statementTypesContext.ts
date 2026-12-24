// Shared context, symbol lookup, and diagnostic helpers for statementTypes rules.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import { resolveHostEnum } from '../../host/hostModel';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { Span } from '../../parser/nodes';
import { resolveRuntimeFunction, resolveVbaLibraryQualifier } from '../../runtime/vbaRuntime';
import type { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { VbaSymbol } from '../../symbols/symbolModel';
import type { PushFn } from '../analysisContext';
import type { ModuleTypes } from '../typeFields';
import { isKnownScalarType, normalizeType, sourceIdentifierBinding } from '../typeInference';
import { tokenText } from '../walker';

/** What a variable holds, as far as these rules care. */
export type Category = 'variant' | 'number' | 'date' | 'string' | 'boolean' | 'object' | 'udt' | 'class';

const NUMBER_TYPES = new Set(['byte', 'integer', 'long', 'longlong', 'longptr', 'currency', 'single', 'double', 'decimal']);

/** The type each type-declaration character stands for. */
export const SUFFIX_TYPES: Readonly<Record<string, string>> = {
	'%': 'integer', '&': 'long', '^': 'longlong', '@': 'currency', '!': 'single', '#': 'double', '$': 'string',
};

export interface StatementTypesContext {
	source: string;
	symbols: ReturnType<typeof buildModuleSymbols>;
	projectVisibleSymbols: readonly VbaSymbol[] | undefined;
	activity: ConditionalActivityTracker | undefined;
	push: PushFn;
	udts: ReadonlySet<string>;
	enums: ReadonlySet<string>;
	/** Whether an untyped variable is a Variant, which a Deftype line changes. */
	untypedIsVariant: boolean;
	/** The Types this module declares, with their fields. */
	types: ModuleTypes;
	/** The project's class, document and UserForm names. */
	classes: ReadonlySet<string>;
	/** Whether each module Type holds an object, as far as it has been read. */
	holdsObject: Map<string, boolean | undefined>;
	/** First variable-size member of each module Type, memoized to break UDT cycles/DAGs. */
	variableSize: Map<string, string | undefined>;
	/** The Types and Enums this module declares, lowercased. */
	ownTypes: ReadonlySet<string>;
}

/** The single variable a bare name binds to, or undefined. */
export function variableNamed(ctx: StatementTypesContext, procSym: VbaSymbol | undefined, name: string): VbaSymbol | undefined {
	const binding = sourceIdentifierBinding(ctx.symbols, procSym, ctx.projectVisibleSymbols, name, 'expression');
	if (binding.scope === 'unresolved' || binding.scope === 'ambiguous' || binding.definitions.length !== 1) {
		return undefined;
	}
	const [definition] = binding.definitions;
	return definition.kind === 'localVariable' || definition.kind === 'moduleVariable' || definition.kind === 'parameter'
		? definition
		: undefined;
}

/**
 * The type a Function of the module or project returns, where it returns no
 * array and its type is known: its As clause, or Variant for one of this
 * module with none when no Deftype line could type it. Another module's
 * Function with no As clause is left unknown, since a Deftype line there may
 * type it.
 */
export function functionReturnTypeNamed(ctx: StatementTypesContext, procSym: VbaSymbol | undefined, name: string): string | undefined {
	const binding = sourceIdentifierBinding(ctx.symbols, procSym, ctx.projectVisibleSymbols, name, 'expression');
	if (binding.scope === 'unresolved' || binding.scope === 'ambiguous' || binding.definitions.length !== 1) {
		return undefined;
	}
	const [definition] = binding.definitions;
	if (definition.kind !== 'function' || definition.isArray) {
		return undefined;
	}
	return definition.asType
		?? (ctx.untypedIsVariant && definition.moduleName === ctx.symbols.moduleName ? 'Variant' : undefined);
}

/** The scalar type a Function of the module or project returns, when the name is one. */
export function scalarFunctionNamed(ctx: StatementTypesContext, procSym: VbaSymbol | undefined, name: string): string | undefined {
	const binding = sourceIdentifierBinding(ctx.symbols, procSym, ctx.projectVisibleSymbols, name, 'expression');
	// VBA's own `CStr(1)`, where no name of the project hides it (issue #612,
	// measured in Excel 16.0).
	if (binding.scope === 'unresolved') {
		const runtime = resolveRuntimeFunction(name);
		const type = runtime?.kind === 'function' ? normalizeType(runtime.returns) : undefined;
		return type && type !== 'variant' && isKnownScalarType(type) ? runtime!.returns : undefined;
	}
	if (binding.scope === 'ambiguous' || binding.definitions.length !== 1) {
		return undefined;
	}
	const [definition] = binding.definitions;
	const type = normalizeType(definition.asType);
	return (definition.kind === 'function' || (definition.kind === 'declare' && definition.declareKind === 'Function'))
		&& !definition.isArray && type && type !== 'variant' && type !== 'object' && isKnownScalarType(type)
		? definition.asType
		: undefined;
}

export function category(ctx: StatementTypesContext, symbol: VbaSymbol | undefined): Category | undefined {
	if (!symbol || symbol.isArray) {
		return undefined;
	}
	const type = normalizeType(symbol.asType);
	if (!type) {
		return ctx.untypedIsVariant ? 'variant' : undefined;
	}
	if (type === 'variant') {
		return 'variant';
	}
	const bareType = type.includes('.') ? type.slice(type.lastIndexOf('.') + 1) : type;
	if (
		NUMBER_TYPES.has(type)
		|| ctx.enums.has(type)
		|| ctx.enums.has(bareType)
		|| resolveVbaLibraryQualifier(bareType)?.constants !== undefined
		|| resolveHostEnum(symbol.asType ?? type) !== undefined
	) {
		return 'number';
	}
	if (type === 'date' || type === 'string' || type === 'boolean' || type === 'object') {
		return type;
	}
	if (ctx.udts.has(type)) {
		return 'udt';
	}
	// A name no scalar type or Enum claims is a class: Collection, Range, a
	// class module.
	return isKnownScalarType(type) ? undefined : 'class';
}

/** A name that binds to a Const or an Enum member. */
export function isConstantName(ctx: StatementTypesContext, procSym: VbaSymbol | undefined, name: string): boolean {
	const binding = sourceIdentifierBinding(ctx.symbols, procSym, ctx.projectVisibleSymbols, name, 'expression');
	return binding.scope !== 'ambiguous' && binding.scope !== 'unresolved'
		&& binding.definitions.length > 0
		&& binding.definitions.every((definition) => definition.kind === 'constant' || definition.kind === 'enumMember');
}

export function variableRequired(ctx: StatementTypesContext, name: string, span: Span): void {
	ctx.push(
		'variableRequired',
		`'${name}' is a constant, and a constant cannot be assigned to here. This is a VBE compile error: Variable required - can't assign to this expression.`,
		span,
	);
}

export function udtMismatch(ctx: StatementTypesContext, name: string, span: Span): void {
	ctx.push(
		'udtValueMismatch',
		`'${name}' is a user-defined type, which cannot be used as a single value here. This is a VBE compile error: Type mismatch.`,
		span,
	);
}

export function udtCoercion(ctx: StatementTypesContext, name: string, span: Span): void {
	ctx.push(
		'udtVariantCoercion',
		`'${name}' is a user-defined type, and a Variant cannot hold one declared in a standard module or a private class. This is a VBE compile error: Only user-defined types defined in public object modules can be coerced to or from a variant or passed to late-bound functions.`,
		span,
	);
}

/** The index of the `(` after a statement's Mid or MidB, with `$` or not; undefined for another statement. */
export function midStatementOpen(toks: readonly VbaToken[]): number | undefined {
	const head = tokenText(toks[0]);
	if (head !== 'mid' && head !== 'midb') {
		return undefined;
	}
	const open = toks[1]?.rawText === '$' ? 2 : 1;
	return toks[open]?.rawText === '(' ? open : undefined;
}
