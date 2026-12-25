// Shared type-inference primitives, caches, type-name normalizers, and token helpers.

import type { VbaToken } from '../lexer/tokenKinds';
import { IDENT_RE } from '../lexer/tokenHelpers';
import { resolveHostEnum } from '../host/hostModel';
import { VBA_RUNTIME_CONSTANTS } from '../runtime/vbaRuntime';
import { resolveScalarPrimitiveType, resolveStdoleEnum } from '../runtime/vbaScalarAliases';
import type { ProcedureNode, Span } from '../parser/nodes';
import type { buildModuleSymbols } from '../symbols/buildModuleSymbols';
import { type VbaSymbol, defTypeFor, isProcedureKind } from '../symbols/symbolModel';
import {
	resolveMemberCompletionNamed,
	type MemberCompletion,
	type MemberCompletionContext,
} from '../completion/memberAccess';
import { isInvalidNumericString } from './stringConversion';

export function resolveExactMemberCompletion(
	source: string,
	memberName: string,
	memberEndOffset: number,
	memberCtx: MemberCompletionContext,
): MemberCompletion | undefined {
	return resolveMemberCompletionNamed(source, memberEndOffset, memberName, memberCtx);
}

export function perProcedureCache<V>(
	store: WeakMap<ReturnType<typeof buildModuleSymbols>, WeakMap<ProcedureNode, V>>,
	symbols: ReturnType<typeof buildModuleSymbols>,
): WeakMap<ProcedureNode, V> {
	let byProc = store.get(symbols);
	if (!byProc) {
		byProc = new WeakMap<ProcedureNode, V>();
		store.set(symbols, byProc);
	}
	return byProc;
}

/**
 * A procedure's view of a module-level table: the procedure's own entries
 * over the module's, read through without copying. The per-procedure
 * environments used to copy the whole module table for every procedure,
 * which on a module with a thousand procedures and hundreds of module-level
 * names was 6% of the analysis pass in four places (issue #139). Iteration
 * yields the module entries the overlay does not shadow, then the overlay.
 */
export class LayeredMap<V> implements ReadonlyMap<string, V> {
	private cachedSize: number | undefined;
	constructor(
		private readonly base: ReadonlyMap<string, V>,
		private readonly overlay: ReadonlyMap<string, V>,
		private readonly hidden?: ReadonlySet<string>,
	) {}

	get(key: string): V | undefined {
		return this.overlay.has(key) ? this.overlay.get(key) : this.hidden?.has(key) ? undefined : this.base.get(key);
	}

	has(key: string): boolean {
		return this.overlay.has(key) || (!this.hidden?.has(key) && this.base.has(key));
	}

	get size(): number {
		// These views retain immutable module and procedure snapshots.
		if (this.cachedSize !== undefined) { return this.cachedSize; }
		let shadowed = 0;
		for (const key of this.overlay.keys()) {
			if (this.base.has(key)) {
				shadowed++;
			}
		}
		for (const key of this.hidden ?? []) {
			if (!this.overlay.has(key) && this.base.has(key)) { shadowed++; }
		}
		return this.cachedSize = this.base.size + this.overlay.size - shadowed;
	}

	*entries(): MapIterator<[string, V]> {
		for (const entry of this.base.entries()) {
			if (!this.overlay.has(entry[0]) && !this.hidden?.has(entry[0])) {
				yield entry;
			}
		}
		yield* this.overlay.entries();
	}

	*keys(): MapIterator<string> {
		for (const [key] of this.entries()) {
			yield key;
		}
	}

	*values(): MapIterator<V> {
		for (const [, value] of this.entries()) {
			yield value;
		}
	}

	forEach(callback: (value: V, key: string, map: ReadonlyMap<string, V>) => void, thisArg?: unknown): void {
		for (const [key, value] of this.entries()) {
			callback.call(thisArg, value, key, this);
		}
	}

	[Symbol.iterator](): MapIterator<[string, V]> {
		return this.entries();
	}
}

/**
 * The membership counterpart of {@link LayeredMap}: a procedure's names over
 * the module's. Callers only ask `has`, so that is all it provides.
 */
export class LayeredSet {
	constructor(
		private readonly base: ReadonlySet<string> | ReadonlyMap<string, unknown>,
		private readonly overlay: ReadonlySet<string>,
	) {}

	has(key: string): boolean {
		return this.overlay.has(key) || this.base.has(key);
	}
}

/**
 * The type a DefType line gives a name declared with no type and no type
 * character: `DefInt A-Z` then `Dim i` is an Integer (issue #285). A Variant
 * is no type to report on, so it gives undefined, as no DefType does.
 */
export function defTypeOf(symbols: ReturnType<typeof buildModuleSymbols>, name: string): string | undefined {
	return defTypeFor(symbols.defTypes, name);
}

/** Remove complete enclosing groups in one scan and one slice. */
export function unwrapOuterParens(toks: VbaToken[]): VbaToken[] {
	if (toks.length < 2 || toks[0].rawText !== '(') {
		return toks;
	}
	let wrappers = 0;
	while (toks[wrappers]?.rawText === '(') { wrappers++; }
	let depth = 0;
	for (let i = 0; i < toks.length; i++) {
		const text = toks[i].rawText;
		if (text === '(') { depth++; }
		else if (text === ')') {
			depth--;
			if (depth < 0) { return toks; }
			// An opening prefix parenthesis encloses the whole expression
			// only when its partner is at the mirrored suffix position.
			if (depth < wrappers && i !== toks.length - 1 - depth) { wrappers = depth; }
		}
	}
	return depth === 0 && wrappers > 0 ? toks.slice(wrappers, -wrappers) : toks;
}

export function spanForTokens(toks: readonly VbaToken[], sliceStart: number): Span {
	const first = toks[0];
	const last = toks[toks.length - 1];
	return { start: sliceStart + first.start, end: sliceStart + last.end };
}

export function normalizeType(type: string | undefined): string | undefined {
	if (!type) {
		return undefined;
	}
	return type
		.replace(/\s*\(\s*\)\s*$/, '')
		.trim()
		.toLowerCase();
}

const NUMERIC_TYPES: ReadonlySet<string> = new Set([
	'byte', 'integer', 'long', 'longlong', 'longptr', 'single', 'double', 'currency', 'decimal',
]);

let runtimeEnumNames: ReadonlySet<string> | undefined;

function getRuntimeEnumNames(): ReadonlySet<string> {
	if (!runtimeEnumNames) {
		const names = new Set<string>();
		for (const item of VBA_RUNTIME_CONSTANTS) {
			if (item.type) {
				const lower = item.type.toLowerCase();
				if (!isKnownScalarType(lower) && lower !== 'variant' && lower !== 'object') {
					names.add(lower);
				}
			}
		}
		runtimeEnumNames = names;
	}
	return runtimeEnumNames;
}

/**
 * True when `typeRaw` names a known VBA runtime, host, or project Enum.
 * In VBA (MS-VBAL 5.2.3.1.2), every Enum has underlying storage type Long.
 */
export function isKnownEnumType(typeRaw: string | undefined, memberCtx?: MemberCompletionContext): boolean {
	if (!typeRaw) {
		return false;
	}
	const trimmed = typeRaw.trim();
	if (!trimmed) {
		return false;
	}
	const lower = normalizeType(trimmed);
	if (!lower) {
		return false;
	}
	const dot = lower.lastIndexOf('.');
	const qualifier = dot >= 0 ? lower.slice(0, dot) : undefined;
	const bare = dot >= 0 ? lower.slice(dot + 1) : lower;
	if ((!qualifier || qualifier === 'vba') && getRuntimeEnumNames().has(bare)) {
		return true;
	}
	if ((!qualifier || qualifier === 'stdole') && resolveStdoleEnum(bare) !== undefined) {
		return true;
	}
	if (memberCtx && (resolveHostEnum(trimmed, memberCtx.model) !== undefined
		|| (dot >= 0 && resolveHostEnum(bare, memberCtx.model) !== undefined))) {
		return true;
	}
	if (memberCtx?.projectClassMembers?.some((m) => m.kind === 'enum' && m.name.toLowerCase() === bare)) {
		return true;
	}
	return false;
}

export function isNumericType(type: string): boolean {
	return NUMERIC_TYPES.has(resolveScalarPrimitiveType(type));
}

export function isKnownScalarType(type: string): boolean {
	const primitive = resolveScalarPrimitiveType(type);
	return primitive === 'string' || primitive === 'boolean' || primitive === 'date' || NUMERIC_TYPES.has(primitive);
}

/** A local whose value the procedure's text fixes: its default, or one literal. */
export interface KnownLocalValue {
	/** 'empty' is a Variant nothing ever assigns, whose value 0 is Empty's as a number. */
	kind: 'number' | 'string' | 'empty';
	value: number | string;
	/** 'default' when nothing ever assigns it, 'literal' when every assignment is the same literal. */
	origin: 'default' | 'literal';
	/**
	 * A `Mid(x, ...) = ` statement rewrites characters of the value without
	 * changing its length, so the length is still known and the characters are
	 * not.
	 */
	contentMutated?: boolean;
}

export function simpleTypeNameForAssignment(type: string): string | undefined {
	const trimmed = type.replace(/\s*\(\s*\)\s*$/, '').trim();
	return IDENT_RE.test(trimmed) ? trimmed : undefined;
}

// One-way proof only: strings with digits are left unknown until VBA conversion
// semantics are modeled explicitly.
/** Whether no locale converts the string to a number (see stringConversion.ts). */
export function isProvablyNonNumericString(value: string): boolean {
	return isInvalidNumericString(value);
}

export function stringLiteralValue(raw: string): string {
	return raw
		.replace(/^"/, '')
		.replace(/"$/, '')
		.replace(/""/g, '"');
}

// Per-pass memo (read-only by the engine's derived-table convention): this is
// rebuilt per procedure inside sourceNameScopeFor, but is a pure function of the
// module symbols, so compute it once per parse and share it across members/rules.
const MODULE_NON_CALLABLE_SYMBOLS = new WeakMap<
	ReturnType<typeof buildModuleSymbols>,
	Map<string, VbaSymbol>
>();

export function moduleNonCallableSymbols(
	symbols: ReturnType<typeof buildModuleSymbols>,
): Map<string, VbaSymbol> {
	const cached = MODULE_NON_CALLABLE_SYMBOLS.get(symbols);
	if (cached) {
		return cached;
	}
	const out = new Map<string, VbaSymbol>();
	const callableNames = new Set(
		(symbols.root.children ?? [])
			.filter((sym) => isProcedureKind(sym.kind) || sym.kind === 'declare')
			.map((sym) => sym.name.toLowerCase()),
	);
	for (const sym of symbols.root.children ?? []) {
		if (isNonCallableSymbol(sym) && !callableNames.has(sym.name.toLowerCase())) {
			out.set(sym.name.toLowerCase(), sym);
		}
		if (sym.kind === 'enum') {
			for (const child of sym.children ?? []) {
				if (!callableNames.has(child.name.toLowerCase())) {
					out.set(child.name.toLowerCase(), child);
				}
			}
		}
	}
	MODULE_NON_CALLABLE_SYMBOLS.set(symbols, out);
	return out;
}

const SAME_MODULE_TYPE_NAMES = new WeakMap<
	ReturnType<typeof buildModuleSymbols>,
	ReadonlySet<string>
>();

/**
 * Lowercased names of `Type` (struct) declarations in this module, memoized per
 * parse. Shared by the operand rules (`non-scalar-binary-operand`,
 * `argument-shape-mismatch`) so each does not independently rescan `root.children`.
 */
export function sameModuleTypeNames(
	symbols: ReturnType<typeof buildModuleSymbols>,
): ReadonlySet<string> {
	const cached = SAME_MODULE_TYPE_NAMES.get(symbols);
	if (cached) {
		return cached;
	}
	const names = new Set<string>();
	for (const child of symbols.root.children ?? []) {
		if (child.kind === 'type') {
			names.add(child.name.toLowerCase());
		}
	}
	SAME_MODULE_TYPE_NAMES.set(symbols, names);
	return names;
}

export function isNonCallableSymbol(sym: VbaSymbol): boolean {
	return (
		sym.kind === 'parameter' ||
		sym.kind === 'localVariable' ||
		sym.kind === 'moduleVariable' ||
		sym.kind === 'constant' ||
		sym.kind === 'enum' ||
		sym.kind === 'enumMember' ||
		sym.kind === 'type'
	);
}
