// Module/project callable type signatures and runtime signature parsing.

import type { VbaToken } from '../lexer/tokenKinds';
import { resolveRuntimeFunction, type VbaRuntimeFunction } from '../runtime/vbaRuntime';
import type { buildModuleSymbols } from '../symbols/buildModuleSymbols';
import {
	type VbaProcedureSignature,
	type VbaSymbol,
	isBareCallableKind,
	isProcedureKind,
	procedureParamsFromSymbol,
} from '../symbols/symbolModel';
import {
	isNamedSlot,
	type CallArguments,
	type CallableParamType,
	type CallableTypeSignature,
} from './callExtraction';
import { stripHeaderBrackets, tokenName } from './walker';
import { defTypeOf } from './typeInferencePrimitives';
import {
	type SourceNameScope,
	bareCallableSourceShadowed,
	runtimeCallableSourceShadowed,
} from './typeInferenceEnvironments';

// Signature tables and per-procedure environments used to be rebuilt by every
// rule (7+ call sites each iterating all module symbols plus all project
// procedures; audit #5). They are pure functions of the per-pass
// buildModuleSymbols result (plus the per-pass projectProcedures /
// projectVisibleSymbols identities), so memoize them per pass with value-keyed
// WeakMaps, following the procedureSymbolFor precedent. Results are shared:
// callers must not mutate the returned maps (none do - the engine treats all
// derived tables as read-only).
const MODULE_TYPE_SIGNATURES = new WeakMap<
	ReturnType<typeof buildModuleSymbols>,
	Map<string, CallableTypeSignature>
>();
const SAME_MODULE_CALLABLE_SIGNATURES = new WeakMap<
	ReturnType<typeof buildModuleSymbols>,
	Map<string, CallableTypeSignature[]>
>();
const CALLABLE_TYPE_SIGNATURES = new WeakMap<
	ReturnType<typeof buildModuleSymbols>,
	{
		projectProcedures: ReadonlyMap<string, readonly VbaProcedureSignature[]> | undefined;
		result: Map<string, CallableTypeSignature>;
	}
>();
const UNIQUE_PROJECT_TYPE_SIGNATURES = new WeakMap<
	ReadonlyMap<string, readonly VbaProcedureSignature[]>,
	Map<string, CallableTypeSignature>
>();
const EMPTY_PROJECT_TYPE_SIGNATURES = new Map<string, CallableTypeSignature>();

export function buildModuleTypeSignatures(
	symbols: ReturnType<typeof buildModuleSymbols>,
): Map<string, CallableTypeSignature> {
	const cached = MODULE_TYPE_SIGNATURES.get(symbols);
	if (cached) {
		return cached;
	}
	const out = new Map<string, CallableTypeSignature>();
	for (const symbol of symbols.root.children ?? []) {
		if (isProcedureKind(symbol.kind) || symbol.kind === 'declare') {
			out.set(symbol.name.toLowerCase(), moduleSignatureFromSymbol(symbols, symbol));
		}
	}
	MODULE_TYPE_SIGNATURES.set(symbols, out);
	return out;
}

/** A procedure's signature, its untyped parameters and result typed by the module's DefType lines (issue #285). */
function moduleSignatureFromSymbol(symbols: ReturnType<typeof buildModuleSymbols>, symbol: VbaSymbol): CallableTypeSignature {
	const declared = callableTypeSignatureFromSymbol(symbol);
	if (!symbols.defTypes || symbol.kind === 'declare') {
		return declared;
	}
	return {
		...declared,
		params: declared.params.map((p) => (p.type || p.paramArray ? p : { ...p, type: defTypeOf(symbols, p.name) })),
		returnType: declared.returnType ?? (symbol.kind === 'function' || symbol.kind === 'propertyGet' ? defTypeOf(symbols, symbol.name) : undefined),
	};
}

export function sameModuleCallableSignatures(
	symbols: ReturnType<typeof buildModuleSymbols>,
): Map<string, CallableTypeSignature[]> {
	const cached = SAME_MODULE_CALLABLE_SIGNATURES.get(symbols);
	if (cached) {
		return cached;
	}
	const out = new Map<string, CallableTypeSignature[]>();
	for (const symbol of symbols.root.children ?? []) {
		if (!isBareCallableKind(symbol.kind)) {
			continue;
		}
		const signature = moduleSignatureFromSymbol(symbols, symbol);
		const key = signature.name.toLowerCase();
		const arr = out.get(key);
		if (arr) {
			arr.push(signature);
		} else {
			out.set(key, [signature]);
		}
	}
	SAME_MODULE_CALLABLE_SIGNATURES.set(symbols, out);
	return out;
}

function callableTypeSignatureFromSymbol(symbol: VbaSymbol): CallableTypeSignature {
	return {
		name: symbol.name,
		params: procedureParamsFromSymbol(symbol, { includePassing: true }).map((p) => ({
			name: stripHeaderBrackets(p.name),
			type: p.type,
			optional: p.optional,
			paramArray: p.paramArray,
			isArray: p.isArray,
			byRef: isByRefProcedureParam(p),
		})),
		returnType: symbol.asType,
		...(symbol.kind === 'function' || symbol.kind === 'propertyGet' ? { valued: true } : {}),
	};
}

export function callableTypeSignaturesFor(
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectProcedures: ReadonlyMap<string, readonly VbaProcedureSignature[]> | undefined,
): Map<string, CallableTypeSignature> {
	const cached = CALLABLE_TYPE_SIGNATURES.get(symbols);
	if (cached && cached.projectProcedures === projectProcedures) {
		return cached.result;
	}
	// Copy: buildModuleTypeSignatures' result is memoized and must stay pure.
	const own = buildModuleTypeSignatures(symbols);
	const out = new Map(own);
	if (symbols.moduleKind === 'standard') {
		const modKey = symbols.moduleName.toLowerCase();
		for (const [lower, sig] of own) {
			const qualified = `${modKey}.${lower}`;
			if (!out.has(qualified)) {
				out.set(qualified, sig);
			}
		}
	}
	for (const [lower, sig] of uniqueProjectTypeSignatures(projectProcedures)) {
		if (!out.has(lower)) {
			out.set(lower, sig);
		}
	}
	CALLABLE_TYPE_SIGNATURES.set(symbols, { projectProcedures, result: out });
	return out;
}

export function uniqueProjectTypeSignatures(
	projectProcedures: ReadonlyMap<string, readonly VbaProcedureSignature[]> | undefined,
): Map<string, CallableTypeSignature> {
	if (!projectProcedures) {
		return EMPTY_PROJECT_TYPE_SIGNATURES;
	}
	const cached = UNIQUE_PROJECT_TYPE_SIGNATURES.get(projectProcedures);
	if (cached) {
		return cached;
	}
	const out = new Map<string, CallableTypeSignature>();
	for (const [lower, candidates] of projectProcedures) {
		if (candidates.length === 1) {
			out.set(lower, callableTypeSignatureOf(candidates[0]));
		}
	}
	UNIQUE_PROJECT_TYPE_SIGNATURES.set(projectProcedures, out);
	return out;
}

// The project index keeps a module's signature objects until that module
// changes, so converting per object spares the unchanged ones on each
// keystroke (issue #1418).
const CALLABLE_TYPE_SIGNATURE_OF = new WeakMap<VbaProcedureSignature, CallableTypeSignature>();

function callableTypeSignatureOf(candidate: VbaProcedureSignature): CallableTypeSignature {
	let sig = CALLABLE_TYPE_SIGNATURE_OF.get(candidate);
	if (!sig) {
		sig = {
			name: candidate.name,
			params: candidate.params.map((p) => ({
				name: p.name,
				type: p.type,
				optional: p.optional,
				paramArray: p.paramArray,
				isArray: p.isArray,
				byRef: isByRefProcedureParam(p),
			})),
			returnType: candidate.returnType,
			...(candidate.kind === 'function' ? { valued: true } : {}),
		};
		CALLABLE_TYPE_SIGNATURE_OF.set(candidate, sig);
	}
	return sig;
}

export function isByRefProcedureParam(param: { byRef?: boolean; byVal?: boolean; paramArray?: boolean }): boolean {
	if (param.paramArray) {
		return false;
	}
	return param.byRef === true || param.byVal !== true;
}

interface ParenthesizedCallName {
	name: string;
	/** The name without its type-declaration character, where it has one. */
	baseName?: string;
	parenIndex: number;
	nameEndIndex: number;
}

/** The type-declaration characters, which the lexer gives as a token of their own. */
const CALL_TYPE_CHARACTERS: ReadonlySet<string> = new Set(['$', '%', '&', '^', '@', '!', '#']);

export function parenthesizedCallNameAt(
	toks: readonly VbaToken[],
	nameIndex: number,
): ParenthesizedCallName | undefined {
	const baseName = tokenName(toks[nameIndex]);
	if (!baseName) {
		return undefined;
	}
	// `Left$(s, 1)` names VBA's Left$, and `F#(1, 2)` calls F: the VBE reads
	// a character between a name and an adjacent `(` as the name's, whichever
	// it is (issue #1752, measured in Excel 16.0).
	const suffix = toks[nameIndex + 1];
	if (
		suffix && CALL_TYPE_CHARACTERS.has(suffix.rawText) &&
		toks[nameIndex].end === suffix.start &&
		toks[nameIndex + 2]?.rawText === '(' &&
		suffix.end === toks[nameIndex + 2].start
	) {
		return {
			name: suffix.rawText === '$' ? `${baseName}$` : baseName,
			baseName,
			parenIndex: nameIndex + 2,
			nameEndIndex: nameIndex + 1,
		};
	}
	if (toks[nameIndex + 1]?.rawText === '(') {
		return { name: baseName, parenIndex: nameIndex + 1, nameEndIndex: nameIndex };
	}
	return undefined;
}

export function callableSignatureForCall(
	call: CallArguments,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames?: SourceNameScope,
): CallableTypeSignature | undefined {
	if (call.lookupKey) {
		return moduleSignatures.get(call.lookupKey);
	}
	return callableSignatureFor(call.name, moduleSignatures, sourceNames);
}

export function namedArgumentSlot(slot: VbaToken[]): { name: string; value: VbaToken[] } | undefined {
	if (!isNamedSlot(slot)) {
		return undefined;
	}
	return {
		name: stripHeaderBrackets(slot[0].rawText),
		value: slot.slice(2),
	};
}

export function callableSignatureFor(
	name: string,
	moduleSignatures: ReadonlyMap<string, CallableTypeSignature>,
	sourceNames?: SourceNameScope,
): CallableTypeSignature | undefined {
	if (bareCallableSourceShadowed(name, sourceNames)) {
		return undefined;
	}
	const user = moduleSignatures.get(name.toLowerCase());
	if (user) {
		return user;
	}
	if (runtimeCallableSourceShadowed(name, sourceNames)) {
		return undefined;
	}
	// The runtime table leaves out the type names; called, `String(n, c)` is
	// String$'s Variant twin and takes its arguments (issue #332), returning Null
	// rather than raising 94 when Character is Null.
	const isVariantString = name.toLowerCase() === 'string';
	const runtime = resolveRuntimeFunction(name) ?? (isVariantString ? resolveRuntimeFunction('String$') : undefined);
	if (!runtime) {
		return undefined;
	}
	const sig = runtimeTypeSignature(runtime);
	if (isVariantString) {
		return {
			...sig,
			name: 'String',
			returnType: 'Variant',
			params: sig.params.map((p) => ({ ...p, nullRaises: false })),
		};
	}
	return sig;
}

function runtimeTypeSignature(runtime: VbaRuntimeFunction): CallableTypeSignature {
	if (runtime.params) {
		return {
			name: runtime.name,
			params: runtime.params.map((p) => ({
				name: p.name,
				type: p.type,
				optional: p.optional ?? false,
				paramArray: p.paramArray ?? false,
				...(p.isArray ? { isArray: true } : {}),
				...(p.nullRaises ? { nullRaises: true } : {}),
			})),
			returnType: runtime.returns,
			runtime: true,
		};
	}
	return { ...parseRuntimeDisplaySignature(runtime.name, runtime.signature, runtime.returns), runtime: true };
}

export function runtimeAritySignature(runtime: VbaRuntimeFunction): CallableTypeSignature | undefined {
	if (runtime.params || runtimeSignatureParameterText(runtime.signature) !== undefined) {
		return runtimeTypeSignature(runtime);
	}
	// A statement's signature is its argument list after the name, unparenthesized.
	if (runtime.kind === 'statement' && ARGUMENT_LIST_STATEMENTS.has(runtime.name.toLowerCase())) {
		return parseRuntimeDisplaySignature(runtime.name, `${runtime.name}(${runtime.signature.slice(runtime.name.length).trim()})`);
	}
	return undefined;
}

/**
 * The statements whose arguments are a plain list, each measured to refuse a
 * missing argument (Argument not optional), one too many (Wrong number of
 * arguments) and a repeated named one (Named argument already specified) in
 * Excel, Word, PowerPoint and Access 16.0 (issue #1414). Line Input #, Name
 * ... As and Width # have syntax of their own. Beep, Randomize, Reset, Load
 * and Unload were measured for their counts only (build 20527): Beep and Reset
 * take no argument, Randomize one optional, Load and Unload exactly one, as
 * statements and through Call.
 */
const ARGUMENT_LIST_STATEMENTS: ReadonlySet<string> = new Set([
	'appactivate', 'chdir', 'chdrive', 'deletesetting', 'filecopy', 'kill', 'mkdir', 'rmdir', 'savesetting', 'sendkeys', 'setattr',
	'beep', 'randomize', 'reset', 'load', 'unload',
]);

export function parseRuntimeDisplaySignature(
	name: string,
	signature: string,
	returnType?: string,
): CallableTypeSignature {
	const inner = runtimeSignatureParameterText(signature);
	if (inner === undefined) {
		return { name, params: [], returnType };
	}
	const params = splitSignatureTopLevel(inner)
		.map(parseRuntimeParamType)
		.filter((p): p is CallableParamType => p !== undefined);
	return { name, params, returnType };
}

/**
 * The text of a display signature's parameter list: from its first `(` to the
 * `)` that closes it.
 *
 * Not to the LAST `)`. A signature can go on past its parameter list with a
 * return type that has parentheses of its own - `Values() As Long()`, a
 * Function returning an array - and reading to the last one took `) As Long(`
 * for the parameters: one required parameter named `As`. Every call to such a
 * member with its empty argument list then reported "expected 1 argument",
 * `Bridge.EmptyBytes()` in vbaSQLBridge among them, in code that compiles.
 * A `)` inside a quoted default value closes nothing.
 */
export function runtimeSignatureParameterText(signature: string): string | undefined {
	const open = signature.indexOf('(');
	if (open < 0) {
		return undefined;
	}
	let depth = 0;
	let quoted = false;
	for (let i = open; i < signature.length; i++) {
		const ch = signature[i];
		if (ch === '"') {
			quoted = !quoted;
		} else if (quoted) {
			continue;
		} else if (ch === '(') {
			depth++;
		} else if (ch === ')') {
			depth--;
			if (depth === 0) {
				return signature.slice(open + 1, i);
			}
		}
	}
	return undefined;
}

function parseRuntimeParamType(raw: string): CallableParamType | undefined {
	let text = raw.trim();
	if (!text) {
		return undefined;
	}
	const optional = text.startsWith('[') && text.endsWith(']');
	text = text.replace(/^\[/, '').replace(/\]$/, '').trim();
	const paramArray = /^ParamArray\b/i.test(text);
	text = text.replace(/^ParamArray\b\s*/i, '');
	text = text.replace(/^(?:ByVal|ByRef)\b\s*/i, '');
	text = text.replace(/\s*=\s*.*$/, '').trim();
	const as = /\bAs\s+([\p{L}_][\p{L}\p{M}\p{N}_]*(?:\(\))?)/iu.exec(text);
	const first = /[\p{L}_][\p{L}\p{M}\p{N}_]*/u.exec(text)?.[0];
	if (!first) {
		return undefined;
	}
	return {
		name: first,
		type: as?.[1],
		optional,
		paramArray,
	};
}

/**
 * A parameter list split at its top-level commas. Quoted text is opaque, the
 * way runtimeSignatureParameterText treats it: a default of `")"` read as a
 * bracket used to leave the depth unbalanced, and every comma after it was
 * taken for the inside of a parameter - `F([s As String = ")"], [n As Long])`
 * came out as one parameter, and a call passing both was reported as passing
 * too many.
 */
export function splitSignatureTopLevel(text: string): string[] {
	const out: string[] = [];
	let depth = 0;
	let start = 0;
	let quoted = false;
	for (let i = 0; i < text.length; i++) {
		const c = text[i];
		if (c === '"') {
			quoted = !quoted;
		} else if (quoted) {
			continue;
		} else if (c === '(' || c === '[') {
			depth++;
		} else if (c === ')' || c === ']') {
			depth--;
		} else if (c === ',' && depth === 0) {
			out.push(text.slice(start, i));
			start = i + 1;
		}
	}
	out.push(text.slice(start));
	return out;
}
