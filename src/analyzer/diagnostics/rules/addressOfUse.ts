// Rule: AddressOf where the VBE refuses it (issue #299, each measured in
// 64-bit Excel 16.0 as a compile error).
//
// AddressOf compiles only as a whole argument of a project procedure or of
// a method such as Collection.Add, and only on a Sub, Function or Property
// of a standard module. Elsewhere:
//
//  - outside an argument, `p = AddressOf Cb`, in parentheses of its own,
//    `Take((AddressOf Cb))`, in Debug.Print, or as the argument of Len,
//    CLng, CLngPtr, CStr or Abs: "Syntax error"; of ObjPtr: "Type
//    mismatch". VarPtr, StrPtr, Hex, IsEmpty and TypeName take it. With an
//    operator after it, `Take(AddressOf Cb + 1)`: "Argument not optional";
//  - on a name nothing declares, or a class's member, `AddressOf K.Run`:
//    "Variable not defined" (under Option Explicit); on a variable:
//    "Expected Sub, Function, or Property"; on a VBA function such as Len:
//    "Syntax error"; on a Declare: "Invalid use of AddressOf operator";
//  - into a ByVal Long, Integer or Byte parameter in 64-bit VBA: "Type
//    mismatch", since AddressOf gives a LongPtr (#298). 64-bit is the
//    host's Win64, not a project argument or a #Const (see hostWin64).

import {
	type ConditionalActivityTracker,
	type ConditionalCompilationEnvironment,
	compilerConstantsWithDefaults,
	hostWin64,
} from '../../conditional/conditionalCompilation';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { ModuleNode, Span } from '../../parser/nodes';
import { resolveRuntimeFunction } from '../../runtime/vbaRuntime';
import type { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { VbaProcedureSignature, VbaProjectClassMembers } from '../../symbols/symbolModel';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import { VALUE_WORD_ERRORS } from './malformedLines';
import { callableTypeSignaturesFor, normalizeType } from '../typeInference';
import {
	activeModuleMembers,
	forEachStatementWithHeaders,
	statementAndBranchSpans,
	statementTokens,
	tokenName,
	tokenText,
} from '../walker';
import { t } from '../../i18n';

const NARROW: ReadonlySet<string> = new Set(['long', 'integer', 'byte']);

/** The VBA functions measured to refuse an AddressOf argument, and the error each gives. */
function addressOfRefusedByError(name: string): string | undefined {
	switch (name) {
		case 'len':
		case 'clng':
		case 'clngptr':
		case 'cstr':
		case 'abs':
			return t('vba.vbeError.syntaxError');
		case 'objptr':
			return t('vba.vbeError.typeMismatch');
		default:
			return undefined;
	}
}

export function checkAddressOfUse(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectProcedures: ReadonlyMap<string, readonly VbaProcedureSignature[]> | undefined,
	projectClassMembers: readonly VbaProjectClassMembers[] | undefined,
	conditionalCompilation: ConditionalCompilationEnvironment | undefined,
	host: string | undefined,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	if (!/\bAddressOf\b/i.test(source)) {
		return;
	}
	// VB6 keeps the reading it had, the project's Win64 included: what it
	// should read there is unmeasured.
	const win64 = host?.toLowerCase() === 'vb6'
		? compilerConstantsWithDefaults(conditionalCompilation).get('win64')
		: hostWin64(conditionalCompilation);
	const is64 = typeof win64 === 'number' ? win64 !== 0 : win64 === true;
	const explicit = /^[ \t]*Option[ \t]+Explicit\b/im.test(source);
	const signatures = callableTypeSignaturesFor(symbols, projectProcedures);
	const moduleMembers = new Map((symbols.root.children ?? []).map((child) => [child.name.toLowerCase(), child.kind]));
	const standardModules = new Map((projectClassMembers ?? []).filter((type) => type.kind === 'standardModule').map((type) => [type.name.toLowerCase(), new Set(type.members.map((member) => member.name.toLowerCase()))]));
	const projectProcedureNames = new Set([...standardModules.values()].flatMap((names) => [...names]));
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		const locals = new Set([
			...member.params.map((param) => param.name.toLowerCase()),
			...(procedureSymbolFor(symbols, member)?.children ?? []).map((child) => child.name.toLowerCase()),
		]);
		forEachStatementWithHeaders(source, member.body, (stmt) => {
			const isSingleLineIf = stmt.kind === 'Statement' && (stmt.singleLineIfBranches?.length ?? 0) > 0;
			for (const span of statementAndBranchSpans(stmt)) {
				const rawToks = statementTokens(source, span);
				const thenIndex = isSingleLineIf && span === stmt.span ? rawToks.findIndex((tok) => tokenText(tok) === 'then') : -1;
				const toks = thenIndex >= 0 ? rawToks.slice(0, thenIndex + 1) : rawToks;
				toks.forEach((tok, i) => {
					if (tok.kind !== 'keyword' || tokenText(tok) !== 'addressof'
						|| toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!' || toks[i + 1]?.rawText === ':=') {
						return;
					}
					const problem = addressOfProblem(toks, i, {
						member: member.name.toLowerCase(),
						locals,
						moduleMembers,
						standardModules,
						projectProcedureNames,
						signatures,
						is64,
						explicit,
						isStandardModule: symbols.moduleKind === 'standard',
					});
					if (problem) {
						const end = problem.endIndex ?? (toks[i + 1] && tokenName(toks[i + 1]) ? (toks[i + 2]?.rawText === '.' && toks[i + 3] ? i + 3 : i + 1) : i);
						const at: Span = { start: span.start + tok.start, end: span.start + toks[end].end };
						push('addressOfMisuse', t('vba.diag.addressOfUse.thisIsAVbeCompileError', { why: problem.why, error: problem.error }), at);
					}
				});
			}
		}, activity);
	}
}

interface Scope {
	member: string;
	locals: ReadonlySet<string>;
	moduleMembers: ReadonlyMap<string, string>;
	standardModules: ReadonlyMap<string, ReadonlySet<string>>;
	projectProcedureNames: ReadonlySet<string>;
	signatures: ReturnType<typeof callableTypeSignaturesFor>;
	is64: boolean;
	explicit: boolean;
	isStandardModule: boolean;
}

const ADDRESSOF_ENDING_WORDS: ReadonlySet<string> = new Set(['then', 'to', 'else', 'goto', 'gosub']);

function addressOfProblem(toks: readonly VbaToken[], at: number, scope: Scope): { why: string; error: string; endIndex?: number } | undefined {
	const first = toks[at + 1];
	const name = tokenName(first);
	if (!name) {
		if (!first || first.kind === 'colon' || first.rawText === ')' || first.rawText === ',' || first.rawText === ';'
			|| (first.kind === 'keyword' && ADDRESSOF_ENDING_WORDS.has(tokenText(first)))) {
			return {
				why: t('vba.phrase.expressionsSyntax.hasNothingAfterIt', { token: toks[at].rawText }),
				error: t('vba.vbeError.syntaxError'),
				endIndex: at,
			};
		}
		if (first.rawText === '(' && toks[at + 2]?.rawText === ')') {
			return undefined;
		}
		return {
			why: t('vba.phrase.addressOfUse.takesProcedureName', { token: first.rawText }),
			error: t('vba.vbeError.syntaxError'),
			endIndex: at + 1,
		};
	}
	const qualified = toks[at + 2]?.rawText === '.' && tokenName(toks[at + 3]) !== undefined;
	const last = qualified ? at + 3 : at + 1;
	const text = toks.slice(at + 1, last + 1).map((tok) => tok.rawText).join('');
	// Where it stands: the open parenthesis or the call statement it is an argument of.
	let depth = 0;
	let open = -1;
	for (let k = at - 1; k >= 0; k--) {
		const raw = toks[k].rawText;
		if (raw === ')') {
			depth++;
		} else if (raw === '(') {
			if (depth === 0) {
				open = k;
				break;
			}
			depth--;
		}
	}
	const before = toks[at - 1];
	const after = toks[last + 1];
	// A call statement's argument: `Take AddressOf Cb`, `c.Add AddressOf Cb`,
	// `.Add AddressOf Cb`, `Take fn:=AddressOf Cb`, `Take2 x = 1, AddressOf Cb`.
	let chainEnd = 0;
	if (toks[0]?.rawText === '.' && tokenName(toks[1]) !== undefined) {
		chainEnd = 1;
	}
	if (tokenName(toks[chainEnd]) !== undefined) {
		while (chainEnd < toks.length && tokenName(toks[chainEnd]) !== undefined) {
			chainEnd++;
			while (chainEnd < toks.length && toks[chainEnd]?.rawText === '(') {
				let d = 1;
				chainEnd++;
				while (chainEnd < toks.length && d > 0) {
					if (toks[chainEnd].rawText === '(') { d++; }
					else if (toks[chainEnd].rawText === ')') { d--; }
					chainEnd++;
				}
			}
			if (toks[chainEnd]?.rawText === '.' && toks[chainEnd].start === toks[chainEnd - 1].end) {
				chainEnd++;
			} else {
				break;
			}
		}
	}
	const isAssignHead = toks[chainEnd]?.rawText === '=' || tokenText(toks[0]) === 'set' || tokenText(toks[0]) === 'let';
	const isNamedArg = before?.rawText === ':=' && tokenName(toks[at - 2]) !== undefined;
	const slotStart = isNamedArg ? at - 2 : at;
	const slotBefore = toks[slotStart - 1];
	const statementArgument = open < 0 && chainEnd > 0 && !isAssignHead && slotStart >= chainEnd
		&& (slotStart === chainEnd || slotBefore?.rawText === ',');
	// `Debug.Print AddressOf Cb`: Print takes no AddressOf, whatever it names.
	if (open < 0 && tokenText(toks[0]) === 'debug' && toks[1]?.rawText === '.' && tokenText(toks[2]) === 'print') {
		return { why: t('vba.phrase.addressOfUse.debugPrintTakesNoAddressOf', { text }), error: t('vba.vbeError.syntaxError') };
	}
	const startsSlot = slotBefore?.rawText === '(' || slotBefore?.rawText === ',' || statementArgument;
	if (!startsSlot || (open < 0 && !statementArgument)) {
		return { why: t('vba.phrase.addressOfUse.onlyAsArgument', { text }), error: t('vba.vbeError.syntaxError') };
	}
	if (after && after.rawText !== ',' && after.rawText !== ')') {
		return { why: t('vba.phrase.addressOfUse.mustBeWholeArgument', { text }), error: t('vba.vbeError.argumentNotOptional') };
	}
	const callee = open >= 0 ? toks[open - 1] : toks[0];
	const calleeName = tokenName(callee)?.toLowerCase();
	if (open >= 0 && (!calleeName || toks[open - 1]?.rawText === '(')) {
		return { why: t('vba.phrase.addressOfUse.cannotStandInParentheses', { text }), error: t('vba.vbeError.syntaxError') };
	}
	const member = open >= 0 ? toks[open - 2]?.rawText === '.' : toks[1]?.rawText === '.';
	// Some VBA functions take it and some do not: VarPtr, StrPtr, Hex,
	// IsEmpty and TypeName compile; these do not (measured in Excel 16.0).
	const refused = calleeName && !member && !scope.signatures.has(calleeName) ? addressOfRefusedByError(calleeName) : undefined;
	if (refused) {
		return { why: t('vba.phrase.addressOfUse.calleeTakesNoAddressOf', { callee: callee.rawText, text }), error: refused };
	}
	// What it names.
	if (qualified) {
		const procedures = scope.standardModules.get(name.toLowerCase());
		const procedure = tokenName(toks[at + 3])!.toLowerCase();
		if (!procedures?.has(procedure)) {
			return scope.explicit ? { why: t('vba.phrase.addressOfUse.namesNoStandardModuleProcedure', { text }), error: t('vba.vbeError.variableNotDefined') } : undefined;
		}
	} else {
		const lower = name.toLowerCase();
		const kind = scope.moduleMembers.get(lower);
		if (scope.locals.has(lower) || kind === 'moduleVariable' || kind === 'constant') {
			return { why: t('vba.phrase.addressOfUse.isVariable', { name }), error: t('vba.phrase.addressOfUse.expectedSubFunctionOrProperty') };
		}
		if (kind === 'declare') {
			return { why: t('vba.phrase.addressOfUse.isDeclare', { name }), error: t('vba.vbeError.invalidUseOfAddressOf') };
		}
		const ownProcedure = kind === 'sub' || kind === 'function' || kind?.startsWith('property');
		if (ownProcedure && !scope.isStandardModule) {
			return { why: t('vba.phrase.addressOfUse.isNonStandardModuleProcedure', { name }), error: t('vba.vbeError.invalidUseOfAddressOf') };
		}
		const procedure = ownProcedure || scope.projectProcedureNames.has(lower);
		if (!procedure) {
			// Len, Array and the other reserved words are reserved-keyword-in-expression's.
			if (VALUE_WORD_ERRORS.has(lower)) {
				return undefined;
			}
			if (resolveRuntimeFunction(lower)) {
				return { why: t('vba.phrase.addressOfUse.isVbaFunction', { name }), error: t('vba.vbeError.invalidUseOfAddressOf') };
			}
			return scope.explicit ? { why: t('vba.phrase.addressOfUse.namesNoProjectProcedure', { name }), error: t('vba.vbeError.variableNotDefined') } : undefined;
		}
	}
	// AddressOf gives a LongPtr, which a ByVal Long takes no more than a LongLong (#298).
	const signature = calleeName && !member ? scope.signatures.get(calleeName) : undefined;
	if (signature && scope.is64) {
		let param: (typeof signature.params)[number] | undefined;
		if (isNamedArg) {
			const named = tokenName(toks[at - 2])?.toLowerCase();
			param = named ? signature.params.find((p) => p.name.toLowerCase() === named) : undefined;
		} else {
			let position = 0;
			let parenDepth = 0;
			for (let k = (open >= 0 ? open + 1 : chainEnd); k < slotStart; k++) {
				if (toks[k].rawText === '(') {
					parenDepth++;
				} else if (toks[k].rawText === ')') {
					parenDepth = Math.max(0, parenDepth - 1);
				} else if (parenDepth === 0 && toks[k].rawText === ',') {
					position++;
				}
			}
			param = signature.params[position];
		}
		const type = normalizeType(param?.type);
		if (param && !param.byRef && type && NARROW.has(type)) {
			return {
				why: t('vba.phrase.addressOfUse.longPtrIn64Bit', { text, paramType: param.type, paramName: param.name, signatureName: signature.name }),
				error: t('vba.vbeError.typeMismatch'),
			};
		}
	}
	return undefined;
}
