// Rule family: statement forms the VBE refuses while compiling (issue #125).
// Measured in Excel 16.0 (build 20326, 2026-09-25):
//
//  - collection-operand: `x = c + 1` with c As New Collection -> "Argument
//    not optional". A Collection's default member Item takes an index, so
//    the bare variable has no value for the operator.
//  - sub-used-as-value: `x = Foo` where Foo is a Sub -> "Expected Function
//    or variable".
//  - rem-after-then: `If x Then Rem note` -> "Syntax error". Rem starts a
//    comment only at the start of a statement.
//  - rem-after-statement (issue #231): `x = 1 Rem note`, `Next Rem note`
//    -> "Syntax error"; `Dim m As Long Rem note` at module level -> "Expected:
//    end of statement". In a one-line If's Then or Else list it is a comment.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { BodyNode, LeafStatementNode, ModuleNode, ProcedureNode, Span } from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { isDecimalLineNumber } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import { tokenizeCached } from '../../lexer/tokenize';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { VbaProcedureSignature } from '../../symbols/symbolModel';
import { statementLabelDeclarations, statementLabelReferences } from '../../flow/procedureLabels';
import { procedureSymbolFor, type PushFn } from '../analysisContext';
import { createObjectDefaultQueries, effectiveDeclaredValueType, argumentlessHostDefault, buildModuleTypeSignatures, isKnownScalarType, normalizeType, objectHoldingDefault, typeEnvironmentFor } from '../typeInference';
import { projectClassMemberAt, type MemberCompletionContext } from '../../completion/memberAccess';
import { resolveHostAlias } from '../../host/hostModel';
import {
	activeModuleMembers,
	bareAssignmentTarget,
	blockHeaderStatements,
	firstExecutableTokenIndex,
	isInactiveNode,
	statementAndBranchSpans,
	statementTokens,
	tokenName,
	tokenText,
	topLevelOperatorIndex,
} from '../walker';
import { lateBoundReceiver, memberAssignmentTarget } from './assignments';
import { resolveExactMemberCompletion } from '../typeInference';
import { isParenlessArgumentStart } from './expressions';

/**
 * Whether the statement assigns to a member or an array element that takes any
 * value at compile time: a member typed Variant (a host property, a project
 * or UDT field, a setter's value), a member of a receiver that binds at run
 * time, or an element of a Variant array, declared so or with no As clause.
 * A scalar, enum or unknown target is not: those keep the reading they had.
 */
function untypedAssignmentTarget(
	source: string,
	span: Span,
	toks: readonly VbaToken[],
	first: number,
	env: ReadonlyMap<string, string>,
	arrays: ReadonlySet<string>,
	localArrayTypes: ReadonlyMap<string, string | undefined>,
	memberCtx: MemberCompletionContext,
): boolean {
	const member = memberAssignmentTarget(source, span);
	if (member) {
		if (lateBoundReceiver(source, member.memberSpan.end, memberCtx)) { return true; }
		const resolved = resolveExactMemberCompletion(source, member.member, member.memberSpan.end, memberCtx);
		const type = resolved && !resolved.isArray && !resolved.writeIsArray ? resolved.writeType ?? resolved.declaredType ?? resolved.returns : undefined;
		return type !== undefined && normalizeType(type) === 'variant';
	}
	// `Dim a(1)` with no As clause and no DefType holds Variants too.
	const element = elementAssignmentTarget(toks, first)?.toLowerCase();
	const type = element === undefined ? undefined : localArrayTypes.has(element) ? localArrayTypes.get(element) : env.get(element);
	return element !== undefined && arrays.has(element) && (type === undefined || normalizeType(type) === 'variant');
}

/**
 * The array element a statement assigns to, `a(0) = x`: a name, its balanced
 * argument list and the statement's `=`. Undefined for anything else.
 */
function elementAssignmentTarget(toks: readonly VbaToken[], first: number): string | undefined {
	let i = first;
	if (tokenText(toks[i]) === 'let') { i++; }
	const name = tokenName(toks[i]);
	if (!name || toks[i + 1]?.rawText !== '(') { return undefined; }
	let depth = 0;
	for (let j = i + 1; j < toks.length; j++) {
		const raw = toks[j].rawText;
		if (raw === '(') { depth++; }
		if (raw === ')' && --depth === 0) {
			return toks[j + 1]?.rawText === '=' ? name : undefined;
		}
	}
	return undefined;
}

const SCALAR_OPERATORS: ReadonlySet<string> = new Set(['=', '<', '>', '<=', '>=', '<>', '+', '-', '*', '/', '\\', '&', '^']);

/** The type-declaration characters, which the lexer gives as a token of their own. */
const TYPE_DECLARATION_CHARACTERS: ReadonlySet<string> = new Set(['%', '&', '^', '@', '!', '#', '$']);

/** Excel's Sheets and Worksheets, whose default member is typed Object (issue #369). */
const SHEETS_TYPES: ReadonlySet<string> = new Set(['excel.sheets', 'excel.worksheets']);

export function checkStatementForms(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectProcedures: ReadonlyMap<string, readonly VbaProcedureSignature[]> | undefined,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	memberCtx: MemberCompletionContext = {},
	procedureFilter?: (member: ProcedureNode) => boolean,
): void {
	checkRemPlacement(source, mod, activity, push);
	// The project's other standard modules, and the names this module declares.
	const otherModules = new Set((memberCtx.projectClassMembers ?? [])
		.filter((type) => type.kind === 'standardModule' && type.name.toLowerCase() !== symbols.moduleName.toLowerCase())
		.map((type) => type.name.toLowerCase()));
	const ownNames = new Set((symbols.root.children ?? []).map((symbol) => symbol.name.toLowerCase()));
	// An Enum of the module, unless a Function, Property Get or Declare of
	// the module shares its name: that one is read, and runs (issue #639,
	// measured in Excel 16.0). A variable or a Sub of the name does not.
	const defaultQueries = createObjectDefaultQueries(memberCtx);
	const ownValues = new Set((symbols.root.children ?? [])
		.filter((symbol) => symbol.kind === 'function' || symbol.kind === 'propertyGet' || symbol.kind === 'declare')
		.map((symbol) => symbol.name.toLowerCase()));
	const ownEnums = new Set((symbols.root.children ?? []).filter((symbol) => symbol.kind === 'enum' && !ownValues.has(symbol.name.toLowerCase())).map((symbol) => symbol.name.toLowerCase()));
	// Subs of this module, and of the project's standard modules, by name;
	// a name that is also a Function or a module-level variable anywhere is
	// not judged.
	const subs = new Set<string>();
	const notSubs = new Set<string>();
	for (const symbol of symbols.root.children ?? []) {
		const lower = symbol.name.toLowerCase();
		// A Declare Sub returns nothing either (issue #254).
		if (symbol.kind === 'sub' || (symbol.kind === 'declare' && symbol.declareKind === 'Sub')) {
			subs.add(lower);
		} else if (symbol.kind !== 'type') {
			// A Type of the name gives the Sub no value either (issue #639).
			notSubs.add(lower);
		}
	}
	for (const [lower, signatures] of projectProcedures ?? []) {
		for (const signature of signatures) {
			(signature.kind === 'sub' ? subs : notSubs).add(lower.toLowerCase());
		}
	}
	// Functions and Property Gets that need an argument, by name: this
	// module's, and another module's Public one when it is the only one of
	// its name. Read bare, `Main = F` or `MsgBox F`, one is "Argument not
	// optional" (issues #645, #1803, measured in Excel 16.0).
	const needsArgument = new Map<string, string>();
	const ownNeedsArgument = new Set<string>();
	const ownPublicFunctionNames = new Set<string>();
	const qualifiedNeedsArgument = new Set<string>();
	let ownIsProjectClassCache: boolean | undefined;
	const ownIsProjectClass = (): boolean => (
		ownIsProjectClassCache ??= (memberCtx.projectClassMembers ?? []).some((type) => type.kind === 'class' && type.name.toLowerCase() === ownModuleLower)
	);
	const required = (params: readonly { optional: boolean; paramArray: boolean }[]): boolean => params.some((p) => !p.optional && !p.paramArray);
	const ownSignatures = buildModuleTypeSignatures(symbols);
	const ownModuleLower = symbols.moduleName.toLowerCase();
	for (const [lower, signature] of ownSignatures) {
		if (signature.valued && required(signature.params)) {
			needsArgument.set(lower, ownModuleLower);
			ownNeedsArgument.add(lower);
			qualifiedNeedsArgument.add(`${ownModuleLower}.${lower}`);
		}
	}
	// Also inspect own AST symbols directly so a Property Let written after a
	// Property Get does not overwrite the Property Get's required-arg signature,
	// and Declare Functions with required parameters are included too.
	for (const symbol of symbols.root.children ?? []) {
		const lower = symbol.name.toLowerCase();
		if (symbol.kind === 'function' && symbol.visibility !== 'Private') {
			ownPublicFunctionNames.add(lower);
		}
		const ownSig = ownSignatures.get(lower);
		const isPropertyGetWithRequired =
			symbol.kind === 'propertyGet'
			&& (symbol.children ?? []).some((child) => child.kind === 'parameter' && !child.optional && !child.paramArray);
		const isDeclareFnWithRequired =
			symbol.kind === 'declare' && symbol.declareKind !== 'Sub' && ownSig !== undefined && required(ownSig.params);
		if (isPropertyGetWithRequired || isDeclareFnWithRequired) {
			needsArgument.set(lower, ownModuleLower);
			ownNeedsArgument.add(lower);
			qualifiedNeedsArgument.add(`${ownModuleLower}.${lower}`);
		}
	}
	for (const [lower, signatures] of projectProcedures ?? []) {
		const lowerKey = lower.toLowerCase();
		for (const sig of signatures) {
			if (sig.kind === 'function' && sig.visibility !== 'Private'
				&& sig.moduleName.toLowerCase() !== ownModuleLower && required(sig.params)) {
				qualifiedNeedsArgument.add(`${sig.moduleName.toLowerCase()}.${lowerKey}`);
			}
		}
		const [only] = signatures;
		if (signatures.length === 1 && !ownSignatures.has(lowerKey) && !ownNames.has(lowerKey)
			&& only.kind === 'function'
			&& only.visibility !== 'Private' && only.moduleName.toLowerCase() !== ownModuleLower && required(only.params)) {
			needsArgument.set(lowerKey, only.moduleName.toLowerCase());
		}
	}
	let classSubNames: Set<string> | undefined;
	let classIndex = 0;
	let memberIndex = 0;
	const mightBeClassSub = (name: string): boolean => {
		const lower = name.toLowerCase();
		classSubNames ??= new Set();
		if (classSubNames.has(lower)) { return true; }
		const types = memberCtx.projectClassMembers ?? [];
		// Resume after the last candidate: a first hit need not scan the project.
		while (classIndex < types.length) {
			const type = types[classIndex];
			if (type.kind === 'class') {
				while (memberIndex < type.members.length) {
					const member = type.members[memberIndex++];
					if (member.sub) {
						const candidate = member.name.toLowerCase();
						classSubNames.add(candidate);
						if (candidate === lower) { return true; }
					}
				}
			}
			classIndex++;
			memberIndex = 0;
		}
		return false;
	};
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure' && procedureFilter && !procedureFilter(member)) { continue; }
		if (member.kind !== 'Procedure') {
			continue;
		}
		const env = typeEnvironmentFor(symbols, member);
		// An object whose default member needs an index: a Collection, or
		// Excel's Hyperlinks, Areas, Borders, Windows, Workbooks and Shapes
		// (issue #221, measured in Excel 16.0).
		const needsIndex = new Map<string, boolean>();
		const indexed = (lower: string): boolean => {
			let answer = needsIndex.get(lower);
			if (answer === undefined) {
				const type = env.get(lower);
				// A variable As Sheets or Worksheets too, though its default is
				// typed Object: `s = o` and `o & "x"` do not compile (issue #369).
				const sheets = type !== undefined && SHEETS_TYPES.has(resolveHostAlias(type, memberCtx.model)?.toLowerCase() ?? '');
				answer = type !== undefined && (sheets || defaultQueries.needsIndex(type));
				needsIndex.set(lower, answer);
			}
			return answer;
		};
		const typedValue = (lower: string): boolean => {
			const type = normalizeType(lower === member.name.toLowerCase() ? member.returnType : env.get(lower));
			return type !== undefined && isKnownScalarType(type);
		};
		const locals = new Set<string>();
		// Arrays, whose `x(1)` is an element: the procedure's, and the module's
		// that no local hides.
		const arrays = new Set<string>();
		// A local array's own element type, DefType applied; undefined holds
		// Variants. A local hides the module's name, so env cannot say.
		const localArrayTypes = new Map<string, string | undefined>();
		for (const child of procedureSymbolFor(symbols, member)?.children ?? []) {
			locals.add(child.name.toLowerCase());
			if (child.isArray) {
				arrays.add(child.name.toLowerCase());
				localArrayTypes.set(child.name.toLowerCase(), effectiveDeclaredValueType(symbols, child));
			}
		}
		for (const child of symbols.root.children ?? []) {
			if (child.isArray && !locals.has(child.name.toLowerCase())) {
				arrays.add(child.name.toLowerCase());
			}
		}
		visitStatementsAndAllHeaders(source, member.body, (stmt) => {
			for (const span of statementAndBranchSpans(stmt)) {
				const toks = statementTokens(source, span);
				const at = (i: number) => ({ start: span.start + toks[i].start, end: span.start + toks[i].end });
				const target = bareAssignmentTarget(source, span);
				// A Set's `=` is the assignment too: `Set c = New Collection` is no
				// operand, and neither is `Set cols(1) = c`, whose target is
				// indexed (issue #140).
				const first = firstExecutableTokenIndex(toks);
				// `Foo` or `Call Foo` from another module, where a module is
				// named Foo: the name means the module before its Sub (issue
				// #369, measured in Excel 16.0). `Foo.Foo` compiles.
				// A line label is its own namespace: `Foo:`, `GoTo Foo` and
				// `Resume Foo` compile beside a module Foo (issue #403).
				let labels: Set<number> | undefined;
				const isLabel = (i: number): boolean => {
					if (toks[i] === undefined) { return false; }
					labels ??= new Set([...statementLabelDeclarations(source, span), ...statementLabelReferences(source, span)].map((label) => label.span.start));
					return labels.has(span.start + toks[i].start);
				};
				const callee = tokenText(toks[first]) === 'call' ? first + 1 : first;
				const calleeName = target === undefined ? tokenName(toks[callee])?.toLowerCase() : undefined;
				if (calleeName && toks[callee + 1]?.rawText !== '.' && toks[callee + 1]?.rawText !== '=' && otherModules.has(calleeName)
					&& !locals.has(calleeName) && !ownNames.has(calleeName) && !isLabel(callee)) {
					push('malformedStatement', `'${toks[callee].rawText}' names a module of this project before any procedure in it, so it cannot be called bare from another module; write ${toks[callee].rawText}.${toks[callee].rawText}. This is a VBE compile error: Expected variable or procedure, not module.`, at(callee));
				}
				// `Range("A1").Value = c`, `k.w = c`, `a(0) = c`: an assignment to a
				// member or an element that holds a Variant, or whose receiver binds
				// at run time, takes any value, and fails as it runs. Its `=` is
				// the assignment, no comparison. Measured in Excel, Word,
				// PowerPoint and Access 16.0: a Collection into a Variant host
				// property, a class's Variant field, a Variant array's element or
				// a late-bound receiver compiles; into a scalar target it is
				// "Argument not optional", which the comparison reading below
				// still reports.
				const setStatement = tokenText(toks[first]) === 'set';
				// Only a statement that reads such an object needs the target read.
				const readsIndexedOrHoldingObject = (): boolean => toks.some((tok) => {
					const lower = tokenName(tok)?.toLowerCase();
					return lower !== undefined && env.has(lower) && (indexed(lower) || objectHoldingDefault(env.get(lower), memberCtx) !== undefined);
				});
				const untypedTarget = target === undefined && !setStatement && readsIndexedOrHoldingObject()
					&& untypedAssignmentTarget(source, span, toks, first, env, arrays, localArrayTypes, memberCtx);
				const assigns = target !== undefined || setStatement || untypedTarget;
				const eq = untypedTarget
					? first + topLevelOperatorIndex(toks.slice(first), '=')
					: assigns ? toks.findIndex((tok) => tok.rawText === '=') : -1;
				// A one-line If is judged as its condition here; each branch is its
				// own span with its own assignment (issue #140: `If c Is Nothing
				// Then Set c = New Collection`).
				const then = tokenText(toks[first]) === 'if' && stmt.kind === 'Statement' && stmt.singleLineIfBranches
					? toks.findIndex((tok) => tokenText(tok) === 'then')
					: -1;
				const limit = then > 0 ? then : toks.length;
				const head = tokenText(toks[first]);
				const rawEq = COMPARING_OR_LOOP_HEADS.has(head) ? -1 : topLevelOperatorIndex(toks.slice(first, limit), '=');
				const stmtAssignEq = rawEq >= 0 && isAssignmentEquals(toks, first, first + rawEq) ? first + rawEq : -1;
				let parenDepth = 0;
				for (let i = 0; i < limit; i++) {
					const raw = toks[i].rawText;
					if (raw === '(') {
						parenDepth++;
						continue;
					}
					if (raw === ')') {
						parenDepth = Math.max(0, parenDepth - 1);
						continue;
					}
					const name = tokenName(toks[i]);
					const inExpr = name !== undefined && isExpressionValueAt(toks, i, head, stmtAssignEq, callee, parenDepth);
					// `x = c.DoIt()` or `MsgBox c.DoIt` with DoIt a Sub of c's class (issues #369, #1803).
					// After AddressOf it is addressof-misuse's (issue #299); Set RHS is propertyUse's.
					if (name && inExpr && !(setStatement && stmtAssignEq >= 0 && i > stmtAssignEq)
						&& toks[i - 1]?.rawText === '.' && toks[i + 1]?.rawText !== '.' && tokenText(toks[i - 3]) !== 'addressof'
						&& mightBeClassSub(name)
						&& projectClassMemberAt(source, span.start + toks[i - 1].end, name, memberCtx)?.sub) {
						push('subUsedAsValue', `'${name}' is a Sub of the class, which returns nothing, so it cannot be used as a value. This is a VBE compile error: Expected Function or variable.`, at(i));
						continue;
					}
					// `Main = F`, `MsgBox F`, `Debug.Print F`, `If F = "" Then`,
					// `Module1.F`, and `Me.F` with F a Function/Property Get that
					// needs an argument (issues #645, #1803).
					const bareLower = name?.toLowerCase();
					const isDotted = toks[i - 1]?.rawText === '.';
					const isChainedDot = toks[i - 3]?.rawText === '.';
					const qualifier = isDotted ? tokenName(toks[i - 2])?.toLowerCase() : undefined;
					// `F#(1, 2)` calls F: the type-declaration character stands
					// between the name and its arguments (issue #1752).
					const suffixedCall = TYPE_DECLARATION_CHARACTERS.has(toks[i + 1]?.rawText ?? '') && toks[i + 1].start === toks[i].end
						&& toks[i + 2]?.rawText === '(';
					const bareArgumentStart = isParenlessArgumentStart(toks[i + 1])
						&& !CLAUSE_END_KEYWORDS.has(tokenText(toks[i + 1]))
						&& toks[i + 1].start > toks[i].end;
					const matchesBareNeedsArg = !isDotted
						&& bareLower !== undefined
						&& needsArgument.has(bareLower)
						&& !locals.has(bareLower)
						&& (ownNeedsArgument.has(bareLower) || !env.has(bareLower))
						&& bareLower !== member.name.toLowerCase();
					const matchesQualifiedNeedsArg = isDotted && !isChainedDot && qualifier !== undefined && bareLower !== undefined
						&& qualifiedNeedsArgument.has(`${qualifier}.${bareLower}`)
						&& !locals.has(qualifier)
						&& !env.has(qualifier);
					const matchesMeNeedsArg = isDotted && !isChainedDot && qualifier === 'me' && bareLower !== undefined
						&& symbols.moduleKind !== 'standard'
						&& ownNeedsArgument.has(bareLower)
						&& !(ownPublicFunctionNames.has(bareLower) && ownIsProjectClass());
					if (name && inExpr && (matchesBareNeedsArg || matchesQualifiedNeedsArg || matchesMeNeedsArg)
						&& !suffixedCall && !['(', '.', '!', ':='].includes(toks[i + 1]?.rawText ?? '')
						// `n = Twice 3` gives its argument outside parentheses, a Syntax
						// error that expression-call-requires-parens reports (issue #1726).
						&& !bareArgumentStart
						&& !isLabel(i)) {
						push('argumentCount', `'${name}' needs an argument, and is read here with none. This is a VBE compile error: Argument not optional.`, at(i));
						continue;
					}
					if (!name || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!' || toks[i + 1]?.rawText === ':=' || i === eq - 1) {
						continue;
					}
					// `Main = Foo()` reads the module Foo too (issue #369).
					const nameLower = name.toLowerCase();
					if (i !== callee && toks[i + 1]?.rawText !== '.' && otherModules.has(nameLower) && !locals.has(nameLower) && !ownNames.has(nameLower) && !isLabel(i)) {
						push('malformedStatement', `'${name}' names a module of this project before any procedure in it, so it cannot be used bare from another module; write ${name}.${name}. This is a VBE compile error: Expected variable or procedure, not module.`, at(i));
						continue;
					}
					// `Main = E` reads an Enum type as a value (issue #436, measured
					// in Excel 16.0).
					// So does TypeName(E) (issue #639).
					const typeNameArgument = tokenText(toks[i - 2]) === 'typename' && toks[i - 1]?.rawText === '(' && toks[i + 1]?.rawText === ')';
					if (((target && i === eq + 1 && toks.length === eq + 2) || typeNameArgument) && ownEnums.has(nameLower) && !locals.has(nameLower)) {
						push('malformedStatement', `'${name}' names an Enum type, which has no value; name one of its members, as in ${name}.Member. This is a VBE compile error: Expected variable or procedure, not enum type.`, at(i));
						continue;
					}
					// `AddressOf TimerProc` takes the procedure's address, not its value.
					if (tokenText(toks[i - 1]) === 'addressof') {
						continue;
					}
					const lower = name.toLowerCase();
					// `CStr(x)`, `Len(x)`: the whole argument of either (issue #438,
					// measured in Word 16.0).
					const valueCall = toks[i - 1]?.rawText === '(' && toks[i + 1]?.rawText === ')' && toks[i - 3]?.rawText !== '.'
						? ['cstr', 'len'].find((fn) => fn === tokenText(toks[i - 2])) : undefined;
					// `x(1)` where no default member on the way takes an argument:
					// a Word Document's Name, a Range's Text (issue #438).
					if (toks[i + 1]?.rawText === '(' && toks[i - 1]?.rawText !== '.' && env.has(lower) && !arrays.has(lower)) {
						const through = argumentlessHostDefault(env.get(lower), memberCtx);
						if (through) {
							const typeName = env.get(lower)!;
							push('argumentCount', `'${name}' is ${/^[aeiou]/i.test(typeName) ? 'an' : 'a'} ${typeName}, whose default member ${through} takes no argument. This is a VBE compile error: Wrong number of arguments or invalid property assignment.`, at(i));
							continue;
						}
					}
					// `"x" & rst!Field1` reads a Field, not the Recordset (issue #1743).
					const memberAfter = ['(', '.', '!'].includes(toks[i + 1]?.rawText ?? '');
					if (!memberAfter && indexed(lower)) {
						const typeName = env.get(lower)!;
						// A Collection's is builtin-arguments' (issue #242).
						if (valueCall && normalizeType(typeName) !== 'collection') {
							push('collectionOperand', `'${name}' is ${/^[aeiou]/i.test(typeName) ? 'an' : 'a'} ${typeName}: its default member Item needs an index, so ${toks[i - 2].rawText} has no value to take. This is a VBE compile error: Argument not optional.`, at(i));
							continue;
						}
						const previous = i - 1 === eq ? undefined : toks[i - 1];
						const operator = [toks[i + 1], previous].find((tok) => tok && ((tok.kind === 'operator' && SCALAR_OPERATORS.has(tok.rawText)) || tokenText(tok) === 'mod'));
						if (operator) {
							push('collectionOperand', `'${name}' is ${/^[aeiou]/i.test(typeName) ? 'an' : 'a'} ${typeName}: its default member Item needs an index, so '${operator.rawText}' has no value to work on. This is a VBE compile error: Argument not optional.`, at(i));
							continue;
						}
						// `s = c` with s a String: the whole value of a Let into a
						// typed value (issue #221).
						if (target && i === eq + 1 && toks.length === eq + 2 && typedValue(target.name.toLowerCase())) {
							push('collectionOperand', `'${name}' is ${/^[aeiou]/i.test(typeName) ? 'an' : 'a'} ${typeName}: its default member Item needs an index, so it has no value for '${target.name}' to take. This is a VBE compile error: Argument not optional.`, at(i));
							continue;
						}
					}
					// `x + 1` and `s = x` on a Word Paragraph, whose default member
					// Range holds an object (issue #462, measured in Word 16.0).
					const holding = !memberAfter && env.has(lower) ? objectHoldingDefault(env.get(lower), memberCtx) : undefined;
					if (holding) {
						const typeName = env.get(lower)!;
						const previous = i - 1 === eq ? undefined : toks[i - 1];
						const operator = [toks[i + 1], previous].find((tok) => tok && ((tok.kind === 'operator' && SCALAR_OPERATORS.has(tok.rawText)) || tokenText(tok) === 'mod'));
						const intoTyped = !operator && target && i === eq + 1 && toks.length === eq + 2 && typedValue(target.name.toLowerCase());
						if (valueCall) {
							push('collectionOperand', `'${name}' is ${/^[aeiou]/i.test(typeName) ? 'an' : 'a'} ${typeName}: its default member ${holding.name} holds an object (${holding.returns}), so ${toks[i - 2].rawText} has no value to take. This is a VBE compile error: ${valueCall === 'len' ? "Variable required - can't assign to this expression" : 'Type mismatch'}.`, at(i));
							continue;
						}
						if (operator || intoTyped) {
							push('collectionOperand', `'${name}' is ${/^[aeiou]/i.test(typeName) ? 'an' : 'a'} ${typeName}: its default member ${holding.name} holds an object (${holding.returns}), so ${operator ? `'${operator.rawText}' has no value to work on` : `it has no value for '${target!.name}' to take`}. This is a VBE compile error: Type mismatch.`, at(i));
							continue;
						}
					}
					if (inExpr && !bareArgumentStart && subs.has(lower) && !notSubs.has(lower) && !locals.has(lower) && !env.has(lower) && !isLabel(i)) {
						push('subUsedAsValue', `'${name}' is a Sub, which returns nothing, so it cannot be used as a value. This is a VBE compile error: Expected Function or variable.`, at(i));
					}
				}
			}
		}, activity);
	}
}

const REM_COMMENT = /^rem\b/i;

const COMPARING_OR_LOOP_HEADS: ReadonlySet<string> = new Set([
	'if', 'elseif', 'do', 'loop', 'while', 'select', 'case', 'for',
]);

const NON_VALUE_STATEMENT_HEADS: ReadonlySet<string> = new Set([
	'dim', 'static', 'const', 'private', 'public', 'global', 'friend',
	'option', 'implements', 'exit', 'end', 'goto', 'gosub', 'resume',
	'erase', 'next', 'declare', 'type', 'enum', 'event',
	'defbool', 'defbyte', 'defint', 'deflng', 'defcur', 'defsng',
	'defdbl', 'defdec', 'defdate', 'defstr', 'defobj', 'defvar',
	'deflnglng', 'deflngptr',
]);

/** Clause-delimiting keywords that terminate a bare expression rather than starting a parenless argument. */
const CLAUSE_END_KEYWORDS: ReadonlySet<string> = new Set([
	'then', 'else', 'to', 'step', 'like', 'as', 'in', 'until', 'while',
]);

const NON_EXPRESSION_PREV_KEYWORDS: ReadonlySet<string> = new Set([
	'as', 'new', 'addressof', 'goto', 'gosub', 'resume', '#',
]);

/**
 * Whether a top-level `=` at `eq` separates an assignment LHS from its RHS
 * (such as `x =`, `Set x =`, `a(0) =`, `obj.Prop =`, `.Prop =`), as opposed to
 * a comparison `=` inside a call statement argument (`MsgBox F = ""`).
 */
function isAssignmentEquals(toks: readonly VbaToken[], first: number, eq: number): boolean {
	const head = tokenText(toks[first]);
	let k = head === 'set' || head === 'let' ? first + 1 : first;
	if (k >= eq) {
		return false;
	}
	if (toks[k]?.rawText === '.') {
		k++;
	}
	if (k >= eq || !tokenName(toks[k])) {
		return false;
	}
	while (k < eq) {
		if (!tokenName(toks[k])) {
			return false;
		}
		k++;
		while (k < eq && toks[k]?.rawText === '(') {
			let depth = 1;
			k++;
			while (k < eq && depth > 0) {
				if (toks[k].rawText === '(') { depth++; }
				else if (toks[k].rawText === ')') { depth--; }
				k++;
			}
			if (depth !== 0) {
				return false;
			}
		}
		if (k === eq) {
			return true;
		}
		if (toks[k]?.rawText !== '.' && toks[k]?.rawText !== '!') {
			return false;
		}
		k++;
	}
	return false;
}

/**
 * Whether token `i` sits in an expression/value position (not a declaration,
 * assignment target at depth 0, statement-level call head, type/label/AddressOf
 * target, or loop variable).
 */
function isExpressionValueAt(
	toks: readonly VbaToken[],
	i: number,
	head: string,
	stmtAssignEq: number,
	callee: number,
	parenDepth: number,
): boolean {
	if (NON_VALUE_STATEMENT_HEADS.has(head)) {
		return false;
	}
	if (stmtAssignEq >= 0 && i <= stmtAssignEq && parenDepth === 0) {
		return false;
	}
	const prev = tokenText(toks[i - 1]);
	if (NON_EXPRESSION_PREV_KEYWORDS.has(prev)) {
		return false;
	}
	if (toks[i - 1]?.rawText === '.') {
		const beforeQual = tokenText(toks[i - 3]);
		if (beforeQual === 'addressof' || beforeQual === 'as' || beforeQual === 'new') {
			return false;
		}
	}
	if (stmtAssignEq < 0 && parenDepth === 0) {
		if (isStatementHeadChain(toks, callee, i)) {
			return false;
		}
		if (head === 'redim') {
			return false;
		}
		if (head === 'for' && (prev === 'for' || prev === 'each')) {
			return false;
		}
		if (head === 'open' && (prev === 'for' || prev === 'access' || prev === 'lock')) {
			return false;
		}
	}
	return true;
}

/**
 * Whether token `targetIndex` is the callee or a member in the statement-head
 * call chain starting at `callee` (e.g. `Foo`, `c.DoWork`, `c.Self.S`,
 * `c.At(1).F`, `.Self.F`). A whitespace-separated `.Member` after the head
 * (such as `c.S .Self` or `MsgBox .F`) is an argument expression, not part of
 * the head chain.
 */
function isStatementHeadChain(toks: readonly VbaToken[], callee: number, targetIndex: number): boolean {
	let k = callee;
	if (toks[k]?.rawText === '.') {
		k++;
	}
	while (k <= targetIndex) {
		if (!tokenName(toks[k])) {
			return false;
		}
		if (k === targetIndex) {
			return true;
		}
		k++;
		while (k < targetIndex && toks[k]?.rawText === '(') {
			let depth = 1;
			k++;
			while (k < targetIndex && depth > 0) {
				if (toks[k].rawText === '(') { depth++; }
				else if (toks[k].rawText === ')') { depth--; }
				k++;
			}
			if (depth !== 0) {
				return false;
			}
		}
		if ((toks[k]?.rawText !== '.' && toks[k]?.rawText !== '!') || toks[k].start > toks[k - 1].end) {
			return false;
		}
		k++;
	}
	return false;
}

/**
 * Visits every leaf statement plus all block headers, including If/ElseIf
 * branch conditions (which sit on `IfBlock.branches` rather than `node.body`).
 */
function visitStatementsAndAllHeaders(
	source: string,
	body: BodyNode[],
	visit: (stmt: LeafStatementNode) => void,
	activity?: ConditionalActivityTracker,
): void {
	for (const node of body) {
		if (isInactiveNode(activity, node)) {
			continue;
		}
		if (isLeafStatement(node)) {
			visit(node);
		} else if (node.kind === 'IfBlock') {
			for (const branch of node.branches) {
				if (branch.branchKind !== 'else') {
					visit({
						kind: 'Statement',
						span: branch.headerSpan,
						raw: source.slice(branch.headerSpan.start, branch.headerSpan.end),
					});
				}
				visitStatementsAndAllHeaders(source, branch.body, visit, activity);
			}
		} else if ('body' in node && Array.isArray(node.body)) {
			const { before, after } = blockHeaderStatements(source, node);
			if (before) {
				visit(before);
			}
			visitStatementsAndAllHeaders(source, node.body, visit, activity);
			if (after) {
				visit(after);
			}
		}
	}
}

/**
 * Rules: rem-after-then and rem-after-statement (issues #125 and #231,
 * measured in Excel 16.0). A Rem comment stands at the start of a statement,
 * after a line number or a label, after a block Else, or after a statement
 * in a one-line If's Then or Else list; it may swallow that If's Else. Right
 * after Then, and after any other statement, it is a compile error: "Syntax
 * error" in a procedure, "Expected: end of statement" at module level and on
 * a procedure's own line. The lexer makes it a comment wherever it stands,
 * so its words are never read as code; this judges where it stands.
 */
function checkRemPlacement(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	// Procedure bodies, from the end of the header line to the End line.
	const bodies: Span[] = [];
	for (const member of mod.members) {
		if (member.kind === 'Procedure') {
			const lineEnd = source.indexOf('\n', member.span.start);
			bodies.push({ start: lineEnd < 0 ? member.span.end : lineEnd, end: member.span.end });
		}
	}
	const inBody = (offset: number): boolean => bodies.some((body) => offset > body.start && offset <= body.end);
	let segment: VbaToken[] = [];
	let oneLineIf = false;
	const judge = (endedByColon: boolean): void => {
		const toks = segment;
		segment = [];
		if (toks.length === 0 || toks[0].kind === 'directive') {
			return;
		}
		const last = toks[toks.length - 1];
		const rem = last.kind === 'comment' && REM_COMMENT.test(last.rawText) ? last : undefined;
		const head = isDecimalLineNumber(toks[0]) ? 1 : 0;
		const opener = tokenText(toks[head]);
		const then = opener === 'if' || opener === 'elseif' ? toks.findIndex((tok) => tokenText(tok) === 'then') : -1;
		// The lexer leaves a Rem right after Then a word, so an If stays a
		// one-line If: `If x Then Rem note`, and `ElseIf x Then Rem note`.
		const word = then > head ? toks[then + 1] : undefined;
		if (word && tokenText(word) === 'rem' && !activity?.isInactive(word)) {
			push('remAfterThen', "'Rem' cannot follow 'Then' on one line: a Rem comment starts only at the start of a statement. This is a VBE compile error: Syntax error.", remWord(word));
		}
		if (!oneLineIf && opener === 'if') {
			if (then > head && then < toks.length - 1) {
				oneLineIf = true;
				return;
			}
			// `If x Then:` opens a one-line If too.
			oneLineIf = then > head && endedByColon;
		}
		if (!rem || oneLineIf || toks.length - 1 === head) {
			return;
		}
		if (toks.length - 1 === head + 1 && tokenText(toks[head]) === 'else') {
			return;
		}
		if (activity?.isInactive(rem)) {
			return;
		}
		const error = inBody(rem.start) ? 'Syntax error' : 'Expected: end of statement';
		push('remAfterStatement', `'Rem' starts a comment only at the start of a statement, after a line number, a label or Else, or in a one-line If. Put a colon before it, or use an apostrophe. This is a VBE compile error: ${error}.`, remWord(rem));
	};
	for (const token of tokenizeCached(source)) {
		if (token.kind === 'newline' || token.kind === 'colon') {
			judge(token.kind === 'colon');
			if (token.kind === 'newline') {
				oneLineIf = false;
			}
			continue;
		}
		segment.push(token);
	}
	judge(false);
}

/** The word Rem itself, not the comment it starts. */
function remWord(token: VbaToken): Span {
	return { start: token.start, end: token.start + 3 };
}
