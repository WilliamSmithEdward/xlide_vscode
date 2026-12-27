// Rule family: unresolved-name rules (audit #0).
//
// Extracted verbatim from analyzeModule.ts: Option Explicit presence,
// undeclared variable reads/writes, member-not-found on exhaustively known
// surfaces, and unknown/non-callable bare call statements.

import { detectEol, lineStartAtAnyBreak, lineEndAtOrAfter } from '../../../vbaSourceScan';
import { getExcelObjectModel, type HostObjectModel } from '../../host/excelObjectModel';
import { HOST_LIBRARY_NAMES } from '../../host/hostLibraries';
import { isDrawingFormWord } from '../drawingForms';
import { STDOLE_CONSTANT_NAMES } from '../../host/stdoleLibrary';
import type { VbaHostToken } from '../../host/hostRegistry';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import {
	isMsFormsLibraryValue,
	isOfficeLibraryValue,
	msFormsLibraryUnreferenced,
	officeLibraryUnreferenced,
	resolveHostAlias,
	resolveHostConstant,
	resolveHostEnum,
	resolveHostGlobal,
	resolveHostGlobalMember,
	resolveHostMember,
} from '../../host/hostModel';
import type { VbaToken } from '../../lexer/tokenKinds';
import { tokenizeCached } from '../../lexer/tokenize';
import type { ModuleNode, ProcedureNode, Span } from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { isThenOrElseKeywordAt } from '../../parser/parserState';
import { resolveExpressionType, type ExpressionTypeContext } from '../../expression/resolveExpressionType';
import {
	resolveRuntimeConstant,
	resolveRuntimeFunction,
	resolveRuntimeObject,
	resolveVbaLibraryQualifier,
} from '../../runtime/vbaRuntime';
import { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import { referencedProjectNames as indexedReferencedProjectNames, type ReferencedProjectSurface } from '../../symbols/referencedProjects';
import type { BareIdentifierContext } from '../../symbols/nameResolution';
import {
	type ModuleSymbolKind,
	type VbaProcedureSignature,
	type VbaProjectClassMembers,
	type VbaSymbol,
} from '../../symbols/symbolModel';
import {
	applicationMemberNames,
	designerClassMemberNames,
	procedureSymbolFor,
	type PushFn,
	type VbaDiagnosticData,
} from '../analysisContext';
import { t } from '../../i18n';
import { forEachUndeclaredReferenceSpan, valueReadReferences } from '../rules/shared';
import { callableTypeSignaturesFor, sourceIdentifierBound } from '../typeInference';
import {
	absoluteSpan,
	activeModuleMembers,
	bareAssignmentTarget,
	firstExecutableTokenIndex,
	forEachVariableGroup,
	setAssignmentTarget,
	statementTokens,
	tokenName,
	tokenText,
} from '../walker';
import { hasOptionExplicit, redimTargetNamesIn } from './undeclaredCalls';

export {
	checkBuiltinsReadBare,
	checkMemberNotFound,
	checkNonCallableCallStatement,
	checkUnknownCallStatement,
} from './undeclaredCalls';

/**
 * Rule: a code module that contains real code but no `Option Explicit` lets
 * variables be used without declaration. Empty/attribute-only modules are
 * skipped to avoid noise on blank document modules.
 */
export function checkOptionExplicit(
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	let hasExplicit = false;
	let hasCode = false;
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Option' && /^explicit\b/i.test(member.optionText.trim())) {
			hasExplicit = true;
		}
		if (
			member.kind === 'Procedure' ||
			member.kind === 'VariableGroup' ||
			member.kind === 'Type' ||
			member.kind === 'Enum' ||
			member.kind === 'Declare'
		) {
			hasCode = true;
		}
	}
	if (hasExplicit || !hasCode) {
		return;
	}
	// Anchor as a zero-width marker at the module top - the insertion point for
	// `Option Explicit` - rather than spanning the whole first physical line.
	// A full first-line range collides with any error on that line (e.g. the
	// missing-block-closer on a not-yet-closed first procedure, a common editing
	// state), and a warning sharing an error's exact range obscures the red
	// squiggle. A zero-width range keeps the gutter/Problems entry without
	// painting over a more severe diagnostic.
	push(
		'optionExplicitMissing',
		t('vba.diag.optionExplicitMissing'),
		{ start: 0, end: 0 },
	);
}

/**
 * Rule: with `Option Explicit`, a variable must be declared before it can be
 * assigned or read. The rule only runs once the caller has supplied the
 * project-visible identifier set, so cross-module globals and enum members do
 * not false-positive.
 */
export function checkUndeclaredVariables(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	activity: ConditionalActivityTracker | undefined,
	knownIdentifiers: ReadonlySet<string> | undefined,
	projectProcedures: ReadonlyMap<string, readonly VbaProcedureSignature[]> | undefined,
	projectMembers: readonly VbaProjectClassMembers[] | undefined,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	implicitMembers: readonly { name: string; type: string }[] | undefined,
	moduleKind: ModuleSymbolKind | undefined,
	hostModel: HostObjectModel | undefined,
	designerClass: string | undefined,
	referencedHosts: readonly string[] | undefined,
	push: PushFn,
	ownMembers: ReadonlySet<string> = new Set(),
	procedureFilter?: (member: ProcedureNode) => boolean,
	project: ProjectQualifiers = {},
): void {
	if (!hasOptionExplicit(mod, activity) || !knownIdentifiers) {
		return;
	}
	// A library name or the project name qualifies a global in an expression
	// as it does in an As clause: `Set app = Excel.Application`,
	// `Word.Application`, `VBAProject.Module2.Twice(4)` (issue #101; each
	// runs in its host). The libraries are the host's own, those merged into
	// its model (Office, MSForms), the ones the project references, and VBA.
	//
	// Such a name stands only before a dot. Bare, `v = stdole`, `v = Excel`
	// and `v = VBA` are "Expected variable or procedure, not project", and
	// `stdole.Checked`, `Scripting.BinaryCompare` and `DAO.dbOpenDynaset`
	// with their references compile, in any case, bracketed or continued
	// (issue #1495, measured in Excel, Word, PowerPoint and Access 16.0).
	const libraryQualifiers = libraryQualifierNames(hostModel, referencedHosts, project);
	// Without the Office reference, an Access database's until one is added,
	// Office's constants, enums and its own name are "Variable not defined"
	// (measured in Access 16.0), though the host model merges them in.
	const officeUnreferenced = officeLibraryUnreferenced(project.referencedLibraries);
	const msFormsUnreferenced = msFormsLibraryUnreferenced(project.referencedLibraries);
	const isLibraryName = (lower: string): boolean => lower === 'vba'
		|| (libraryQualifiers.has(lower)
			&& !(officeUnreferenced && lower === 'office')
			&& !(msFormsUnreferenced && lower === 'msforms'));
	const isHostValue = (name: string): boolean =>
		(resolveHostConstant(name, hostModel) !== undefined || resolveHostEnum(name, hostModel) !== undefined)
		&& !(officeUnreferenced && isOfficeLibraryValue(name, hostModel))
		&& !(msFormsUnreferenced && isMsFormsLibraryValue(name, hostModel));
	const referencedNames = referencedProjectNames(project.referencedProjectSurfaces);
	// Behind a referenced project XLIDE did not read, a name it cannot place is
	// left unjudged: the project may supply it (issue #1621).
	const unreadProject = hasUnreadProjectReference(project);
	const standsBeforeDot = (span: Span): boolean => BEFORE_DOT.test(source.slice(span.end, span.end + 256));
	// A stdole constant or LoadPicture read as a value. Written to, it is the
	// VBE's "Assignment to constant not permitted" or "Variable required"
	// (`Color = 1`, `For Gray = 1 To 3`, `Input #1, Color`), which main
	// reported as undeclared and still does; so is a constant called as a
	// one-line If's branch, `If v Then Checked`. LoadPicture's result is no
	// constant, so a Const's value, which comes without a span, may not use it.
	const stdoleValueAt = (lower: string, context: BareIdentifierContext, span: Span | undefined): boolean => {
		if (context === 'assignmentTarget') { return false; }
		if (span === undefined) { return lower !== 'loadpicture'; }
		const use = stdoleNameUse(source, span);
		return use === 'read' || (use === 'branchCall' && lower === 'loadpicture');
	};
	// A form's controls are declared by its DESIGNER, not its text, and the seed
	// has three states, not two: a list, a vouched-for-empty list, and no answer
	// at all. Reading no answer as an empty one claimed every control the form's
	// own code-behind names was undeclared - and the VBE stops handing out a
	// designer once the form has been shown, so running your own form turned its
	// code red against source that had just compiled. A form vouched for as EMPTY
	// still reports: that is the case worth keeping, and the member rule draws the
	// same line (issue #48). An Access form or report answers with the list
	// its TypeInfo stream holds, record-source fields included, and the VBE
	// checks a bare name against that list the same way (issue #206).
	if (moduleKind === 'userform' && implicitMembers === undefined) {
		return;
	}
	const implicitMemberNames = new Set(
		(implicitMembers ?? []).map((member) => member.name.toLowerCase()),
	);

	const bracketNamesEvaluate = hostEvaluatesBracketedNames(hostModel);
	const moduleSignatures = callableTypeSignaturesFor(symbols, projectProcedures);
	const appMembers = applicationMemberNames(hostModel);
	// The designer's class contributes members the text never declares, and a
	// bare reference to one - `Caption = "x"` in a form - is correct code.
	const designerMembers = designerClassMemberNames(designerClass, hostModel);
	// `ReDim items(2) As Long` at procedure level DECLARES `items` when nothing
	// else does (MS-VBAL 5.4.3.3), and Option Explicit accepts it (issue #99,
	// runs in Excel 16.0). Per procedure, below.
	let redimDeclared: ReadonlyMap<string, number> = new Map();
	// Without a span the question is only whether the name is known at all,
	// as the walk that finds the references asks it.
	const isKnown = (
		name: string,
		procSym: VbaSymbol | undefined,
		context: BareIdentifierContext,
		span?: Span,
		statementStart?: number,
	): boolean => {
		const lower = name.toLowerCase();
		const redimAt = redimDeclared.get(lower);
		const atOffset = span?.start ?? statementStart;
		return (
			(isLibraryName(lower) && (span === undefined || standsBeforeDot(span))) ||
			// `Me = 1` in an object module assigns Me's default member: it
			// compiles, and raises 438 only if there is none (measured in
			// Excel 16.0). In a standard module Me has its own rule.
			(lower === 'me' && moduleKind !== undefined && moduleKind !== 'standard') ||
			(redimAt !== undefined && (atOffset === undefined || atOffset >= redimAt)) ||
			// Step and the B and BF flags of a drawing method's special form,
			// `Me.Line Step(1, 1)-(2, 2), , BF` (drawingForms.ts).
			(span !== undefined && isDrawingFormWord(source, span)) ||
			// A UserForm's controls are members the designer declared, not the
			// module's text; referring to one is correct VBA.
			implicitMemberNames.has(lower) ||
			designerMembers.has(lower) ||
			// The module's own object: UsedRange in a sheet, Tag in a form
			// (issue #228).
			ownMembers.has(lower) ||
			sourceIdentifierBound(symbols, procSym, projectVisibleSymbols, name, context) ||
			knownIdentifiers.has(lower) ||
			appMembers.has(lower) ||
			resolveHostGlobal(name, hostModel) !== undefined ||
			// Members of the host's hidden Global interface are callable bare
			// (Word's InchesToPoints, Excel's Union) - issue #34.
			resolveHostGlobalMember(name, hostModel) !== undefined ||
			// An enum name is a legal qualifier: `XlAxisType.xlCategory` is
			// ordinary VBA, and Option Explicit called the qualifier undeclared.
			isHostValue(name) ||
			resolveRuntimeConstant(name) !== undefined ||
			resolveRuntimeObject(name) !== undefined ||
			resolveRuntimeFunction(name) !== undefined ||
			// VBA's own enums and modules qualify their members the same way:
			// `VbMsgBoxResult.vbYes`, `ColorConstants.vbRed`, `Strings.Left`.
			resolveVbaLibraryQualifier(name) !== undefined ||
			// A read referenced project's modules and members (issue #1503).
			referencedNames.has(lower) ||
			// stdole's own names, which stand bare in the default references of
			// every host (stdoleLibrary.ts): `Set p = LoadPicture(path)`,
			// `v = Checked`. SavePicture is a Sub, so it has no value to read, and
			// is the call rule's, but a call inside a one-line If is read here as
			// an expression, so its place counts. The StdFunctions module
			// qualifies LoadPicture, `StdFunctions.LoadPicture(path)`; bare, it is
			// "Expected variable or procedure, not module".
			(STDOLE_VALUE_NAMES.has(lower) && stdoleValueAt(lower, context, span)) ||
			(lower === 'savepicture' && context === 'expression' && span !== undefined && stdoleNameUse(source, span) === 'branchCall') ||
			(lower === 'stdfunctions' && span !== undefined && STDOLE_FUNCTION_AFTER.test(source.slice(span.end, span.end + 256))) ||
			unreadProject
		);
	};

	let eol: string | undefined;
	const moduleEol = (): string => eol ??= detectEol(source);
	const ctxForTypes = {
		moduleName: symbols.moduleName,
		moduleKind,
		model: hostModel,
		projectClassMembers: projectMembers,
		projectVisibleSymbols,
	};
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Procedure' && procedureFilter && !procedureFilter(member)) { continue; }
		if (member.kind !== 'Procedure') {
			continue;
		}
		const procSym = procedureSymbolFor(symbols, member);
		redimDeclared = redimTargetNamesIn(source, member.body, activity);
		const declarationData = declarationDataFor(source, member, moduleEol);
		forEachUndeclaredReferenceSpan(source, member.body, (span) => {
			const reported = new Set<string>();
			const report = (
				name: string,
				span: Span,
				mode: 'assigning to it' | 'using it',
				context: BareIdentifierContext,
				assignedType?: () => string,
			): void => {
				const key = `${span.start}:${span.end}`;
				if (reported.has(key) || isKnown(name, procSym, context, span)) {
					return;
				}
				reported.add(key);
				if (isLibraryName(name.toLowerCase())) {
					push(
						'undeclaredVariable',
						t('vba.diag.libraryUsedWithoutDot', { name }),
						span,
					);
					return;
				}
				push(
					'undeclaredVariable',
					mode === 'assigning to it'
						? t('vba.diag.undeclaredVariableAssign', { name })
						: t('vba.diag.undeclaredVariableUse', { name }),
					span,
					declarationData(name, assignedType?.()),
				);
			};
			const scalarTarget = bareAssignmentTarget(source, span);
			const objectTarget = scalarTarget ? undefined : setAssignmentTarget(source, span);
			const target = scalarTarget ?? objectTarget;
			// `Date = #1/1/2020#` is VBA's Date statement, which sets the
			// system date, as `Time = t` sets the time. `Date` is a keyword, so
			// no declaration names it. `Let Date = d` and `Set Date = o` are
			// Syntax errors and still reach the report (measured in Excel, Word,
			// PowerPoint and Access 16.0). The tokens, not the text, say whether
			// a `Let` comes first: `Let _` continues onto the next line.
			const dateStatement = scalarTarget !== undefined && scalarTarget.name.toLowerCase() === 'date'
				&& !startsWithLet(statementTokens(source, span));
			// `Case = 3` is a Select arm, which the VBE reads as `Case Is = 3`
			// (issue #1732, measured in the same four hosts). It assigns nothing.
			const caseComparison = scalarTarget !== undefined && scalarTarget.name.toLowerCase() === 'case'
				&& !startsWithLet(statementTokens(source, span));
			if (target && !dateStatement && !caseComparison) {
				// A THUNK, called past the isKnown guard inside `report`. Typing
				// the right-hand side costs a bind of the module, and running it
				// for every assignment made a module whose variables are all
				// declared - which is most modules - pay that for no findings
				// (github.com/WilliamSmithEdward/xlide_vscode/issues/62).
				//
				// A `Set` makes the name an object whatever the right-hand side
				// turns out to be; anything else is read off the expression, and
				// Variant where nothing narrows it.
				report(
					target.name,
					target.span,
					'assigning to it',
					'assignmentTarget',
					() => (objectTarget ? 'Object' : assignedValueType(source, span, ctxForTypes)),
				);
			} else {
				const loopTarget = forLoopVariableTarget(source, span);
				if (loopTarget) {
					report(
						loopTarget.name,
						loopTarget.span,
						'assigning to it',
						'assignmentTarget',
						() => (
							loopTarget.kind === 'for'
								? (loopTarget.isFloatingPoint ? 'Double' : 'Long')
								: forEachElementType(source, span, loopTarget.collectionTokens, ctxForTypes)
						),
					);
				}
			}
			for (const ref of valueReadReferences(
				source,
				span,
				(name) => isKnown(name, procSym, 'expression', undefined, span.start),
				moduleSignatures,
				projectMembers,
			).filter((read) => !isKnown(read.name, procSym, 'expression', read.span))) {
				if (ref.bracketed && bracketNamesEvaluate) {
					continue;
				}
				report(ref.name, ref.span, 'using it', 'expression');
			}
		}, activity);
	}

	// A Const's value and an Enum member's value name things too: `Const K =
	// asdf` is "Variable not defined", and `eB = asdf` in an Enum "Constant
	// expression required" (issue #369, measured in Excel 16.0).
	const checkValue = (span: Span, procSym: VbaSymbol | undefined, enumMember: boolean, contextKind: 'constValue' | 'optionalDefault' = 'constValue'): void => {
		// The names in each value, after its `=`. A value calls nothing, so
		// every name in it not after a `.` is read; a declaration's own names
		// stand before an `=`.
		const toks = statementTokens(source, span);
		let inValue = false;
		for (let i = 0; i < toks.length; i++) {
			const tok = toks[i];
			if (tok.rawText === '=') {
				inValue = true;
				continue;
			}
			if (tok.rawText === ',') {
				inValue = false;
				continue;
			}
			const name = tok.kind === 'identifier' ? tokenName(tok) : undefined;
			const tokSpan: Span = { start: span.start + tok.start, end: span.start + tok.end };
			// A name before a `.` qualifies: `Module2.B1`, `Excel.xlUp`.
			const qualifier = toks[i + 1]?.rawText === '.';
			const bareLibrary = name !== undefined && isLibraryName(name.toLowerCase()) && !standsBeforeDot(tokSpan);
			if (!inValue || !name || qualifier || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!' || (!bareLibrary && isKnown(name, procSym, 'expression'))) {
				continue;
			}
			push(
				'undeclaredVariable',
				bareLibrary
					? t('vba.diag.libraryUsedWithoutDot', { name })
					: enumMember
						? t('vba.diag.undeclaredEnumValue', { name })
						: t('vba.diag.undeclaredConstValue', {
							name,
							context: contextKind === 'optionalDefault'
								? t('vba.direct.undeclared.optionalParamDefault')
								: t('vba.direct.undeclared.constValue'),
						}),
				tokSpan,
			);
		}
	};
	redimDeclared = new Map();
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup' && member.isConst) {
			checkValue(member.span, undefined, false);
		} else if (member.kind === 'Enum') {
			for (const item of member.members) {
				if (item.valueRaw !== undefined && !activity?.isInactive(item.span)) {
					checkValue(item.span, undefined, true);
				}
			}
		} else if (member.kind === 'Procedure') {
			// An Optional parameter's default is a constant from outside the
			// procedure: `Optional x As Long = y` with nothing named y is
			// "Variable not defined" (issue #445, measured in Excel 16.0).
			for (const param of member.params) {
				if (param.defaultRaw !== undefined) {
					checkValue(param.span, undefined, false, 'optionalDefault');
				}
			}
			const procSym = procedureSymbolFor(symbols, member);
			forEachVariableGroup(member.body, (group) => {
				if (group.isConst) {
					checkValue(group.span, procSym, false);
				}
			}, activity);
		}
	}
}

/**
 * Whether `[name]` on its own is a HOST LOOKUP rather than a variable.
 *
 * In Excel the square brackets are shorthand for `Application.Evaluate`, so
 * `[A1]` and `[TaxRate]` are ordinary code that compiles and needs no
 * declaration. Word has no such feature - measured in the VBE, `v = [foo]`
 * with nothing declaring `foo` is a compile error there - so the report is
 * right for Word and PowerPoint and must stay.
 *
 * Only a POSITIVELY identified non-Excel host reports. An absent model is
 * Excel's by default (issue #28), and a host whose model knows nothing
 * asserts nothing, so both of those suppress rather than guess.
 */
function hostEvaluatesBracketedNames(hostModel: HostObjectModel | undefined): boolean {
	return hostModel?.hostName === undefined || hostModel.hostName === 'Excel';
}

/** Whether a statement's first executable token, past a line number or label, is `Let`. */
function startsWithLet(toks: readonly VbaToken[]): boolean {
	return tokenText(toks[firstExecutableTokenIndex(toks)]) === 'let';
}

/**
 * Lower-cased names that may qualify a global in an expression: the libraries
 * whose types the host model carries (its own and the shared ones merged into
 * it), the libraries the project references, and the project itself, which is
 * `VBAProject` unless renamed. An absent model is Excel's by default.
 */
const libraryQualifierModels = new WeakMap<HostObjectModel, {
	types: HostObjectModel['types']; enums: HostObjectModel['enums']; names: ReadonlySet<string>;
}>();

/** stdole's names with a value: LoadPicture's result and the enum members. SavePicture is a Sub. */
const STDOLE_VALUE_NAMES: ReadonlySet<string> = new Set(['loadpicture', ...STDOLE_CONSTANT_NAMES]);
/**
 * A one-line If's Then or Else, not a member of that name (`v.Then`,
 * `v!Else`), as the parser reads it: `x! Then` is a Single and then Then.
 */
function isBranchKeyword(toks: readonly VbaToken[], i: number): boolean {
	return isThenOrElseKeywordAt(toks, i, 'then') || isThenOrElseKeywordAt(toks, i, 'else');
}

/**
 * How a stdole name is used where it stands, read from the tokens of its
 * statement, so strings, nesting and line continuations don't mislead:
 *
 * - `write`: an assignment's target, indexed or not (`Color = 1`,
 *   `Color(1) = 1`, `Set Default = p`), an LSet, RSet or Mid statement's
 *   target, a For or For Each counter, or a variable Input #, Line Input # or
 *   Get # reads into;
 * - `branchCall`: called as a one-line If's branch, `If v Then Checked` or
 *   `Else Call SavePicture(p, "x")`, which the undeclared walk reads as an
 *   expression;
 * - `read`: anything else.
 */
function stdoleNameUse(source: string, span: Span): 'read' | 'write' | 'branchCall' {
	const toks = tokenizeCached(source);
	let at = -1;
	for (let low = 0, high = toks.length - 1; low <= high;) {
		const mid = (low + high) >> 1;
		if (toks[mid].start < span.start) { low = mid + 1; } else if (toks[mid].start > span.start) { high = mid - 1; } else { at = mid; break; }
	}
	if (at < 0) { return 'read'; }
	// The statement's head: past a newline, a colon, or a one-line If's Then or Else.
	let head = at;
	while (head > 0 && toks[head - 1].kind !== 'newline' && toks[head - 1].kind !== 'colon'
		&& !isBranchKeyword(toks, head - 1)) {
		head--;
	}
	const branch = head > 0 && isBranchKeyword(toks, head - 1);
	if (head < at && toks[head].kind === 'integerLiteral') { head++; }
	const before = toks.slice(head, at).map((tok) => tok.rawText.toLowerCase());
	// Past the name's own argument list, at the same depth.
	let after = at + 1;
	if (toks[after]?.rawText === '(') {
		for (let depth = 0; after < toks.length; after++) {
			if (toks[after].rawText === '(') { depth++; }
			if (toks[after].rawText === ')' && --depth === 0) { after++; break; }
			if (toks[after].kind === 'newline') { break; }
		}
	}
	const next = toks[after]?.rawText;
	const atHead = before.length === 0 || (before.length === 1 && ['set', 'let'].includes(before[0]));
	if (atHead && next === '=') { return 'write'; }
	if ((before.length === 1 && ['lset', 'rset'].includes(before[0]))
		|| /^midb?\$?\($/.test(before.join(''))
		|| before[before.length - 1] === 'for' || (before.length >= 2 && before[before.length - 2] === 'for' && before[before.length - 1] === 'each')) {
		return 'write';
	}
	// Input # and Line Input # read into every variable after the file number,
	// Get # into its third argument; at the statement's own depth only.
	const io = before[0] === 'line' && before[1] === 'input' ? 'input' : before[0];
	if ((io === 'input' || io === 'get') && before.includes('#')) {
		let depth = 0;
		let commas = 0;
		for (const text of before) {
			if (text === '(') { depth++; } else if (text === ')') { depth--; } else if (text === ',' && depth === 0) { commas++; }
		}
		if (depth === 0 && commas >= (io === 'input' ? 1 : 2)) {
			return 'write';
		}
	}
	if (branch && (before.length === 0 || (before.length === 1 && before[0] === 'call')) && next !== '.' && next !== '!') {
		return 'branchCall';
	}
	return 'read';
}

/**
 * `.LoadPicture` after StdFunctions, bracketed or not, past spaces and line
 * continuations. `StdFunctions.SavePicture` stays unknown: a qualified call's
 * arguments are not checked against stdole's signature.
 */
const STDOLE_FUNCTION_AFTER = /^[ \t]*(?:_[ \t]*\r?\n[ \t]*)*\.[ \t]*(?:loadpicture\b|\[loadpicture\])/i;

/** What the project's dir stream says qualifies a name, where it was read. */
export interface ProjectQualifiers {
	/** Every reference's name, type libraries and VBA projects alike. */
	referencedLibraries?: readonly string[];
	/** Which of those are VBA projects. */
	referencedProjects?: readonly string[];
	/** The project's own name: `VBAProject`, `Project`, an Access database's. */
	projectName?: string;
	/** What each referenced VBA project XLIDE read offers this one. */
	referencedProjectSurfaces?: readonly ReferencedProjectSurface[];
}

/**
 * The names a read referenced project offers unqualified, lowercased: its
 * visible modules' names, and every member of its visible standard modules
 * (issue #1503). `Service.Value()` and `Value()` compile.
 */
function referencedProjectNames(surfaces: readonly ReferencedProjectSurface[] | undefined): ReadonlySet<string> {
	const names = new Set<string>();
	for (const surface of surfaces ?? []) {
		for (const name of indexedReferencedProjectNames(surface).bareNames) {
			names.add(name);
		}
	}
	return names;
}

/** A dot after a name, across spaces and line continuations. */
const BEFORE_DOT = /^[ \t]*(?:_[ \t]*\r?\n[ \t]*)*\./;

function libraryQualifierNames(
	hostModel: HostObjectModel | undefined,
	referencedHosts: readonly string[] | undefined,
	project: ProjectQualifiers,
): Set<string> {
	const model = hostModel ?? getExcelObjectModel();
	let cached = libraryQualifierModels.get(model);
	if (!cached || cached.types !== model.types || cached.enums !== model.enums) {
		const names = new Set<string>();
		for (const qualified of Object.keys(model.types)) {
			const dot = qualified.indexOf('.');
			if (dot > 0) { names.add(qualified.slice(0, dot).toLowerCase()); }
		}
		for (const enumeration of Object.values(model.enums ?? {})) {
			if (enumeration.library) { names.add(enumeration.library.toLowerCase()); }
		}
		cached = { types: model.types, enums: model.enums, names };
		libraryQualifierModels.set(model, cached);
	}
	// The project's own name qualifies its modules, and only it: Word's is
	// `Project`, where `VBAProject.Module1.Helper()` is "Variable not
	// defined" (issue #1495). `VBAProject` stands in while the name is unread.
	const out = new Set<string>([(project.projectName ?? 'VBAProject').toLowerCase(), ...cached.names]);
	for (const token of referencedHosts ?? []) {
		const name = HOST_LIBRARY_NAMES[token as VbaHostToken];
		if (name) {
			out.add(name.toLowerCase());
		}
	}
	// A reference's recorded name vouches for what follows it: a type
	// library's, and another VBA project's, read or not. Read, the
	// referenced-project rule judges what follows its dot. Unread, the VBE
	// accepts `ProbeLibrary.WidgetColor` as it does for a read one, so the
	// name is no undeclared variable (issue #1621).
	for (const name of project.referencedLibraries ?? []) {
		out.add(name.toLowerCase());
	}
	return out;
}

/**
 * Whether the project references a VBA project XLIDE did not read: one on a
 * network path, missing, locked or protected. Its names are unknown, so a bare
 * name or call XLIDE cannot place may be one of them, and the VBE accepts it
 * as such in every host (issue #1621).
 */
export function hasUnreadProjectReference(project: Pick<ProjectQualifiers, 'referencedProjects' | 'referencedProjectSurfaces'>): boolean {
	const read = new Set((project.referencedProjectSurfaces ?? []).map((surface) => surface.name.toLowerCase()));
	return (project.referencedProjects ?? []).some((name) => !read.has(name.toLowerCase()));
}

/**
 * Extracts the loop control variable from a `For <var> = ...` or
 * `For Each <var> In <collection>` header so Option Explicit can offer a
 * preferred `Declare '<var>' As Long` / `Declare '<var>' As <ElementType|Variant>`
 * quick fix (xlide_vbide #502).
 */
function forLoopVariableTarget(
	source: string,
	span: Span,
):
	| { kind: 'for'; name: string; span: Span; isFloatingPoint: boolean }
	| { kind: 'forEach'; name: string; span: Span; collectionTokens: VbaToken[] }
	| undefined {
	const toks = statementTokens(source, span);
	const first = firstExecutableTokenIndex(toks);
	if (tokenText(toks[first]) !== 'for') {
		return undefined;
	}
	const second = toks[first + 1];
	if (!second) {
		return undefined;
	}
	if (tokenText(second) === 'each') {
		const varTok = toks[first + 2];
		const inTok = toks[first + 3];
		const name = varTok && (varTok.kind === 'identifier' || varTok.kind === 'keyword')
			? tokenName(varTok)
			: undefined;
		if (!name || tokenText(inTok) !== 'in') {
			return undefined;
		}
		const collectionTokens: VbaToken[] = [];
		for (let i = first + 4; i < toks.length; i++) {
			if (toks[i].kind === 'comment' || toks[i].kind === 'colon') {
				break;
			}
			collectionTokens.push(toks[i]);
		}
		return {
			kind: 'forEach',
			name,
			span: absoluteSpan(span, varTok),
			collectionTokens,
		};
	}
	const name = (second.kind === 'identifier' || second.kind === 'keyword') ? tokenName(second) : undefined;
	if (!name || toks[first + 2]?.rawText !== '=') {
		return undefined;
	}
	let isFloatingPoint = false;
	for (let i = first + 3; i < toks.length; i++) {
		if (toks[i].kind === 'comment' || toks[i].kind === 'colon') {
			break;
		}
		if (toks[i].kind === 'floatLiteral') {
			isFloatingPoint = true;
			break;
		}
	}
	return {
		kind: 'for',
		name,
		span: absoluteSpan(span, second),
		isFloatingPoint,
	};
}

function usableElementTypeName(raw: string | undefined): string | undefined {
	const trimmed = raw?.trim();
	if (!trimmed) {
		return undefined;
	}
	const shortName = trimmed.includes('.') ? trimmed.slice(trimmed.lastIndexOf('.') + 1) : trimmed;
	const shortLower = shortName.toLowerCase();
	if (
		!shortName ||
		shortLower === 'variant' ||
		shortLower === 'object' ||
		shortLower === 'any' ||
		/\(\s*\)$/.test(shortName)
	) {
		return undefined;
	}
	return shortName;
}

/**
 * Infers the element type of a `For Each <var> In <collection>` expression
 * when the collection's element type is statically known, falling back to
 * `Variant` for arrays, `Collection`, `Object`, `Variant`, or unknown types.
 */
function forEachElementType(
	source: string,
	span: Span,
	collectionTokens: readonly VbaToken[],
	ctx: ExpressionTypeContext,
): string {
	const tokens = collectionTokens.filter((tok) => tok.kind !== 'comment' && tok.kind !== 'newline');
	if (tokens.length === 0) {
		return 'Variant';
	}
	const exprSpan: Span = {
		start: span.start + tokens[0].start,
		end: span.start + tokens[tokens.length - 1].end,
	};
	const resolved = resolveExpressionType(source, exprSpan, ctx);
	if (!resolved?.complete || /\(\s*\)$/.test(resolved.type)) {
		return 'Variant';
	}
	const lower = resolved.type.trim().toLowerCase();
	if (
		lower === 'variant' ||
		lower === 'object' ||
		lower === 'collection' ||
		lower === 'vba.collection' ||
		lower === 'dictionary' ||
		lower === 'scripting.dictionary'
	) {
		return 'Variant';
	}
	const qualifiedHost = resolveHostAlias(resolved.type, ctx.model) ?? resolved.type;
	if (qualifiedHost.toLowerCase() === 'excel.range') {
		return 'Range';
	}
	const hostItem = resolveHostMember(qualifiedHost, 'Item', ctx.model);
	const hostShort = usableElementTypeName(hostItem?.returns);
	if (hostShort) {
		return hostShort;
	}
	const classShort = lower.includes('.') ? lower.slice(lower.lastIndexOf('.') + 1) : lower;
	const projectClass = ctx.projectClassMembers?.find((cls) => cls.name.toLowerCase() === classShort);
	const memberShort = usableElementTypeName(projectClass?.members.find((mem) => mem.defaultMember)?.returns);
	if (memberShort) {
		return memberShort;
	}
	return 'Variant';
}

/**
 * The type the right-hand side of an assignment gives the name being declared.
 * `Variant` where nothing narrows it, which is what VBA would have given the
 * name anyway and what the developer would have typed by hand.
 */
function assignedValueType(
	source: string,
	span: Span,
	ctx: ExpressionTypeContext,
): string {
	const target = bareAssignmentTarget(source, span);
	const tokens = target?.valueTokens.filter((t) => t.kind !== 'comment' && t.kind !== 'newline');
	if (!tokens || tokens.length === 0) {
		return 'Variant';
	}
	const valueSpan = {
		start: span.start + tokens[0].start,
		end: span.start + tokens[tokens.length - 1].end,
	};
	const value = resolveExpressionType(source, valueSpan, ctx);
	return value?.complete ? value.type : 'Variant';
}

/**
 * A `Dim` for the missing name, placed at the top of the enclosing procedure
 * under any declarations already there - where a VBA author puts them, and
 * where `Dim` must appear before the first use anyway.
 *
 * Only offered for an ASSIGNMENT to the name: a bare read gives nothing to
 * infer a type from, and declaring a name the author only reads is as likely to
 * be papering over a typo as to be the fix.
 */
function declarationDataFor(
	source: string,
	member: ProcedureNode,
	moduleEol: () => string,
): (name: string, declaredType: string | undefined) => VbaDiagnosticData | undefined {
	// The insertion site depends only on this procedure and source. Resolve it
	// once, and only when a diagnostic actually offers a declaration edit.
	let site: { insertAt: number; indent: string; eol: string; inline?: boolean } | null | undefined;
	return (name, declaredType) => {
		// Any letter the code page holds starts an identifier (issue #207).
		if (!declaredType || !/^\p{L}[\p{L}\p{N}_]*$/u.test(name)) {
			return undefined;
		}
		if (site === undefined) {
			const inline = inlineDeclarationOffset(source, member);
			const insertAt = inline ?? declarationInsertOffset(source, member);
			site = insertAt === undefined ? null : inline !== undefined ? { insertAt, indent: '', eol: '', inline: true } : {
				insertAt,
				indent: leadingWhitespaceOfLineAt(source, insertAt),
				eol: moduleEol(),
			};
		}
		if (!site) {
			return undefined;
		}
		const isArrayType = /\(\s*\)$/.test(declaredType);
		const dimTarget = isArrayType ? `${name}()` : name;
		const dimType = isArrayType ? declaredType.replace(/\(\s*\)$/, '').trim() : declaredType;
		return {
			declareVariable: {
				variableName: dimTarget,
				declaredType: dimType,
				edit: {
					span: { start: site.insertAt, end: site.insertAt },
					newText: site.inline ? `Dim ${dimTarget} As ${dimType}: ` : `${site.indent}Dim ${dimTarget} As ${dimType}${site.eol}`,
				},
			},
		};
	};
}

/**
 * Where a Dim goes in a procedure whose first statement shares the header's
 * line, `Public Sub Main(): total = 5: End Sub`: before that statement, with
 * a colon after it (issue #1726). A line of its own there would be above the
 * header, at module level, or below the procedure. Undefined when the body
 * starts on a line of its own.
 */
function inlineDeclarationOffset(source: string, member: ProcedureNode): number | undefined {
	const first = member.body.find((stmt) => isLeafStatement(stmt) || 'body' in stmt);
	if (!first) {
		return undefined;
	}
	const lineStart = lineStartAtAnyBreak(source, first.span.start);
	return source.slice(lineStart, first.span.start).trim() === '' ? undefined : first.span.start;
}

/** Offset of the line after the procedure's leading declarations. */
function declarationInsertOffset(source: string, member: ProcedureNode): number | undefined {
	let insertAt: number | undefined;
	for (const stmt of member.body) {
		if (!isLeafStatement(stmt)) {
			break;
		}
		const text = source.slice(stmt.span.start, stmt.span.end).trim();
		if (text === '' || text.startsWith("'")) {
			continue;
		}
		if (!/^(?:Dim|Static|Const)\b/i.test(text)) {
			break;
		}
		insertAt = lineStartAfter(source, stmt.span.end);
	}
	return insertAt ?? firstBodyLineStart(source, member);
}

/** Start of the line following `offset`. */
function lineStartAfter(source: string, offset: number): number {
	const next = lineEndAtOrAfter(source, offset);
	return next < source.length ? next + (source[next] === '\r' && source[next + 1] === '\n' ? 2 : 1) : next;
}

/** Start of the first body line of a procedure, just after its header line. */
function firstBodyLineStart(source: string, member: ProcedureNode): number | undefined {
	const first = member.body.find((stmt) => isLeafStatement(stmt) || 'body' in stmt);
	if (first) {
		return lineStartAtAnyBreak(source, first.span.start);
	}
	return lineStartAfter(source, member.span.start);
}

/** The indentation of the line at `offset`, reused for the inserted line. */
function leadingWhitespaceOfLineAt(source: string, offset: number): string {
	const start = lineStartAtAnyBreak(source, offset);
	const end = lineEndAtOrAfter(source, start);
	const line = source.slice(start, end);
	return /^[ \t]*/.exec(line)?.[0] ?? '';
}
