// Active VBA diagnostics engine (MS-VBAL Phase 5).
//
// `analyzeModule` runs the high-confidence semantic rules from the rule
// catalogue over one module's source and returns offset-based diagnostics. It
// is pure (no `vscode`): the editor layer converts spans to ranges and severity
// names to the VS Code enum. Structural block-balance checking stays in
// `src/vbaStructuralDiagnostics.ts` (analyzeVbaStructure); this engine adds the semantic rules on
// top, so the two do not overlap or double-report.
//
// Design rule (see /memories): no "looks like" heuristics. Every rule here is
// deterministic - it flags a construct only when the language guarantees it is
// an error. The one cross-module rule, `unknown-call`, fires only on a call
// statement whose callee is a bare (non-member) identifier - the lone-identifier
// form, the parenless-argument form (`MsgBox "hi"`), or `Call name` - whose name
// resolves to no procedure anywhere in the project, no VBA runtime
// function/statement, no host global or Application member, and no in-scope
// declaration - the unambiguous VBE "Sub or Function not defined" error.
// The `undeclared-variable` rule follows the same conservative pattern: it runs
// only when the caller has supplied project-visible names, and it scans
// statement-level reads while deliberately skipping unresolved external-style
// calls and type-name positions to avoid false positives.

import { tokenizeCached } from '../lexer/tokenize';
import type { VbaToken } from '../lexer/tokenKinds';
import {
	absoluteSpan,
	activeModuleMembers,
	statementTokens,
	walkProcedureStatements,
	type ProcedureStatementVisitor,
} from './walker';
import { physicalLineSpanAtOffset } from '../../vbaSourceScan';
import { deadBranchSpansIn, unreachableStatementsIn } from './typeInference';
import {
	walkProcedureExpressions,
	type ProcedureExpressionVisitor,
} from './exprWalk';
import type {
	ModuleNode,
	ProcedureNode,
	Span,
} from '../parser/nodes';
import { hostObjectModelForToken, hostObjectModelForTokens } from '../host/hostRegistry';
import { parseModule } from '../parser/parseModule';
import { buildModuleSymbols } from '../symbols/buildModuleSymbols';
import { createConditionalActivityTracker } from '../conditional/conditionalCompilation';
import type { ModuleSymbolKind, VbaProjectClassMembers } from '../symbols/symbolModel';
import { type MemberCompletionContext } from '../completion/memberAccess';
import type { EventHandlerDocumentType } from '../completion/eventHandlers';
import {
	DIAGNOSTIC_RULES,
	DiagnosticRuleName,
	DiagnosticSeverity,
	normalizeDiagnosticSeverityOverride,
} from './ruleMetadata';

export type {
	AnalysisFailure,
	AnalyzeModuleOptions,
	
	
	VbaDiagnostic,
	VbaDiagnosticData,
	
} from './analysisContext';
import { isObjectModuleKind } from './analysisContext';
import type {
	AnalysisFailure,
	AnalyzeModuleOptions,
	DiagnosticSeverityOverrides,
	PushFn,
	RulePassContext,
	VbaDiagnostic,
	VbaDiagnosticData,
} from './analysisContext';
import { DIAGNOSTIC_RULE_REGISTRY } from './registry';
import {
	incompleteMemberAccess,
	isNonUnaryBinaryOperator,
} from './rules/expressions';
import { rememberProjectWrittenNames } from './moduleState';
import { AnalysisCancelled, checkAnalysisCancellation } from './analysisCancellation';

/** Resolves the effective severity of a rule, or undefined when switched off. */
function severityOf(
	rule: DiagnosticRuleName,
	overrides: DiagnosticSeverityOverrides | undefined,
): DiagnosticSeverity | undefined {
	const meta = DIAGNOSTIC_RULES[rule];
	const override = normalizeDiagnosticSeverityOverride(meta.code, overrides?.[meta.code]);
	if (override === 'off') {
		return undefined;
	}
	return override ?? meta.defaultSeverity;
}

/**
 * Analyzes one VBA module source and returns its active diagnostics.
 * Never throws: a failure of its own costs the findings of what failed - one
 * rule, one rule's walk, or the whole pass - and is reported to
 * `opts.onInternalError`, so a caller can tell a module that is clean from one
 * that was not fully checked.
 */
export function analyzeModule(
	source: string,
	opts: AnalyzeModuleOptions = {},
): VbaDiagnostic[] {
	const report = internalErrorReporter(opts);
	try {
		return runRules(source, withResolvedHostModel(withUsableProjectProcedures(opts, report)), report);
	} catch (err) {
		report(err, { stage: 'analysis' });
		return [];
	}
}

type ReportInternalError = (error: unknown, where: AnalysisFailure) => void;

function internalErrorReporter(opts: AnalyzeModuleOptions): ReportInternalError {
	const callback = opts.onInternalError;
	return (error, where) => {
		if (error instanceof AnalysisCancelled) { throw error; }
		try {
			callback?.(error, where);
		} catch {
			// The host's callback failing must not make analysis throw.
		}
	};
}

/**
 * `projectProcedures` is a Map from lowercased name to signatures
 * (projectProcedureSignatures). The editor contexts carry an array under the
 * same name (visibleProcedureSignatures), and one passed here made nine rules
 * throw on first use while the rest reported as usual. It is left out and
 * reported instead: converting it would not give the same checks, since the
 * array holds the module's own private procedures too.
 */
function withUsableProjectProcedures(opts: AnalyzeModuleOptions, report: ReportInternalError): AnalyzeModuleOptions {
	const procedures: unknown = opts.projectProcedures;
	if (procedures === undefined || procedures instanceof Map) {
		return opts;
	}
	const given = Array.isArray(procedures) ? 'an array' : typeof procedures;
	report(
		new TypeError(`projectProcedures must be a Map of lowercased name to signatures (projectProcedureSignatures), not ${given}`),
		{ stage: 'options' },
	);
	return { ...opts, projectProcedures: undefined };
}

/**
 * A rule's statement visitor that cannot stop the shared walk for every other
 * rule: its first failure is reported, and the rule sits out the rest of the
 * module while the others walk on.
 */
function guardStatementVisitor(
	visitor: ProcedureStatementVisitor,
	rule: string,
	report: ReportInternalError,
): ProcedureStatementVisitor {
	let failed = false;
	const fail = (err: unknown): void => {
		failed = true;
		report(err, { stage: 'statement-walk', rule });
	};
	return (member) => {
		if (failed) {
			return undefined;
		}
		let callback: ReturnType<ProcedureStatementVisitor>;
		try {
			callback = visitor(member);
		} catch (err) {
			fail(err);
			return undefined;
		}
		if (!callback) {
			return undefined;
		}
		const visit = callback;
		return (stmt) => {
			if (failed) {
				return;
			}
			try {
				visit(stmt);
			} catch (err) {
				fail(err);
			}
		};
	};
}

/** The expression-walk counterpart of {@link guardStatementVisitor}. */
function guardExpressionVisitor(
	visitor: ProcedureExpressionVisitor,
	rule: string,
	report: ReportInternalError,
): ProcedureExpressionVisitor {
	let failed = false;
	const fail = (err: unknown): void => {
		failed = true;
		report(err, { stage: 'expression-walk', rule });
	};
	const skip = (): void => undefined;
	return (member) => {
		if (failed) {
			return skip;
		}
		let visit: ReturnType<ProcedureExpressionVisitor>;
		try {
			visit = visitor(member);
		} catch (err) {
			fail(err);
			return skip;
		}
		return (expr) => {
			if (failed) {
				return;
			}
			try {
				visit(expr);
			} catch (err) {
				fail(err);
			}
		};
	};
}

/**
 * Resolves the `host` token into a hostModel once, up front, so every
 * `opts.hostModel` consumer inherits the caller's choice. An explicit
 * hostModel wins; absent both, the Excel defaults ride as they always have.
 */
export function withResolvedHostModel(opts: AnalyzeModuleOptions): AnalyzeModuleOptions {
	if (opts.hostModel !== undefined) {
		return opts;
	}
	const referenced = opts.referencedHosts ?? [];
	if (opts.host === undefined && referenced.length === 0) {
		return opts;
	}
	// A referenced library is resolved alongside the host, in declaration
	// order, which is the order VBA itself resolves an ambiguous name in.
	const resolved = referenced.length === 0
		? hostObjectModelForToken(opts.host)
		: hostObjectModelForTokens([...(opts.host === undefined ? [] : [opts.host]), ...referenced]);
	return resolved === undefined ? opts : { ...opts, hostModel: resolved };
}

export function incompleteExpressionEditSpan(
	source: string,
	offset: number,
): Span | undefined {
	const line = physicalLineSpanAtOffset(source, offset);
	const statement = activeStatementSpanOnLine(source, line, offset);
	return incompleteMemberAccess(source, statement, { includeLeadingDot: true })?.span
		?? trailingBinaryOperatorEditSpan(source, statement, offset)
		?? trailingAsClauseEditSpan(source, statement, offset)
		?? unmatchedOpenParenEditSpan(source, statement, offset);
}

function runRules(
	source: string,
	opts: AnalyzeModuleOptions,
	report: ReportInternalError,
): VbaDiagnostic[] {
	checkAnalysisCancellation(opts);
	if (opts.isCancelled) {
		const filter = opts.walkProcedureFilter;
		opts = { ...opts, walkProcedureFilter: member => { checkAnalysisCancellation(opts); return filter?.(member) ?? true; } };
	}
	const moduleName = opts.moduleName ?? 'Module';
	const moduleKind = opts.moduleKind ?? 'standard';
	const overrides = opts.severityOverrides;

	// Provenance tracking for incremental re-analysis: pushes during the shared
	// procedure walks are stamped with the walked procedure so the incremental
	// layer can cache and splice them per procedure; pushes from module-wide
	// rule passes are recomputed every time. When a walkProcedureFilter is
	// active, walk-phase pushes for filtered-out (clean) procedures are dropped
	// entirely - their cached diagnostics get spliced back by the caller.
	let phase: 'run' | 'walk' = 'run';
	let walkMemberStart: number | undefined;
	let walkMemberIncluded = true;

	const pushInto = (sink: VbaDiagnostic[], eagerProcedures = false): PushFn => (
		rule: DiagnosticRuleName,
		message: string,
		span: Span,
		data?: VbaDiagnosticData,
	): void => {
		if (phase === 'walk' && !walkMemberIncluded) {
			return;
		}
		const severity = severityOf(rule, overrides);
		if (!severity || (opts.errorsOnly && severity !== 'error')) {
			return;
		}
		const meta = DIAGNOSTIC_RULES[rule];
		const eagerMember = eagerProcedures ? procedureContaining(span) : undefined;
		if (eagerMember && opts.walkProcedureFilter && !opts.walkProcedureFilter(eagerMember)) { return; }
		sink.push({
			code: meta.code,
			message,
			severity,
			span,
			specReference: meta.specReference,
			origin: eagerMember ? 'walk' : phase,
			...(eagerMember ? { walkMemberStart: eagerMember.span.start } : {}),
			...(phase === 'walk' && walkMemberStart !== undefined ? { walkMemberStart } : {}),
			...(data ? { data } : {}),
		});
	};

	const mod = opts.parsedModule ?? parseModule(source);
	const procedures = mod.members.filter((m): m is ProcedureNode => m.kind === 'Procedure');
	const procedureContaining = (span: Span): ProcedureNode | undefined => {
		let lo = 0, hi = procedures.length;
		while (lo < hi) {
			const mid = (lo + hi) >>> 1;
			if (procedures[mid].span.start <= span.start) { lo = mid + 1; } else { hi = mid; }
		}
		const member = procedures[lo - 1];
		return member && span.end <= member.span.end ? member : undefined;
	};

	const ctx: RulePassContext = {
		source,
		moduleName,
		moduleKind,
		opts,
		mod,
		symbols: buildModuleSymbols(moduleName, moduleKind, source, {
			conditionalCompilation: opts.conditionalCompilation,
			parsedModule: mod,
		}),
		activity: createConditionalActivityTracker(mod, opts.conditionalCompilation),
		memberCtx: diagnosticMemberCompletionContext(opts, source, mod),
	};
	rememberProjectWrittenNames(ctx.symbols, opts.projectWrittenNames);

	// Each rule reports into its own buffer; per-statement rules all ride the
	// one shared procedure-statement walk (audit #0). Flushing the buffers in
	// registry order keeps the historical rule-major diagnostic order.
	const buffers: VbaDiagnostic[][] = [];
	const statementVisitors: ProcedureStatementVisitor[] = [];
	const takesHeaders: boolean[] = [];
	const expressionVisitors: ProcedureExpressionVisitor[] = [];
	for (const rule of DIAGNOSTIC_RULE_REGISTRY) {
		checkAnalysisCancellation(opts);
		if (opts.errorsOnly && NON_ERROR_RULES.has(rule.name)) { continue; }
		const buffer: VbaDiagnostic[] = [];
		buffers.push(buffer);
		const push = pushInto(buffer, rule.incrementalProcedureBodies);
		// Isolate each rule: one rule throwing during construction or its eager
		// run() must not discard every other rule's diagnostics for the module.
		try {
			if (rule.run) {
				rule.run(ctx, push);
			}
			if (rule.procedureStatements) {
				statementVisitors.push(guardStatementVisitor(rule.procedureStatements(ctx, push), rule.name, report));
				takesHeaders.push(rule.blockHeaders === true);
			}
			if (rule.procedureExpressions) {
				expressionVisitors.push(guardExpressionVisitor(rule.procedureExpressions(ctx, push), rule.name, report));
			}
		} catch (err) {
			// Degrade only this rule; keep the rest of the pass intact.
			report(err, { stage: 'rule', rule: rule.name });
		}
	}
	// A visitor throwing during a shared walk must not blank the run()-based
	// diagnostics already collected, nor the other walk.
	const filter = opts.walkProcedureFilter;
	const walkHooks = {
		beforeMember: (member: ProcedureNode): void => {
			checkAnalysisCancellation(opts);
			walkMemberStart = member.span.start;
			walkMemberIncluded = filter ? filter(member) : true;
		},
		skipBody: (member: ProcedureNode): boolean => (filter ? !filter(member) : false),
	};
	phase = 'walk';
	// Each rule's visitor is guarded on its own; what these catch is the walk
	// itself failing, which ends it for every rule from there on.
	try {
		walkProcedureStatements(ctx.mod, ctx.activity, statementVisitors, walkHooks, { source: ctx.source, takes: takesHeaders });
	} catch (err) {
		report(err, { stage: 'statement-walk' });
	}
	try {
		walkProcedureExpressions(ctx.mod, ctx.activity, expressionVisitors, walkHooks);
	} catch (err) {
		report(err, { stage: 'expression-walk' });
	}
	phase = 'run';
	checkAnalysisCancellation(opts);
	walkMemberStart = undefined;
	walkMemberIncluded = true;

	const out: VbaDiagnostic[] = [];
	for (const buffer of buffers) {
		for (const diag of buffer) {
			out.push(diag);
		}
	}
	return withoutRuntimeErrorsInDeadCode(out, ctx);
}

// These rules only emit warnings/information; severity overrides cannot promote them.
const NON_ERROR_RULES: ReadonlySet<string> = new Set([
	'unusedDeclarations', 'unusedPrivateProcedures', 'unreachableCode', 'unusedLabels', 'emptyStringLiterals', 'docComments',
]);

/** The codes of the rules that report an error raised when a statement runs. */
const RUNTIME_ERROR_CODES: ReadonlySet<string> = new Set(
	Object.values(DIAGNOSTIC_RULES).filter((meta) => meta.diagnosticKind === 'deterministic-runtime-error').map((meta) => meta.code),
);

/**
 * Drops a run-time error found in a statement that never runs: under a guard
 * the code decides against (`x = 2: If x = 1 Then y = Sqr(-1)`), after
 * `GoTo` or Exit, or in a loop of no pass (issues #406, #430, measured in
 * Excel 16.0). Each rule used to decide this on its own, and the ones that
 * judge a literal did not.
 */
function withoutRuntimeErrorsInDeadCode(diagnostics: VbaDiagnostic[], ctx: RulePassContext): VbaDiagnostic[] {
	const runtime = diagnostics.filter((diag) => RUNTIME_ERROR_CODES.has(diag.code));
	if (runtime.length === 0) {
		return diagnostics;
	}
	const dead: Span[] = [];
	for (const member of activeModuleMembers(ctx.mod, ctx.activity)) {
		if (member.kind === 'Procedure' && runtime.some(diag =>
			diag.span.start >= member.span.start && diag.span.end <= member.span.end)) {
			for (const node of unreachableStatementsIn(ctx.source, member, ctx.symbols, ctx.activity)) {
				dead.push(node.span);
			}
			dead.push(...deadBranchSpansIn(ctx.source, member, ctx.symbols, ctx.activity));
		}
	}
	if (dead.length === 0) {
		return diagnostics;
	}
	return diagnostics.filter((diag) => !RUNTIME_ERROR_CODES.has(diag.code)
		|| !dead.some((span) => diag.span.start >= span.start && diag.span.end <= span.end));
}

function diagnosticMemberCompletionContext(
	opts: AnalyzeModuleOptions,
	source: string,
	mod: ModuleNode,
): MemberCompletionContext {
	const ctx: MemberCompletionContext = {
		projectClassMembers: opts.projectClassMembers,
		projectSymbols: opts.projectVisibleSymbols,
		allowSetAssignmentRefinement: false,
		includeLibraryQualifierSurfaces: false,
		model: opts.hostModel,
		// Audit #1: member resolution used to re-parse the module and re-lex the
		// source prefix once per dotted reference. Hand it the per-pass AST and
		// the shared full-source token stream instead.
		parsedModule: mod,
		sourceTokens: tokenizeCached(source).filter((t) => t.kind !== 'comment'),
		// The With-scan index of a procedure is built once per pass, not once per
		// leading-dot member: without the cache a 2,000-line With block cost
		// 1.8 s, with it 0.3 s, and the findings are identical (issue #134).
		withScanCache: new Map(),
		receiverTypeCache: new Map(),
		receiverChainCache: new Map(),
		memberSurfaceCache: new Map(),
		referencedProjectSurfaces: opts.referencedProjectSurfaces,
		referencedLookupOrder: { libraries: opts.referencedLibraries, hostName: opts.hostModel?.hostName ?? opts.host ?? 'Excel' },
	};
	const meProjectType = meProjectTypeFor(opts.moduleName, opts.moduleKind);
	if (meProjectType) {
		ctx.meProjectType = meProjectType;
	}
	const meType = meHostTypeFor(opts.moduleName, opts.moduleKind, opts.host, opts.designerClass, opts.documentType);
	if (meType) {
		ctx.meType = meType;
	}
	const codeNames = documentCodeNames(opts.projectClassMembers, opts.host);
	if (codeNames) {
		ctx.codeNames = codeNames;
	}
	return ctx;
}

/**
 * The document modules whose `Me` has a host type, by code name. Reached from
 * another module, through the name or a variable of its type, such a module
 * is the same closed class as its `Me`: `Dim w As ThisWorkbook` then
 * `w.UsedRange` is "Method or data member not found", measured in Excel and
 * Word 16.0. A renamed one, BookCode for ThisWorkbook, is known by the
 * document type the host reads from its VB_Base. A module with a designer
 * class already reaches it through its project type, and a sheet without
 * one stays unchecked, as its `Me` does.
 */
function documentCodeNames(
	projectClassMembers: readonly VbaProjectClassMembers[] | undefined,
	host: string | undefined,
): Record<string, string> | undefined {
	let codeNames: Record<string, string> | undefined;
	for (const candidate of projectClassMembers ?? []) {
		if (candidate.kind !== 'document' || candidate.designerClass) {
			continue;
		}
		const hostType = meHostTypeFor(candidate.name, 'document', host, undefined, candidate.documentType);
		if (hostType) {
			(codeNames ??= {})[candidate.name.toLowerCase()] = hostType;
		}
	}
	return codeNames;
}

function meProjectTypeFor(
	moduleName: string | undefined,
	moduleKind: ModuleSymbolKind | undefined,
): string | undefined {
	return moduleName && isObjectModuleKind(moduleKind) ? moduleName : undefined;
}

function meHostTypeFor(
	moduleName: string | undefined,
	moduleKind: ModuleSymbolKind | undefined,
	host?: string,
	designerClass?: string,
	documentType?: EventHandlerDocumentType,
): string | undefined {
	// A designer class is what the module IS, whatever kind it is listed as: a
	// VB6 form's `Me` reaches Arrange and Show from `VB.MDIForm`, which the
	// module's own text never declares. The module's project type still applies
	// alongside, so `Me` keeps its own procedures too.
	if (designerClass) {
		return designerClass;
	}
	if (moduleKind !== 'document') {
		return undefined;
	}
	// The host's word for the object outranks the code name, which the user
	// can change: a workbook module renamed BookCode is still a Workbook. A
	// sheet stays without one unless its designer class came with it, since
	// only then are the ActiveX controls that are members of it known too.
	switch (documentType) {
		case 'workbook':
			return 'Excel.Workbook';
		case 'document':
			return 'Word.Document';
		case 'worksheet':
		case 'chart':
			return undefined;
	}
	if (!moduleName) {
		return undefined;
	}
	const lower = moduleName.toLowerCase();
	switch ((host ?? 'excel').toLowerCase()) {
		case 'excel':
			return lower === 'thisworkbook' ? 'Excel.Workbook' : undefined;
		case 'word':
			return lower === 'thisdocument' ? 'Word.Document' : undefined;
		default:
			// PowerPoint has no document modules; other hosts' document
			// surfaces are unmodelled, and silence beats a wrong type.
			return undefined;
	}
}

function activeStatementSpanOnLine(source: string, line: Span, offset: number): Span {
	const safeOffset = Math.max(0, Math.min(offset, source.length));
	const toks = statementTokens(source, line);
	let depth = 0;
	let start = line.start;
	let end = line.end;
	for (const tok of toks) {
		if (tok.kind === 'punctuation') {
			if (tok.rawText === '(') {
				depth++;
			} else if (tok.rawText === ')') {
				depth = Math.max(0, depth - 1);
			}
			continue;
		}
		if (tok.kind !== 'colon' || depth !== 0) {
			continue;
		}
		const colon = absoluteSpan(line, tok);
		if (safeOffset <= colon.start) {
			end = colon.start;
			break;
		}
		start = colon.end;
	}
	return { start, end };
}

function trailingBinaryOperatorEditSpan(
	source: string,
	span: Span,
	offset: number,
): Span | undefined {
	const toks = statementTokens(source, span);
	const last = toks[toks.length - 1];
	if (!isNonUnaryBinaryOperator(last)) {
		return undefined;
	}
	const active = absoluteSpan(span, last);
	if (offset < active.start) {
		return undefined;
	}
	const cursorTail = source.slice(active.end, Math.min(offset, span.end));
	return /^[ \t]*$/.test(cursorTail) ? active : undefined;
}

const TRAILING_CLAUSE_KEYWORDS: ReadonlySet<string> = new Set([
	'as', 'new', 'typeof', 'dim', 'static', 'const', 'redim', 'preserve', 'withevents',
	'implements', 'set', 'call', 'erase', 'goto', 'gosub', 'exit', 'raiseevent', 'lib', 'alias',
]);

function trailingAsClauseEditSpan(
	source: string,
	span: Span,
	offset: number,
): Span | undefined {
	const toks = statementTokens(source, span);
	const last = toks[toks.length - 1];
	if (!last) {
		return undefined;
	}
	const lastWord = (last.canonicalText ?? last.rawText).toLowerCase();
	const prev = toks[toks.length - 2];
	const prevWord = prev ? (prev.canonicalText ?? prev.rawText).toLowerCase() : '';
	const isMemberName = prev?.rawText === '.' || prev?.rawText === '!';
	const isTrailingClause = (last.kind === 'keyword' && !isMemberName && TRAILING_CLAUSE_KEYWORDS.has(lastWord))
		|| (last.kind === 'keyword' && lastWord === 'error' && (prevWord === 'on' || prevWord === 'local'))
		|| (last.kind === 'punctuation' && last.rawText === ',');
	if (!isTrailingClause) {
		return undefined;
	}
	const active = absoluteSpan(span, last);
	if (offset < active.start) {
		return undefined;
	}
	const cursorTail = source.slice(active.end, Math.min(offset, span.end));
	return /^[ \t]*$/.test(cursorTail) ? active : undefined;
}

function unmatchedOpenParenEditSpan(
	source: string,
	span: Span,
	offset: number,
): Span | undefined {
	const stack: VbaToken[] = [];
	for (const tok of statementTokens(source, span)) {
		if (tok.kind !== 'punctuation') {
			continue;
		}
		if (tok.rawText === '(') {
			stack.push(tok);
		} else if (tok.rawText === ')' && stack.length > 0) {
			stack.pop();
		}
	}
	const firstUnmatched = stack[0];
	if (!firstUnmatched) {
		return undefined;
	}
	const active = absoluteSpan(span, firstUnmatched);
	return offset >= active.start ? active : undefined;
}
