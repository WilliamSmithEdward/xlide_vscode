import { isKnownDirectiveFreeModule } from '../parser/moduleParseFacts';
import type {
	BodyNode,
	ConditionalDirectiveNode,
	ModuleNode,
	ProcedureNode,
	Span,
} from '../parser/nodes';
import {
	ConditionalExpressionParser,
	directiveExpressionTokens,
	isNull,
	truthy,
	type ConditionalReading,
	type ConditionalValue,
	type StringConversion,
} from './conditionalExpression';

export type { ConditionalValue };
export type ConditionalActivity = 'active' | 'inactive' | 'unknown';

export interface ConditionalCompilationEnvironment {
	compilerConstants?: Readonly<Record<string, ConditionalValue>>;
	projectConstants?: Readonly<Record<string, ConditionalValue>>;
}

export interface ConditionalDirectiveOccurrence {
	directive: ConditionalDirectiveNode;
	container:
		| { kind: 'module' }
		| { kind: 'procedure'; name: string; span: Span };
}

interface ConditionalConstDefinition {
	name: string;
	nameSpan: Span;
	valueRaw?: string;
	value: ConditionalValue | undefined;
	directive: ConditionalDirectiveNode;
}

export interface ConditionalCompilationIndex {
	directives: ConditionalDirectiveOccurrence[];
	constants: ConditionalConstDefinition[];
}

export interface ConditionalActivityTracker {
	activityForSpan(span: Span): ConditionalActivity;
	isInactive(span: Span): boolean;
	/**
	 * Whether the two spans sit in different arms of one `#If` chain, and so
	 * are never compiled together however the constants evaluate.
	 */
	mutuallyExclusive(a: Span, b: Span): boolean;
	/**
	 * Whether the two spans sit under exactly the same arms, so every build
	 * either compiles both or neither. Stricter than "not mutually exclusive":
	 * spans in two SEPARATE chains are neither exclusive nor the same branch,
	 * because a build may take one and not the other. Rules that pair two
	 * pieces of one construct need this, since a pairing made across different
	 * chains is a guess about a build that may never exist.
	 */
	inSameBranch(a: Span, b: Span): boolean;
}

/**
 * The compiler constants of 64-bit Office on Windows. One that is on is 1,
 * not True (-1): `#If Not Win64` is true there, since Not 1 is -2, and
 * `#If VBA7 = True` is false (issue #214, measured in 64-bit Excel 16.0).
 * One that is off is 0.
 */
const DEFAULT_COMPILER_CONSTANTS: Readonly<Record<string, ConditionalValue>> = {
	VBA7: 1,
	VBA6: 1,
	Win64: 1,
	// Win32 is on in 64-bit Office as well: it means Windows, not a width
	// (issue #192, measured in 64-bit Excel 16.0). Win16 is off.
	Win32: 1,
	Win16: 0,
	Mac: 0,
	// `TWINBASIC` is a compiler auto-constant defined only by the twinBASIC
	// compiler; in Excel VBA it is undefined, and an undefined name is 0
	// (VBE-oracle verified). Modern VBA libraries gate twinBASIC-only
	// intrinsics behind `#If TWINBASIC Then ...`, so without this default those
	// (inactive) branches were analyzed and produced false positives. Unlike a
	// genuine unprovable host flag, TWINBASIC's value in VBA is known, so it
	// is a default, not left `unknown`.
	TWINBASIC: 0,
};

function effectiveConditionalCompilationEnvironment(
	env: ConditionalCompilationEnvironment = {},
): ConditionalCompilationEnvironment {
	return {
		compilerConstants: {
			...DEFAULT_COMPILER_CONSTANTS,
			...(env.compilerConstants ?? {}),
		},
		projectConstants: env.projectConstants,
	};
}

export function createConditionalActivityTracker(
	module: ModuleNode,
	env: ConditionalCompilationEnvironment = {},
): ConditionalActivityTracker | undefined {
	if (!moduleHasConditionalDirectives(module)) {
		return undefined;
	}
	const effectiveEnv = effectiveConditionalCompilationEnvironment(env);
	// One forward sweep at construction: replay the directive stack once and
	// record the activity in effect after each directive, so per-span queries
	// become a binary search instead of a full replay from offset 0.
	const events = collectConditionalActivityEvents(module, effectiveEnv);
	// Mirror conditionalActivityAtOffset: directives starting at or after the
	// queried offset are not applied.
	const eventForSpan = (span: Span): ConditionalActivityEvent | undefined => {
		let lo = -1;
		let hi = events.length - 1;
		while (lo < hi) {
			const mid = (lo + hi + 1) >> 1;
			if (events[mid].start < span.start) {
				lo = mid;
			} else {
				hi = mid - 1;
			}
		}
		return lo >= 0 ? events[lo] : undefined;
	};
	const activityAt = (span: Span): ConditionalActivity =>
		eventForSpan(span)?.activity ?? 'active';
	// A procedure whose header is restated in each arm of an `#If` starts at
	// its first header, but a build compiles it whenever any header is live,
	// with that header's signature (issue #1751). Its whole span takes the
	// activity of the first header that is not inactive.
	const procedureActivity = new Map<string, ConditionalActivity>();
	for (const member of module.members) {
		if (member.kind !== 'Procedure' || !member.alternativeHeaders || activityAt(member.span) !== 'inactive') {
			continue;
		}
		const live = member.alternativeHeaders.find((header) => activityAt(header.span) !== 'inactive');
		if (live) {
			procedureActivity.set(`${member.span.start}:${member.span.end}`, activityAt(live.span));
		}
	}
	const activityForSpan = (span: Span): ConditionalActivity =>
		(procedureActivity.size > 0 ? procedureActivity.get(`${span.start}:${span.end}`) : undefined) ?? activityAt(span);
	return {
		activityForSpan,
		isInactive: (span: Span): boolean => activityForSpan(span) === 'inactive',
		mutuallyExclusive: (a: Span, b: Span): boolean =>
			armsDiverge(eventForSpan(a)?.branch, eventForSpan(b)?.branch),
		// Arms are immutable and structurally shared, so one arm is one object:
		// identity IS the comparison, including after a nested chain has opened
		// and closed again between the two spans.
		inSameBranch: (a: Span, b: Span): boolean =>
			eventForSpan(a)?.branch === eventForSpan(b)?.branch,
	};
}

/**
 * One arm of one `#If` chain, as a persistent stack: `parent` is the enclosing
 * chain's arm. Immutable, so an event can keep the arm in effect when it was
 * recorded without copying the stack.
 */
interface ConditionalArm {
	/** Identifies the `#If` chain; every arm of one chain shares it. */
	chain: number;
	/** 0 for the `#If`, then one per `#ElseIf` / `#Else`. */
	index: number;
	parent: ConditionalArm | undefined;
}

/**
 * Whether the two arm stacks disagree about which arm of a shared chain they
 * are in - the branches then exclude each other, whatever the constants are
 * worth. Parent paths descend by source-order chain ID, allowing a linear walk.
 */
function armsDiverge(a: ConditionalArm | undefined, b: ConditionalArm | undefined): boolean {
	// Chain IDs increase in source order, so each parent path descends by ID.
	// Merge the paths to find their innermost shared chain without a cross scan.
	while (a && b) {
		if (a === b) {
			return false;
		}
		if (a.chain === b.chain) {
			return a.index !== b.index;
		}
		if (a.chain > b.chain) {
			a = a.parent;
		} else {
			b = b.parent;
		}
	}
	return false;
}

interface ConditionalActivityEvent {
	start: number;
	activity: ConditionalActivity;
	branch: ConditionalArm | undefined;
}

/** The environment's `#Const` values keyed by lower-cased name, the way lookups spell them. */
function projectConstantsOf(env: ConditionalCompilationEnvironment): Map<string, ConditionalValue | undefined> {
	// An entry with no value is a #Const left unknown (applyConditionalDirective).
	const out = new Map<string, ConditionalValue | undefined>();
	for (const [name, value] of Object.entries(env.projectConstants ?? {})) {
		out.set(name.toLowerCase(), value);
	}
	return out;
}

function collectConditionalActivityEvents(
	module: ModuleNode,
	effectiveEnv: ConditionalCompilationEnvironment,
): ConditionalActivityEvent[] {
	const directives = collectConditionalDirectives(module);
	const projectConstants = projectConstantsOf(effectiveEnv);
	const evaluate = createConditionalExpressionEvaluator(effectiveEnv, projectConstants);
	const stack: ConditionalFrame[] = [];
	let current: ConditionalActivity = 'active';
	let branch: ConditionalArm | undefined;
	let chains = 0;
	const events: ConditionalActivityEvent[] = [];
	for (const { directive } of directives) {
		current = applyConditionalDirective(directive, evaluate, projectConstants, stack, current);
		switch (directive.directiveKind) {
			case 'If':
				branch = { chain: chains++, index: 0, parent: branch };
				break;
			case 'ElseIf':
			case 'Else':
				// An `#ElseIf` with no open `#If` is a parse-level error; leave
				// the stack alone rather than inventing an arm for it.
				if (branch) {
					branch = { chain: branch.chain, index: branch.index + 1, parent: branch.parent };
				}
				break;
			case 'EndIf':
				branch = branch?.parent;
				break;
			default:
				break;
		}
		events.push({ start: directive.span.start, activity: current, branch });
	}
	return events;
}

export function moduleHasConditionalDirectives(module: ModuleNode): boolean {
	if (isKnownDirectiveFreeModule(module)) { return false; }
	for (const member of module.members) {
		if (member.kind === 'ConditionalDirective') {
			return true;
		}
		if (member.kind === 'Procedure' && bodyHasConditionalDirectives(member.body)) {
			return true;
		}
		if (
			(member.kind === 'Enum' || member.kind === 'Type') &&
			(member.directives?.length ?? 0) > 0
		) {
			return true;
		}
	}
	return false;
}

export function indexConditionalCompilation(
	module: ModuleNode,
	env: ConditionalCompilationEnvironment = {},
): ConditionalCompilationIndex {
	const directives = collectConditionalDirectives(module);
	const constants = collectConditionalConstants(
		directives,
		effectiveConditionalCompilationEnvironment(env),
	);
	return { directives, constants };
}

export function collectConditionalDirectives(
	module: ModuleNode,
): ConditionalDirectiveOccurrence[] {
	const out: ConditionalDirectiveOccurrence[] = [];
	for (const member of module.members) {
		if (member.kind === 'ConditionalDirective') {
			out.push({ directive: member, container: { kind: 'module' } });
		} else if (member.kind === 'Procedure') {
			collectBodyDirectives(member.body, member, out);
		} else if (member.kind === 'Enum' || member.kind === 'Type') {
			for (const directive of member.directives ?? []) {
				out.push({ directive, container: { kind: 'module' } });
			}
		}
	}
	return out.sort((a, b) => a.directive.span.start - b.directive.span.start);
}

/**
 * Parses the VBE "Conditional Compilation Arguments" project property, which
 * MS-OVBA stores as `Name = Value : Name2 = Value2`.
 *
 * The VBE accepts integers here, and writes booleans as VBA does: -1 for True,
 * 0 for False. A value that is not an integer is kept as its raw text, so a
 * comparison against a string constant still works and an unreadable entry
 * cannot silently become a number. An entry with no `=` names nothing and is
 * skipped rather than guessed at. A name is a VBA identifier, whose letters
 * are any the project's code page holds, so a name opening with an E acute
 * is one (issue #207).
 */
export function parseProjectConditionalConstants(
	raw: string | undefined,
): Record<string, ConditionalValue> {
	const constants: Record<string, ConditionalValue> = {};
	for (const entry of (raw ?? '').split(':')) {
		const eq = entry.indexOf('=');
		if (eq < 0) {
			continue;
		}
		const name = entry.slice(0, eq).trim();
		const valueText = entry.slice(eq + 1).trim();
		if (!/^\p{L}[\p{L}\p{N}_]*$/u.test(name)) {
			continue;
		}
		constants[name] = /^[+-]?\d+$/.test(valueText) ? Number(valueText) : valueText;
	}
	return constants;
}

/**
 * The constants a directive sees, the defaults for 64-bit Office included:
 * what `conditionalCompilerConstants` gives for the environment the branch
 * activity is decided in (issue #215). Not for deciding whether the code
 * runs in 64-bit Office, where a project argument must not count: that is
 * `hostWin64`.
 */
export function compilerConstantsWithDefaults(
	env: ConditionalCompilationEnvironment = {},
): Map<string, ConditionalValue> {
	return conditionalCompilerConstants(effectiveConditionalCompilationEnvironment(env));
}

/**
 * Win64 as the host has it, over the defaults, never the project's: what a
 * rule reads to tell whether the code runs in 64-bit Office. A project's
 * conditional compilation argument `Win64 = 0` (Tools > Project Properties)
 * turns `#If Win64` off and nothing else: measured in 64-bit Excel, Word,
 * PowerPoint and Access, a Declare without PtrSafe is still refused, and
 * VarPtr into a Long and AddressOf into a ByVal Long are still a Type
 * mismatch. A module's `#Const Win64 = 0` is the same (issue #1528).
 */
export function hostWin64(env: ConditionalCompilationEnvironment | undefined): ConditionalValue | undefined {
	return conditionalCompilerConstants({ compilerConstants: effectiveConditionalCompilationEnvironment(env).compilerConstants }).get('win64');
}

export function conditionalCompilerConstants(
	env: ConditionalCompilationEnvironment = {},
): Map<string, ConditionalValue> {
	const constants = new Map<string, ConditionalValue>();
	for (const [name, value] of Object.entries(env.compilerConstants ?? {})) {
		constants.set(name.toLowerCase(), value);
	}
	for (const [name, value] of Object.entries(env.projectConstants ?? {})) {
		constants.set(name.toLowerCase(), value);
	}
	return constants;
}

export function evaluateConditionalExpression(
	expression: string | undefined,
	env: ConditionalCompilationEnvironment = {},
): ConditionalValue | undefined {
	if (!expression?.trim()) {
		return undefined;
	}
	const parser = new ConditionalExpressionParser(
		directiveExpressionTokens(expression),
		conditionalCompilerConstants(env),
		env.projectConstants !== undefined,
	);
	return parser.parse();
}

export function conditionalActivityAtOffset(
	module: ModuleNode,
	offset: number,
	env: ConditionalCompilationEnvironment = {},
): ConditionalActivity {
	const effectiveEnv = effectiveConditionalCompilationEnvironment(env);
	const directives = collectConditionalDirectives(module);
	const projectConstants = projectConstantsOf(effectiveEnv);
	const evaluate = createConditionalExpressionEvaluator(effectiveEnv, projectConstants);
	const stack: ConditionalFrame[] = [];
	let current: ConditionalActivity = 'active';

	for (const { directive } of directives) {
		if (directive.span.start >= offset) {
			break;
		}
		current = applyConditionalDirective(directive, evaluate, projectConstants, stack, current);
	}
	return current;
}

/** An `#If`, `#ElseIf` or `#Const` expression the VBE refuses to compile, and why. */
export type InvalidConditionDirective =
	| { reason: 'null'; directive: ConditionalDirectiveNode }
	| { reason: 'nothing'; directive: ConditionalDirectiveNode }
	| { reason: 'type-mismatch'; directive: ConditionalDirectiveNode; value: string; as: StringConversion };

/**
 * The `#If` and `#ElseIf` lines whose condition the VBE refuses, wherever the
 * line is: the VBE refuses each of these in an arm it skips too, and as an
 * `#ElseIf` after a taken arm, so no arm is replayed; only the `#Const` lines
 * are read, in order, since every one defines its constant (issue #192).
 *
 * - Null: "Invalid use of Null" (issues #208 and #1351, Excel 16.0).
 *   `#If Null`, `#If Null = 1`, `#If Not Null` and a `#Const N = Null` read
 *   by `#If N` all are. Null that three-valued logic decides (`Null Or True`,
 *   `Null And False`) is no Null condition. A line is read for it only when it
 *   names Null or a constant has held Null.
 * - The literal Nothing: "Invalid use of object" (issue #1351, Excel 16.0).
 *   `#If Nothing`, `#If (Nothing)` and `#If Not Nothing` are; `#If Nothing Is
 *   Nothing` is not, and nor is a constant set to Nothing (`#If O` after
 *   `#Const O = Nothing` compiles), so a condition whose value is such a
 *   constant is not listed, a choice the measurements support only for the
 *   constant alone; a literal Nothing beside one still is. A line is read for
 *   it only when it names Nothing.
 * - A string VBA cannot convert: "Type mismatch" (Excel 16.0). A condition
 *   that is a string no locale reads as True or False (`#If "abc"`, `#If ""`,
 *   `#If " True "`, `#If S` after `#Const S = "x"`), or that hands one to an
 *   operator needing a number or a Boolean (`#If Not "abc"`,
 *   `#If UNDEFINED_X - "abc"`, `#If "abc" = 1`). A `#Const` value that hands
 *   one to an operator is refused too (`#Const A = "abc" + 1`), even when
 *   nothing reads it; one that is a string is not (`#Const S = "x"`). A line
 *   is read for it only when it can hold a string at all: a quote, an `&`, or
 *   a constant that is one.
 *
 * A line the parser cannot read (a value missing, a `(` or a string left open)
 * reports no Type mismatch and no Nothing; those are left to the syntax.
 */
export function invalidConditionDirectives(
	module: ModuleNode,
	env: ConditionalCompilationEnvironment = {},
): InvalidConditionDirective[] {
	if (!moduleHasConditionalDirectives(module)) {
		return [];
	}
	const effectiveEnv = effectiveConditionalCompilationEnvironment(env);
	const projectConstants = projectConstantsOf(effectiveEnv);
	// Strings the host supplied, until a module #Const gives the name a value.
	const hostStrings = new Set<string>();
	for (const table of [effectiveEnv.compilerConstants, effectiveEnv.projectConstants]) {
		for (const [name, value] of Object.entries(table ?? {})) {
			if (typeof value === 'string') {
				hostStrings.add(name.toLowerCase());
			}
		}
	}
	const read = createConditionalExpressionReader(effectiveEnv, projectConstants, undefined, hostStrings);
	const evaluate = evaluatorOf(read);
	const out: InvalidConditionDirective[] = [];
	// Whether any constant holds a string, so a condition with no quote and
	// no `&` can still be one.
	let stringConstant = [effectiveEnv.compilerConstants, effectiveEnv.projectConstants]
		.some((table) => Object.values(table ?? {}).some((value) => typeof value === 'string'));
	const mayHoldString = (raw: string): boolean => stringConstant || raw.includes('"') || raw.includes('&');
	// Whether any constant holds Null, so a condition that does not name it
	// can still be Null.
	let nullConstant = [effectiveEnv.compilerConstants, effectiveEnv.projectConstants]
		.some((table) => Object.values(table ?? {}).some((value) => isNull(value)));
	const mayBeInvalid = (raw: string): boolean => mayHoldString(raw) || nullConstant
		|| /\b(?:null|nothing)\b/i.test(raw);
	for (const { directive } of collectConditionalDirectives(module)) {
		if (directive.directiveKind === 'Const' && directive.name && mayHoldString(directive.valueRaw ?? '')) {
			const mismatch = read(directive.valueRaw).operatorMismatch;
			if (mismatch !== undefined) {
				out.push({ reason: 'type-mismatch', directive, ...mismatch });
			}
		}
		if ((directive.directiveKind === 'If' || directive.directiveKind === 'ElseIf')
			&& mayBeInvalid(directive.conditionRaw ?? '')) {
			const reading = read(directive.conditionRaw);
			if (reading.mismatch !== undefined) {
				out.push({ reason: 'type-mismatch', directive, ...reading.mismatch });
			} else if (reading.value !== undefined && isNull(reading.value)) {
				out.push({ reason: 'null', directive });
			} else if (reading.nothing) {
				out.push({ reason: 'nothing', directive });
			}
		}
		// A #Const that gives its name a value replaces a host string; one that
		// fails (`#Const FLAG = 1 / 0`) leaves it.
		const replacesHost = directive.directiveKind === 'Const' && directive.name !== undefined
			&& hostStrings.has(directive.name.toLowerCase()) && evaluate(directive.valueRaw) !== undefined;
		if (directive.directiveKind === 'Const' && directive.name) {
			applyConditionalDirective(directive, evaluate, projectConstants, [], 'active');
			const lower = directive.name.toLowerCase();
			if (replacesHost) {
				hostStrings.delete(lower);
			}
			const value = projectConstants.get(lower);
			if (typeof value === 'string') {
				stringConstant = true;
			}
			if (value !== undefined && isNull(value)) {
				nullConstant = true;
			}
		}
	}
	return out;
}

/** The lines `invalidConditionDirectives` refuses for Null. */
export function nullConditionDirectives(
	module: ModuleNode,
	env: ConditionalCompilationEnvironment = {},
): ConditionalDirectiveNode[] {
	return invalidConditionDirectives(module, env)
		.flatMap((item) => item.reason === 'null' ? [item.directive] : []);
}

function applyConditionalDirective(
	directive: ConditionalDirectiveNode,
	evaluate: ConditionalExpressionEvaluator,
	projectConstants: Map<string, ConditionalValue | undefined>,
	stack: ConditionalFrame[],
	current: ConditionalActivity,
): ConditionalActivity {
	switch (directive.directiveKind) {
		case 'Const': {
			// A #Const defines its constant even inside a #If False: the VBE
			// reads every #Const line (issue #192, measured in Excel 16.0).
			if (directive.name) {
				const value = evaluate(directive.valueRaw);
				if (value !== undefined) {
					projectConstants.set(directive.name.toLowerCase(), value);
				} else if (evaluate.readsUnknownName(directive.valueRaw)) {
					// The value reads a name with no value, so it is unknown,
					// not the name's earlier value: a built-in's default is
					// shadowed too (`#Const Win64 = UNDEFINED_X` is 0 in Excel
					// 16.0 when the project leaves UNDEFINED_X undefined).
					projectConstants.set(directive.name.toLowerCase(), undefined);
				}
			}
			return current;
		}
		case 'If': {
			const condition = current === 'inactive'
				? 'inactive' : conditionActivity(directive, evaluate);
			const frame: ConditionalFrame = {
				parent: current,
				current: combineActivity(current, condition),
				seenTrue: condition === 'active',
				seenUnknown: condition === 'unknown',
			};
			stack.push(frame);
			return frame.current;
		}
		case 'ElseIf': {
			const frame = stack[stack.length - 1];
			if (!frame) {
				return current;
			}
			if (frame.seenTrue || frame.parent === 'inactive') {
				// Constants still replay, but this arm cannot change activity.
				frame.current = 'inactive';
				return frame.current;
			}
			const condition = conditionActivity(directive, evaluate);
			if (frame.seenUnknown && condition !== 'inactive') {
				frame.current = combineActivity(frame.parent, 'unknown');
			} else {
				frame.current = combineActivity(frame.parent, condition);
			}
			frame.seenTrue ||= condition === 'active';
			frame.seenUnknown ||= condition === 'unknown';
			return frame.current;
		}
		case 'Else': {
			const frame = stack[stack.length - 1];
			if (!frame) {
				return current;
			}
			if (frame.seenTrue) {
				frame.current = 'inactive';
			} else if (frame.seenUnknown) {
				frame.current = combineActivity(frame.parent, 'unknown');
			} else {
				frame.current = frame.parent;
			}
			frame.seenTrue = true;
			return frame.current;
		}
		case 'EndIf': {
			const frame = stack.pop();
			return frame?.parent ?? current;
		}
		case 'Unknown':
			return current;
	}
}

function collectBodyDirectives(
	body: BodyNode[],
	procedure: ProcedureNode,
	out: ConditionalDirectiveOccurrence[],
): void {
	for (const node of body) {
		if (node.kind === 'ConditionalDirective') {
			out.push({
				directive: node,
				container: {
					kind: 'procedure',
					name: procedure.name,
					span: procedure.span,
				},
			});
		} else if ('body' in node && Array.isArray(node.body)) {
			collectBodyDirectives(node.body, procedure, out);
		}
	}
}

function bodyHasConditionalDirectives(body: BodyNode[]): boolean {
	for (const node of body) {
		if (node.kind === 'ConditionalDirective') {
			return true;
		}
		if ('body' in node && Array.isArray(node.body) && bodyHasConditionalDirectives(node.body)) {
			return true;
		}
	}
	return false;
}

function collectConditionalConstants(
	directives: readonly ConditionalDirectiveOccurrence[],
	env: ConditionalCompilationEnvironment,
): ConditionalConstDefinition[] {
	const projectConstants = projectConstantsOf(env);
	const evaluate = createConditionalExpressionEvaluator(env, projectConstants, true);
	const constants: ConditionalConstDefinition[] = [];
	for (const { directive } of directives) {
		if (directive.directiveKind !== 'Const' || !directive.name || !directive.nameSpan) {
			continue;
		}
		// The index historically supplies a project table even when the caller
		// did not, so an absent name is zero on this path.
		const value = evaluate(directive.valueRaw);
		if (value !== undefined) {
			projectConstants.set(directive.name.toLowerCase(), value);
		}
		constants.push({
			name: directive.name,
			nameSpan: directive.nameSpan,
			valueRaw: directive.valueRaw,
			value,
			directive,
		});
	}
	return constants;
}

interface ConditionalFrame {
	parent: ConditionalActivity;
	current: ConditionalActivity;
	seenTrue: boolean;
	seenUnknown: boolean;
}

function conditionActivity(
	directive: ConditionalDirectiveNode,
	evaluate: ConditionalExpressionEvaluator,
): ConditionalActivity {
	const value = evaluate(directive.conditionRaw);
	const holds = value === undefined ? undefined : truthy(value);
	if (holds === undefined) {
		return 'unknown';
	}
	return holds ? 'active' : 'inactive';
}

interface ConditionalExpressionEvaluator {
	(expression: string | undefined): ConditionalValue | undefined;
	/**
	 * Whether the expression is well formed and reads an ordinary identifier
	 * with no value: one nothing defines, when the project's arguments are not
	 * known, or one a failed `#Const` left unknown. Keywords and bracketed
	 * identifiers do not count.
	 */
	readsUnknownName(expression: string | undefined): boolean;
}

type ConditionalExpressionReader = (expression: string | undefined) => ConditionalReading;

function createConditionalExpressionEvaluator(
	env: ConditionalCompilationEnvironment,
	projectConstants: ReadonlyMap<string, ConditionalValue | undefined>,
	undefinedIsZero = env.projectConstants !== undefined,
): ConditionalExpressionEvaluator {
	return evaluatorOf(createConditionalExpressionReader(env, projectConstants, undefinedIsZero));
}

function evaluatorOf(read: ConditionalExpressionReader): ConditionalExpressionEvaluator {
	return Object.assign((expression: string | undefined) => read(expression).value, {
		readsUnknownName: (expression: string | undefined) => read(expression).unknownName === true,
	});
}

function createConditionalExpressionReader(
	env: ConditionalCompilationEnvironment,
	projectConstants: ReadonlyMap<string, ConditionalValue | undefined>,
	undefinedIsZero = env.projectConstants !== undefined,
	hostStrings?: ReadonlySet<string>,
): ConditionalExpressionReader {
	// Compiler values stay fixed during a replay; module #Const values evolve.
	// Keep the lookup query-local and lazy for replays with no expressions.
	let compilerConstants: ReadonlyMap<string, ConditionalValue> | undefined;
	const constants = {
		get: (name: string): ConditionalValue | undefined => projectConstants.has(name)
			? projectConstants.get(name) : compilerConstants?.get(name),
	};
	return (expression) => {
		if (!expression?.trim()) {
			return { value: undefined };
		}
		compilerConstants ??= conditionalCompilerConstants({ compilerConstants: env.compilerConstants });
		return new ConditionalExpressionParser(
			directiveExpressionTokens(expression),
			constants,
			undefinedIsZero,
			hostStrings,
		).read();
	};
}

function combineActivity(
	parent: ConditionalActivity,
	condition: ConditionalActivity,
): ConditionalActivity {
	if (parent === 'inactive' || condition === 'inactive') {
		return 'inactive';
	}
	if (parent === 'unknown' || condition === 'unknown') {
		return 'unknown';
	}
	return 'active';
}
