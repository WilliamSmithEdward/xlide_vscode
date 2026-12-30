import { VbaToken } from '../lexer/tokenKinds';
import { IDENT_RE } from '../lexer/tokenHelpers';
import type { ModuleNode } from '../parser/nodes';
import type {
	HostMember,
	HostMemberKind,
	HostObjectModel,
} from '../host/excelObjectModel';
import type { VbaDoc } from '../docs/docModel';
import type {
	VbaProjectClassMemberDefinition,
	VbaSymbol,
	VbaProjectClassMember,
	VbaProjectClassMembers,
	VbaSymbolAttribute,
} from '../symbols/symbolModel';
import type { FormControlInfo } from '../symbols/projectIndex';
import type {
	ReferencedLookupOrder,
	ReferencedProjectSurface,
} from '../symbols/referencedProjects';

/** Project/module facts the resolver needs that come from outside the source. */
export interface MemberCompletionContext {
	/**
	 * Lowercased worksheet/document code name -> qualified host type, taken from
	 * the workbook's VBA project (e.g. "sheet1" -> "Excel.Worksheet",
	 * "thisworkbook" -> "Excel.Workbook"). Resolved by CODE NAME, not tab name.
	 */
	codeNames?: Record<string, string>;
	/** Qualified host type that `Me` resolves to in the current module. */
	meType?: string;
	/** Project object type that `Me` resolves to in the current class/document module. */
	meProjectType?: string;
	/** Source-backed symbols exported by standard modules, already filtered for visibility. */
	projectSymbols?: readonly VbaSymbol[];
	/** Source-declared project object members and visible UDT fields, keyed by type. */
	projectClassMembers?: readonly VbaProjectClassMembers[];
	/**
	 * Members the module has that its own text never declares - a UserForm's
	 * controls. Carries the type, so `RegionPick.` can offer ComboBox members
	 * rather than only escaping the undeclared-variable finding.
	 */
	implicitMembers?: readonly FormControlInfo[];
	/**
	 * True/default lets generic Object/Variant receivers narrow from preceding
	 * simple Set assignments. Hard diagnostics disable this because VBA still
	 * compile-binds those receivers late.
	 */
	allowSetAssignmentRefinement?: boolean;
	/**
	 * True/default lets library qualifiers (`VBA.`, `Strings.`, `Excel.`,
	 * `Office.`, ...) expose completion/hover member surfaces. Hard diagnostics
	 * disable this because `vbaLibraryMembers.ts` owns library-qualifier checks.
	 */
	includeLibraryQualifierSurfaces?: boolean;
	/** Host object model to resolve against. Defaults to the Excel model. */
	model?: HostObjectModel;
	/**
	 * Pre-parsed AST of the analyzed source, when the caller already holds one
	 * (the diagnostics engine parses once per pass and resolves many member
	 * references). Used instead of re-parsing the full module for With-scan
	 * windows and declared-binding lookups. Must correspond exactly to the
	 * `source` string passed to the resolver alongside this context.
	 */
	parsedModule?: ModuleNode;
	/**
	 * Full-source significant tokens (comments removed, newlines kept), used to
	 * slice the prefix token stream by offset instead of re-lexing the source
	 * prefix per dotted reference. Only consulted when a token ends exactly at
	 * the requested offset; other offsets fall back to the prefix tokenizer.
	 * Must correspond exactly to the `source` string passed alongside.
	 */
	sourceTokens?: readonly VbaToken[];
	/**
	 * Per-pass memo of the active `With` stack, keyed by enclosing procedure
	 * start. Callers resolving many references against one immutable source pass
	 * a fresh Map; the scan is then paid once per procedure rather than once per
	 * leading-dot member. Must be discarded whenever `source` changes.
	 */
	withScanCache?: Map<number, WithScanIndex>;
	/**
	 * Receiver-chain prefix results for one analysis pass, keyed by the chain's
	 * root token offset and the number of segments resolved (issue #135). The
	 * caller owns its lifetime: one source, one pass.
	 */
	receiverTypeCache?: Map<string, string | undefined>;
	/** Receiver chains already collected, keyed by the dot token's offset (issue #135). */
	receiverChainCache?: Map<number, ReceiverChain>;
	/**
	 * Member surfaces already built for one analysis pass, keyed by type name
	 * (issue #139). A surface merges the host, project and control member
	 * lists of its type, and a large module asks for the same few types
	 * thousands of times. Valid for as long as the model and project members
	 * on this context are: one source, one pass.
	 */
	memberSurfaceCache?: Map<string, MemberSurface | undefined>;
	/** What each referenced VBA project XLIDE read offers: its exposed classes' members. */
	referencedProjectSurfaces?: readonly ReferencedProjectSurface[];
	/** Which library a bare name reaches first, where the surfaces are given. */
	referencedLookupOrder?: ReferencedLookupOrder;
}

/** A single member-completion result. */
export interface MemberCompletion {
	name: string;
	kind: HostMemberKind;
	/** Finer declaration kind for project constants, enums, and library modules (drives completion icon). */
	symbolKind?: 'constant' | 'enum' | 'enumMember' | 'module';
	/** Qualified type the member returns, when chainable. */
	returns?: string;
	/** Verified call signature, when the host metadata has one. */
	signature?: string;
	/** The type a host property declares, when it is not a chainable object. */
	declaredType?: string;
	/** The read/write contract the type library states for a host property. */
	access?: HostMember['access'];
	/** True when source proves assignment to the member is allowed. */
	writable?: boolean;
	/** Declared value type accepted by assignment when source provides one. */
	writeType?: string;
	/** The setter value parameter is an array, rather than a scalar element. */
	writeIsArray?: boolean;
	/** A source field or module variable that holds an array (issue #417). */
	isArray?: boolean;
	/** Qualified type the member belongs to (for detail text). */
	owner: string;
	/** True when the owner member surface is complete enough to prove absence. */
	surfaceExhaustive?: boolean;
	/** Markdown documentation rendered from source or host reference metadata. */
	documentation?: string;
	/** Raw documentation model, used by signature help for parameter notes. */
	doc?: VbaDoc;
	/** Source declaration locations, when this completion comes from project code. */
	definitions?: readonly VbaProjectClassMemberDefinition[];
	/** True when exported source or '@DefaultMember marks this member as the VBA default member. */
	defaultMember?: boolean;
	/** True when exported source (VB_UserMemId = -4) or '@Enumerator marks this member as the For Each enumerator. */
	enumerator?: boolean;
	/** The setters a project property declares (issue #107); absent for host members. */
	letAccessor?: boolean;
	/** A project method declared as a Sub, which gives no value (issue #414). */
	sub?: boolean;
	setAccessor?: boolean;
	/** How many parameters a project property's Let declares, the value's included (issue #414). */
	letParamCount?: number;
	/** Source accessor parameters, including the setter value at the end. */
	procedureParams?: VbaProjectClassMember['procedureParams'];
	/** What a project class member is known to hold or return: Nothing, Empty or a value (issue #414). */
	knownValue?: 'nothing' | 'empty' | 'scalar';
	/** Exported attribute lines attached to this member. */
	attributes?: readonly VbaSymbolAttribute[];
}

export interface ResolvedMemberSurface {
	owner: string;
	members: MemberCompletion[];
	exhaustive: boolean;
}

/** An exhaustive surface reduced to what a member-existence check needs. */
export interface ExhaustiveMemberSurface {
	owner: string;
	hasMember: (memberName: string) => boolean;
}

/** A lightweight presence check, retaining whether absence can be proven. */
export interface MemberPresenceSurface extends ExhaustiveMemberSurface {
	exhaustive: boolean;
}

export const PROJECT_TYPE_PREFIX = 'project:';
/** Receiver key for a host enumeration used as a qualifier: `XlAxisType.xlCategory`. */
export const HOST_ENUM_PREFIX = 'hostEnum:';
/** Receiver key for a host or referenced type library used as a qualifier: `Excel.XlHAlign`, `Office.MsoTriState`. */
export const HOST_LIBRARY_PREFIX = 'hostLibrary:';
export const VBA_LIBRARY_PREFIX = 'vbaLibrary:';
export const COMBINED_TYPE_PREFIX = 'combined:';
const COMBINED_TYPE_SEPARATOR = '|';
export const UNION_TYPE_PREFIX = 'union:';
const UNION_TYPE_SEPARATOR = '|';
/** An exposed class of a referenced VBA project: `referencedClass:<project>:<class>`, lowercased. */
export const REFERENCED_CLASS_PREFIX = 'referencedClass:';
/** A referenced project by its name, and one of its standard modules (issue #1623). */
export const REFERENCED_PROJECT_PREFIX = 'referencedProject:';
export const REFERENCED_MODULE_PREFIX = 'referencedModule:';

export type CompletionMemberSource = Pick<
	HostMember,
	'name' | 'kind' | 'returns' | 'signature' | 'declaredType' | 'access' | 'doc' | 'hidden'
> & {
	writable?: boolean;
	writeType?: string;
	/** The setter value parameter is an array, rather than a scalar element. */
	writeIsArray?: boolean;
	isArray?: boolean;
	definitions?: readonly VbaProjectClassMemberDefinition[];
	defaultMember?: boolean;
	enumerator?: boolean;
	letAccessor?: boolean;
	sub?: boolean;
	setAccessor?: boolean;
	attributes?: readonly VbaSymbolAttribute[];
	symbolKind?: 'constant' | 'enum' | 'enumMember' | 'module';
};

export interface MemberSurface {
	owner: string;
	members: readonly CompletionMemberSource[];
	exhaustive: boolean;
}

export interface ReceiverChainSegment {
	name: string;
	hasArguments: boolean;
}

export interface ReceiverChain {
	segments: ReceiverChainSegment[];
	startIndex: number;
}

export interface ResolvedMemberReturn {
	type: string;
	kind: HostMemberKind;
}

export interface ActiveWithExpression {
	tokens: VbaToken[];
	sliceStart: number;
}

/**
 * The active `With` stack after every complete statement of one procedure.
 *
 * Walking the procedure from its start for each leading-dot member is quadratic
 * in the procedure's length: a single procedure holding 1,200 `With` blocks cost
 * 433 ms to paint, against 78 ms for a module of the same size split into
 * ordinary procedures. Callers that resolve many references against one source
 * pass a `withScanCache`, and then each procedure is walked once.
 */
export interface WithScanIndex {
	tokens: readonly VbaToken[];
	sliceStart: number;
	/** End offset of each complete statement, ascending. */
	boundaries: number[];
	/** Stack after the statement ending at the same position in `boundaries`. */
	stacks: ActiveWithExpression[][];
	/** Token index to resume scanning from, per boundary. */
	resumeAt: number[];
}

export function word(token: VbaToken): string {
	return token.rawText;
}

/** A logical-line boundary: a newline or a statement-separating colon. */
export function isBoundary(token: VbaToken): boolean {
	return token.kind === 'newline' || token.rawText === ':';
}

const PRIVATE_MEMBER_NAMES = new WeakMap<NonNullable<MemberCompletionContext['memberSurfaceCache']>, WeakMap<readonly string[], ReadonlySet<string>>>();

export function privateMemberNames(members: readonly string[], ctx: MemberCompletionContext): ReadonlySet<string> {
	if (!ctx.memberSurfaceCache) { return new Set(members.map(name => name.toLowerCase())); }
	let queries = PRIVATE_MEMBER_NAMES.get(ctx.memberSurfaceCache);
	if (!queries) { queries = new WeakMap(); PRIVATE_MEMBER_NAMES.set(ctx.memberSurfaceCache, queries); }
	let names = queries.get(members);
	if (!names) { names = new Set(members.map(name => name.toLowerCase())); queries.set(members, names); }
	return names;
}

// Raw project lookups must not include inherited host or implicit controls.
// Scope their first-match index to the caller's existing immutable pass cache.
interface ProjectMemberQuery {
	cursor: number;
	byName: Map<string, VbaProjectClassMember>;
}
const PROJECT_MEMBER_QUERIES = new WeakMap<
	NonNullable<MemberCompletionContext['memberSurfaceCache']>,
	WeakMap<VbaProjectClassMembers, ProjectMemberQuery>
>();

export function projectMemberNamed(type: VbaProjectClassMembers, name: string, ctx: MemberCompletionContext): VbaProjectClassMember | undefined {
	const lower = name.toLowerCase();
	if (!ctx.memberSurfaceCache) {
		return type.members.find((member) => member.name.toLowerCase() === lower);
	}
	let types = PROJECT_MEMBER_QUERIES.get(ctx.memberSurfaceCache);
	if (!types) {
		types = new WeakMap();
		PROJECT_MEMBER_QUERIES.set(ctx.memberSurfaceCache, types);
	}
	let query = types.get(type);
	if (!query) {
		query = { cursor: 0, byName: new Map() };
		types.set(type, query);
	}
	const cached = query.byName.get(lower);
	if (cached) { return cached; }
	while (query.cursor < type.members.length) {
		const member = type.members[query.cursor++];
		const key = member.name.toLowerCase();
		if (!query.byName.has(key)) { query.byName.set(key, member); }
		if (key === lower) { return query.byName.get(lower); }
	}
	return undefined;
}

// A surface's members are looked up by name once per reference, and a host
// type has hundreds of them; index each surface the first time it is asked.
const SURFACE_MEMBERS_BY_NAME = new WeakMap<MemberSurface, Map<string, CompletionMemberSource>>();

export function surfaceMemberNamed(surface: MemberSurface, memberName: string): CompletionMemberSource | undefined {
	let byName = SURFACE_MEMBERS_BY_NAME.get(surface);
	if (!byName) {
		byName = new Map();
		// First occurrence wins, as the linear `find` it replaces did.
		for (const member of surface.members) {
			const key = member.name.toLowerCase();
			if (!byName.has(key)) {
				byName.set(key, member);
			}
		}
		SURFACE_MEMBERS_BY_NAME.set(surface, byName);
	}
	return byName.get(memberName.toLowerCase());
}

/**
 * Whether a member called with arguments takes them itself, so the call is
 * what the member declares it returns: a member that declares a parameter
 * and a specific return type. GetSpellingSuggestions("helo") is a
 * SpellingSuggestions, Shapes.Range(Array("A")) and PowerPoint's
 * Shapes.Range(1) a ShapeRange, CommandBars.FindControls(Type:=1) a
 * CommandBarControls (issue #197, measured in Excel, Word and PowerPoint 16.0).
 * A member with no parameters passes the arguments to what it returns:
 * Shapes.Placeholders(1) and GroupItems(1) are Shapes. So does one the library
 * declares As Object and the model types as a collection, which returns an
 * element when given its Index: `ws.ChartObjects(1)` is a ChartObject.
 */
export function memberTakesOwnArguments(signature: string | undefined): boolean {
	if (!signatureDeclaresParameters(signature)) {
		return false;
	}
	const declared = /\)\s+As\s+([\w.]+)\s*$/i.exec(signature ?? '')?.[1];
	return declared !== undefined && !/^(?:Object|Variant)$/i.test(declared);
}

/** Whether a member signature label declares at least one parameter. */
export function signatureDeclaresParameters(signature: string | undefined): boolean {
	return signatureParameters(signature).length > 0;
}

/**
 * Whether a receiver type key is late bound: a value the library declares
 * Object, whose members bind when the code runs (`Worksheets(1)`), so the
 * VBE checks nothing about them at compile time.
 */
export function isLateBoundTypeKey(typeKey: string): boolean {
	return typeKey.startsWith(UNION_TYPE_PREFIX);
}

/** The parameters of a member signature label, trimmed, in order. */
function signatureParameters(signature: string | undefined): string[] {
	const open = signature?.indexOf('(') ?? -1;
	if (!signature || open < 0) {
		return [];
	}
	let depth = 0;
	let start = open + 1;
	const params: string[] = [];
	for (let i = open; i < signature.length; i++) {
		const ch = signature[i];
		if (ch === '(' || ch === '[') {
			depth++;
		} else if (ch === ')' || ch === ']') {
			depth--;
			if (depth === 0 && ch === ')') {
				params.push(signature.slice(start, i));
				break;
			}
		} else if (ch === ',' && depth === 1) {
			params.push(signature.slice(start, i));
			start = i + 1;
		}
	}
	return params.map((param) => param.trim()).filter((param) => param.length > 0);
}

// Members whose declared return IS the already-resolved element/result: the
// default member (Item/_Default) and the creation method Add. A call to one of
// these must not be element-indexed again, or a collection whose element is
// itself a collection (e.g. SparklineGroups.Item(1)) over-resolves one level.
export function isExplicitElementAccessor(name: string): boolean {
	const lower = name.toLowerCase();
	return lower === 'item' || lower === '_default' || lower === 'add';
}

// `Me` and `Debug` are the VBA keywords that can terminate a receiver
// expression (`Me.`, `Debug.Print` inside a With, issue #184); every other
// keyword before a dot (In, To, Then, ...) introduces a fresh expression, so
// the dot is a leading implicit-With member access.
const RECEIVER_TAIL_KEYWORDS = new Set(['me', 'debug']);

/**
 * True when `token` (the token immediately before a `.`) means the dot is a
 * LEADING implicit-With member-access dot rather than `receiver.member`. A dot is
 * explicit only when preceded by something that terminates a receiver expression:
 * a plain identifier, `Me`, or a closing `)`/`]`. Anything else - a statement
 * boundary, an operator (`=`, `&`, `+`, ...), `(`/`,`, or an expression-introducing
 * keyword (`In`, `To`, `Then`, ...) - starts a new expression where `.member`
 * binds to the active `With` block (e.g. `For Each wb In .Workbooks`, `Set x = .Foo`).
 */
export function precedesLeadingMemberDot(token: VbaToken): boolean {
	// A plain identifier or a foreign-name escape `[Foo]` (lexed as one
	// bracketedIdentifier token) terminates a receiver, so the following dot is an
	// explicit `receiver.member`, not an implicit-With leading dot.
	if (token.kind === 'identifier' || token.kind === 'bracketedIdentifier') {
		return false;
	}
	if (token.rawText === ')' || token.rawText === ']') {
		return false;
	}
	if (token.kind === 'keyword' && RECEIVER_TAIL_KEYWORDS.has(token.rawText.toLowerCase())) {
		return false;
	}
	return true;
}

export function isReferencedKey(typeName: string): boolean {
	return typeName.startsWith(REFERENCED_CLASS_PREFIX) || typeName.startsWith(REFERENCED_PROJECT_PREFIX) || typeName.startsWith(REFERENCED_MODULE_PREFIX);
}

export function simpleTypeName(typeText: string): string | undefined {
	const trimmed = typeText.trim();
	if (!IDENT_RE.test(trimmed)) {
		return undefined;
	}
	return trimmed;
}

export function projectTypeKey(lowerName: string): string {
	return `${PROJECT_TYPE_PREFIX}${lowerName}`;
}

export function combinedTypeKey(projectKey: string, hostType: string): string {
	return `${COMBINED_TYPE_PREFIX}${projectKey}${COMBINED_TYPE_SEPARATOR}${hostType}`;
}

export function parseCombinedTypeKey(
	typeName: string,
): { projectKey: string; hostType: string } | undefined {
	if (!typeName.startsWith(COMBINED_TYPE_PREFIX)) {
		return undefined;
	}
	const body = typeName.slice(COMBINED_TYPE_PREFIX.length);
	const sep = body.indexOf(COMBINED_TYPE_SEPARATOR);
	if (sep < 1 || sep >= body.length - 1) {
		return undefined;
	}
	return {
		projectKey: body.slice(0, sep),
		hostType: body.slice(sep + 1),
	};
}

export function parseUnionTypeKey(typeName: string): string[] | undefined {
	if (!typeName.startsWith(UNION_TYPE_PREFIX)) {
		return undefined;
	}
	const parts = typeName
		.slice(UNION_TYPE_PREFIX.length)
		.split(UNION_TYPE_SEPARATOR)
		.filter((item) => item.length > 0);
	return parts.length > 0 ? parts : undefined;
}

export function typeKeyFor(types: readonly string[]): string {
	const out: string[] = [];
	const seen = new Set<string>();
	let lateBound = false;
	for (const type of types) {
		const parts = parseUnionTypeKey(type);
		if (parts) {
			lateBound = true;
		}
		for (const item of parts ?? [type]) {
			const key = item.toLowerCase();
			if (seen.has(key)) {
				continue;
			}
			seen.add(key);
			out.push(item);
		}
	}
	// A one-part union stays a union: it marks a value the library declares
	// Object, whose members bind when it runs (issue #114).
	return out.length === 1 && !lateBound
		? out[0]
		: `${UNION_TYPE_PREFIX}${out.join(UNION_TYPE_SEPARATOR)}`;
}

export function projectClassMembersByName(
	ctx: MemberCompletionContext,
): ReadonlyMap<string, VbaProjectClassMembers> {
	return projectClassMembersIndex(ctx.projectClassMembers ?? NO_PROJECT_CLASS_MEMBERS);
}

const NO_PROJECT_CLASS_MEMBERS: readonly VbaProjectClassMembers[] = [];

// Every project-qualified member access looks its receiver up by name, and a
// module makes thousands of them; index each project's surfaces once.
const PROJECT_CLASS_MEMBERS_BY_NAME = new WeakMap<
	readonly VbaProjectClassMembers[],
	ReadonlyMap<string, VbaProjectClassMembers>
>();

/**
 * The project's surfaces by lower-cased name. A name two surfaces share is
 * left out, so an ambiguous receiver resolves to nothing.
 */
export function projectClassMembersIndex(
	projectClassMembers: readonly VbaProjectClassMembers[],
): ReadonlyMap<string, VbaProjectClassMembers> {
	const cached = PROJECT_CLASS_MEMBERS_BY_NAME.get(projectClassMembers);
	if (cached) {
		return cached;
	}
	const out = new Map<string, VbaProjectClassMembers>();
	const ambiguous = new Set<string>();
	for (const type of projectClassMembers) {
		const key = type.name.toLowerCase();
		if (ambiguous.has(key)) {
			continue;
		}
		if (out.has(key)) {
			out.delete(key);
			ambiguous.add(key);
			continue;
		}
		out.set(key, type);
	}
	PROJECT_CLASS_MEMBERS_BY_NAME.set(projectClassMembers, out);
	return out;
}

export function isGenericObjectDeclaration(declaredType: string): boolean {
	const lower = simpleTypeName(declaredType)?.toLowerCase();
	return lower === 'object' || lower === 'variant';
}
