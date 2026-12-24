// Builds the symbol view of a single module from its parser AST (Phase 4).
//
// Verified against MS-VBAL.pdf, v20250520 (Release: May 20, 2025):
//   - 5.2.3 / 5.2.4 module variable and Const declarations
//   - 5.2.3.3 Type ... End Type / 5.2.3.4 Enum ... End Enum
//   - 5.3 Sub/Function/Property procedures and parameter lists
//   - 5.4 local Dim/Static declarations (including block-nested)
//
// No `vscode` dependency: pure AST -> symbol projection, unit-tested directly.

import {
	createConditionalActivityTracker,
	type ConditionalActivityTracker,
	type ConditionalCompilationEnvironment,
} from '../conditional/conditionalCompilation';
import type {
	AttributeNode,
	BodyNode,
	EventNode,
	EnumNode,
	ModuleNode,
	ModuleMember,
	ProcedureNode,
	ProcKind,
	Span,
	TypeNode,
	VariableGroupNode,
} from '../parser/nodes';
import { parseModule } from '../parser/parseModule';
import { readAttributeAnnotations } from '../annotations/attributeAnnotations';
import { extractLeadingDoc, extractModuleHeaderDoc } from '../docs/docComment';
import type { VbaDoc } from '../docs/docModel';
import type {
	ModuleSymbolKind,
	ModuleSymbols,
	SymbolVisibility,
	VbaSymbol,
	VbaSymbolAttribute,
	VbaSymbolKind,
} from './symbolModel';

export interface BuildModuleSymbolsOptions {
	/**
	 * Conditional-compilation constants for deterministic branch filtering. Branches
	 * that remain unknown stay visible; only proven-inactive declarations are
	 * removed from the shared symbol graph.
	 */
	conditionalCompilation?: ConditionalCompilationEnvironment;
	/**
	 * Pre-parsed AST for `source`. When omitted, the builder parses the source
	 * itself.
	 */
	parsedModule?: ModuleNode;
}

function isInactiveSymbolNode(
	ctx: ConditionalActivityTracker | undefined,
	node: { span: Span },
): boolean {
	return ctx?.isInactive(node.span) ?? false;
}

/** Maps a procedure AST kind to its symbol kind. */
function procSymbolKind(procKind: ProcKind): VbaSymbolKind {
	switch (procKind) {
		case 'Sub':
			return 'sub';
		case 'Function':
			return 'function';
		case 'PropertyGet':
			return 'propertyGet';
		case 'PropertyLet':
			return 'propertyLet';
		case 'PropertySet':
			return 'propertySet';
	}
}

/** Normalizes a raw modifier word to a SymbolVisibility, if it is one. */
function toVisibility(word: string | undefined): SymbolVisibility | undefined {
	switch ((word ?? '').toLowerCase()) {
		case 'public':
			return 'Public';
		case 'private':
			return 'Private';
		case 'friend':
			return 'Friend';
		case 'global':
			return 'Global';
		case 'dim':
			return 'Dim';
		case 'static':
			return 'Static';
		default:
			return undefined;
	}
}

/** Picks the visibility keyword out of a procedure's modifier list. */
function procVisibility(modifiers: string[]): SymbolVisibility | undefined {
	for (const m of modifiers) {
		const v = toVisibility(m);
		if (v && v !== 'Dim' && v !== 'Static') {
			return v;
		}
	}
	return undefined;
}

function symbolAttribute(node: AttributeNode): VbaSymbolAttribute {
	const dot = node.name.indexOf('.');
	if (dot > 0 && dot + 1 < node.name.length) {
		return {
			name: node.name.slice(dot + 1),
			targetName: node.name.slice(0, dot),
			valueRaw: node.valueRaw,
			nameSpan: node.nameSpan,
			fullSpan: node.span,
		};
	}
	return {
		name: node.name,
		valueRaw: node.valueRaw,
		nameSpan: node.nameSpan,
		fullSpan: node.span,
	};
}

function attachMemberAttributes(
	symbols: VbaSymbol[],
	attributes: readonly VbaSymbolAttribute[],
): void {
	if (attributes.length === 0) { return; }
	const byName = new Map<string, VbaSymbol[]>();
	for (const symbol of symbols) {
		const lower = symbol.name.toLowerCase();
		const matches = byName.get(lower);
		if (matches) { matches.push(symbol); }
		else { byName.set(lower, [symbol]); }
	}
	for (const attr of attributes) {
		if (!attr.targetName) { continue; }
		// Every accessor/duplicate receives the attribute, in source order.
		for (const symbol of byName.get(attr.targetName.toLowerCase()) ?? []) {
			symbol.attributes = [...(symbol.attributes ?? []), attr];
		}
	}
}

function attachAnnotationAttributes(source: string, symbols: VbaSymbol[]): void {
	const { annotations } = readAttributeAnnotations(source);
	if (annotations.length === 0) {
		return;
	}
	const procsByName = new Map<string, VbaSymbol[]>();
	for (const symbol of symbols) {
		if (
			symbol.kind !== 'sub' &&
			symbol.kind !== 'function' &&
			symbol.kind !== 'propertyGet' &&
			symbol.kind !== 'propertyLet' &&
			symbol.kind !== 'propertySet'
		) {
			continue;
		}
		const lower = symbol.name.toLowerCase();
		const list = procsByName.get(lower);
		if (list) { list.push(symbol); }
		else { procsByName.set(lower, [symbol]); }
	}
	for (const annotation of annotations) {
		if ((annotation.kind !== 'DefaultMember' && annotation.kind !== 'Enumerator') || !annotation.target) {
			continue;
		}
		const candidates = procsByName.get(annotation.target.toLowerCase());
		if (!candidates || candidates.length === 0) {
			continue;
		}
		const targetSymbol = annotation.targetOccurrence !== undefined
			? candidates[annotation.targetOccurrence] ?? candidates[0]
			: candidates[0];
		const valueRaw = annotation.kind === 'DefaultMember' ? '0' : '-4';
		const alreadyMarked = (targetSymbol.attributes ?? []).some(
			(attr) =>
				(attr.name.toLowerCase() === 'vb_usermemid' || attr.name.toLowerCase() === 'vb_varusermemid') &&
				attr.valueRaw.trim() === valueRaw,
		);
		if (alreadyMarked) {
			continue;
		}
		targetSymbol.attributes = [
			...(targetSymbol.attributes ?? []),
			{
				name: 'VB_UserMemId',
				targetName: targetSymbol.name,
				valueRaw,
				nameSpan: targetSymbol.nameSpan,
				fullSpan: targetSymbol.nameSpan,
			},
		];
	}
}

function extractModuleDoc(source: string, module: ModuleNode): VbaDoc | undefined {
	const headerStart = leadingAttributeEnd(module);
	const headerDoc = extractModuleHeaderDoc(source, headerStart);
	if (headerDoc) {
		return headerDoc;
	}
	const firstNonAttribute = module.members.find(
		(member): member is Exclude<ModuleMember, AttributeNode> => member.kind !== 'Attribute',
	);
	// VBA has no source-level `Class Person` declaration. XLIDE treats a `'''`
	// block directly above the first Option directive as module/class docs.
	return firstNonAttribute?.kind === 'Option'
		? extractLeadingDoc(source, firstNonAttribute.span.start)
		: undefined;
}

function leadingAttributeEnd(module: ModuleNode): number {
	let end = module.span.start;
	for (const member of module.members) {
		if (member.kind !== 'Attribute') {
			break;
		}
		end = member.span.end;
	}
	return end;
}

/** Recursively collects local variable declarations inside a procedure body. */
function collectLocals(
	body: BodyNode[],
	moduleName: string,
	containerName: string,
	out: VbaSymbol[],
	activity: ConditionalActivityTracker | undefined,
): void {
	for (const node of body) {
		if (isInactiveSymbolNode(activity, node)) {
			continue;
		}
		if (node.kind === 'VariableGroup') {
			for (const decl of node.declarations) {
				out.push({
					name: decl.name,
					kind: node.isConst ? 'constant' : 'localVariable',
					nameSpan: decl.nameSpan ?? decl.span,
					fullSpan: decl.span,
					moduleName,
					containerName,
					visibility: toVisibility(node.modifier),
					asType: decl.asType,
					fixedLength: decl.fixedLength,
					defaultRaw: decl.defaultRaw,
					isArray: decl.isArray,
					isAutoInstantiated: decl.isNew,
					arrayBounds: decl.arrayBounds,
				});
			}
		} else if ('body' in node && Array.isArray(node.body)) {
			collectLocals(node.body, moduleName, containerName, out, activity);
		}
	}
}

interface SymbolParameter {
	name: string;
	nameSpan?: Span;
	span: Span;
	asType?: string;
	optional: boolean;
	paramArray: boolean;
	byVal: boolean;
	byRef: boolean;
	isArray: boolean;
	defaultRaw?: string;
}

function buildParameterSymbol(
	param: SymbolParameter,
	moduleName: string,
	containerName: string,
): VbaSymbol {
	return {
		name: param.name,
		kind: 'parameter',
		nameSpan: param.nameSpan ?? param.span,
		fullSpan: param.span,
		moduleName,
		containerName,
		asType: param.asType,
		optional: param.optional,
		paramArray: param.paramArray,
		byVal: param.byVal,
		byRef: param.byRef,
		isArray: param.isArray,
		defaultRaw: param.defaultRaw,
	};
}

/** Builds the symbol for one procedure, with parameter and local children. */
function buildProcedure(
	proc: ProcedureNode,
	moduleName: string,
	flat: VbaSymbol[],
	activity: ConditionalActivityTracker | undefined,
): VbaSymbol {
	const children: VbaSymbol[] = [];
	const header = liveProcedureHeader(proc, activity);
	const symbol: VbaSymbol = {
		name: proc.name,
		kind: procSymbolKind(proc.procKind),
		nameSpan: header.nameSpan ?? proc.span,
		fullSpan: proc.span,
		moduleName,
		visibility: procVisibility(header.modifiers),
		asType: header.returnType,
		isArray: procedureReturnIsArray(header.returnType),
		attributes: proc.attributes?.map(symbolAttribute),
		children,
	};

	for (const param of header.params) {
		const paramSymbol = buildParameterSymbol(param, moduleName, proc.name);
		children.push(paramSymbol);
		flat.push(paramSymbol);
	}

	const locals: VbaSymbol[] = [];
	collectLocals(proc.body, moduleName, proc.name, locals, activity);
	for (const local of locals) {
		children.push(local);
		flat.push(local);
	}

	return symbol;
}

/**
 * The header a build compiles: the first, unless it sits in an inactive `#If`
 * arm and the procedure restates it in a live one (issue #1751).
 */
function liveProcedureHeader(
	proc: ProcedureNode,
	activity: ConditionalActivityTracker | undefined,
): Pick<ProcedureNode, 'nameSpan' | 'modifiers' | 'params' | 'returnType'> {
	if (!activity || !proc.alternativeHeaders || !activity.isInactive(proc.nameSpan ?? { start: proc.span.start, end: proc.span.start })) {
		return proc;
	}
	return proc.alternativeHeaders.find((header) => !activity.isInactive(header.span)) ?? proc;
}

function procedureReturnIsArray(returnType: string | undefined): boolean {
	return /\(\s*\)\s*$/i.test(returnType ?? '');
}

/** Builds the symbol for one external Declare, with parameter children. */
function buildDeclare(
	declare: Extract<ModuleMember, { kind: 'Declare' }>,
	moduleName: string,
	flat: VbaSymbol[],
): VbaSymbol {
	const children: VbaSymbol[] = [];
	const symbol: VbaSymbol = {
		name: declare.name,
		kind: 'declare',
		nameSpan: declare.nameSpan ?? declare.span,
		fullSpan: declare.span,
		moduleName,
		visibility: toVisibility(declare.visibility),
		asType: declare.returnType,
		declareKind: declare.isFunction ? 'Function' : 'Sub',
		ptrSafe: declare.ptrSafe,
		libName: declare.libName,
		aliasName: declare.aliasName,
		children,
	};

	for (const param of declare.params) {
		const paramSymbol = buildParameterSymbol(param, moduleName, declare.name);
		children.push(paramSymbol);
		flat.push(paramSymbol);
	}

	return symbol;
}

/** Builds the symbol for one Event declaration, with parameter children. */
function buildEvent(
	event: EventNode,
	moduleName: string,
	flat: VbaSymbol[],
): VbaSymbol {
	const children: VbaSymbol[] = [];
	const symbol: VbaSymbol = {
		name: event.name,
		kind: 'event',
		nameSpan: event.nameSpan ?? event.span,
		fullSpan: event.span,
		moduleName,
		visibility: toVisibility(event.visibility),
		children,
	};

	for (const param of event.params) {
		const paramSymbol = buildParameterSymbol(param, moduleName, event.name);
		children.push(paramSymbol);
		flat.push(paramSymbol);
	}

	return symbol;
}

/** Builds the symbol for a Type ... End Type, with field children. */
function buildType(
	node: TypeNode,
	moduleName: string,
	flat: VbaSymbol[],
	activity?: ConditionalActivityTracker,
): VbaSymbol {
	const children: VbaSymbol[] = [];
	const symbol: VbaSymbol = {
		name: node.name,
		kind: 'type',
		nameSpan: node.nameSpan ?? node.span,
		fullSpan: node.span,
		moduleName,
		visibility: toVisibility(node.visibility),
		children,
	};
	for (const field of node.fields) {
		if (isInactiveSymbolNode(activity, field)) {
			continue;
		}
		const fieldSymbol: VbaSymbol = {
			name: field.name,
			kind: 'typeField',
			nameSpan: field.nameSpan ?? field.span,
			fullSpan: field.span,
			moduleName,
			containerName: node.name,
			asType: field.asType,
			fixedLength: field.fixedLength,
			...(field.isArray ? { isArray: true } : {}),
			...(field.arrayBounds ? { arrayBounds: field.arrayBounds } : {}),
		};
		children.push(fieldSymbol);
		flat.push(fieldSymbol);
	}
	return symbol;
}

/** Builds the symbol for an Enum ... End Enum, with member children. */
function buildEnum(
	node: EnumNode,
	moduleName: string,
	flat: VbaSymbol[],
	activity?: ConditionalActivityTracker,
): VbaSymbol {
	const children: VbaSymbol[] = [];
	const symbol: VbaSymbol = {
		name: node.name,
		kind: 'enum',
		nameSpan: node.nameSpan ?? node.span,
		fullSpan: node.span,
		moduleName,
		visibility: toVisibility(node.visibility),
		children,
	};
	for (const member of node.members) {
		if (isInactiveSymbolNode(activity, member)) {
			continue;
		}
		const memberSymbol: VbaSymbol = {
			name: member.name,
			kind: 'enumMember',
			nameSpan: member.nameSpan ?? member.span,
			fullSpan: member.span,
			moduleName,
			containerName: node.name,
			defaultRaw: member.valueRaw,
		};
		children.push(memberSymbol);
		flat.push(memberSymbol);
	}
	return symbol;
}

/** Adds module-level variable/const group declarations as flat + child symbols. */
function buildModuleVariables(
	group: VariableGroupNode,
	source: string,
	moduleName: string,
	rootChildren: VbaSymbol[],
	flat: VbaSymbol[],
): void {
	const doc = extractLeadingDoc(source, group.span.start);
	for (const decl of group.declarations) {
		const symbol: VbaSymbol = {
			name: decl.name,
			kind: group.isConst ? 'constant' : 'moduleVariable',
			nameSpan: decl.nameSpan ?? decl.span,
			fullSpan: decl.span,
			moduleName,
			visibility: toVisibility(group.modifier),
			asType: decl.asType,
			fixedLength: decl.fixedLength,
			defaultRaw: decl.defaultRaw,
			isArray: decl.isArray,
			isAutoInstantiated: decl.isNew,
			arrayBounds: decl.arrayBounds,
			doc,
		};
		rootChildren.push(symbol);
		flat.push(symbol);
	}
}

/**
 * Builds the {@link ModuleSymbols} view of a module from its source text.
 *
 * @param moduleName VB component name (used as the module symbol name and as the
 *   owner of every contained symbol).
 * @param moduleKind Workbook-project role of the module (standard/class/etc.).
 * @param source Full VBA source of the module.
 */
export function buildModuleSymbols(
	moduleName: string,
	moduleKind: ModuleSymbolKind,
	source: string,
	options: BuildModuleSymbolsOptions = {},
): ModuleSymbols {
	const module: ModuleNode = options.parsedModule ?? parseModule(source);
	const activity = createConditionalActivityTracker(module, options.conditionalCompilation);
	const rootChildren: VbaSymbol[] = [];
	const flat: VbaSymbol[] = [];
	const moduleAttributes: VbaSymbolAttribute[] = [];
	const memberAttributes: VbaSymbolAttribute[] = [];

	for (const member of module.members) {
		if (isInactiveSymbolNode(activity, member)) {
			continue;
		}
		switch (member.kind) {
			case 'Attribute': {
				const attr = symbolAttribute(member);
				if (attr.targetName) {
					memberAttributes.push(attr);
				} else {
					moduleAttributes.push(attr);
				}
				break;
			}
			case 'Procedure': {
				const proc = buildProcedure(member, moduleName, flat, activity);
				proc.doc = extractLeadingDoc(source, member.span.start);
				rootChildren.push(proc);
				flat.push(proc);
				break;
			}
			case 'Type': {
				const type = buildType(member, moduleName, flat, activity);
				type.doc = extractLeadingDoc(source, member.span.start);
				rootChildren.push(type);
				flat.push(type);
				break;
			}
			case 'Enum': {
				const en = buildEnum(member, moduleName, flat, activity);
				en.doc = extractLeadingDoc(source, member.span.start);
				rootChildren.push(en);
				flat.push(en);
				break;
			}
			case 'VariableGroup': {
				buildModuleVariables(member, source, moduleName, rootChildren, flat);
				break;
			}
			case 'Declare': {
				const symbol = buildDeclare(member, moduleName, flat);
				symbol.doc = extractLeadingDoc(source, member.span.start);
				rootChildren.push(symbol);
				flat.push(symbol);
				break;
			}
			case 'Event': {
				const symbol = buildEvent(member, moduleName, flat);
				symbol.doc = extractLeadingDoc(source, member.span.start);
				rootChildren.push(symbol);
				flat.push(symbol);
				break;
			}
			default:
				break;
		}
	}

	attachMemberAttributes(rootChildren, memberAttributes);
	attachAnnotationAttributes(source, rootChildren);

	const moduleSymbolKind: VbaSymbolKind = 'module';
	const root: VbaSymbol = {
		name: moduleName,
		kind: moduleSymbolKind,
		nameSpan: { start: module.span.start, end: module.span.start },
		fullSpan: module.span,
		moduleName,
		children: rootChildren,
		doc: extractModuleDoc(source, module),
		attributes: moduleAttributes,
	};

	const defTypes = moduleDefTypes(source, activity);
	const implicitLocals = defTypes.size > 0 && !/^[ \t]*Option[ \t]+Explicit\b/im.test(source)
		? moduleImplicitLocals(source, module, rootChildren)
		: undefined;
	return {
		moduleName, moduleKind, root, all: flat,
		...(defTypes.size > 0 ? { defTypes } : {}),
		...(implicitLocals && implicitLocals.size > 0 ? { implicitLocals } : {}),
	};
}

/**
 * The names each procedure assigns, `i = 40000` or `For i = 1 To 3`, that
 * nothing in the procedure or the module declares: with no Option Explicit
 * VBA makes each a local, and a DefType line types it (issue #285).
 */
function moduleImplicitLocals(source: string, module: ModuleNode, rootChildren: readonly VbaSymbol[]): Map<number, Set<string>> {
	const moduleNames = new Set(rootChildren.map((symbol) => symbol.name.toLowerCase()));
	const byNameStart = new Map<number, VbaSymbol>();
	for (const symbol of rootChildren) {
		// Preserve the first-match contract of the previous Array.find.
		if (!byNameStart.has(symbol.nameSpan.start)) {
			byNameStart.set(symbol.nameSpan.start, symbol);
		}
	}
	const out = new Map<number, Set<string>>();
	for (const member of module.members) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		const declared = new Set([member.name, ...member.params.map((param) => param.name)].map((name) => name.toLowerCase()));
		const symbol = byNameStart.get((member.nameSpan ?? member.span).start);
		for (const child of symbol?.children ?? []) {
			declared.add(child.name.toLowerCase());
		}
		const names = new Set<string>();
		const text = source.slice(member.span.start, member.span.end);
		for (const match of text.matchAll(/^[ \t]*(?:\d+[ \t]+)?(?:Let[ \t]+|For[ \t]+)?([A-Za-z]\w*)[ \t]*=(?!=)/gim)) {
			const lower = match[1].toLowerCase();
			if (!declared.has(lower) && !moduleNames.has(lower) && !/^(let|set|for|if|elseif|while|until|case|call|dim|redim|static|const|private|public|global|end|exit|on|resume|mid|lset|rset)$/.test(lower)) {
				names.add(lower);
			}
		}
		if (names.size > 0) {
			out.set(member.span.start, names);
		}
	}
	return out;
}

const DEF_TYPE_NAMES: Readonly<Record<string, string>> = {
	bool: 'Boolean', byte: 'Byte', int: 'Integer', lng: 'Long', lnglng: 'LongLong', lngptr: 'LongPtr', cur: 'Currency',
	sng: 'Single', dbl: 'Double', dec: 'Decimal', date: 'Date', str: 'String', obj: 'Object', var: 'Variant',
};

const DEF_TYPES_CACHE_MAX = 8;
const defTypesCache: { source: string; types: ReadonlyMap<string, string> }[] = [];

/**
 * The type each first letter gives a name declared with no type, from the
 * module's DefType lines: `DefInt A-Z`, `DefStr S, T-U` (MS-VBAL 5.2.2;
 * issue #285, measured in Excel 16.0).
 */
function moduleDefTypes(source: string, activity?: ConditionalActivityTracker): Map<string, string> {
	if (!activity) {
		const index = defTypesCache.findIndex(entry => entry.source === source);
		if (index >= 0) {
			const [entry] = defTypesCache.splice(index, 1);
			entry.source = source;
			defTypesCache.unshift(entry);
			// Each symbol projection still owns its public map. Cached facts must
			// not change if a consumer casts its ReadonlyMap and mutates it.
			return new Map(entry.types);
		}
	}
	const out = new Map<string, string>();
	for (const match of source.matchAll(/^[ \t]*Def(Bool|Byte|Int|LngLng|LngPtr|Lng|Cur|Sng|Dbl|Dec|Date|Str|Obj|Var)[ \t]+([A-Za-z][A-Za-z \t,-]*)/gim)) {
		if (activity && match.index !== undefined && activity.isInactive({ start: match.index, end: match.index + match[0].length })) {
			continue;
		}
		const type = DEF_TYPE_NAMES[match[1].toLowerCase()];
		for (const range of match[2].split(',')) {
			const ends = /^\s*([A-Za-z])\s*(?:-\s*([A-Za-z]))?\s*$/.exec(range);
			if (!ends) {
				continue;
			}
			const from = ends[1].toLowerCase().charCodeAt(0);
			const to = (ends[2] ?? ends[1]).toLowerCase().charCodeAt(0);
			for (let code = from; code <= to; code++) {
				out.set(String.fromCharCode(code), type);
			}
		}
	}
	if (!activity) {
		defTypesCache.unshift({ source, types: out });
		if (defTypesCache.length > DEF_TYPES_CACHE_MAX) { defTypesCache.pop(); }
	}
	return new Map(out);
}
