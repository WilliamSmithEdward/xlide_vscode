import { parseVbaIntegerLiteral } from '../constants/integerConstantExpression';
import {
	isProcedureKind,
	type ModuleSymbols,
	type VbaProjectClassMember,
	type VbaProjectClassMemberDefinition,
	type VbaProjectClassMembers,
	type VbaProjectTypeName,
	type VbaSymbol,
	type VbaSymbolAttribute,
	formatProcedureParamLabel,
	procedureSignatureLabel,
	procedureParamsFromSymbol,
	procedureSignatureFromSymbol,
} from './symbolModel';
import type { EventHandlerDocumentType } from '../completion/eventHandlers';
import type { classMemberValues } from './classMemberFacts';
import {
	isEnumMemberExported,
	isExported,
	isTypeExported,
	moduleKindAsTypeName,
	projectTypeKind,
} from './projectSymbolHelpers';

/**
 * A control on a UserForm, as the designer stores it: its name and type
 * ("MSForms.ListBox"), and what the designer knows of its contents where
 * the native reader got it (issue #315). Absent facts are unknown.
 */
export interface FormControlInfo {
	name: string;
	type: string;
	/** Host event-source class when it differs from `type` (e.g. Access report sections). */
	eventClass?: string;
	/** A MultiPage's page names, in page order. */
	pages?: readonly string[];
	/** A ListBox or ComboBox with no RowSource: its list starts empty. */
	listStartsEmpty?: boolean;
}

export interface ObjectModuleSurfaceInput {
	mod: ModuleSymbols;
	kind: 'class' | 'document' | 'userform';
	classValues?: ReturnType<typeof classMemberValues>;
	sheetControls: boolean;
	implicitMembers: readonly FormControlInfo[];
	implicitMembersKnown: boolean;
	implementsList: string[];
	designerClass?: string;
	documentType?: EventHandlerDocumentType;
	predeclaredId: boolean | undefined;
}

/** Builds one class, document, or form module's member surface from its symbols and metadata. */
export function buildObjectModuleSurface(input: ObjectModuleSurfaceInput): VbaProjectClassMembers {
	const { mod, kind, classValues, sheetControls, implicitMembers, implicitMembersKnown, implementsList, designerClass, documentType, predeclaredId } = input;
	const members = visibleObjectMembers(mod);
	if (kind === 'class' && classValues) {
		for (const member of members) {
			const value = classValues.get(member.name.toLowerCase());
			if (value) {
				member.knownValue = value;
			}
		}
	}
	if (kind === 'userform' || sheetControls) {
		// A form's controls are members of the form, declared by the
		// designer rather than by code, so a qualified reference from
		// another module (`EntryForm.NameBox`) must find them on the
		// form's type - not only inside its own code-behind (#22).
		const own = new Set(members.map((member) => member.name.toLowerCase()));
		for (const control of implicitMembers) {
			if (own.has(control.name.toLowerCase())) {
				continue;
			}
			members.push({
				name: control.name,
				kind: 'property',
				returns: control.type,
				moduleName: mod.moduleName,
			});
		}
	}
	return {
		name: mod.moduleName,
		kind,
		moduleName: mod.moduleName,
		implements: implementsList,
		doc: mod.root.doc,
		// Classes are source-exhaustive. A form is exhaustive when
		// its control list is authoritative (issue #26): with the
		// controls and code-behind here and the UserForm base
		// merged at resolution, the surface proves absence the
		// same way the VBE's compiler does. That holds for an Access
		// form or report too, whose list is its TypeInfo stream's,
		// record-source fields included (issue #206). A worksheet is
		// too when the workbook supplied its class and its ActiveX
		// controls (issue #225); other document modules stay
		// non-exhaustive: their host base carries more
		// than any list here.
		exhaustive: kind === 'class'
			|| (kind === 'userform' && implicitMembersKnown)
			|| sheetControls,
		...(designerClass !== undefined ? { designerClass } : {}),
		...(documentType !== undefined ? { documentType } : {}),
		// Documents and forms always have one; only a class module
		// has to be asked (issue #47).
		predeclaredId: kind === 'class' ? predeclaredId : true,
		members,
		privateMembers: projectMemberCandidateSymbols(mod, false)
			.filter((symbol) => !isVisibleProjectObjectMember(symbol, mod) && projectObjectMemberKind(symbol) !== undefined)
			.map((symbol) => symbol.name),
	};
}

function isVisibleProjectObjectMember(symbol: VbaSymbol, mod: ModuleSymbols): boolean {
	if (isProcedureKind(symbol.kind)) {
		return symbol.visibility !== 'Private';
	}
	if (symbol.kind === 'event') {
		return symbol.visibility !== 'Private';
	}
	if (symbol.kind === 'moduleVariable') {
		return symbol.visibility === 'Public' || symbol.visibility === 'Global';
	}
	if (symbol.kind === 'enum') {
		return isTypeExported(symbol);
	}
	if (symbol.kind === 'enumMember') {
		const container = enumContainerForMember(mod, symbol);
		return container ? isEnumMemberExported(container, mod.moduleKind) : false;
	}
	return false;
}

function isVisibleStandardModuleMember(
	symbol: VbaSymbol,
	mod: ModuleSymbols,
	sameModule: boolean,
): boolean {
	if (!projectObjectMemberKind(symbol)) {
		return false;
	}
	if (sameModule) {
		return true;
	}
	if (symbol.kind === 'enum') {
		return isTypeExported(symbol);
	}
	if (symbol.kind === 'enumMember') {
		const container = enumContainerForMember(mod, symbol);
		return container ? isEnumMemberExported(container, mod.moduleKind) : false;
	}
	return isExported(symbol, mod.moduleKind);
}

function projectObjectMemberKind(symbol: VbaSymbol): VbaProjectClassMember['kind'] | undefined {
	switch (symbol.kind) {
		case 'sub':
		case 'function':
		case 'declare':
			return 'method';
		case 'event':
			return 'event';
		case 'propertyGet':
		case 'propertyLet':
		case 'propertySet':
		case 'moduleVariable':
		case 'constant':
		case 'enum':
		case 'enumMember':
			return 'property';
		default:
			return undefined;
	}
}

function projectObjectMemberWritable(symbol: VbaSymbol): boolean | undefined {
	switch (symbol.kind) {
		case 'propertyLet':
		case 'propertySet':
		case 'moduleVariable':
			return true;
		case 'propertyGet':
		case 'constant':
		case 'enum':
		case 'enumMember':
			return false;
		default:
			return undefined;
	}
}

function projectObjectMemberParameters(symbol: VbaSymbol, mod: ModuleSymbols) {
	return procedureParamsFromSymbol(symbol, {includePassing:true}).map(param => ({...param,
		type:param.type ?? mod.defTypes?.get(param.name[0]?.toLowerCase())}));
}

function projectObjectMemberWriteType(symbol: VbaSymbol, mod: ModuleSymbols): string | undefined {
	switch (symbol.kind) {
		case 'propertyLet':
		case 'propertySet': {
			const value = lastParameter(symbol);
			return value?.asType ?? (value ? mod.defTypes?.get(value.name[0]?.toLowerCase()) : undefined);
		}
		case 'moduleVariable':
			return symbol.asType ?? mod.defTypes?.get(symbol.name[0]?.toLowerCase());
		default:
			return undefined;
	}
}

function enumContainerForMember(
	mod: ModuleSymbols,
	member: VbaSymbol,
): VbaSymbol | undefined {
	const lower = member.containerName?.toLowerCase();
	if (!lower) {
		return undefined;
	}
	return (mod.root.children ?? []).find(
		(symbol) => symbol.kind === 'enum' && symbol.name.toLowerCase() === lower,
	);
}

function projectObjectMemberReturnType(symbol: VbaSymbol, mod: ModuleSymbols): string | undefined {
	if (symbol.kind === 'enumMember') {
		return symbol.containerName;
	}
	return symbol.asType ?? (['function', 'propertyGet', 'moduleVariable'].includes(symbol.kind) ? mod.defTypes?.get(symbol.name[0]?.toLowerCase()) : undefined);
}

function projectObjectMemberDefinition(symbol: VbaSymbol): VbaProjectClassMemberDefinition {
	return {
		moduleName: symbol.moduleName,
		nameSpan: symbol.nameSpan,
		fullSpan: symbol.fullSpan,
	};
}

/**
 * OLE Automation DISPID for a type's default member (the `[default]` member,
 * DISPID_VALUE). VBE exports it as `Attribute X.VB_UserMemId = 0`; parse the
 * value numerically rather than by string match so non-canonical forms like
 * `&H0` resolve deterministically, while `-4` (DISPID_NEWENUM, the `_NewEnum`
 * enumerator) correctly stays non-default. A Public field is marked with
 * `VB_VarUserMemId`, which the VBE honours the same way (issue #256).
 */
const DISPID_VALUE = 0;
const DISPID_NEWENUM = -4;

function parseSignedDispid(raw: string): number | undefined {
	const trimmed = raw.trim();
	if (trimmed.startsWith('-')) {
		const magnitude = parseVbaIntegerLiteral(trimmed.slice(1));
		return magnitude === undefined ? undefined : -magnitude;
	}
	return parseVbaIntegerLiteral(trimmed);
}

function isUserMemIdAttribute(attr: VbaSymbolAttribute): boolean {
	const lower = attr.name.toLowerCase();
	return lower === 'vb_usermemid' || lower === 'vb_varusermemid';
}

function isDefaultMemberAttribute(attr: VbaSymbolAttribute): boolean {
	return isUserMemIdAttribute(attr) && parseSignedDispid(attr.valueRaw) === DISPID_VALUE;
}

function isEnumeratorMemberAttribute(attr: VbaSymbolAttribute): boolean {
	return isUserMemIdAttribute(attr) && parseSignedDispid(attr.valueRaw) === DISPID_NEWENUM;
}

export function isDefaultProjectObjectMember(symbol: VbaSymbol): boolean {
	return (symbol.attributes ?? []).some(isDefaultMemberAttribute);
}

function isEnumeratorProjectObjectMember(symbol: VbaSymbol): boolean {
	return (symbol.attributes ?? []).some(isEnumeratorMemberAttribute);
}

function mergeMemberAttributes(
	existing: readonly VbaSymbolAttribute[] | undefined,
	incoming: readonly VbaSymbolAttribute[] | undefined,
): VbaSymbolAttribute[] | undefined {
	if (!incoming || incoming.length === 0) {
		return existing ? [...existing] : undefined;
	}
	const out = [...(existing ?? [])];
	const seen = new Set(out.map((attr) => `${attr.fullSpan.start}:${attr.fullSpan.end}`));
	for (const attr of incoming) {
		const key = `${attr.fullSpan.start}:${attr.fullSpan.end}`;
		if (seen.has(key)) {
			continue;
		}
		seen.add(key);
		out.push(attr);
	}
	return out;
}

function lastParameter(symbol: VbaSymbol): VbaSymbol | undefined {
	const params = (symbol.children ?? []).filter((child) => child.kind === 'parameter');
	return params[params.length - 1];
}

/** The procedure kind a member symbol is, for its recorded parameters (issue #291). */
function memberProcedureKind(symbol: VbaSymbol): 'sub' | 'function' | 'propertyGet' | 'propertyLet' | 'propertySet' | undefined {
	return symbol.kind === 'sub' || symbol.kind === 'function' || symbol.kind === 'propertyGet' || symbol.kind === 'propertyLet' || symbol.kind === 'propertySet'
		? symbol.kind
		: undefined;
}

function projectObjectMemberSignature(symbol: VbaSymbol): string | undefined {
	const procedure = procedureSignatureFromSymbol(symbol);
	if (procedure) {
		return procedureSignatureLabel(procedure);
	}
	if (symbol.kind === 'event') {
		// A handler must pass each parameter as the event does (issue #220),
		// so the event's label says ByVal and ByRef.
		const params = procedureParamsFromSymbol(symbol, { includePassing: true })
			.map((param) => formatProcedureParamLabel(param, { includePassing: true }))
			.join(', ');
		return `${symbol.name}(${params})`;
	}
	if (symbol.kind !== 'propertyGet') {
		return undefined;
	}
	const params = procedureParamsFromSymbol(symbol)
		.map((param) => formatProcedureParamLabel(param))
		.join(', ');
	const returns = symbol.asType ? ` As ${symbol.asType}` : '';
	return `${symbol.name}(${params})${returns}`;
}

function projectMemberCandidateSymbols(
	mod: ModuleSymbols,
	includeEnumMembers: boolean,
): VbaSymbol[] {
	const out: VbaSymbol[] = [];
	for (const symbol of mod.root.children ?? []) {
		out.push(symbol);
		if (includeEnumMembers && symbol.kind === 'enum') {
			out.push(...(symbol.children ?? []));
		}
	}
	return out;
}

function userTypeFieldSignature(symbol: VbaSymbol): string {
	const fixedLength = symbol.fixedLength ? ` * ${symbol.fixedLength}` : '';
	const as = symbol.asType ? ` As ${symbol.asType}${fixedLength}` : '';
	return `${symbol.name}${as}`;
}

/** One module's part of `visibleTypeNames`. */
export function moduleTypeNames(mod: ModuleSymbols, sameModule: boolean): VbaProjectTypeName[] {
	const out: VbaProjectTypeName[] = [];
	const moduleTypeKind = moduleKindAsTypeName(mod.moduleKind);
	if (moduleTypeKind) {
		out.push({
			name: mod.moduleName,
			kind: moduleTypeKind,
			moduleName: mod.moduleName,
			nameSpan: mod.root.nameSpan,
			fullSpan: mod.root.fullSpan,
			doc: mod.root.doc,
		});
	}
	for (const symbol of mod.root.children ?? []) {
		const kind = projectTypeKind(symbol);
		if (!kind) {
			continue;
		}
		if (!sameModule && !isTypeExported(symbol)) {
			continue;
		}
		out.push({
			name: symbol.name,
			kind,
			moduleName: mod.moduleName,
			nameSpan: symbol.nameSpan,
			fullSpan: symbol.fullSpan,
			visibility: symbol.visibility,
			doc: symbol.doc,
		});
	}
	return out;
}

function visibleObjectMembers(mod: ModuleSymbols): VbaProjectClassMember[] {
	return visibleProjectMembers(
		mod,
		(symbol) => isVisibleProjectObjectMember(symbol, mod),
		{ includeEnumMembers: true },
	);
}

export function visibleStandardModuleMembers(
	mod: ModuleSymbols,
	sameModule: boolean,
): VbaProjectClassMember[] {
	return visibleProjectMembers(
		mod,
		(symbol) => isVisibleStandardModuleMember(symbol, mod, sameModule),
		{ includeEnumMembers: true },
	);
}

function visibleProjectMembers(
	mod: ModuleSymbols,
	isVisible: (symbol: VbaSymbol) => boolean,
	options: { includeEnumMembers?: boolean } = {},
): VbaProjectClassMember[] {
	const byName = new Map<string, VbaProjectClassMember>();
	for (const symbol of projectMemberCandidateSymbols(mod, options.includeEnumMembers === true)) {
		if (!isVisible(symbol)) {
			continue;
		}
		const kind = projectObjectMemberKind(symbol);
		if (!kind) {
			continue;
		}
		const key = symbol.name.toLowerCase();
		const existing = byName.get(key);
		if (existing) {
			const returns = projectObjectMemberReturnType(symbol, mod);
			if (!existing.returns && returns) {
				existing.returns = returns;
			}
			const writable = projectObjectMemberWritable(symbol);
			if (writable === true) {
				existing.writable = true;
			} else if (existing.writable === undefined && writable === false) {
				existing.writable = false;
			}
			if (!existing.writeType) {
				existing.writeType = projectObjectMemberWriteType(symbol, mod);
			}
			if ((symbol.kind === 'propertyLet' || symbol.kind === 'propertySet') && lastParameter(symbol)?.isArray) { existing.writeIsArray = true; }
			if (!existing.signature) {
				existing.signature = projectObjectMemberSignature(symbol);
			}
			if (!existing.doc && symbol.doc) {
				existing.doc = symbol.doc;
			}
			if (isDefaultProjectObjectMember(symbol)) {
				existing.defaultMember = true;
			}
			if (isEnumeratorProjectObjectMember(symbol)) {
				existing.enumerator = true;
			}
			if (symbol.kind === 'propertyLet') {
				existing.letAccessor = true;
			} else if (symbol.kind === 'propertySet') {
				existing.setAccessor = true;
			}
			const procedureKind = memberProcedureKind(symbol);
			if (procedureKind) {
				existing.procedureParams = { ...existing.procedureParams, [procedureKind]: projectObjectMemberParameters(symbol, mod) };
			}
			existing.attributes = mergeMemberAttributes(existing.attributes, symbol.attributes);
			existing.definitions = [
				...(existing.definitions ?? []),
				projectObjectMemberDefinition(symbol),
			];
			continue;
		}
		byName.set(key, {
			name: symbol.name,
			kind,
			...(symbol.kind === 'constant' || symbol.kind === 'enum' || symbol.kind === 'enumMember'
				? { symbolKind: symbol.kind }
				: {}),
			returns: projectObjectMemberReturnType(symbol, mod),
			signature: projectObjectMemberSignature(symbol),
			writable: projectObjectMemberWritable(symbol),
			writeType: projectObjectMemberWriteType(symbol, mod),
			...(symbol.kind === 'moduleVariable' && symbol.isArray ? {isArray:true} : {}),
			...((symbol.kind === 'propertyLet' || symbol.kind === 'propertySet') && lastParameter(symbol)?.isArray ? { writeIsArray: true } : {}),
			moduleName: mod.moduleName,
			visibility: symbol.visibility,
			doc: symbol.doc,
			definitions: [projectObjectMemberDefinition(symbol)],
			defaultMember: isDefaultProjectObjectMember(symbol) || undefined,
			enumerator: isEnumeratorProjectObjectMember(symbol) || undefined,
			...(symbol.kind === 'propertyLet' ? { letAccessor: true } : {}),
			...(symbol.kind === 'propertySet' ? { setAccessor: true } : {}),
			...(symbol.kind === 'sub' ? { sub: true } : {}),
			...(memberProcedureKind(symbol) ? { procedureParams: { [memberProcedureKind(symbol)!]: projectObjectMemberParameters(symbol, mod) } } : {}),
			...(symbol.kind === 'event' ? { eventParams: projectObjectMemberParameters(symbol, mod) } : {}),
			attributes: mergeMemberAttributes(undefined, symbol.attributes),
		});
	}
	return [...byName.values()];
}

export function moduleUserTypeMembers(mod: ModuleSymbols, sameModule: boolean): VbaProjectClassMembers[] {
	const part: VbaProjectClassMembers[] = [];
	for (const symbol of mod.root.children ?? []) {
		if (symbol.kind !== 'type') {
			continue;
		}
		if (!sameModule && !isTypeExported(symbol)) {
			continue;
		}
		part.push({
			name: symbol.name,
			kind: 'userType',
			moduleName: mod.moduleName,
			doc: symbol.doc,
			exhaustive: true,
			members: userTypeFieldMembers(symbol),
		});
	}
	return part;
}

export function moduleEnumMembers(mod: ModuleSymbols, sameModule: boolean): VbaProjectClassMembers[] {
	const part: VbaProjectClassMembers[] = [];
	for (const symbol of mod.root.children ?? []) {
		if (symbol.kind !== 'enum') {
			continue;
		}
		if (!sameModule && !isTypeExported(symbol)) {
			continue;
		}
		part.push({
			name: symbol.name,
			kind: 'enum',
			moduleName: mod.moduleName,
			doc: symbol.doc,
			exhaustive: true,
			members: enumConstantMembers(symbol),
		});
	}
	return part;
}

function enumConstantMembers(symbol: VbaSymbol): VbaProjectClassMember[] {
	return (symbol.children ?? [])
		.filter((member) => member.kind === 'enumMember')
		.map((member) => ({
			name: member.name,
			kind: 'property' as const,
			returns: symbol.name,
			signature: `${symbol.name}.${member.name} As ${symbol.name}`,
			writable: false,
			moduleName: member.moduleName,
			doc: member.doc,
			definitions: [projectObjectMemberDefinition(member)],
		}));
}

function userTypeFieldMembers(symbol: VbaSymbol): VbaProjectClassMember[] {
	return (symbol.children ?? [])
		.filter((field) => field.kind === 'typeField')
		.map((field) => ({
			name: field.name,
			kind: 'property' as const,
			returns: field.asType,
			signature: userTypeFieldSignature(field),
			writable: true,
			writeType: field.asType,
			...(field.isArray ? { isArray: true } : {}),
			moduleName: field.moduleName,
			doc: field.doc,
			definitions: [projectObjectMemberDefinition(field)],
		}));
}
