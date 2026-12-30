import {
	MSFORMS_CONTROL_CLASS_NAMES,
	MSFORMS_REFERENCE_MEMBERS,
	type MsFormsMember,
} from '../host/msformsReferenceMembers';
import { VBA_USERFORM_EXTENDER_MEMBERS, VBA_USERFORM_TYPE } from '../host/userFormExtenderMembers';
import type {
	HostMember,
	HostMemberKind,
	HostObjectModel,
} from '../host/excelObjectModel';
import {
	getHostMembers,
	getHostEnumMembers,
	getHostType,
	resolveHostMemberSignature,
	resolveHostAlias,
	resolveHostEnum,
	bareTypeName,
} from '../host/hostModel';
import { derivedConstantDoc, derivedMemberDoc } from '../host/hostMemberDocs';
import { hostTypeResolvesWhenCompiling } from '../host/typeExtensibility';
import { HOST_DEFAULT_MEMBERS } from '../host/hostDefaultMembers';
import {
	resolveRuntimeClassType,
	resolveRuntimeObjectType,
	resolveVbaLibraryQualifier,
	resolveRuntimeFunction,
} from '../runtime/vbaRuntime';
import { hasDocContent, renderDocMarkdown } from '../docs/docModel';
import {
	isAccessDesignerClass,
	type VbaProjectClassMember,
	type VbaProjectClassMembers,
} from '../symbols/symbolModel';
import { projectSymbolsNamed } from '../symbols/nameResolution';
import {
	declaredTypeNames,
	referencedProjectNames,
	referencedProjectReached,
	type ReferencedObjectMember,
	type ReferencedProjectModule,
	type ReferencedProjectSurface,
} from '../symbols/referencedProjects';
import {
	COMBINED_TYPE_PREFIX,
	HOST_ENUM_PREFIX,
	HOST_LIBRARY_PREFIX,
	PROJECT_TYPE_PREFIX,
	REFERENCED_CLASS_PREFIX,
	REFERENCED_MODULE_PREFIX,
	REFERENCED_PROJECT_PREFIX,
	UNION_TYPE_PREFIX,
	VBA_LIBRARY_PREFIX,
	combinedTypeKey,
	isExplicitElementAccessor,
	isReferencedKey,
	memberTakesOwnArguments,
	parseCombinedTypeKey,
	parseUnionTypeKey,
	projectClassMembersByName,
	projectMemberNamed,
	projectTypeKey,
	simpleTypeName,
	typeKeyFor,
	type CompletionMemberSource,
	type MemberCompletion,
	type MemberCompletionContext,
	type MemberSurface,
	type ReceiverChainSegment,
	type ResolvedMemberReturn,
} from './memberAccessTypes';
import {
	hostLibraryMemberSurface,
	vbaFunctionModuleSurface,
	vbaRootMemberSurface,
} from './libraryMemberSurfaces';

/**
 * The host types a receiver key denotes, for deciding whether a member came
 * from a host library at all.
 *
 * A document module's code name resolves to a COMBINED key - the module's own
 * source surface joined to `Excel.Worksheet` - and the surface built from one
 * is owned by the project name. Reading the owner alone therefore said "not a
 * host type" and `Sheet1.Calculate` stopped painting beside `Me.Calculate`,
 * which is the pair issue #31 exists to keep identical (issue #44).
 */
export function hostReceiverTypesOf(receiverType: string): string[] {
	const union = parseUnionTypeKey(receiverType);
	if (union) {
		return union.flatMap((item) => hostReceiverTypesOf(item));
	}
	const combined = parseCombinedTypeKey(receiverType);
	if (combined) {
		return [combined.hostType];
	}
	return receiverType.startsWith(PROJECT_TYPE_PREFIX) ? [] : [receiverType];
}

export function completionFromSurfaceMember(
	currentType: string,
	surface: MemberSurface,
	mem: CompletionMemberSource,
	ctx: MemberCompletionContext,
): MemberCompletion {
	// A host member the reference never described still gets a tooltip, composed
	// from what the type library declares and marked `derived`.
	const doc = mem.doc?.summary
		? mem.doc
		: (getHostType(surface.owner, ctx.model)
			? derivedMemberDoc(mem, surface.owner) ?? mem.doc
			: mem.doc);
	return {
		name: mem.name,
		kind: mem.kind,
		returns: mem.returns,
		// A pure project surface already selected the first project member.
		// Its absent signature stays absent; rescanning cannot add one.
		signature: mem.signature ?? (currentType.startsWith(PROJECT_TYPE_PREFIX) ? undefined : signatureForMember(currentType, mem.name, ctx)),
		declaredType: mem.declaredType,
		access: mem.access,
		writable: mem.writable,
		writeType: mem.writeType,
		...(mem.writeIsArray ? { writeIsArray: true } : {}),
		...(mem.isArray ? { isArray: true } : {}),
		owner: surface.owner,
		surfaceExhaustive: surface.exhaustive,
		documentation: hasDocContent(doc)
			? renderDocMarkdown(doc)
			: undefined,
		doc,
		definitions: mem.definitions,
		defaultMember: mem.defaultMember,
		...(mem.enumerator ? { enumerator: true } : {}),
		letAccessor: mem.letAccessor,
		sub: mem.sub,
		setAccessor: mem.setAccessor,
		...(letParamsOf(mem) !== undefined ? { letParamCount: letParamsOf(mem) } : {}),
		...((mem as { knownValue?: MemberCompletion['knownValue'] }).knownValue ? { knownValue: (mem as { knownValue?: MemberCompletion['knownValue'] }).knownValue } : {}),
		...((mem as VbaProjectClassMember).procedureParams ? {procedureParams: (mem as VbaProjectClassMember).procedureParams} : {}),
		...(mem.symbolKind ? { symbolKind: mem.symbolKind } : {}),
		attributes: mem.attributes,
	};
}

/** How many parameters a project property's Let declares, if the member says. */
function letParamsOf(mem: object): number | undefined {
	return (mem as { procedureParams?: { propertyLet?: readonly unknown[] } }).procedureParams?.propertyLet?.length;
}

function signatureForMember(
	typeName: string,
	memberName: string,
	ctx: MemberCompletionContext,
): string | undefined {
	const union = parseUnionTypeKey(typeName);
	if (union) {
		const signatures = union
			.map((type) => signatureForMember(type, memberName, ctx))
			.filter((signature): signature is string => Boolean(signature));
		const distinct = new Set(signatures);
		return distinct.size === 1 ? signatures[0] : undefined;
	}
	const combined = parseCombinedTypeKey(typeName);
	if (combined) {
		return (
			projectMemberSignature(combined.projectKey, memberName, ctx) ??
			resolveHostMemberSignature(combined.hostType, memberName, ctx.model)
		);
	}
	if (typeName.startsWith(PROJECT_TYPE_PREFIX)) {
		return projectMemberSignature(
			typeName.slice(PROJECT_TYPE_PREFIX.length),
			memberName,
			ctx,
		);
	}
	const runtimeObject = resolveRuntimeObjectType(typeName);
	if (runtimeObject) {
		return runtimeObject.members.find(
			(member) => member.name.toLowerCase() === memberName.toLowerCase(),
		)?.signature;
	}
	return resolveHostMemberSignature(typeName, memberName, ctx.model);
}

function projectMemberSignature(
	projectKey: string,
	memberName: string,
	ctx: MemberCompletionContext,
): string | undefined {
	const projectType = projectClassMembersByName(ctx).get(projectKey);
	return projectType ? projectMemberNamed(projectType, memberName, ctx)?.signature : undefined;
}

export function memberSurfaceForType(
	typeName: string,
	ctx: MemberCompletionContext,
): MemberSurface | undefined {
	const cache = ctx.memberSurfaceCache;
	if (!cache) {
		return computeMemberSurfaceForType(typeName, ctx);
	}
	if (cache.has(typeName)) {
		return cache.get(typeName);
	}
	const surface = computeMemberSurfaceForType(typeName, ctx);
	cache.set(typeName, surface);
	return surface;
}

function computeMemberSurfaceForType(
	typeName: string,
	ctx: MemberCompletionContext,
): MemberSurface | undefined {
	const union = parseUnionTypeKey(typeName);
	if (union) {
		const surfaces = union
			.map((item) => memberSurfaceForType(item, ctx))
			.filter((item): item is MemberSurface => Boolean(item));
		if (surfaces.length === 0) {
			return undefined;
		}
		return {
			owner: union.map(bareTypeName).join(' | '),
			members: mergeCompletionMembers(...surfaces.map((surface) => surface.members)),
			// A union is what the library declares Object - ActiveSheet, a
			// Sheets item - so VBA binds its members when it runs and a name on
			// none of the parts is not a compile error (issue #114:
			// `ActiveSheet.asdf` compiles). Never exhaustive.
			exhaustive: false,
		};
	}
	if (typeName.startsWith(REFERENCED_PROJECT_PREFIX) || typeName.startsWith(REFERENCED_MODULE_PREFIX)) {
		return referencedModuleSurface(typeName, ctx);
	}
	if (typeName.startsWith(REFERENCED_CLASS_PREFIX)) {
		const found = referencedClassOfKey(typeName, ctx);
		return found && {
			owner: `${found.project.name}.${found.module.name}`,
			members: (found.module.objectMembers ?? []).map((member) => ({
				name: member.name,
				kind: member.kind,
				returns: member.returnsClass && referencedClassKey(found.project, member.returnsClass),
			})),
			// A default member forwards nothing by name: `ws.Nope` fails, and an
			// index into it, `ws(1)`, is left unjudged below.
			exhaustive: true,
		};
	}
	if (typeName.startsWith(VBA_LIBRARY_PREFIX)) {
		const qualifierName = typeName.slice(VBA_LIBRARY_PREFIX.length);
		if (qualifierName.toLowerCase() === 'vba') {
			return vbaRootMemberSurface();
		}
		const qualifier = resolveVbaLibraryQualifier(qualifierName);
		if (!qualifier) {
			return undefined;
		}
		if (!qualifier.constants) {
			return vbaFunctionModuleSurface(qualifier.name);
		}
		return {
			owner: qualifier.name,
			members: qualifier.constants.map((constant) => ({
				name: constant.name,
				kind: 'property' as const,
				declaredType: constant.type ?? qualifier.name,
				access: 'read-only' as const,
			})),
			// Its members are exactly the type library's, so one can be proved absent.
			exhaustive: true,
		};
	}
	if (typeName.startsWith(HOST_LIBRARY_PREFIX)) {
		return hostLibraryMemberSurface(typeName.slice(HOST_LIBRARY_PREFIX.length), ctx.model);
	}
	if (typeName.startsWith(HOST_ENUM_PREFIX)) {
		const enumName = typeName.slice(HOST_ENUM_PREFIX.length);
		const constants = getHostEnumMembers(enumName, ctx.model);
		if (constants.length === 0) {
			return undefined;
		}
		return {
			owner: enumName,
			members: constants.map((constant) => ({
				name: constant.name,
				kind: 'property' as const,
				declaredType: enumName,
				access: 'read-only' as const,
				doc: constant.doc ?? derivedConstantDoc(constant, resolveHostEnum(enumName, ctx.model)),
			})),
			// An enum's members are exactly its constants, so this surface can
			// prove one absent - unlike the object types, which never can.
			exhaustive: true,
		};
	}
	const combined = parseCombinedTypeKey(typeName);
	if (combined) {
		const projectType = projectClassMembersByName(ctx).get(combined.projectKey);
		const hostType = getHostType(combined.hostType, ctx.model);
		const controls = implicitMembersOf(combined.projectKey, ctx);
		// A form's `Me` is combined:<form>|MSForms.UserForm, and MSForms is not
		// part of the Excel host model, so the base surface comes from the
		// forms metadata when the host type names a forms class.
		const formsMembers = msFormsControlMembers(combined.hostType);
		const baseMembers = formsMembers ?? getHostMembers(combined.hostType, ctx.model);
		if (!projectType && !hostType && !formsMembers && controls.length === 0) {
			return undefined;
		}
		return {
			owner: projectType?.name ?? combined.hostType,
			members: mergeCompletionMembers(projectType?.members ?? [], controls, baseMembers),
			// A form's own `Me` follows the same authority rule as its
			// qualified name (#26): the forms base plus an index-proven
			// control list proves absence, and so does an Access form's or
			// report's, whose list is its TypeInfo stream's (issue #206).
			// Other combined surfaces keep the host-exhaustive gate.
			exhaustive: formsMembers || isAccessDesignerClass(combined.hostType)
				? projectType?.exhaustive === true
				// A worksheet's ActiveX controls are known when the workbook
				// supplied them (issue #225).
				: (controls.length === 0 || (projectType?.kind === 'document' && projectType.exhaustive === true)) &&
					projectSourceSurfaceCompleteWhenMergedWithHost(projectType) &&
					hostType?.exhaustive === true,
		};
	}
	if (typeName.startsWith(PROJECT_TYPE_PREFIX)) {
		const projectKey = typeName.slice(PROJECT_TYPE_PREFIX.length);
		const projectType = projectClassMembersByName(ctx).get(projectKey);
		const controls = implicitMembersOf(projectKey, ctx);
		if (!projectType) {
			return controls.length > 0
				? { owner: ctx.meProjectType ?? projectKey, members: controls, exhaustive: false }
				: undefined;
		}
		const designerMembers = (projectType.kind === 'userform' || projectType.kind === 'document') && projectType.designerClass
			? getHostMembers(projectType.designerClass, ctx.model)
			: [];
		if (designerMembers.length > 0) {
			// An Access form or report is its own library's class, not a
			// UserForm: `Form_Orders.Requery` reaches Access.Form's members,
			// and Show and Hide are not among them. Exhaustive when the index
			// holds the design's member list (issue #206). So is a VB6 form:
			// `Form1.Cls` and `f.CurrentX` reach VB.Form (issue #358). A
			// worksheet reaches Excel.Worksheet's, a closed interface, so
			// `Sheet1.Nope` is refused while compiling (issue #225).
			return {
				owner: projectType.name,
				members: mergeCompletionMembers(
					projectType.members,
					controls,
					designerMembers,
				),
				exhaustive: projectType.exhaustive === true
					&& (projectType.kind !== 'document' || (getHostType(projectType.designerClass!, ctx.model)?.exhaustive === true && hostTypeResolvesWhenCompiling(projectType.designerClass!))),
			};
		}
		if (projectType.kind === 'userform') {
			// A form IS an MSForms.UserForm wherever it is reached from, so a
			// qualified reference from another module gets Show, Hide and the
			// rest of the form surface alongside the form's code and controls
			// (#22). Exhaustive exactly when the index proved the control list
			// (host-supplied or parsed from a `.frm` designer header): the
			// merged code-behind + controls + UserForm base surface then
			// proves absence the same way the VBE's compiler does (#26).
			return {
				owner: projectType.name,
				members: mergeCompletionMembers(
					projectType.members,
					controls,
					msFormsControlMembers(VBA_USERFORM_TYPE) ?? [],
				),
				exhaustive: projectType.exhaustive === true,
			};
		}
		return {
			owner: projectType.name,
			members: mergeCompletionMembers(projectType.members, controls),
			exhaustive: controls.length > 0
				? false
				: projectType.exhaustive ?? projectType.kind === 'class',
		};
	}
	const runtimeObject = resolveRuntimeObjectType(typeName);
	if (runtimeObject) {
		return {
			owner: runtimeObject.name,
			members: runtimeObject.members,
			exhaustive: runtimeObject.exhaustive,
		};
	}
	const controlMembers = msFormsControlMembers(typeName);
	if (controlMembers) {
		return {
			owner: typeName,
			members: controlMembers,
			// Not exhaustive: this list is for offering members, and treating it
			// as complete would let absence become a diagnostic about form code.
			exhaustive: false,
		};
	}
	const hostType = getHostType(typeName, ctx.model);
	return {
		owner: typeName,
		members: getHostMembers(typeName, ctx.model),
		// A complete member list proves absence only where the type library
		// says VBA resolves against the interface while compiling. Most of
		// Excel's object model is extensible, so `Application.Match` - a
		// worksheet function on no interface at all - is ordinary VBA, and
		// calling it absent reported working code as an error.
		exhaustive: hostType?.exhaustive === true && hostTypeResolvesWhenCompiling(typeName),
	};
}

const MSFORMS_CONTROL_CLASS_SET: ReadonlySet<string> = new Set(MSFORMS_CONTROL_CLASS_NAMES);

/**
 * Members of `MSForms.ComboBox` and friends, for a form's controls - and of
 * `MSForms.UserForm` for the form itself, where VBA's own additions (Show,
 * Hide, Name, Left, ...) join the type library's list.
 *
 * A placed control also carries the `Control` base surface - Left, Top,
 * Visible, Name, SetFocus, Move, ZOrder - which the library declares once on
 * `MSForms.Control` rather than repeating per type, so it is merged here. The
 * per-type list wins where a name appears in both.
 */
export function msFormsControlMembers(typeName: string): HostMember[] | undefined {
	const match = /^MSForms\.([A-Za-z][\w]*)$/.exec(typeName);
	const reference = match ? MSFORMS_REFERENCE_MEMBERS[match[1]] : undefined;
	let members: readonly MsFormsMember[] | undefined = reference;
	if (typeName === VBA_USERFORM_TYPE) {
		members = [...VBA_USERFORM_EXTENDER_MEMBERS, ...(reference ?? [])];
	} else if (match && MSFORMS_CONTROL_CLASS_SET.has(match[1])) {
		const own = new Set((reference ?? []).map((member) => member.name.toLowerCase()));
		members = [
			...(reference ?? []),
			...(MSFORMS_REFERENCE_MEMBERS['Control'] ?? []).filter(
				(member) => !own.has(member.name.toLowerCase()),
			),
		];
	}
	if (!members || members.length === 0) {
		return undefined;
	}
	return members.map((member) => ({
		name: member.name,
		kind: member.kind,
		returns: member.returns,
		readOnly: member.readOnly,
		signature: member.signature,
	})) as HostMember[];
}

/**
 * A form's controls are members of the form itself, so `Me.` - and the form's
 * own name, which reaches its predeclared instance - offers them alongside the
 * code it declares. Only the module being edited has a control list to offer:
 * the context carries one, and it is that module's.
 */
function implicitMembersOf(
	projectKey: string,
	ctx: MemberCompletionContext,
): CompletionMemberSource[] {
	if (!ctx.implicitMembers?.length || ctx.meProjectType?.toLowerCase() !== projectKey) {
		return [];
	}
	return ctx.implicitMembers.map((member) => ({
		name: member.name,
		kind: 'property' as HostMemberKind,
		returns: member.type,
	}));
}

export function resolveAnyMemberReturnType(
	ownerType: string,
	memberName: string,
	ctx: MemberCompletionContext,
): ResolvedMemberReturn | undefined {
	const union = parseUnionTypeKey(ownerType);
	if (union) {
		const resolved = union
			.map((item) => resolveAnyMemberReturnType(item, memberName, ctx))
			.filter((item): item is ResolvedMemberReturn => Boolean(item));
		if (resolved.length === 0) {
			return undefined;
		}
		return {
			type: typeKeyFor(resolved.map((item) => item.type)),
			kind: resolved.every((item) => item.kind === 'method') ? 'method' : 'property',
		};
	}
	if (
		isReferencedKey(ownerType)
		|| ownerType.startsWith(VBA_LIBRARY_PREFIX)
		|| ownerType.startsWith(HOST_LIBRARY_PREFIX)
	) {
		const lower = memberName.toLowerCase();
		const member = memberSurfaceForType(ownerType, ctx)?.members.find((candidate) => candidate.name.toLowerCase() === lower);
		return member?.returns ? { type: member.returns, kind: member.kind } : undefined;
	}
	const combined = parseCombinedTypeKey(ownerType);
	if (combined) {
		const projectType = projectClassMembersByName(ctx).get(combined.projectKey);
		const projectMember = projectType ? projectMemberNamed(projectType, memberName, ctx) : undefined;
		if (projectMember?.returns) {
			const type = resolveDeclaredObjectType(projectMember.returns, ctx, ctx.model);
			return type ? { type, kind: projectMember.kind } : undefined;
		}
		return implicitMemberReturn(combined.projectKey, memberName, ctx)
			?? msFormsMemberReturn(combined.hostType, memberName)
			?? hostMemberReturn(combined.hostType, memberName, ctx.model);
	}
	if (!ownerType.startsWith(PROJECT_TYPE_PREFIX)) {
		const runtimeObject = resolveRuntimeObjectType(ownerType);
		if (runtimeObject) {
			const member = runtimeObject.members.find(
				(item) => item.name.toLowerCase() === memberName.toLowerCase(),
			);
			return member?.returns ? { type: member.returns, kind: member.kind } : undefined;
		}
		return msFormsMemberReturn(ownerType, memberName)
			?? hostMemberReturn(ownerType, memberName, ctx.model);
	}
	const projectKey = ownerType.slice(PROJECT_TYPE_PREFIX.length);
	const projectType = projectClassMembersByName(ctx).get(projectKey);
	const member = projectType ? projectMemberNamed(projectType, memberName, ctx) : undefined;
	if (!member?.returns) {
		return implicitMemberReturn(projectKey, memberName, ctx);
	}
	const type = resolveDeclaredObjectType(member.returns, ctx, ctx.model);
	return type ? { type, kind: member.kind } : undefined;
}

/**
 * `Views.SelectedItem.` chains into the returned object's own MSForms surface
 * (issue #32): the member's bare return name ("Tab", "Font") resolves to its
 * qualified type exactly when the forms metadata carries that surface, so a
 * primitive or unmodelled return ends the chain instead of guessing.
 */
function msFormsMemberReturn(
	ownerType: string,
	memberName: string,
): ResolvedMemberReturn | undefined {
	const member = msFormsControlMembers(ownerType)?.find(
		(candidate) => candidate.name.toLowerCase() === memberName.toLowerCase(),
	);
	if (!member?.returns) {
		return undefined;
	}
	const type = resolveMsFormsTypeName(`MSForms.${member.returns}`);
	return type ? { type, kind: member.kind } : undefined;
}

/** `Me.RegionPick.` chains through the control's own type. */
function implicitMemberReturn(
	projectKey: string,
	memberName: string,
	ctx: MemberCompletionContext,
): ResolvedMemberReturn | undefined {
	const control = implicitMembersOf(projectKey, ctx).find(
		(member) => member.name.toLowerCase() === memberName.toLowerCase(),
	);
	return control?.returns ? { type: control.returns, kind: 'property' } : undefined;
}

export function applyDefaultMemberReturnType(
	typeName: string | undefined,
	hasArguments: boolean,
	ctx: MemberCompletionContext,
	/** How many default members deep this index has passed: a library cycle ends. */
	depth = 0,
): string | undefined {
	if (!typeName || !hasArguments) {
		return typeName;
	}
	// `ws(1)` reaches a referenced class's default member: the class it returns
	// where the member takes the index itself (issue #1623), and otherwise
	// unjudged. Never the class's own members.
	if (typeName.startsWith(REFERENCED_CLASS_PREFIX)) {
		const found = referencedClassOfKey(typeName, ctx);
		if (!found?.module.defaultMember) { return typeName; }
		return found.module.defaultMemberClass ? referencedClassKey(found.project, found.module.defaultMemberClass) : undefined;
	}
	const union = parseUnionTypeKey(typeName);
	if (union) {
		return typeKeyFor(
			union.map((item) => hostMemberReturn(item, 'Item', ctx.model)?.type ?? item),
		);
	}
	// `Me("txtName").Value` in an Access form reaches its designer class's
	// default member, Access.Form's Controls, which is late bound: it
	// compiles (measured in Access 16.0). Where the designer has no default
	// member to index, the project type stays.
	const designerClass = parseCombinedTypeKey(typeName)?.hostType
		?? (typeName.startsWith(PROJECT_TYPE_PREFIX) ? projectClassMembersByName(ctx).get(typeName.slice(PROJECT_TYPE_PREFIX.length))?.designerClass : undefined);
	if (designerClass && depth < 3) {
		const indexed = applyDefaultMemberReturnType(designerClass, true, ctx, depth + 1);
		return indexed === designerClass ? typeName : indexed;
	}
	if (typeName.startsWith(PROJECT_TYPE_PREFIX) || typeName.startsWith(COMBINED_TYPE_PREFIX)) {
		return typeName;
	}
	const element = hostMemberReturn(typeName, 'Item', ctx.model);
	if (element) {
		return element.type;
	}
	// An index passes through a default property that takes none to the
	// object it returns, when that object has an Item to take it: Access.Form's
	// Controls, whose Item is As Object.
	const passThrough = HOST_DEFAULT_MEMBERS[typeName];
	if (depth < 3 && passThrough?.kind === 'property' && passThrough.required === 0
		&& getHostMembers(passThrough.returns, ctx.model).some((m) => m.name.toLowerCase() === 'item')) {
		return applyDefaultMemberReturnType(passThrough.returns, true, ctx, depth + 1);
	}
	// An Item the library types As Object and names no class for is late
	// bound: `c.Controls(0).Caption` reads Caption on what Access's Children
	// returns, and compiles (issue #1755). Indexing does not leave the
	// collection's own type behind.
	return getHostMembers(typeName, ctx.model).some((m) => m.name.toLowerCase() === 'item' && m.declaredType === 'Object')
		? undefined
		: typeName;
}

function hostMemberReturn(
	ownerType: string,
	memberName: string,
	model: HostObjectModel | undefined,
): ResolvedMemberReturn | undefined {
	const members = getHostMembers(ownerType, model);
	const member = members.find(
		(m) => m.name.toLowerCase() === memberName.toLowerCase(),
	);
	if (member?.returns) {
		// An accessor the library declares `As Object` is late bound however
		// well the model knows its element: `Worksheets(1).NoSuchMember`
		// compiles (issue #114). A one-part union keeps the element for
		// completion and chaining without closing its surface. The
		// hand-written collections carry the repaired type on Item, so the
		// library's word is read off `_Default` as well.
		const defaultMember = memberName.toLowerCase() === 'item'
			? members.find((m) => m.name === '_Default')
			: undefined;
		const declaredObject = [member, defaultMember].some((m) =>
			m?.declaredType === 'Object' || /\bAs Object\s*$/i.test(m?.signature ?? ''));
		return {
			type: declaredObject ? `${UNION_TYPE_PREFIX}${member.returns}` : member.returns,
			kind: member.kind,
		};
	}
	if (member?.returnsAnyOf?.length) {
		return { type: typeKeyFor(member.returnsAnyOf), kind: member.kind };
	}
	return undefined;
}

export function resolveDeclaredObjectType(
	declaredType: string,
	ctx: MemberCompletionContext,
	model: HostObjectModel | undefined,
): string | undefined {
	// The project's own declarations are consulted BEFORE the referenced type
	// libraries, which is what VBA does. The Excel object model owns a lot of
	// ordinary nouns - Point, Border, Font, Shape, Style, Name - so a developer
	// who declares one of those got the library type's members instead of their
	// own, with nothing to indicate the name was ambiguous.
	const key = projectKeyForTypeName(declaredType, ctx);
	if (key) {
		const codeNameHost = ctx.codeNames?.[key];
		return codeNameHost ? combinedTypeKey(key, codeNameHost) : projectTypeKey(key);
	}
	if (ctx.includeLibraryQualifierSurfaces !== false && ctx.allowSetAssignmentRefinement !== false) {
		const runtimeClass = resolveRuntimeClassType(declaredType);
		if (runtimeClass) {
			return runtimeClass;
		}
	}
	return resolveHostAlias(declaredType, model) ?? resolveMsFormsTypeName(declaredType) ?? referencedClassOfDeclaredType(declaredType, ctx);
}

/** The key of the referenced project's exposed class a declared type names, `ProbeLibrary.Widget` or a bare `Widget`. */
function referencedClassOfDeclaredType(declaredType: string, ctx: MemberCompletionContext): string | undefined {
	const surfaces = ctx.referencedProjectSurfaces;
	if (!surfaces?.length) {
		return undefined;
	}
	const names = declaredTypeNames(declaredType);
	if (!names || names.length > 2) {
		return undefined;
	}
	const lower = names[names.length - 1].toLowerCase();
	let project: ReferencedProjectSurface | undefined;
	if (names.length === 2) {
		project = surfaces.find((surface) => surface.name.toLowerCase() === names[0].toLowerCase());
	} else if (ctx.referencedLookupOrder && !projectClassMembersByName(ctx).has(lower) && !isOwnTypeOrEnum(lower, ctx)) {
		project = referencedProjectReached(lower, surfaces, ctx.referencedLookupOrder, (offered) => offered.types.has(lower));
	}
	const module = project && referencedProjectNames(project).types.get(lower);
	// The class itself: an Enum it declares, `As WidgetColor`, is a Long.
	return project && module?.kind === 'class' && module.name.toLowerCase() === lower ? referencedClassKey(project, module.name) : undefined;
}

/** The key of the default instance a bare name reaches, where no name of this project or an earlier library has it. */
export function referencedInstanceOfName(root: string, ctx: MemberCompletionContext): string | undefined {
	const lower = root.toLowerCase();
	if (!ctx.referencedProjectSurfaces?.length || !ctx.referencedLookupOrder || isOwnTypeOrEnum(lower, ctx) || resolveRuntimeFunction(lower)) {
		return undefined;
	}
	// The first project that offers the name in any form. A hidden module offers nothing.
	const project = referencedProjectReached(lower, ctx.referencedProjectSurfaces, ctx.referencedLookupOrder,
		(offered) => offered.bareNames.has(lower) || offered.types.has(lower));
	const module = project && referencedProjectNames(project).modules.get(lower);
	return project && module?.kind === 'class' && module.visible && module.predeclared ? referencedClassKey(project, module.name) : undefined;
}

/** Whether this module or another of the project declares a Type or Enum of the name. */
function isOwnTypeOrEnum(lower: string, ctx: MemberCompletionContext): boolean {
	return !!ctx.parsedModule?.members.some((member) => (member.kind === 'Type' || member.kind === 'Enum') && member.name?.toLowerCase() === lower)
		|| projectSymbolsNamed(ctx.projectSymbols, lower).some((symbol) => symbol.kind === 'type' || symbol.kind === 'enum');
}

function referencedClassKey(project: ReferencedProjectSurface, className: string): string {
	return `${REFERENCED_CLASS_PREFIX}${project.name.toLowerCase()}:${className.toLowerCase()}`;
}

function referencedClassOfKey(typeName: string, ctx: MemberCompletionContext): { project: ReferencedProjectSurface; module: ReferencedProjectModule } | undefined {
	const [projectName, className] = typeName.slice(REFERENCED_CLASS_PREFIX.length).split(':');
	const project = ctx.referencedProjectSurfaces?.find((surface) => surface.name.toLowerCase() === projectName);
	const module = project && referencedProjectNames(project).modules.get(className);
	return project && module?.kind === 'class' ? { project, module } : undefined;
}

/**
 * Whether the arguments in `x.Member(1)` go on to what Member returns, an
 * index into it. A referenced class's member answers from what it declares,
 * whatever it is called: `w.Item(1)` on a parameterless Item indexes its result.
 */
export function argumentsIndexResult(ownerType: string, segment: ReceiverChainSegment, ctx: MemberCompletionContext): boolean {
	if (!segment.hasArguments) {
		return false;
	}
	if (ownerType.startsWith(REFERENCED_CLASS_PREFIX)) {
		const lower = segment.name.toLowerCase();
		return !referencedClassOfKey(ownerType, ctx)?.module.objectMembers?.find((member) => member.name.toLowerCase() === lower)?.takesArguments;
	}
	if (ownerType.startsWith(REFERENCED_PROJECT_PREFIX) || ownerType.startsWith(REFERENCED_MODULE_PREFIX)) {
		const lower = segment.name.toLowerCase();
		return !referencedModuleMembers(ownerType, ctx).find((member) => member.name.toLowerCase() === lower)?.takesArguments;
	}
	return !isExplicitElementAccessor(segment.name) && !memberTakesOwnArguments(signatureForMember(ownerType, segment.name, ctx));
}

/** The referenced project a project or module key names, and that module, if any. */
function referencedModuleOfKey(typeName: string, ctx: MemberCompletionContext): { project: ReferencedProjectSurface; module?: ReferencedProjectModule } | undefined {
	const moduleKey = typeName.startsWith(REFERENCED_MODULE_PREFIX);
	const [projectName, moduleName] = typeName.slice((moduleKey ? REFERENCED_MODULE_PREFIX : REFERENCED_PROJECT_PREFIX).length).split(':');
	const project = ctx.referencedProjectSurfaces?.find((surface) => surface.name.toLowerCase() === projectName);
	if (!project) { return undefined; }
	if (!moduleKey) { return { project }; }
	// The surface's name index, built once per surface, rather than a scan of its modules per lookup.
	const module = referencedProjectNames(project).modules.get(moduleName);
	return module && module.kind === 'standard' && module.visible ? { project, module } : undefined;
}

/** A project's visible modules of one kind, from its name index. */
function referencedModulesOf(project: ReferencedProjectSurface, keep: (module: ReferencedProjectModule) => boolean): ReferencedProjectModule[] {
	return [...referencedProjectNames(project).modules.values()].filter((module) => module.visible && keep(module));
}

/** The Public members a project key's visible standard modules, or a module key's one module, offer. */
function referencedModuleMembers(typeName: string, ctx: MemberCompletionContext): readonly ReferencedObjectMember[] {
	const found = referencedModuleOfKey(typeName, ctx);
	if (!found) { return []; }
	const modules = found.module ? [found.module] : referencedModulesOf(found.project, (module) => module.kind === 'standard');
	return modules.flatMap((module) => module.moduleMembers ?? []);
}

/**
 * What a referenced project's name, or one of its standard modules, offers
 * after a dot: the modules (a project's), and their Public members with the
 * class each returns, so `ProbeLibrary.NewWidget().Nope` reaches Widget. Never
 * exhaustive: the referenced-project rule judges a name after the project or
 * module itself, and its Types, Enums and classes are not listed here.
 */
function referencedModuleSurface(typeName: string, ctx: MemberCompletionContext): MemberSurface | undefined {
	const found = referencedModuleOfKey(typeName, ctx);
	if (!found) { return undefined; }
	const modules = found.module ? [] : referencedModulesOf(found.project, (module) => module.kind === 'standard');
	const lowerProject = found.project.name.toLowerCase();
	return {
		owner: found.module ? `${found.project.name}.${found.module.name}` : found.project.name,
		members: [
			...modules.map((module) => ({ name: module.name, kind: 'property' as const, returns: `${REFERENCED_MODULE_PREFIX}${lowerProject}:${module.name.toLowerCase()}` })),
			// An exposed class with a default instance is that instance by its
			// qualified name: `With ProbeLibrary.Solo` (issue #1623).
			...(found.module ? [] : referencedModulesOf(found.project, (module) => module.kind === 'class' && !!module.predeclared)
				.map((module) => ({ name: module.name, kind: 'property' as const, returns: referencedClassKey(found.project, module.name) }))),
			...referencedModuleMembers(typeName, ctx).map((member) => ({
				name: member.name,
				kind: member.kind,
				returns: member.returnsClass && referencedClassKey(found.project, member.returnsClass),
			})),
		],
		exhaustive: false,
	};
}

/**
 * Canonical `MSForms.<Type>` for a declared type the forms metadata knows,
 * case-insensitively - `Dim t As MSForms.TextBox` and a control member typed
 * `MSForms.ComboBox` both chain through it. Qualified names only: a bare
 * `TextBox` stays unresolved rather than guessed, since without the reference
 * line we cannot know MSForms is what it means.
 */
function resolveMsFormsTypeName(declaredType: string): string | undefined {
	const match = /^MSForms\s*\.\s*([A-Za-z][\w]*)$/i.exec(declaredType.trim());
	if (!match) {
		return undefined;
	}
	const lower = match[1].toLowerCase();
	for (const key of Object.keys(MSFORMS_REFERENCE_MEMBERS)) {
		if (key.toLowerCase() === lower) {
			return `MSForms.${key}`;
		}
	}
	return undefined;
}

export function projectKeyForTypeName(
	typeName: string | undefined,
	ctx: MemberCompletionContext,
): string | undefined {
	if (!typeName) {
		return undefined;
	}
	const surfaces = projectClassMembersByName(ctx);
	const key = simpleTypeName(typeName)?.toLowerCase();
	if (!key) {
		// Module-qualified UDT: `Dim pt As ModTypes.TPoint`.
		const names = declaredTypeNames(typeName);
		if (names && names.length === 2) {
			const modSurface = surfaces.get(names[0].toLowerCase());
			const typeSurface = surfaces.get(names[1].toLowerCase());
			if (modSurface?.kind === 'standardModule' && typeSurface?.kind === 'userType') {
				return names[1].toLowerCase();
			}
		}
		return undefined;
	}
	const projectType = surfaces.get(key);
	// A standard module is not a type you can declare against, and an Enum is a
	// VALUE type: `Dim c As Corner` is a Long, not an object. Both are member
	// surfaces so `Module.Member` and `Corner.TopLeft` resolve, but neither may
	// answer here or a plain enum variable would look like an object.
	return projectType
		&& projectType.kind !== 'standardModule'
		&& projectType.kind !== 'enum'
		? key
		: undefined;
}

function mergeCompletionMembers(
	...memberGroups: readonly (readonly CompletionMemberSource[])[]
): CompletionMemberSource[] {
	const out: CompletionMemberSource[] = [];
	const seen = new Set<string>();
	for (const members of memberGroups) {
		for (const member of members) {
			const key = member.name.toLowerCase();
			if (seen.has(key)) {
				continue;
			}
			seen.add(key);
			out.push(member);
		}
	}
	return out;
}

function projectSourceSurfaceCompleteWhenMergedWithHost(
	projectType: VbaProjectClassMembers | undefined,
): boolean {
	if (!projectType) {
		return true;
	}
	if (projectType.kind === 'userform') {
		return false;
	}
	return true;
}
