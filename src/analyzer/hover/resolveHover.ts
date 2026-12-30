// Hover resolver.
//
// Given VBA source and a cursor offset, this describes the identifier under the
// cursor: its declaration signature, kind, origin module, and visibility. It
// resolves user symbols from the live module's symbol graph and host symbols
// (globals, code names, and `receiver.member` members) from the host model.
//
// Pure analyzer code: depends only on the lexer, symbol graph, and host model,
// never on vscode. See docs/xlide_vba_language_service_roadmap.md (Phase 7).

import { tokenizeCached } from '../lexer/tokenize';
import { VbaToken } from '../lexer/tokenKinds';
import { firstTokenEndingAtOrAfter, isIdentLike } from '../lexer/tokenHelpers';
import { editorModuleSymbols } from '../symbols/editorModuleSymbols';
import {
	type ModuleSymbols,
	ModuleSymbolKind,
	VbaProcedureSignature,
	VbaSymbol,
	formatProcedureParamLabel,
	isProcedureKind,
	procedureDeclarationSignature,
	procedureParamsFromSymbol,
	procedureSignatureFromSymbol,
} from '../symbols/symbolModel';
import { Span } from '../parser/nodes';
import { HostConstant, HostMember, HostObjectModel } from '../host/excelObjectModel';
import {
	bareTypeName,
	getHostType,
	hostDisplayName,
	hostLibraryDisplayName,
	resolveHostAlias,
	resolveHostConstant,
	resolveHostEnum,
	resolveHostGlobal,
	resolveHostGlobalMember,
} from '../host/hostModel';
import {
	resolveRuntimeClassType,
	resolveRuntimeConstant,
	resolveRuntimeFunction,
	resolveRuntimeObject,
	resolveVbaLibraryEnum,
	resolveVbaLibraryQualifier,
} from '../runtime/vbaRuntime';
import { vbaRuntimeDescription } from '../runtime/vbaRuntimeDocs';
import { derivedConstantDoc } from '../host/hostMemberDocs';
import {
	MemberCompletion,
	resolveMemberCompletionNamed,
} from '../completion/memberAccess';
import { resolveHostLibraryName } from '../completion/libraryMemberSurfaces';
import {
	collectModuleConditionalConstants,
	isConditionalDirectiveLine,
	resolveCompilerConstant,
	resolveValueLiteral,
} from '../completion/specialValues';
import type { ProjectTypeName } from '../completion/typeCompletion';
import { constantSignature } from '../completion/identifierCompletion';
import {
	resolveTypeReferenceAt,
	type ResolvedTypeReference,
} from '../semantic/typeSemanticTokens';
import { DocRegistry } from '../docs/docRegistry';
import { VbaDoc, hasDocContent, renderDocMarkdown } from '../docs/docModel';
import type { VbaProjectClassMembers } from '../symbols/symbolModel';
import { macroNameStringAt, macroNameStringMayResolveAt, macroNameTarget } from '../completion/macroNames';
import { commentAnnotationMayHoverAt, resolveCommentAnnotationHover } from '../annotations/commentAnnotations';
import { localizedMemberAccess, localizedMemberKind, t } from '../i18n';

/** A resolved hover description for the identifier under the cursor. */
export interface HoverInfo {
	/** Declaration signature line, rendered by the provider as VBA code. */
	signature: string;
	/** Plain-text detail lines (origin module, visibility, source note). */
	details: string[];
	/** Span of the identifier the hover applies to. */
	span: Span;
	/** Markdown documentation (summary, params, returns) when available. */
	documentation?: string;
}

/** Project/module facts the hover resolver needs from outside the source. */
export interface HoverContext {
	/** Lowercased worksheet/document code name -> qualified host type. */
	codeNames?: Record<string, string>;
	/** Qualified host type that `Me` resolves to in the current module. */
	meType?: string;
	/** Project object type that `Me` resolves to in the current class/document module. */
	meProjectType?: string;
	/** Name of the module being edited (for "Declared in Module" text). */
	moduleName?: string;
	/** Kind of the module being edited. */
	moduleKind?: ModuleSymbolKind;
	/** Host object model to resolve against. Defaults to the Excel model. */
	model?: HostObjectModel;
	/** Source-declared project object members and visible UDT fields, keyed by type. */
	projectClassMembers?: readonly VbaProjectClassMembers[];
	/**
	 * Members the module has that its own text never declares - a form's
	 * controls. Needed twice over: to describe the control itself, and to type
	 * the receiver so a member after the dot resolves at all.
	 */
	implicitMembers?: readonly { name: string; type: string }[];
	/** Project type names visible in declaration type positions. */
	projectTypes?: readonly ProjectTypeName[];
	/** Exported project procedures/Declares visible as bare calls from this module. */
	projectProcedures?: readonly VbaProcedureSignature[];
	/** Visible procedures including the current standard module, for procedure-name strings. */
	macroProcedures?: readonly VbaProcedureSignature[];
	/** Developer-defined external documentation (overrides the curated library). */
	docRegistry?: DocRegistry;
}

/**
 * The reference's description of a constant, or one composed from its
 * enumeration when the reference does not describe it.
 */
function hostConstantDocumentation(
	constant: HostConstant,
	model: HostObjectModel | undefined,
): string | undefined {
	if (hasDocContent(constant.doc)) {
		return renderDocMarkdown(constant.doc);
	}
	const derived = derivedConstantDoc(constant, constant.type ? resolveHostEnum(constant.type, model) : undefined);
	return derived && hasDocContent(derived) ? renderDocMarkdown(derived) : undefined;
}

function contains(span: Span, offset: number): boolean {
	return offset >= span.start && offset <= span.end;
}

/** Whether project context could produce a hover here. String literals stay
 * eligible because their parameter can name a macro in project metadata. */
export function hoverMayResolveAt(source: string, offset: number): boolean {
	if (commentAnnotationMayHoverAt(source, offset)) { return true; }
	const tokens = tokenizeCached(source);
	if (findIdentTokenIndex(tokens, offset) >= 0) { return true; }
	return macroNameStringMayResolveAt(source, offset, true);
}

/**
 * Resolves a hover description for the identifier at `offset`, or undefined when
 * the cursor is not on a resolvable identifier.
 */
export function resolveHover(
	source: string,
	offset: number,
	ctx: HoverContext = {},
): HoverInfo | undefined {
	const tokens = tokenizeCached(source);
	const idx = findIdentTokenIndex(tokens, offset);
	if (idx < 0) {
		return resolveCommentAnnotationHover(source, offset) ?? resolveMacroNameHover(source, offset, ctx);
	}
	const token = tokens[idx];
	const span: Span = { start: token.start, end: token.end };
	const name = token.rawText;
	const dollarToken = tokens[idx + 1]?.rawText === '$' && tokens[idx + 1].start === token.end
		? tokens[idx + 1]
		: undefined;
	const suffixedName = dollarToken ? `${name}$` : undefined;
	const suffixedSpan: Span | undefined = dollarToken ? { start: token.start, end: dollarToken.end } : undefined;

	// Type names in declarations and `New` expressions: primitives, host types,
	// and project-defined classes/enums/UDTs share the type resolver. This must
	// run before member access so qualified type names such as `Types.TPoint`
	// hover the type token rather than treating it as an expression member.
	const typeHover = resolveTypeReferenceAt(source, offset, {
		projectTypes: ctx.projectTypes,
		model: ctx.model,
	});
	if (typeHover) {
		return buildTypeHover(typeHover, ctx.model);
	}

	// Member access: `receiver.member` - describe the host or project member.
	if (idx > 0 && tokens[idx - 1].rawText === '.') {
		const member = (suffixedName && dollarToken
			? resolveMemberCompletionNamed(source, dollarToken.end, suffixedName, ctx)
			: undefined)
			?? resolveMemberCompletionNamed(source, token.end, name, ctx);
		if (member) {
			return buildMemberHover(member, ctx, member.name.endsWith('$') && suffixedSpan ? suffixedSpan : span);
		}
		// Unknown member - do not guess.
		return undefined;
	}
	// Bang dictionary access: `receiver!key` is a string-keyed default-member
	// lookup (`receiver("key")`), never a bare local variable or runtime function.
	if (idx > 0 && tokens[idx - 1].rawText === '!') {
		return undefined;
	}

	// Reserved literal identifiers (True, False, Empty, Null, Nothing) and `Me`
	// cannot be shadowed by user declarations (MS-VBAL 3.3.5.2).
	const specialValueHover = resolveSpecialValueHover(name, ctx, span);
	if (specialValueHover) {
		return specialValueHover;
	}

	// Predefined and module `#Const` conditional compilation constants inside
	// `#If`, `#ElseIf`, and `#Const` directive lines (MS-VBAL 3.4.1).
	if (isConditionalDirectiveLine(tokens, idx)) {
		const directiveHover = resolveConditionalConstantHover(source, name, span);
		if (directiveHover) {
			return directiveHover;
		}
	}

	// User symbol declared in the current module (live, no save required).
	const userHover = resolveUserSymbol(source, offset, name, ctx, span);
	if (userHover) {
		return userHover;
	}

	// A control the designer declared. It comes before the host globals and
	// code names below because inside a form its own members bind first.
	const controlHover = resolveImplicitMemberHover(name, ctx, span);
	if (controlHover) {
		return controlHover;
	}

	const projectModuleHover = resolveProjectModuleHover(name, ctx, span);
	if (projectModuleHover && tokens[idx + 1]?.rawText === '.') {
		return projectModuleHover;
	}

	const projectProcedureHover = resolveProjectProcedureHover(name, ctx, span);
	if (projectProcedureHover) {
		return projectProcedureHover;
	}

	if (projectModuleHover) {
		return projectModuleHover;
	}

	// Host global identifier (e.g. ThisWorkbook, Application).
	const globalType = resolveHostGlobal(name, ctx.model);
	if (globalType) {
		return {
			signature: `${name} As ${bareTypeName(globalType)}`,
			details: [t('vba.hover.hostGlobal', { host: hostDisplayName(ctx.model) })],
			span,
			documentation: externalDocMarkdown(ctx, name),
		};
	}

	// Worksheet/document code name (e.g. Sheet1, ThisWorkbook component).
	const codeType = ctx.codeNames?.[name.toLowerCase()];
	if (codeType) {
		const friendly = bareTypeName(codeType);
		return {
			signature: `${name} As ${friendly}`,
			details: [t('vba.hover.codeName', { type: friendly })],
			span,
			documentation: externalDocMarkdown(ctx, name),
		};
	}

	const runtimeObject = resolveRuntimeObject(name);
	if (runtimeObject) {
		return {
			signature: `${runtimeObject.name} As ${bareTypeName(runtimeObject.type)}`,
			details: [t('vba.hover.runtimeObject')],
			span,
			documentation: externalDocMarkdown(ctx, name),
		};
	}

	const runtimeConstant = resolveRuntimeConstant(name);
	if (runtimeConstant) {
		return {
			signature: constantSignature(runtimeConstant),
			details: [t('vba.hover.runtimeConstant')],
			span,
			documentation: externalDocMarkdown(ctx, name),
		};
	}

	const hostConstant = resolveHostConstant(name, ctx.model);
	if (hostConstant) {
		return {
			signature: constantSignature(hostConstant),
			details: [t('vba.hover.hostConstant', { host: hostDisplayName(ctx.model) })],
			span,
			// The reference describes each enum member ("xlCategory: Axis displays
			// categories"); a developer override still wins.
			documentation: externalDocMarkdown(ctx, name)
				?? hostConstantDocumentation(hostConstant, ctx.model),
		};
	}

	// Built-in VBA runtime function/statement (MsgBox, Left, Left$, CLng, RGB, ...).
	const runtime = (suffixedName ? resolveRuntimeFunction(suffixedName) : undefined)
		?? resolveRuntimeFunction(name);
	if (runtime) {
		return {
			signature: runtime.signature,
			details: [t('vba.hover.runtimeSymbol', { kind: localizedMemberKind(runtime.kind) })],
			span: runtime.name.endsWith('$') && suffixedSpan ? suffixedSpan : span,
			// A developer-supplied description still overrides the reference
			// summary, the way it does for every other documented symbol.
			documentation: externalDocMarkdown(ctx, runtime.name)
				?? externalDocMarkdown(ctx, name)
				?? runtimeReferenceMarkdown(runtime.name, runtime.kind),
		};
	}

	// A member of the host's hidden Global interface, callable bare - Word's
	// InchesToPoints, Excel's Union (issue #34). Last so the VBA library's own
	// names keep winning bare resolution.
	const globalMember = resolveHostGlobalMember(name, ctx.model);
	if (globalMember) {
		return {
			signature: hostGlobalMemberSignature(globalMember),
			details: [t('vba.hover.hostMember', { host: hostDisplayName(ctx.model), kind: localizedMemberKind(globalMember.kind) })],
			span,
			documentation: externalDocMarkdown(ctx, name)
				?? (hasDocContent(globalMember.doc) ? renderDocMarkdown(globalMember.doc) : undefined),
		};
	}

	// Built-in library and module qualifiers (`VBA`, `Excel`, `Word`, `Office`,
	// `Strings`, `Constants`, `VbMsgBoxResult`, ...). Placed last so declared
	// variables, project modules, globals, and runtime symbols win first.
	if (name.toLowerCase() === 'vba') {
		return {
			signature: 'VBA',
			details: [t('vba.completion.type.typeLibraryQualifier')],
			span,
		};
	}
	const hostLibrary = resolveHostLibraryName(name, ctx.model);
	if (hostLibrary) {
		return {
			signature: hostLibrary,
			details: [t('vba.completion.type.typeLibraryQualifier')],
			span,
		};
	}
	const vbaEnum = resolveVbaLibraryEnum(name);
	if (vbaEnum) {
		return {
			signature: vbaEnum,
			details: [t('vba.completion.type.libraryEnum', { library: 'VBA' })],
			span,
		};
	}
	const vbaQualifier = resolveVbaLibraryQualifier(name);
	if (vbaQualifier) {
		return {
			signature: vbaQualifier.name,
			details: [t('vba.completion.vbaLibraryModule')],
			span,
		};
	}

	return undefined;
}

/** The reference summary for a built-in, rendered for a hover body. */
function resolveSpecialValueHover(
	name: string,
	ctx: HoverContext,
	span: Span,
): HoverInfo | undefined {
	const literal = resolveValueLiteral(name);
	if (literal) {
		return {
			signature: `${literal.name} As ${literal.typeName}`,
			details: [literal.detail()],
			span,
			documentation: literal.doc ? literal.doc() : undefined,
		};
	}
	if (name.toLowerCase() === 'me') {
		const isObjectModule = Boolean(ctx.meType || ctx.meProjectType || (ctx.moduleKind && ctx.moduleKind !== 'standard'));
		if (!isObjectModule) {
			return undefined;
		}
		const displayType = ctx.meType ? bareTypeName(ctx.meType) : (ctx.meProjectType ?? ctx.moduleName);
		const details = [t('vba.completion.currentObjectInstance')];
		if (ctx.meProjectType && (!displayType || ctx.meProjectType.toLowerCase() !== displayType.toLowerCase())) {
			details.push(t('vba.hover.declaredInModule', { moduleName: ctx.meProjectType }));
		}
		return {
			signature: displayType ? `Me As ${displayType}` : 'Me',
			details,
			span,
		};
	}
	return undefined;
}

function resolveConditionalConstantHover(
	source: string,
	name: string,
	span: Span,
): HoverInfo | undefined {
	const builtin = resolveCompilerConstant(name);
	if (builtin) {
		return {
			signature: builtin.name,
			details: [t('vba.completion.compilerConstant')],
			span,
			documentation: builtin.doc(),
		};
	}
	const lower = name.toLowerCase();
	const moduleConst = collectModuleConditionalConstants(source).find(
		(entry) => entry.name.toLowerCase() === lower,
	);
	if (moduleConst) {
		return {
			signature: moduleConst.valueRaw
				? `#Const ${moduleConst.name} = ${moduleConst.valueRaw}`
				: `#Const ${moduleConst.name}`,
			details: [t('vba.completion.moduleCompilerConstant')],
			span,
		};
	}
	return undefined;
}

function runtimeReferenceMarkdown(name: string, kind: string): string | undefined {
	const description = vbaRuntimeDescription(name);
	return description === undefined
		? undefined
		: `**${t('vba.hover.runtimeSymbol', { kind: localizedMemberKind(kind) })}**

${description}`;
}

/** `InchesToPoints(Inches As Single) As Single`, or built from name and return. */
function hostGlobalMemberSignature(member: HostMember): string {
	if (member.signature) {
		return member.signature;
	}
	const call = member.kind === 'method' ? '()' : '';
	// The declared type is what the reader wants to see, chainable or not:
	// `Value As Variant` beats a bare `Value`.
	const declared = member.declaredType ?? member.returns;
	const ret = declared ? ` As ${bareTypeName(declared)}` : '';
	return `${member.name}${call}${ret}`;
}

/**
 * Describes a member the module has that its own text never declares: a form
 * control. No line of code declares it, so the type the designer gave it is
 * the whole of what there is to say.
 */
function resolveImplicitMemberHover(
	name: string,
	ctx: HoverContext,
	span: Span,
): HoverInfo | undefined {
	const member = (ctx.implicitMembers ?? []).find(
		(candidate) => candidate.name.toLowerCase() === name.toLowerCase(),
	);
	if (!member) {
		return undefined;
	}
	const owner = ctx.meProjectType ?? ctx.moduleName;
	return {
		signature: `${member.name} As ${member.type}`,
		details: [owner ? t('vba.hover.controlOnNamedForm', { owner }) : t('vba.hover.controlOnForm')],
		span,
		documentation: externalDocMarkdown(ctx, name),
	};
}

function buildTypeHover(typeRef: ResolvedTypeReference, model?: HostObjectModel): HoverInfo {
	const signature = typeSignature(typeRef);
	return {
		signature,
		details: [typeDetail(typeRef, model)],
		span: typeRef.span,
		documentation: typeRef.documentation,
	};
}

function typeSignature(typeRef: ResolvedTypeReference): string {
	switch (typeRef.kind) {
		case 'class':
			return `Class ${typeRef.name}`;
		case 'document':
			return t('vba.hover.documentModuleNamed', { name: typeRef.name });
		case 'userform':
			return `UserForm ${typeRef.name}`;
		case 'enum':
			return `Enum ${typeRef.name}`;
		case 'userType':
			return `Type ${typeRef.name}`;
		default:
			return typeRef.name;
	}
}

function typeDetail(typeRef: ResolvedTypeReference, model?: HostObjectModel): string {
	switch (typeRef.kind) {
		case 'primitive':
			return t('vba.hover.primitiveType');
		case 'host':
			if (typeRef.moduleName?.toLowerCase() === 'vba') {
				return typeRef.detail;
			}
			// The type's own library, not the project's host: `Word.Document`
			// in an Excel workbook is a Word type (issue #77). The source's
			// own qualifier is the answer where it has one - `Word.Range`
			// says Word whatever the bare name resolves to - and the model's
			// alias answers for a bare name.
			return t('vba.hover.hostType', {
				library: typeRef.qualifier
					?? hostLibraryDisplayName(resolveHostAlias(typeRef.name, model), model),
			});
		case 'external':
			return t('vba.hover.externalType');
		default:
			return typeRef.detail;
	}
}

/** Builds a hover for a resolved host or project object member. */
function buildMemberHover(
	member: MemberCompletion,
	ctx: HoverContext,
	span: Span,
): HoverInfo {
	const ownerName = bareTypeName(member.owner);
	const hostType = !!getHostType(member.owner, ctx.model);
	const externalDoc = externalDocMarkdown(ctx, member.name, ownerName);
	const documentation = hostType
		? externalDoc ?? member.documentation
		: member.documentation ?? externalDoc;
	if (member.symbolKind === 'enum') {
		return {
			signature: `${ownerName}.${member.name}`,
			details: [t('vba.completion.type.libraryEnum', { library: ownerName })],
			span,
			documentation,
		};
	}
	if (member.symbolKind === 'module') {
		return {
			signature: `${ownerName}.${member.name}`,
			details: [t('vba.completion.vbaLibraryModule')],
			span,
			documentation,
		};
	}
	// The declared type is what the reader wants to see, chainable or not:
	// `Value As Variant` beats a bare `Value`.
	const declared = member.declaredType ?? member.returns;
	const ret = declared ? ` As ${bareTypeName(declared)}` : '';
	const call = member.kind === 'method' || member.isArray ? '()' : '';
	const runtimeType = !!resolveRuntimeObject(member.owner)
		|| Boolean(resolveRuntimeClassType(member.owner))
		|| member.owner === 'VBA'
		|| Boolean(resolveVbaLibraryQualifier(member.owner));
	const signature = member.signature
		? `${ownerName}.${member.signature}`
		: `${ownerName}.${member.name}${call}${ret}`;
	// The read/write contract belongs on the origin line, not in the signature:
	// `Row As Long` is the VBA declaration, "read-only" is a fact about it.
	// A constant reached through its enumeration is an enum member, not a
	// property of an object, and saying "read-only" of one adds nothing.
	const hostEnum = resolveHostEnum(ownerName, ctx.model);
	if (hostEnum) {
		return {
			signature,
			details: [t('vba.hover.enumMemberOf', { owner: ownerName })],
			span,
			documentation,
		};
	}
	const memberKind = localizedMemberKind(member.kind);
	const origin = runtimeType
		? t('vba.hover.runtimeSymbol', { kind: memberKind })
		: hostType
			? t('vba.hover.hostMember', { host: hostLibraryDisplayName(member.owner, ctx.model), kind: memberKind })
			: t('vba.hover.ownerMember', { owner: ownerName, kind: memberKind });
	const details = [member.access ? t('vba.hover.memberWithAccess', { origin, access: localizedMemberAccess(member.access) }) : origin];
	// A composed description must never read as a transcribed one.
	if (member.doc?.source === 'derived' && documentation === member.documentation) {
		details.push(t('vba.hover.derivedFromTypeLibrary'));
	}
	return { signature, details, span, documentation };
}

/**
 * Renders developer-defined external documentation for `name` (optionally within
 * `qualifier`) to Markdown, or undefined when none is registered. This is the
 * override that lets a developer re-describe a curated library symbol.
 */
function externalDocMarkdown(
	ctx: HoverContext,
	name: string,
	qualifier?: string,
): string | undefined {
	const doc = ctx.docRegistry?.lookup(name, qualifier);
	return hasDocContent(doc) ? renderDocMarkdown(doc) : undefined;
}

/** Finds the index of the identifier-like token whose span covers `offset`. */
function findIdentTokenIndex(tokens: VbaToken[], offset: number): number {
	// Jump to the first token that can touch the offset. At a shared boundary
	// inspect both neighbors to preserve the identifier preference below.
	const lo = firstTokenEndingAtOrAfter(tokens, offset);
	let fallback = -1;
	for (let i = lo; i < tokens.length && tokens[i].start <= offset; i += 1) {
		const t = tokens[i];
		if (offset >= t.start && offset <= t.end) {
			if (isIdentLike(t)) {
				// Prefer a token that strictly contains the offset over one that only
				// touches it at a boundary (cursor sitting between two tokens).
				if (offset > t.start && offset < t.end) {
					return i;
				}
				fallback = i;
			} else if (t.rawText === '$' && i > 0 && isIdentLike(tokens[i - 1]) && tokens[i - 1].end === t.start) {
				if (offset > t.start && offset <= t.end) {
					return i - 1;
				}
				fallback = i - 1;
			}
		}
	}
	return fallback;
}

/** Builds a hover for a user symbol resolved from the live module graph. */
function resolveUserSymbol(
	source: string,
	offset: number,
	name: string,
	ctx: HoverContext,
	span: Span,
): HoverInfo | undefined {
	const moduleName = ctx.moduleName ?? 'Module';
	const symbol = findUserSymbol(source, offset, name, ctx, moduleName);
	if (!symbol) {
		return findRedimArrayHover(source, offset, name, ctx, moduleName, span);
	}
	const info = buildSymbolHover(symbol, moduleName, span);
	// Precedence: an inline `'''` doc-comment on the declaration wins; otherwise
	// fall back to a developer-defined external metadata entry.
	const doc: VbaDoc | undefined =
		symbol.doc ?? ctx.docRegistry?.lookup(symbol.name, moduleName);
	if (hasDocContent(doc)) {
		info.documentation = renderDocMarkdown(doc);
	}
	return info;
}

/**
 * A string that names a procedure, `Application.Run "Demo.BuildReport"` or a
 * handler string such as ReDim's `.OnClick "Demo.BuildReport"`: the procedure
 * it names (issue #217).
 */
function resolveMacroNameHover(source: string, offset: number, ctx: HoverContext): HoverInfo | undefined {
	const macro = macroNameStringAt(source, offset, ctx);
	const target = macro ? macroNameTarget(macro.text, ctx) : undefined;
	if (!macro || !target) {
		return undefined;
	}
	const span: Span = { start: macro.contentSpan.start, end: macro.contentSpan.end };
	return resolveProjectProcedureHover(target.name, { ...ctx, projectProcedures: [target] }, span);
}

function resolveProjectProcedureHover(
	name: string,
	ctx: HoverContext,
	span: Span,
): HoverInfo | undefined {
	const matches = (ctx.projectProcedures ?? []).filter(
		(procedure) => procedure.name.toLowerCase() === name.toLowerCase(),
	);
	if (matches.length === 0) {
		return undefined;
	}
	if (matches.length > 1) {
		return {
			signature: name,
			details: [
				t('vba.hover.ambiguousProjectProcedure'),
				t('vba.hover.candidates', { candidates: matches.map((procedure) => procedure.moduleName).join(', ') }),
			],
			span,
		};
	}
	const procedure = matches[0];
	const details = [
		t('vba.hover.declaredInModule', { moduleName: procedure.moduleName }),
		t('vba.hover.visibility', { visibility: procedure.visibility ?? 'Public' }),
	];
	if (procedure.external) {
		details.push(t('vba.hover.externalDeclaration'));
		if (procedure.libName) {
			details.push(t('vba.hover.lib', { libName: procedure.libName }));
		}
		if (procedure.aliasName) {
			details.push(t('vba.hover.alias', { aliasName: procedure.aliasName }));
		}
	}
	const info: HoverInfo = {
		signature: procedureDeclarationSignature(procedure, { includePassing: true }),
		details,
		span,
	};
	const doc: VbaDoc | undefined =
		procedure.doc ?? ctx.docRegistry?.lookup(procedure.name, procedure.moduleName);
	if (hasDocContent(doc)) {
		info.documentation = renderDocMarkdown(doc);
	}
	return info;
}

/** Signature and detail for each module surface a bare name can resolve to. */
const MODULE_SURFACE_HOVER: Record<string, { signature: (name: string) => string; detail: () => string }> = {
	standardModule: { signature: (name) => `Module ${name}`, detail: () => t('vba.hover.standardModule') },
	class: { signature: (name) => `Class ${name}`, detail: () => t('vba.hover.classModule') },
	document: { signature: (name) => t('vba.hover.documentModuleNamed', { name }), detail: () => t('vba.hover.documentModule') },
	userform: { signature: (name) => `UserForm ${name}`, detail: () => t('vba.hover.userForm') },
};

function resolveProjectModuleHover(
	name: string,
	ctx: HoverContext,
	span: Span,
): HoverInfo | undefined {
	// Any object-module surface answers, not only standard modules: a class with a predeclared
	// instance (or a UserForm, or a document module) is a bare receiver too, and hovering
	// `ROneCOne` in `ROneCOne.DataView(...)` should describe it the way completion resolves it.
	// `userType` surfaces are excluded: a UDT name is not a value an expression starts from.
	const surface = (ctx.projectClassMembers ?? []).find(
		(item) => item.kind in MODULE_SURFACE_HOVER &&
			item.name.toLowerCase() === name.toLowerCase(),
	);
	if (!surface) {
		return undefined;
	}
	const hover = MODULE_SURFACE_HOVER[surface.kind];
	const doc = hasDocContent(surface.doc)
		? renderDocMarkdown(surface.doc)
		: externalDocMarkdown(ctx, surface.name);
	return {
		signature: hover.signature(surface.name),
		details: [hover.detail()],
		span,
		documentation: doc,
	};
}

interface HoverSymbolIndex {
	procedures: VbaSymbol[];
	ordered: boolean;
	top: ReadonlyMap<string, VbaSymbol>;
	enumMembers: ReadonlyMap<string, VbaSymbol>;
	locals: WeakMap<VbaSymbol, ReadonlyMap<string, VbaSymbol>>;
}

// The borrowed editor symbol graph is immutable; output and external docs stay fresh.
const HOVER_SYMBOL_INDEXES = new WeakMap<ModuleSymbols, HoverSymbolIndex>();

function firstSymbolsByName(symbols: readonly VbaSymbol[]): Map<string, VbaSymbol> {
	const first = new Map<string, VbaSymbol>();
	for (const symbol of symbols) {
		const lower = symbol.name.toLowerCase();
		if (!first.has(lower)) { first.set(lower, symbol); }
	}
	return first;
}

function hoverSymbolIndex(module: ModuleSymbols): HoverSymbolIndex {
	const cached = HOVER_SYMBOL_INDEXES.get(module);
	if (cached) { return cached; }
	const procedures: VbaSymbol[] = [];
	let ordered = true;
	for (const symbol of module.all) {
		if (!isProcedureKind(symbol.kind)) { continue; }
		const previous = procedures[procedures.length - 1];
		if (symbol.fullSpan.start > symbol.fullSpan.end || previous && previous.fullSpan.end > symbol.fullSpan.start) { ordered = false; }
		procedures.push(symbol);
	}
	const top = firstSymbolsByName(module.root.children ?? []);
	const enumMembers = new Map<string, VbaSymbol>();
	for (const symbol of module.root.children ?? []) {
		if (symbol.kind !== 'enum') { continue; }
		for (const member of symbol.children ?? []) {
			const lower = member.name.toLowerCase();
			if (!enumMembers.has(lower)) { enumMembers.set(lower, member); }
		}
	}
	const index = { procedures, ordered, top, enumMembers, locals: new WeakMap<VbaSymbol, ReadonlyMap<string, VbaSymbol>>() };
	HOVER_SYMBOL_INDEXES.set(module, index);
	return index;
}

function enclosingHoverProcedure(index: HoverSymbolIndex, offset: number): VbaSymbol | undefined {
	if (!index.ordered) { return index.procedures.find(symbol => contains(symbol.fullSpan, offset)); }
	// Lower-bound by inclusive end preserves the first match at touching spans.
	let lo = 0, hi = index.procedures.length;
	while (lo < hi) {
		const mid = (lo + hi) >>> 1;
		if (index.procedures[mid].fullSpan.end < offset) { lo = mid + 1; }
		else { hi = mid; }
	}
	const symbol = index.procedures[lo];
	return symbol && contains(symbol.fullSpan, offset) ? symbol : undefined;
}

// Only read-only editor snapshots reach buildSymbolHover. Keep the immutable
// signature with its symbol; details, documentation and spans stay request-local.
const PROCEDURE_HOVER_SIGNATURES = new WeakMap<VbaSymbol, string>();

/** Finds the user symbol the cursor resolves to, or undefined. */
function findUserSymbol(
	source: string,
	offset: number,
	name: string,
	ctx: HoverContext,
	moduleName: string,
): VbaSymbol | undefined {
	let mod;
	try {
		mod = editorModuleSymbols(moduleName, ctx.moduleKind ?? 'standard', source);
	} catch {
		return undefined;
	}
	const index = hoverSymbolIndex(mod);
	const lower = name.toLowerCase();
	const enclosing = enclosingHoverProcedure(index, offset);
	if (enclosing) {
		let locals = index.locals.get(enclosing);
		if (!locals) {
			locals = firstSymbolsByName(enclosing.children ?? []);
			index.locals.set(enclosing, locals);
		}
		const local = locals.get(lower);
		if (local) { return local; }
	} else {
		const enclosingType = (mod.root.children ?? []).find(
			(s) => s.kind === 'type' && contains(s.fullSpan, offset),
		);
		const field = enclosingType?.children?.find((f) => f.name.toLowerCase() === lower);
		if (field) { return field; }
	}
	return index.top.get(lower) ?? index.enumMembers.get(lower);

}

const PROC_KEYWORD: Record<string, string> = {
	sub: 'Sub',
	function: 'Function',
	propertyGet: 'Property Get',
	propertyLet: 'Property Let',
	propertySet: 'Property Set',
};

/** Renders the signature line and detail lines for a user symbol. */
function buildSymbolHover(
	symbol: VbaSymbol,
	moduleName: string,
	span: Span,
): HoverInfo {
	const details: string[] = [];
	let signature: string;

	if (isProcedureKind(symbol.kind)) {
		const cached = PROCEDURE_HOVER_SIGNATURES.get(symbol);
		if (cached !== undefined) {
			signature = cached;
		} else {
			const keyword = PROC_KEYWORD[symbol.kind] ?? 'Sub';
			// Each parameter as the declaration wrote it: ByVal or ByRef, Optional
			// in brackets with its default, ParamArray, and an array's `()`; the
			// same facts a caller in another module is shown (issue #1748).
			const params = procedureParamsFromSymbol(symbol, { includePassing: true })
				.map((param) => formatProcedureParamLabel(param, { includePassing: true }))
				.join(', ');
			const ret = symbol.asType ? ` As ${symbol.asType}` : '';
			signature = `${keyword} ${symbol.name}(${params})${ret}`;
			PROCEDURE_HOVER_SIGNATURES.set(symbol, signature);
		}
		details.push(t('vba.hover.declaredInModule', { moduleName }));
		details.push(t('vba.hover.visibility', { visibility: symbol.visibility ?? 'Public' }));
	} else if (symbol.kind === 'declare') {
		const callable = procedureSignatureFromSymbol(symbol);
		signature = callable ? procedureDeclarationSignature(callable) : `Declare ${symbol.name}`;
		details.push(t('vba.hover.declaredInModule', { moduleName }));
		details.push(t('vba.hover.visibility', { visibility: symbol.visibility ?? 'Public' }));
		details.push(t('vba.hover.externalDeclaration'));
		if (symbol.libName) {
			details.push(t('vba.hover.lib', { libName: symbol.libName }));
		}
		if (symbol.aliasName) {
			details.push(t('vba.hover.alias', { aliasName: symbol.aliasName }));
		}
	} else if (symbol.kind === 'enum') {
		signature = `Enum ${symbol.name}`;
		details.push(t('vba.hover.declaredInModule', { moduleName }));
		details.push(t('vba.hover.visibility', { visibility: symbol.visibility ?? 'Public' }));
	} else if (symbol.kind === 'type') {
		signature = `Type ${symbol.name}`;
		details.push(t('vba.hover.declaredInModule', { moduleName }));
		details.push(t('vba.hover.visibility', { visibility: symbol.visibility ?? 'Public' }));
	} else if (symbol.kind === 'enumMember') {
		signature = symbol.name;
		details.push(t('vba.hover.memberOfEnum', { container: symbol.containerName ?? '' }).trimEnd());
	} else if (symbol.kind === 'typeField') {
		const arraySuffix = symbolArraySuffix(symbol);
		const as = symbolAsClause(symbol);
		signature = `${symbol.name}${arraySuffix}${as}`;
		details.push(t('vba.hover.fieldOfType', { container: symbol.containerName ?? '' }).trimEnd());
	} else {
		// Variables, parameters, and constants.
		const prefix = symbol.kind === 'constant' ? 'Const ' : '';
		const arraySuffix = symbolArraySuffix(symbol);
		const as = symbolAsClause(symbol);
		const initializer =
			symbol.kind === 'constant' && symbol.defaultRaw ? ` = ${symbol.defaultRaw}` : '';
		signature = `${prefix}${symbol.name}${arraySuffix}${as}${initializer}`;
		if (symbol.kind === 'parameter' || symbol.kind === 'localVariable') {
			if (symbol.containerName) {
				details.push(
					symbol.kind === 'parameter'
						? t('vba.hover.parameterIn', { container: symbol.containerName })
						: t('vba.hover.localIn', { container: symbol.containerName }),
				);
			}
		} else {
			details.push(t('vba.hover.declaredInModule', { moduleName }));
			if (symbol.visibility) {
				details.push(t('vba.hover.visibility', { visibility: symbol.visibility }));
			}
		}
	}

	return { signature, details, span };
}

function symbolArraySuffix(symbol: VbaSymbol): string {
	if (!symbol.isArray && !symbol.paramArray) {
		return '';
	}
	return symbol.arrayBounds ? `(${symbol.arrayBounds})` : '()';
}

/**
 * Resolves hover for a local array implicitly declared via `ReDim` (without a
 * prior `Dim`, valid when `Option Explicit` is absent). Scans only the
 * enclosing procedure so undeclared-variable diagnostics remain unaffected.
 */
function findRedimArrayHover(
	source: string,
	offset: number,
	name: string,
	ctx: HoverContext,
	moduleName: string,
	span: Span,
): HoverInfo | undefined {
	let mod;
	try {
		mod = editorModuleSymbols(moduleName, ctx.moduleKind ?? 'standard', source);
	} catch {
		return undefined;
	}
	const enclosing = enclosingHoverProcedure(hoverSymbolIndex(mod), offset);
	if (!enclosing) {
		return undefined;
	}
	const procText = source.slice(enclosing.fullSpan.start, enclosing.fullSpan.end);
	const lower = name.toLowerCase();
	// Match `ReDim [Preserve] <decl>, <decl>, ...` on logical lines.
	const redimLineRe = /^[ \t]*(?:\d+[ \t]+)?ReDim\b(?:[ \t]+Preserve\b)?[ \t]+([^\r\n':]+)/gim;
	for (const lineMatch of procText.matchAll(redimLineRe)) {
		const clause = lineMatch[1];
		// Split top-level comma-separated declarators (respecting parentheses in bounds).
		const parts: string[] = [];
		let depth = 0;
		let start = 0;
		for (let i = 0; i < clause.length; i++) {
			const ch = clause[i];
			if (ch === '(') { depth++; }
			else if (ch === ')' && depth > 0) { depth--; }
			else if (ch === ',' && depth === 0) {
				parts.push(clause.slice(start, i));
				start = i + 1;
			}
		}
		parts.push(clause.slice(start));
		for (const part of parts) {
			const declMatch = /^\s*([A-Za-z_][A-Za-z0-9_]*)\s*\(([^)]*)\)(?:\s+As\s+(?:New\s+)?([A-Za-z_][A-Za-z0-9_.]*(?:\s*\*\s*\S+)?))?/i.exec(part);
			if (!declMatch || declMatch[1].toLowerCase() !== lower) {
				continue;
			}
			const declName = declMatch[1];
			const bounds = declMatch[2].trim();
			const asType = declMatch[3]?.trim();
			const signature = `${declName}(${bounds})${asType ? ` As ${asType}` : ''}`;
			return {
				signature,
				details: [t('vba.hover.localIn', { container: enclosing.name })],
				span,
			};
		}
	}
	return undefined;
}

function symbolAsClause(symbol: VbaSymbol): string {
	if (!symbol.asType) {
		return '';
	}
	const fixedLength = symbol.fixedLength ? ` * ${symbol.fixedLength}` : '';
	return ` As ${symbol.asType}${fixedLength}`;
}
