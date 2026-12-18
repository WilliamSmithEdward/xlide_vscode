import { parseModule } from '../parser/parseModule';
import { blockHeaderLineSpan } from '../parser/physicalLineSpans';
import type { ModuleNode, ProcedureNode, ProcKind, Span } from '../parser/nodes';
import { detectEol } from '../../vbaSourceScan';
import { refactor, refuse, type VbaRefactorResult } from './refactorTypes';
import { lookupModuleSource } from './shared';
import { isRefactorObjectType } from './typeKinds';
import { t } from '../i18n';

/**
 * Implement Interface: a stub for every member an `Implements` promises and
 * the class has not written yet.
 *
 * Signatures are COPIED from the interface's own source text rather than
 * rebuilt from a symbol table. A rebuilt signature drifts - a missing
 * `Optional`, a lost `ParamArray`, a `ByRef` turned `ByVal` - and VBA rejects
 * an implementing member whose signature does not match to the letter, so the
 * copy is the only version that is always right.
 *
 * Bodies raise rather than return. A stub that silently returns the default
 * value is a bug that compiles, runs, and reports nothing.
 */

const NOT_IMPLEMENTED = "Err.Raise 5 'TODO: implement this interface member";

export interface ImplementInterfaceInput {
	/** The implementing class. */
	source: string;
	/** Which interface, when the class implements more than one. */
	interfaceName?: string;
	/** The source of every module the project has, keyed by module name. */
	moduleSources: Readonly<Record<string, string>>;
}

export function implementInterface(input: ImplementInterfaceInput): VbaRefactorResult {
	const implemented = implementsNames(input.source);
	if (implemented.length === 0) {
		return refuse(t('vba.refactor.implementInterface.noInterface'));
	}

	const wanted = input.interfaceName
		?? (implemented.length === 1 ? implemented[0] : undefined);
	if (!wanted) {
		return refuse(t('vba.refactor.implementInterface.multipleInterfaces', { interfaces: implemented.join(', ') }));
	}
	const name = implemented.find((n) => n.toLowerCase() === wanted.toLowerCase());
	if (!name) {
		return refuse(t('vba.refactor.implementInterface.doesNotImplement', { name: wanted }));
	}

	const interfaceSource = lookupModuleSource(input.moduleSources, name);
	if (interfaceSource === undefined) {
		return refuse(t('vba.refactor.shared.projectMissingModule', { name }));
	}

	const members = publicMembersOf(interfaceSource);
	if (members.length === 0) {
		return refuse(t('vba.refactor.implementInterface.noPublicMembers', { name }));
	}

	// The refusal checks above do not need the implementing class AST.
	const module: ModuleNode = parseModule(input.source);

	const requiredNames = new Set(members.map(member => `${name}_${member.name}`.toLowerCase()));
	const kindsByName = new Map<string, Set<ProcKind>>();
	for (const member of module.members) {
		if (member.kind !== 'Procedure') { continue; }
		const key = member.name.toLowerCase();
		if (!requiredNames.has(key)) { continue; }
		let kinds = kindsByName.get(key);
		if (!kinds) { kinds = new Set(); kindsByName.set(key, kinds); }
		kinds.add(member.procKind);
	}
	const missing: InterfaceMember[] = [];
	for (const member of members) {
		const qualifiedName = `${name}_${member.name}`;
		const kinds = kindsByName.get(qualifiedName.toLowerCase());
		if (kinds?.has(member.procKind)) { continue; }
		// Property Get/Let/Set may share a name; Sub/Function cannot share one
		// with a different callable kind. Refuse instead of creating a collision.
		if (kinds && (member.procKind === 'Sub' || member.procKind === 'Function'
			|| kinds.has('Sub') || kinds.has('Function'))) {
			return refuse(t('vba.refactor.implementInterface.memberKindCollision', { qualifiedName, interfaceName: name }));
		}
		missing.push(member);
	}
	if (missing.length === 0) {
		return refuse(t('vba.refactor.implementInterface.alreadyImplemented', { name }));
	}

	const eol = detectEol(input.source);
	const stubs = missing
		.map((member) => stubFor(name, member, eol))
		.join(eol + eol);
	const at = input.source.length;

	return refactor(
		missing.length === 1
			? t('vba.refactor.implementInterface.titleSingle', { name })
			: t('vba.refactor.implementInterface.titlePlural', { count: missing.length, name }),
		[{
			span: { start: at, end: at },
			newText: (input.source.endsWith(eol) ? '' : eol) + eol + stubs + eol,
		}],
	);
}

/** A member the interface promises, with its header copied verbatim. */
interface InterfaceMember {
	name: string;
	procKind: ProcKind;
	/** Declared-name token relative to signature; absent on incomplete syntax. */
	nameSpan?: Span;
	/** `Property Get Total() As Long`, exactly as the interface writes it. */
	signature: string;
	/** The keyword that closes it: Sub, Function or Property. */
	closer: string;
}

/**
 * The public members of an interface module. A public FIELD counts: VBA
 * exposes `Public Total As Long` on an interface as a Get/Let pair, and a
 * class that implements the interface has to write both.
 */
function publicMembersOf(source: string): InterfaceMember[] {
	const module = parseModule(source);
	const localValueTypes = new Set(
		module.members
			.filter((member) => member.kind === 'Enum' || member.kind === 'Type')
			.map((member) => member.name.toLowerCase()),
	);
	const out: InterfaceMember[] = [];
	for (const member of module.members) {
		if (member.kind === 'Procedure') {
			if (/^private$/i.test(member.modifiers.find((m) => /^(public|private|friend)$/i.test(m)) ?? '')) {
				continue;
			}
			out.push({
				name: member.name,
				procKind: member.procKind,
				...headerText(source, member),
				closer: closerFor(member.procKind),
			});
			continue;
		}
		if (member.kind === 'VariableGroup' && /^public$/i.test(member.modifier) && !member.isConst) {
			for (const decl of member.declarations) {
				const type = decl.asType ?? 'Variant';
				const isVariant = type.trim().toLowerCase() === 'variant';
				const isObject = isRefactorObjectType(type) && !localValueTypes.has(type.trim().toLowerCase());
				const fieldName = decl.nameSpan && source[decl.nameSpan.start] === '[' ? `[${decl.name}]` : decl.name;
				out.push({
					name: decl.name,
					procKind: 'PropertyGet',
					signature: `Property Get ${fieldName}() As ${type}`,
					nameSpan: { start: 'Property Get '.length, end: 'Property Get '.length + fieldName.length },
					closer: 'Property',
				});
				if (!isObject || isVariant) {
					const letPrefix = 'Property Let ';
					out.push({
						name: decl.name,
						procKind: 'PropertyLet',
						signature: `${letPrefix}${fieldName}(ByVal RHS As ${type})`,
						nameSpan: { start: letPrefix.length, end: letPrefix.length + fieldName.length },
						closer: 'Property',
					});
				}
				if (isObject || isVariant) {
					const setPrefix = 'Property Set ';
					out.push({
						name: decl.name,
						procKind: 'PropertySet',
						signature: `${setPrefix}${fieldName}(ByVal RHS As ${type})`,
						nameSpan: { start: setPrefix.length, end: setPrefix.length + fieldName.length },
						closer: 'Property',
					});
				}
			}
		}
	}
	return out;
}

/**
 * The member's header line as the interface wrote it, minus its access
 * modifier: an implementing member is always Private, and VBA rejects it
 * otherwise.
 */
function headerText(source: string, member: ProcedureNode): Pick<InterfaceMember, 'signature' | 'nameSpan'> {
	const header = blockHeaderLineSpan(source, member.span);
	const line = source.slice(header.start, header.end);
	// Strip any single-line `: End Sub|Function|Property` suffix on an empty interface stub.
	const withoutInlineEnd = line.replace(/\s*:\s*End\s+(?:Sub|Function|Property)\b.*$/i, '');
	const leadTrim = withoutInlineEnd.length - withoutInlineEnd.trimStart().length;
	const trimmed = withoutInlineEnd.trim();
	// Handle both `Public Static Sub` and `Static Public Sub`.
	const visibilityMatch = /^(Static\s+)?(?:Public|Private|Friend)\s+/i.exec(trimmed);
	const signature = visibilityMatch
		? `${visibilityMatch[1] ?? ''}${trimmed.slice(visibilityMatch[0].length)}`
		: trimmed;
	const removedBeforeName = visibilityMatch
		? leadTrim + (visibilityMatch[0].length - (visibilityMatch[1]?.length ?? 0))
		: leadTrim;
	const nameSpan = member.nameSpan ? {
		start: member.nameSpan.start - header.start - removedBeforeName,
		end: member.nameSpan.end - header.start - removedBeforeName,
	} : undefined;
	return { signature, nameSpan };
}

function closerFor(procKind: ProcedureNode['procKind']): string {
	switch (procKind) {
		case 'Sub': return 'Sub';
		case 'Function': return 'Function';
		default: return 'Property';
	}
}

function stubFor(interfaceName: string, member: InterfaceMember, eol: string): string {
	// The name VBA requires: the interface, an underscore, the member.
	const span = member.nameSpan;
	const qualifiedName = `${interfaceName}_${member.name}`;
	const writtenName = span && member.signature[span.start] === '[' ? `[${qualifiedName}]` : qualifiedName;
	const renamed = span && span.start >= 0 && span.end > span.start && span.end <= member.signature.length
		? member.signature.slice(0, span.start) + writtenName + member.signature.slice(span.end)
		: member.signature;
	return [
		`Private ${renamed}`,
		`    ${NOT_IMPLEMENTED}`,
		`End ${member.closer}`,
	].join(eol);
}

/** The interfaces an `Implements` line names, in source order. */
export function implementsNames(source: string): string[] {
	const out: string[] = [];
	for (const match of source.matchAll(/^[ \t]*Implements[ \t]+([\p{L}_][\p{L}\p{M}\p{N}_.]*)/gimu)) {
		out.push(match[1]);
	}
	return out;
}
