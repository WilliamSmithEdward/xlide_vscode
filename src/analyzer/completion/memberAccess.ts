// Member-access completion resolver.
//
// Given VBA source and a cursor offset positioned just after a member-access dot
// (e.g. `ThisWorkbook.`, `ws.Range("A1").`), this resolves the type of the
// receiver expression and returns the verified host members available on it.
//
// Pure analyzer code: depends only on the lexer, parser, and host model, never
// on vscode. See docs/xlide_vba_language_service_roadmap.md (Host-Context Member
// Completion addendum).

import type { VbaToken } from '../lexer/tokenKinds';
import type { HostMemberKind } from '../host/excelObjectModel';
import { getHostType } from '../host/hostModel';
import type {
	VbaProjectClassMember,
	VbaProjectClassMemberDefinition,
	VbaProjectClassMembers,
} from '../symbols/symbolModel';
import {
	PROJECT_TYPE_PREFIX,
	isExplicitElementAccessor,
	isLateBoundTypeKey,
	memberTakesOwnArguments,
	parseCombinedTypeKey,
	precedesLeadingMemberDot,
	privateMemberNames,
	projectClassMembersByName,
	projectClassMembersIndex,
	projectMemberNamed,
	signatureDeclaresParameters,
	surfaceMemberNamed,
	type ExhaustiveMemberSurface,
	type MemberCompletion,
	type MemberCompletionContext,
	type MemberPresenceSurface,
	type MemberSurface,
	type ResolvedMemberSurface,
} from './memberAccessTypes';
import {
	completionFromSurfaceMember,
	hostReceiverTypesOf,
	memberSurfaceForType,
	msFormsControlMembers,
} from './memberAccessSurface';
import {
	completionMemberPrefix,
	precededByMemberAccessDot,
	prefixSignificantTokens,
	receiverTypeFromTokens,
} from './memberAccessReceiver';

export {
	isExplicitElementAccessor,
	isLateBoundTypeKey,
	memberTakesOwnArguments,
	msFormsControlMembers,
	precededByMemberAccessDot,
	precedesLeadingMemberDot,
	projectClassMembersIndex,
	signatureDeclaresParameters,
	type ExhaustiveMemberSurface,
	type MemberCompletion,
	type MemberCompletionContext,
	type MemberPresenceSurface,
	type ResolvedMemberSurface,
};

/** Whether suggestions exist, without materializing rows or rendering documentation. */
export function hasMemberCompletions(
	source: string,
	offset: number,
	ctx: MemberCompletionContext = {},
): boolean {
	return memberCompletionStatus(source, offset, ctx) === true;
}

/**
 * True/false for a known surface; undefined when the receiver still needs
 * context or the caret has moved past the member name.
 */
export function memberCompletionStatus(
	source: string,
	offset: number,
	ctx: MemberCompletionContext = {},
): boolean | undefined {
	const hit = memberSurfaceAtCaret(source, offset, ctx);
	if (!hit) { return undefined; }
	const prefix = hit.typedPrefix.toLowerCase();
	return hit.surface.members.some(mem => !mem.hidden && mem.name.toLowerCase().startsWith(prefix));
}

/**
 * Resolves the member completions available at `offset`. Returns an empty array
 * when the cursor is not in a member-access position or the receiver type
 * cannot be resolved to a known host or source-backed project type.
 */
export function resolveMemberCompletions(
	source: string,
	offset: number,
	ctx: MemberCompletionContext = {},
): MemberCompletion[] {
	const hit = memberSurfaceAtCaret(source, offset, ctx);
	if (!hit) {
		return [];
	}
	const { currentType, surface, typedPrefix } = hit;
	const lowerPrefix = typedPrefix.toLowerCase();
	return surface.members
		.filter((mem) => mem.name.toLowerCase().startsWith(lowerPrefix))
		// OFFERED is narrower than KNOWN (issue #56): a member the type
		// library marks hidden or restricted, or whose name VBA cannot write
		// at all, is still resolved, hovered and coloured - code that names
		// one is real code - but it is never proposed, because accepting the
		// proposal would produce something the VBE refuses to compile.
		.filter((mem) => !mem.hidden)
		.map((mem) => completionFromSurfaceMember(currentType, surface, mem, ctx));
}

/**
 * Resolves the single member named `memberName` at `offset` without building
 * completion rows (and rendering documentation) for the whole member surface.
 */
export function resolveMemberCompletionNamed(
	source: string,
	offset: number,
	memberName: string,
	ctx: MemberCompletionContext = {},
): MemberCompletion | undefined {
	const hit = memberSurfaceAtDot(source, offset, ctx);
	if (!hit) {
		return undefined;
	}
	const mem = surfaceMemberNamed(hit.surface, memberName);
	return mem
		? completionFromSurfaceMember(hit.currentType, hit.surface, mem, ctx)
		: undefined;
}

/**
 * The kind of the HOST member named `memberName` ending at `offset`, or
 * undefined when the receiver is not a host object or carries no such member.
 *
 * Semantic-token painting calls this once per member-access dot in a module, so
 * it stops at the member's kind rather than building a completion row. The
 * receiver is resolved exactly the way hover resolves it, which is the point:
 * what the editor can describe is what it should be willing to color.
 */
export function resolveHostMemberKindAt(
	source: string,
	offset: number,
	memberName: string,
	ctx: MemberCompletionContext = {},
): HostMemberKind | undefined {
	const hit = memberSurfaceAtDot(source, offset, ctx);
	if (!hit || !hostReceiverTypesOf(hit.currentType).some((type) => getHostType(type, ctx.model))) {
		return undefined;
	}
	if (ctx.memberSurfaceCache) {
		return surfaceMemberNamed(hit.surface, memberName)?.kind;
	}
	const lowerName = memberName.toLowerCase();
	return hit.surface.members.find((member) => member.name.toLowerCase() === lowerName)?.kind;
}

/**
 * Resolves just the source definition locations of the member named
 * `memberName` ending at `offset`. Reference/rename providers call this once
 * per textual occurrence, so it skips completion-row construction (signature
 * lookup, documentation markdown) and bails on a cheap char-level scan when
 * no member-access dot precedes the name. Callers that already hold the
 * module's significant prefix tokens can pass them to skip the tokenization.
 */
export function resolveMemberDefinitionsAt(
	source: string,
	offset: number,
	memberName: string,
	ctx: MemberCompletionContext = {},
	prefixTokens?: VbaToken[],
): readonly VbaProjectClassMemberDefinition[] {
	const safeOffset = Math.max(0, Math.min(offset, source.length));
	const bracketed = source[safeOffset - 1] === ']' && source[safeOffset - memberName.length - 2] === '['
		&& source.slice(safeOffset - memberName.length - 1, safeOffset - 1).toLowerCase() === memberName.toLowerCase();
	if (!precededByMemberAccessDot(source, safeOffset - memberName.length - (bracketed ? 2 : 0))) {
		return [];
	}
	// Only trust supplied tokens that end exactly with the member name; when a
	// surrounding token swallows the name (e.g. a bracketed identifier), fall
	// back to tokenizing the prefix so behavior matches the unsliced path.
	const last = prefixTokens?.[prefixTokens.length - 1];
	const tokens =
		last && last.end === safeOffset &&
		last.rawText.toLowerCase() === memberName.toLowerCase()
			? prefixTokens
			: undefined;
	const hit = memberSurfaceAtDot(source, safeOffset, ctx, tokens);
	if (!hit) {
		return [];
	}
	if (ctx.memberSurfaceCache) {
		return surfaceMemberNamed(hit.surface, memberName)?.definitions ?? [];
	}
	const lowerName = memberName.toLowerCase();
	return hit.surface.members.find((m) => m.name.toLowerCase() === lowerName)
		?.definitions ?? [];
}

/**
 * The surface a menu at the caret lists from. A member name the caret has
 * moved past (`Debug.Print `) is finished, so no member list is open there.
 */
function memberSurfaceAtCaret(
	source: string,
	offset: number,
	ctx: MemberCompletionContext,
): { currentType: string; surface: MemberSurface; typedPrefix: string } | undefined {
	return memberSurfaceAtDot(source, offset, ctx, undefined, true);
}

function memberSurfaceAtDot(
	source: string,
	offset: number,
	ctx: MemberCompletionContext,
	prefixTokens?: VbaToken[],
	prefixAtCaret = false,
): { currentType: string; surface: MemberSurface; typedPrefix: string } | undefined {
	// Keep newline tokens: they mark statement boundaries so a dangling
	// member-access dot on a previous line is not merged into this chain.
	const tokens = prefixTokens ?? prefixSignificantTokens(source, offset, ctx);
	if (tokens.length === 0) {
		return undefined;
	}

	// Identify the typed member prefix (text after the dot) and the dot itself,
	// including glued string-function `$` suffixes such as `VBA.Left$` / `Strings.Trim$`.
	const peeled = peelMemberDotPosition(tokens, offset, prefixAtCaret);
	if (!peeled) {
		return undefined;
	}
	const { dotIndex: i, typedPrefix } = peeled;
	// tokens[i] is the member-access dot; the receiver chain ends at i-1.
	const currentType = receiverTypeFromTokens(tokens, i, source, offset, ctx);
	if (!currentType) {
		return undefined;
	}
	const surface = memberSurfaceForType(currentType, ctx);
	if (!surface) {
		return undefined;
	}
	return { currentType, surface, typedPrefix };
}

function peelMemberDotPosition(
	tokens: readonly VbaToken[],
	offset: number,
	prefixAtCaret: boolean,
): { dotIndex: number; typedPrefix: string } | undefined {
	let i = tokens.length - 1;
	let typedPrefix = '';
	if (
		tokens[i].rawText === '$'
		&& i > 1
		&& tokens[i - 1].end === tokens[i].start
		&& tokens[i - 2].rawText === '.'
	) {
		const basePrefix = completionMemberPrefix(tokens[i - 1]);
		if (basePrefix !== undefined) {
			if (prefixAtCaret && tokens[i].end !== offset) {
				return undefined;
			}
			typedPrefix = `${basePrefix}$`;
			i -= 2;
		}
	} else {
		const memberPrefix = completionMemberPrefix(tokens[i]);
		if (memberPrefix !== undefined && i > 0 && tokens[i - 1].rawText === '.') {
			if (prefixAtCaret && tokens[i].end !== offset) {
				return undefined;
			}
			typedPrefix = memberPrefix;
			i -= 1;
		}
	}
	if (i < 0 || tokens[i].rawText !== '.') {
		return undefined;
	}
	return { dotIndex: i, typedPrefix };
}

/**
 * Resolves the complete source/host member surface at a member-access dot,
 * including empty-but-exhaustive project surfaces that cannot be represented by
 * completion rows alone.
 */
export function resolveMemberSurfaceAt(
	source: string,
	offset: number,
	ctx: MemberCompletionContext = {},
): ResolvedMemberSurface | undefined {
	const currentType = resolveReceiverTypeAt(source, offset, ctx);
	if (!currentType) {
		return undefined;
	}
	const surface = memberSurfaceForType(currentType, ctx);
	if (!surface) {
		return undefined;
	}
	return {
		owner: surface.owner,
		exhaustive: surface.exhaustive,
		members: surface.members.map((mem) =>
			completionFromSurfaceMember(currentType, surface, mem, ctx),
		),
	};
}

/** Known public members, including non-exhaustive host/designer surfaces. */
export function resolveMemberPresenceSurfaceAt(
	source: string,
	offset: number,
	ctx: MemberCompletionContext = {},
): MemberPresenceSurface | undefined {
	const surface = memberPresenceSurfaceAt(source, offset, ctx, false);
	return surface ? {
		owner: surface.owner,
		exhaustive: surface.exhaustive,
		hasMember: (memberName) => surfaceMemberNamed(surface, memberName) !== undefined,
	} : undefined;
}

function memberPresenceSurfaceAt(
	source: string,
	offset: number,
	ctx: MemberCompletionContext,
	exhaustiveOnly: boolean,
): MemberSurface | undefined {
	const currentType = resolveReceiverTypeAt(source, offset, ctx);
	const surface = currentType ? memberSurfaceForType(currentType, ctx) : undefined;
	return surface && (!exhaustiveOnly || surface.exhaustive) ? surface : undefined;
}

/**
 * The member surface of the receiver ending at `offset` when the surface can
 * prove a member absent, without building a completion row for every member
 * (issue #139). The member-not-found rules ask this for every dot in a
 * module and only ever test one name against it.
 */
export function resolveExhaustiveMemberSurfaceAt(
	source: string,
	offset: number,
	ctx: MemberCompletionContext = {},
): ExhaustiveMemberSurface | undefined {
	const surface = memberPresenceSurfaceAt(source, offset, ctx, true);
	if (!surface) {
		return undefined;
	}
	return {
		owner: surface.owner,
		hasMember: (memberName) => surfaceMemberNamed(surface, memberName) !== undefined,
	};
}

/**
 * The owner to name when a reference reaches a Private member of a project
 * module through an object - `Sheet1.Secret()` from anywhere, `Me.Secret()`
 * inside Sheet1 - where the rest of the surface cannot prove absence. VBA
 * refuses each, "Method or data member not found" (issue #219, measured in
 * Excel 16.0). Undefined when the member is not Private there, or the
 * surface has a public member of that name.
 */
export function privateMemberOwnerAt(
	source: string,
	offset: number,
	memberName: string,
	ctx: MemberCompletionContext = {},
): string | undefined {
	const projectTypes = projectClassMembersByName(ctx);
	if (projectTypes.size === 0) { return undefined; }
	const currentType = resolveReceiverTypeAt(source, offset, ctx);
	if (!currentType) {
		return undefined;
	}
	const projectKey = parseCombinedTypeKey(currentType)?.projectKey
		?? (currentType.startsWith(PROJECT_TYPE_PREFIX) ? currentType.slice(PROJECT_TYPE_PREFIX.length) : undefined);
	const projectType = projectKey ? projectTypes.get(projectKey) : undefined;
	const lower = memberName.toLowerCase();
	if (!projectType?.privateMembers || !privateMemberNames(projectType.privateMembers, ctx).has(lower)) {
		return undefined;
	}
	const surface = memberSurfaceForType(currentType, ctx);
	return surface && surfaceMemberNamed(surface, memberName) ? undefined : projectType.name;
}

/** The project type (class, form, document) a receiver resolves to, if any. */
export function projectTypeAt(
	source: string,
	offset: number,
	ctx: MemberCompletionContext = {},
): VbaProjectClassMembers | undefined {
	const projectTypes = projectClassMembersByName(ctx);
	if (projectTypes.size === 0) { return undefined; }
	const currentType = resolveReceiverTypeAt(source, offset, ctx);
	if (!currentType) {
		return undefined;
	}
	const projectKey = parseCombinedTypeKey(currentType)?.projectKey
		?? (currentType.startsWith(PROJECT_TYPE_PREFIX) ? currentType.slice(PROJECT_TYPE_PREFIX.length) : undefined);
	return projectKey ? projectTypes.get(projectKey) : undefined;
}

/** The member of a project class module a reference reaches, if the receiver is one. */
export function projectClassMemberAt(
	source: string,
	offset: number,
	memberName: string,
	ctx: MemberCompletionContext = {},
): VbaProjectClassMember | undefined {
	const projectType = projectTypeAt(source, offset, ctx);
	if (projectType?.kind !== 'class') {
		return undefined;
	}
	const lower = memberName.toLowerCase();
	return projectMemberNamed(projectType, lower, ctx);
}

/**
 * Resolves the qualified host type whose members are accessible at a
 * member-access dot ending the text before `offset`. Returns undefined when the
 * cursor is not in a member-access position or the receiver cannot be resolved.
 *
 * Used by hover to describe `receiver.member` symbols; the dot may be followed
 * by a partially typed member name, which is ignored here.
 */
export function resolveReceiverTypeAt(
	source: string,
	offset: number,
	ctx: MemberCompletionContext = {},
): string | undefined {
	const tokens = prefixSignificantTokens(source, offset, ctx);
	if (tokens.length === 0) {
		return undefined;
	}
	const peeled = peelMemberDotPosition(tokens, offset, false);
	if (!peeled) {
		return undefined;
	}
	return receiverTypeFromTokens(tokens, peeled.dotIndex, source, offset, ctx);
}
