import { tokenize } from '../lexer/tokenize';
import { VbaToken } from '../lexer/tokenKinds';
import { isIdentLike, statementTokensCached } from '../lexer/tokenHelpers';
import { completionLineCursorContext } from './cursorContext';
import { parseModule } from '../parser/parseModule';
import {
	BodyNode,
	isLeafStatement,
	LeafStatementNode,
	ModuleNode,
	ProcedureNode,
	procedureAtOffset,
	VariableGroupNode,
} from '../parser/nodes';
import {
	resolveHostGlobal,
	resolveHostEnum,
	resolveHostGlobalMember,
} from '../host/hostModel';
import {
	resolveRuntimeObject,
	resolveVbaLibraryQualifier,
} from '../runtime/vbaRuntime';
import { projectSymbolsNamed } from '../symbols/nameResolution';
import {
	HOST_ENUM_PREFIX,
	HOST_LIBRARY_PREFIX,
	REFERENCED_PROJECT_PREFIX,
	VBA_LIBRARY_PREFIX,
	combinedTypeKey,
	isBoundary,
	isGenericObjectDeclaration,
	precedesLeadingMemberDot,
	projectClassMembersByName,
	projectMemberNamed,
	projectTypeKey,
	word,
	type ActiveWithExpression,
	type MemberCompletionContext,
	type ReceiverChain,
	type ReceiverChainSegment,
	type WithScanIndex,
} from './memberAccessTypes';
import {
	applyDefaultMemberReturnType,
	argumentsIndexResult,
	projectKeyForTypeName,
	referencedInstanceOfName,
	resolveAnyMemberReturnType,
	resolveDeclaredObjectType,
} from './memberAccessSurface';
import { resolveHostLibraryName } from './libraryMemberSurfaces';

/**
 * Char-level fast path: true when the identifier starting at `nameStart` is
 * preceded by a member-access dot, allowing for whitespace and `_` line
 * continuations (the only trivia the lexer permits between the dot and the
 * member name).
 */
export function precededByMemberAccessDot(source: string, nameStart: number): boolean {
	let i = nameStart - 1;
	for (;;) {
		while (i >= 0 && (source[i] === ' ' || source[i] === '\t')) {
			i -= 1;
		}
		if (i < 0) {
			return false;
		}
		const ch = source[i];
		if (ch === '.') {
			return true;
		}
		if (ch === '\n' || ch === '\r') {
			if (ch === '\n' && i > 0 && source[i - 1] === '\r') {
				i -= 1;
			}
			i -= 1;
			while (i >= 0 && (source[i] === ' ' || source[i] === '\t')) {
				i -= 1;
			}
			if (i < 0 || source[i] !== '_') {
				return false;
			}
			i -= 1;
			continue;
		}
		return false;
	}
}

/**
 * Significant prefix tokens (comments removed, newlines kept) for `offset`.
 * When the context carries full-source tokens and a token ends exactly at
 * `offset`, slices the shared stream instead of re-lexing the prefix; the two
 * paths produce identical tokens because the cut sits on a token boundary.
 */
export function prefixSignificantTokens(
	source: string,
	offset: number,
	ctx: MemberCompletionContext,
): VbaToken[] {
	const shared = ctx.sourceTokens;
	if (shared && shared.length > 0) {
		// Binary search for the last token with end <= offset.
		let lo = 0;
		let hi = shared.length - 1;
		let found = -1;
		while (lo <= hi) {
			const mid = (lo + hi) >> 1;
			if (shared[mid].end <= offset) {
				found = mid;
				lo = mid + 1;
			} else {
				hi = mid - 1;
			}
		}
		if (found >= 0 && shared[found].end === offset) {
			// Receiver chains never cross a logical-statement boundary and every
			// consumer walks backward stopping at one, so the prefix only needs
			// to reach back to the previous newline token (kept as the boundary
			// marker). Slicing from module start instead copies O(module) tokens
			// per query, which turns a large-module analysis pass quadratic.
			let start = found;
			while (start > 0 && shared[start].kind !== 'newline') {
				start--;
			}
			return shared.slice(start, found + 1);
		}
	}
	return completionLineCursorContext(source, offset).significantTokens;
}

/** Bracketed foreign names are prefixes too, including an unfinished escape. */
export function completionMemberPrefix(token: VbaToken): string | undefined {
	if (isIdentLike(token)) { return token.rawText; }
	if (token.kind === 'bracketedIdentifier') {
		return token.rawText.slice(1).replace(/\]$/, '');
	}
	return undefined;
}

/**
 * Walks the receiver chain ending at the dot `tokens[dotIndex]` and resolves it
 * to a qualified host type, threading return types through each `.member` hop.
 */
export function receiverTypeFromTokens(
	tokens: VbaToken[],
	dotIndex: number,
	source: string,
	offset: number,
	ctx: MemberCompletionContext,
): string | undefined {
	// A dot whose chain is the previous dot's plus one member takes that dot's
	// chain and adds the member, instead of walking the whole chain back again
	// (issue #135: a 4,000-member chain took 2.4 s, each dot re-walking it).
	// Expression-introducing keywords (Then, Else, Call, ...) mark a leading
	// With dot; resolving them as identifier roots scans all preceding statements.
	const before = tokens[dotIndex - 1];
	const leading = before?.kind === 'keyword' && /^(Then|Else|Call)$/i.test(before.rawText) && tokens[dotIndex - 2]?.rawText !== '.';
	// Inside a With block, `Workbooks.Open .Value`, `MsgBox .Address`, or
	// `Debug.Assert .Count` has horizontal whitespace (no `_` continuation)
	// before `.`: the dot opens an implicit-With argument, not a member of the callee.
	const gapBeforeDot = before ? source.slice(before.end, tokens[dotIndex].start) : '';
	const beforeIsCallTail = before !== undefined
		&& (!precedesLeadingMemberDot(before) || (before.kind === 'keyword' && tokens[dotIndex - 2]?.rawText === '.'));
	const spacedWithArg = beforeIsCallTail
		&& gapBeforeDot.length > 0
		&& !gapBeforeDot.includes('_');
	if (spacedWithArg) {
		const activeWith = withReceiverTypeAt(source, tokens[dotIndex].end, ctx);
		if (activeWith) {
			return activeWith;
		}
	}
	const chain = leading ? undefined : chainExtendedFromPreviousDot(tokens, dotIndex, ctx) ?? collectReceiverChainWithStart(tokens, dotIndex - 1);
	if (chain && ctx.receiverChainCache) {
		ctx.receiverChainCache.set(tokens[dotIndex].start, chain);
	}
	// The chain's root resolves the same at every dot of one statement, so the
	// type walk resumes from the longest prefix already resolved.
	const cacheBase = chain && ctx.receiverTypeCache ? tokens[chain.startIndex]?.start : undefined;
	const explicitReceiver = receiverTypeFromChain(chain?.segments ?? [], source, offset, ctx, cacheBase);
	if (explicitReceiver) {
		return explicitReceiver;
	}
	const groupedReceiver = receiverTypeFromParenthesizedReceiver(
		tokens,
		dotIndex - 1,
		source,
		offset,
		ctx,
	);
	if (groupedReceiver) {
		return groupedReceiver;
	}
	const implicitWithChain = collectImplicitWithChain(tokens, dotIndex - 1);
	if (implicitWithChain === undefined) {
		return undefined;
	}
	return receiverTypeFromImplicitWithChain(
		withReceiverTypeAt(source, tokens[dotIndex].end, ctx),
		implicitWithChain,
		ctx,
	);
}

function receiverTypeFromImplicitWithChain(
	withType: string | undefined,
	chain: ReceiverChainSegment[],
	ctx: MemberCompletionContext,
): string | undefined {
	let currentType = withType;
	for (const segment of chain) {
		if (!currentType) {
			return undefined;
		}
		const resolved = resolveAnyMemberReturnType(currentType, segment.name, ctx);
		if (!resolved) {
			return undefined;
		}
		// A member called with arguments indexes into its return type; when that
		// type is a host collection, applyDefaultMemberReturnType resolves the
		// element (and no-ops otherwise). This holds for method-kind accessors too
		// (e.g. ws.ChartObjects(1).Chart), so it must not be gated on kind. But
		// Item/_Default/Add already return the resolved element/result, so they are
		// not re-indexed (avoids over-resolving SparklineGroups.Item(1) one level).
		currentType = applyDefaultMemberReturnType(
			resolved.type,
			argumentsIndexResult(currentType, segment, ctx),
			ctx,
		);
	}
	return currentType;
}

function receiverTypeFromExpressionTokens(
	tokens: VbaToken[],
	source: string,
	offset: number,
	ctx: MemberCompletionContext,
): string | undefined {
	if (tokens.length === 0) {
		return undefined;
	}
	const chain = collectReceiverChainWithStart(tokens, tokens.length - 1);
	if (!chain) {
		return undefined;
	}
	const prefix = tokens.slice(0, chain.startIndex);
	if (
		prefix.length > 0 &&
		!(prefix.length === 1 && prefix[0].rawText.toLowerCase() === 'new')
	) {
		return undefined;
	}
	return receiverTypeFromChain(chain.segments, source, offset, ctx);
}

function receiverTypeFromParenthesizedReceiver(
	tokens: VbaToken[],
	endIndex: number,
	source: string,
	offset: number,
	ctx: MemberCompletionContext,
): string | undefined {
	let lo = 0;
	let hi = endIndex;
	const MAX_PAREN_RECEIVER_DEPTH = 64;
	for (let depth = 0; depth < MAX_PAREN_RECEIVER_DEPTH; depth++) {
		if (hi < lo || tokens[hi]?.rawText !== ')') {
			return undefined;
		}
		const open = matchParenLeft(tokens, hi);
		if (open < lo) {
			return undefined;
		}
		// After a name or another list the parentheses hold arguments, not a
		// grouped receiver: `k.Wrap(r).Caption` with k late-bound is Wrap's
		// result, whatever r is (issue #594).
		const before = open > lo ? tokens[open - 1] : undefined;
		if (before && (isIdentLike(before) || before.rawText === ')' || before.rawText === ']')) {
			return undefined;
		}
		const innerLo = open + 1;
		const innerHi = hi - 1;
		if (innerLo > innerHi) {
			return undefined;
		}
		const expressionTokens = tokens.slice(innerLo, innerHi + 1);
		const resolved = receiverTypeFromExpressionTokens(expressionTokens, source, offset, ctx);
		if (resolved !== undefined) {
			return resolved;
		}
		lo = innerLo;
		hi = innerHi;
	}
	return undefined;
}

function receiverTypeFromChain(
	chain: ReceiverChainSegment[],
	source: string,
	offset: number,
	ctx: MemberCompletionContext,
	cacheBase?: number,
): string | undefined {
	if (chain.length === 0) {
		return undefined;
	}
	// Prefix results of this chain, keyed by the root token's offset and the
	// number of segments resolved: the longest cached prefix is where the walk
	// resumes, and every prefix reached is stored for the next dot.
	const cache = cacheBase === undefined ? undefined : ctx.receiverTypeCache;
	const keyFor = (segments: number): string => `${cacheBase}:${segments}`;
	let resumeAt = 0;
	let currentType: string | undefined;
	if (cache) {
		for (let s = chain.length; s >= 1; s -= 1) {
			const key = keyFor(s);
			if (cache.has(key)) {
				currentType = cache.get(key);
				resumeAt = s;
				break;
			}
		}
	}
	if (resumeAt === 0) {
		const root = chain[0];
		const declared = root.name.toLowerCase() === 'me' ? undefined : findDeclaredBinding(source, offset, root.name, ctx);
		if (declared?.isArray) {
			// An unindexed array (`wbs.`) has no members; an indexed array (`wbs(1).`)
			// consumes the subscript to yield the element type without double-indexing
			// through the element type's default member (e.g. Workbooks.Item).
			currentType = root.hasArguments ? resolveRoot(root.name, source, offset, ctx) : undefined;
			cache?.set(keyFor(1), currentType);
			if (!currentType) {
				return undefined;
			}
		} else {
			const rootType = resolveRoot(root.name, source, offset, ctx);
			if (!rootType) {
				cache?.set(keyFor(1), undefined);
				return undefined;
			}
			currentType = applyDefaultMemberReturnType(rootType, root.hasArguments, ctx);
			cache?.set(keyFor(1), currentType);
		}
		resumeAt = 1;
	}
	for (let s = resumeAt; s < chain.length && currentType; s += 1) {
		const segment = chain[s];
		const resolved = resolveAnyMemberReturnType(currentType, segment.name, ctx);
		if (!resolved) {
			cache?.set(keyFor(s + 1), undefined);
			return undefined;
		}
		// A member called with arguments indexes into its return type; when that
		// type is a host collection, applyDefaultMemberReturnType resolves the
		// element (and no-ops otherwise). This holds for method-kind accessors too
		// (e.g. ws.ChartObjects(1).Chart), so it must not be gated on kind. But
		// Item/_Default/Add already return the resolved element/result, so they are
		// not re-indexed (avoids over-resolving SparklineGroups.Item(1) one level).
		currentType = applyDefaultMemberReturnType(
			resolved.type,
			argumentsIndexResult(currentType, segment, ctx),
			ctx,
		);
		cache?.set(keyFor(s + 1), currentType);
	}
	return currentType;
}

/**
 * The chain for the dot at `dotIndex` when the token before it is a plain
 * member name that follows an already-resolved dot: that dot's cached chain
 * plus this member. Any other shape (arguments, a root, a boundary) is
 * collected the long way.
 */
function chainExtendedFromPreviousDot(
	tokens: VbaToken[],
	dotIndex: number,
	ctx: MemberCompletionContext,
): ReceiverChain | undefined {
	const cache = ctx.receiverChainCache;
	const member = tokens[dotIndex - 1];
	const previousDot = tokens[dotIndex - 2];
	if (!cache || !member || !isIdentLike(member) || previousDot?.rawText !== '.') {
		return undefined;
	}
	const previous = cache.get(previousDot.start);
	if (!previous) {
		return undefined;
	}
	return {
		segments: [...previous.segments, { name: word(member), hasArguments: false }],
		startIndex: previous.startIndex,
	};
}

function collectReceiverChainWithStart(
	tokens: VbaToken[],
	endIndex: number,
): ReceiverChain | undefined {
	const segments: ReceiverChainSegment[] = [];
	let i = endIndex;
	let pendingHasArguments = false;
	let startIndex: number;
	for (;;) {
		// A statement boundary ends the receiver expression; anything to the left
		// belongs to a different statement and must not join this chain.
		if (i >= 0 && isBoundary(tokens[i])) {
			return undefined;
		}
		// Skip a trailing call/index argument list: ... ident ( args ) .
		if (i >= 0 && tokens[i].rawText === ')') {
			const open = matchParenLeft(tokens, i);
			if (open < 0) {
				return undefined;
			}
			// Empty parens foo() are a call with no index, not collection indexing;
			// only a non-empty argument list resolves to an element (matches the
			// assignment-inference path's argumentTokens.length > 0 check).
			if (open < i - 1) {
				pendingHasArguments = true;
			}
			i = open - 1;
			continue;
		}
		if (i < 0 || !isIdentLike(tokens[i])) {
			return undefined;
		}
		startIndex = i;
		segments.unshift({
			name: word(tokens[i]),
			hasArguments: pendingHasArguments,
		});
		pendingHasArguments = false;
		i -= 1;
		if (i >= 0 && tokens[i].rawText === '.') {
			i -= 1;
			continue;
		}
		break;
	}
	return { segments, startIndex };
}

function collectImplicitWithChain(
	tokens: VbaToken[],
	endIndex: number,
): ReceiverChainSegment[] | undefined {
	if (endIndex < 0 || precedesLeadingMemberDot(tokens[endIndex])) {
		return [];
	}
	const segments: ReceiverChainSegment[] = [];
	let i = endIndex;
	let pendingHasArguments = false;
	for (;;) {
		if (i >= 0 && isBoundary(tokens[i])) {
			return undefined;
		}
		if (i >= 0 && tokens[i].rawText === ')') {
			const open = matchParenLeft(tokens, i);
			if (open < 0) {
				return undefined;
			}
			// Empty parens foo() are a call with no index, not collection indexing;
			// only a non-empty argument list resolves to an element (matches the
			// assignment-inference path's argumentTokens.length > 0 check).
			if (open < i - 1) {
				pendingHasArguments = true;
			}
			i = open - 1;
			continue;
		}
		if (i < 0 || !isIdentLike(tokens[i])) {
			return undefined;
		}
		segments.unshift({
			name: word(tokens[i]),
			hasArguments: pendingHasArguments,
		});
		pendingHasArguments = false;
		i -= 1;
		if (i >= 0 && tokens[i].rawText === '.') {
			const prior = i - 1;
			if (prior < 0 || precedesLeadingMemberDot(tokens[prior])) {
				return segments;
			}
			i = prior;
			continue;
		}
		return undefined;
	}
}

/** Returns the index of the '(' matching the ')' at `closeIndex`, or -1. */
function matchParenLeft(tokens: VbaToken[], closeIndex: number): number {
	let depth = 0;
	for (let i = closeIndex; i >= 0; i -= 1) {
		const t = tokens[i].rawText;
		if (t === ')') {
			depth += 1;
		} else if (t === '(') {
			depth -= 1;
			if (depth === 0) {
				return i;
			}
		}
	}
	return -1;
}

/** Resolves the qualified host type of the root identifier of a chain. */
function resolveRoot(
	root: string,
	source: string,
	offset: number,
	ctx: MemberCompletionContext,
): string | undefined {
	const model = ctx.model;
	const lower = root.toLowerCase();

	if (lower === 'me') {
		const projectKey = projectKeyForTypeName(ctx.meProjectType, ctx);
		if (ctx.meType) {
			return projectKey ? combinedTypeKey(projectKey, ctx.meType) : ctx.meType;
		}
		return projectKey ? projectTypeKey(projectKey) : undefined;
	}
	const declared = findDeclaredBinding(source, offset, root, ctx);
	if (declared) {
		if (declared.asType) {
			const declaredObjectType = resolveDeclaredObjectType(declared.asType, ctx, model);
			if (declaredObjectType) {
				return declaredObjectType;
			}
			if (!isGenericObjectDeclaration(declared.asType)) {
				return undefined;
			}
		}
		return ctx.allowSetAssignmentRefinement === false
			? undefined
			: findSetAssignedObjectType(source, offset, root, ctx);
	}
	const implicitMember = (ctx.implicitMembers ?? []).find(
		(member) => member.name.toLowerCase() === lower,
	);
	if (implicitMember) {
		return implicitMember.type;
	}
	const projectSurface = projectClassMembersByName(ctx).get(lower);
	const projectKey = projectSurface ? lower : undefined;
	const runtimeObject = resolveRuntimeObject(root);
	if (runtimeObject) {
		return runtimeObject.type;
	}
	const asGlobal = resolveHostGlobal(root, model);
	if (asGlobal) {
		return projectKey ? combinedTypeKey(projectKey, asGlobal) : asGlobal;
	}
	const asCode = ctx.codeNames?.[lower];
	if (asCode) {
		return projectKey ? combinedTypeKey(projectKey, asCode) : asCode;
	}
	// A member of the host's hidden Global interface with a typed return is a
	// receiver too: Excel's Union(a, b) yields a Range, Word's RecentFiles a
	// RecentFiles (issue #34). Ranked with the other host-injected names.
	const asGlobalMember = resolveHostGlobalMember(root, model)?.returns;
	if (asGlobalMember) {
		return projectKey ? combinedTypeKey(projectKey, asGlobalMember) : asGlobalMember;
	}
	// VBA's own library (`VBA.`), enums (`VbMsgBoxResult.`), constant modules
	// (`ColorConstants.`, `Constants.`), and function modules (`Strings.`,
	// `DateTime.`, ...). VBA is first in every project's references, so it
	// wins a name a host shares - `Constants.vbCrLf` in Excel is VBA's module,
	// not Excel's Constants enum.
	const allowLibrarySurfaces = ctx.includeLibraryQualifierSurfaces !== false;
	if (!projectKey && allowLibrarySurfaces && lower === 'vba') {
		return `${VBA_LIBRARY_PREFIX}VBA`;
	}
	const asVbaLibrary = !projectKey ? resolveVbaLibraryQualifier(root) : undefined;
	if (asVbaLibrary?.constants || (asVbaLibrary && allowLibrarySurfaces)) {
		return `${VBA_LIBRARY_PREFIX}${asVbaLibrary.name}`;
	}
	// An enum name reaches its own constants: `XlAxisType.xlCategory` is ordinary
	// VBA and is how a reader tells one library's xlNone from another's.
	const asEnum = !projectKey ? resolveHostEnum(root, model) : undefined;
	if (asEnum) {
		return `${HOST_ENUM_PREFIX}${asEnum.displayName}`;
	}
	if (
		projectSurface?.kind === 'standardModule'
		|| projectSurface?.kind === 'class'
		|| projectSurface?.kind === 'userform'
		// An Enum name reaches its constants: `Corner.TopLeft` is ordinary VBA,
		// and is how a reader tells one enum's TopLeft from another's.
		|| projectSurface?.kind === 'enum'
		// A document module whose host type is unknown (no code name reached
		// the analyzer) still reaches its own code. Its surface is never
		// exhaustive, so only a Private member is provably out of reach.
		|| projectSurface?.kind === 'document'
	) {
		// A standard module's name reaches its members. A class or UserForm name does too:
		// UserForms always carry their predeclared default instance, and factory-style classes
		// (VB_PredeclaredId) are addressed by name as a matter of course. The attribute itself
		// is invisible to a host that reads module text without its header, so the offer is
		// not gated on it; misusing a class that is not predeclared is the diagnostics' concern.
		return projectTypeKey(lower);
	}
	// A referenced project's class with a default instance is that instance by name.
	const referencedInstance = projectSurface ? undefined : referencedInstanceOfName(root, ctx);
	if (referencedInstance) {
		return referencedInstance;
	}
	// A read referenced project's own name reaches its standard modules and
	// their members: `ProbeLibrary.NewWidget()` (issue #1623).
	const referencedProject = projectSurface ? undefined : ctx.referencedProjectSurfaces?.find((surface) => surface.name.toLowerCase() === lower);
	if (referencedProject) {
		return `${REFERENCED_PROJECT_PREFIX}${referencedProject.name.toLowerCase()}`;
	}
	// Host and referenced type libraries (`Excel.`, `Word.`, `PowerPoint.`,
	// `Access.`, `Office.`, ...) reach their globals, enums, and constants
	// when not shadowed by a user declaration or module.
	if (!projectSurface && allowLibrarySurfaces) {
		const hostLibrary = resolveHostLibraryName(root, model);
		if (hostLibrary) {
			return `${HOST_LIBRARY_PREFIX}${hostLibrary}`;
		}
	}
	return ctx.allowSetAssignmentRefinement === false
		? undefined
		: findSetAssignedObjectType(source, offset, root, ctx);
}

function withReceiverTypeAt(
	source: string,
	offset: number,
	ctx: MemberCompletionContext,
): string | undefined {
	let currentType: string | undefined;
	for (const expression of activeWithExpressionsAt(source, offset, ctx)) {
		const explicitType = receiverTypeFromExpressionTokens(
			expression.tokens,
			source,
			expression.sliceStart,
			ctx,
		);
		if (explicitType) {
			currentType = explicitType;
			continue;
		}
		const implicitChain = collectImplicitWithChain(
			expression.tokens,
			expression.tokens.length - 1,
		);
		if (implicitChain === undefined) {
			return undefined;
		}
		currentType = receiverTypeFromImplicitWithChain(currentType, implicitChain, ctx);
		if (!currentType) {
			return undefined;
		}
	}
	return currentType;
}

function activeWithExpressionsAt(
	source: string,
	offset: number,
	ctx: MemberCompletionContext,
): ActiveWithExpression[] {
	const scan = activeWithScanWindow(source, offset, ctx);
	const index = withScanIndex(scan, ctx);
	// Resume from the last complete statement before `offset` rather than from
	// the top of the procedure, then finish the partial statement the offset
	// sits in. Same answer, paid once per procedure instead of once per dot.
	const at = lastBoundaryAtOrBefore(index.boundaries, offset);
	const stack = at < 0 ? [] : index.stacks[at].slice();
	let statement: VbaToken[] = [];
	const flush = (): void => {
		processWithStackStatement(statement, stack, index.sliceStart);
		statement = [];
	};
	for (let i = at < 0 ? 0 : index.resumeAt[at]; i < index.tokens.length; i += 1) {
		const token = index.tokens[i];
		// Boundaries are absolute; the fallback lexer numbers its tokens from the
		// start of the sliced procedure, so the window's own start is added back.
		if (token.end + index.sliceStart > offset) {
			break;
		}
		if (token.kind === 'comment') {
			continue;
		}
		if (isBoundary(token)) {
			flush();
			continue;
		}
		statement.push(token);
	}
	flush();
	return stack;
}

function withScanIndex(
	scan: { text: string; sliceStart: number; procedureStart: number; windowEnd: number },
	ctx: MemberCompletionContext,
): WithScanIndex {
	const cached = scan.procedureStart >= 0
		? ctx.withScanCache?.get(scan.procedureStart)
		: undefined;
	if (cached) {
		return cached;
	}
	const window = withScanTokens(scan, Number.MAX_SAFE_INTEGER, ctx);
	const boundaries: number[] = [];
	const stacks: ActiveWithExpression[][] = [];
	const resumeAt: number[] = [];
	const stack: ActiveWithExpression[] = [];
	let currentSnapshot: ActiveWithExpression[] = [];
	let statement: VbaToken[] = [];
	for (let i = 0; i < window.tokens.length; i += 1) {
		const token = window.tokens[i];
		if (token.kind === 'comment') {
			continue;
		}
		if (!isBoundary(token)) {
			statement.push(token);
			continue;
		}
		const prevLen = stack.length;
		const prevTop = stack[prevLen - 1];
		processWithStackStatement(statement, stack, window.sliceStart);
		if (stack.length !== prevLen || stack[stack.length - 1] !== prevTop) {
			currentSnapshot = stack.slice();
		}
		statement = [];
		boundaries.push(token.end + window.sliceStart);
		stacks.push(currentSnapshot);
		resumeAt.push(i + 1);
	}
	const index: WithScanIndex = {
		tokens: window.tokens,
		sliceStart: window.sliceStart,
		boundaries,
		stacks,
		resumeAt,
	};
	if (scan.procedureStart >= 0) {
		ctx.withScanCache?.set(scan.procedureStart, index);
	}
	return index;
}

/** Index of the last boundary at or before `offset`, or -1. */
function lastBoundaryAtOrBefore(boundaries: readonly number[], offset: number): number {
	let lo = 0;
	let hi = boundaries.length - 1;
	let found = -1;
	while (lo <= hi) {
		const mid = (lo + hi) >> 1;
		if (boundaries[mid] <= offset) {
			found = mid;
			lo = mid + 1;
		} else {
			hi = mid - 1;
		}
	}
	return found;
}

/**
 * Tokens of the active `With` scan window.
 *
 * Re-lexing the enclosing procedure for every leading-dot member is quadratic in
 * the procedure's length, and semantic-token painting asks once per dot: a
 * module of 400 `With` blocks cost 455 microseconds per dot against 2 for every
 * other receiver shape. When the caller holds the full-source stream, the window
 * is a slice of it - the tokens are then already at absolute offsets, so the
 * slice start the callers add is zero.
 */
function withScanTokens(
	scan: { text: string; sliceStart: number; windowEnd: number },
	offset: number,
	ctx: MemberCompletionContext,
): { tokens: readonly VbaToken[]; sliceStart: number } {
	const shared = ctx.sourceTokens;
	if (!shared || shared.length === 0) {
		return { tokens: [...tokenize(scan.text)], sliceStart: scan.sliceStart };
	}
	let lo = 0;
	let hi = shared.length;
	while (lo < hi) {
		const mid = (lo + hi) >> 1;
		if (shared[mid].start < scan.sliceStart) {
			lo = mid + 1;
		} else {
			hi = mid;
		}
	}
	const limit = Math.min(offset, scan.windowEnd);
	let end = lo;
	while (end < shared.length && shared[end].end <= limit) {
		end += 1;
	}
	return { tokens: shared.slice(lo, end), sliceStart: 0 };
}

function activeWithScanWindow(
	source: string,
	offset: number,
	ctx: MemberCompletionContext,
): { text: string; sliceStart: number; procedureStart: number; windowEnd: number } {
	const safeOffset = Math.max(0, offset);
	const module: ModuleNode = ctx.parsedModule ?? parseModule(source);
	const enclosing = procedureAtOffset(module, safeOffset);
	if (!enclosing) {
		// Module level: the window is everything before the offset, and there is
		// no procedure to key an index on.
		return { text: source.slice(0, safeOffset), sliceStart: 0, procedureStart: -1, windowEnd: safeOffset };
	}
	return {
		text: source.slice(enclosing.span.start, enclosing.span.end),
		sliceStart: enclosing.span.start,
		procedureStart: enclosing.span.start,
		windowEnd: enclosing.span.end,
	};
}

function processWithStackStatement(
	statement: readonly VbaToken[],
	stack: ActiveWithExpression[],
	sliceStart: number,
): void {
	const start = statementExecutableStart(statement);
	const first = statement[start];
	if (!first) {
		return;
	}
	const firstWord = word(first).toLowerCase();
	if (firstWord === 'with') {
		stack.push({
			tokens: statement.slice(start + 1),
			sliceStart: sliceStart + first.start,
		});
		return;
	}
	if (firstWord === 'end' && word(statement[start + 1] ?? first).toLowerCase() === 'with') {
		stack.pop();
	}
}

function statementExecutableStart(statement: readonly VbaToken[]): number {
	if (
		statement.length > 1 &&
		statement[0].kind === 'integerLiteral' &&
		/^\d+$/.test(statement[0].rawText)
	) {
		return 1;
	}
	if (
		statement.length > 2 &&
		isIdentLike(statement[0]) &&
		statement[1].rawText === ':'
	) {
		return 2;
	}
	return 0;
}

function findSetAssignedObjectType(
	source: string,
	offset: number,
	name: string,
	ctx: MemberCompletionContext,
): string | undefined {
	const module: ModuleNode = ctx.parsedModule ?? parseModule(source);
	const lower = name.toLowerCase();
	const enclosing = procedureAtOffset(module, offset);

	if (enclosing) {
		const hit = latestSetAssignmentInBody(enclosing.body, source, offset, lower);
		if (hit) {
			return receiverTypeFromExpressionTokens(hit.valueTokens, source, hit.offset, ctx);
		}
	}

	let latest: SetAssignment | undefined;
	for (const member of module.members) {
		if (member.kind !== 'Statement' || member.span.end > offset) {
			continue;
		}
		const hit = setAssignment(source, member);
		if (hit?.name.toLowerCase() === lower) {
			latest = hit;
		}
	}
	return latest
		? receiverTypeFromExpressionTokens(latest.valueTokens, source, latest.offset, ctx)
		: undefined;
}

interface SetAssignment {
	name: string;
	valueTokens: VbaToken[];
	offset: number;
}

function latestSetAssignmentInBody(
	body: BodyNode[],
	source: string,
	offset: number,
	lowerName: string,
): SetAssignment | undefined {
	let latest: SetAssignment | undefined;
	for (const node of body) {
		if (isLeafStatement(node)) {
			if (node.span.end > offset) {
				continue;
			}
			const hit = setAssignment(source, node);
			if (hit?.name.toLowerCase() === lowerName) {
				latest = hit;
			}
		} else if ('body' in node && Array.isArray(node.body)) {
			const hit = latestSetAssignmentInBody(node.body, source, offset, lowerName);
			if (hit) {
				latest = hit;
			}
		}
	}
	return latest;
}

function setAssignment(source: string, stmt: LeafStatementNode): SetAssignment | undefined {
	const tokens = statementTokensCached(source, stmt.span);
	let i = 0;
	if (
		tokens.length >= 2 &&
		(tokens[0].kind === 'identifier' || tokens[0].kind === 'keyword') &&
		tokens[1].rawText === ':'
	) {
		i = 2;
	}
	if (tokens[i]?.rawText.toLowerCase() !== 'set') {
		return undefined;
	}
	const nameToken = tokens[i + 1];
	if (!nameToken || nameToken.kind !== 'identifier') {
		return undefined;
	}
	const equals = tokens[i + 2];
	if (!equals || equals.kind !== 'operator' || equals.rawText !== '=') {
		return undefined;
	}
	return {
		name: nameToken.rawText,
		valueTokens: tokens.slice(i + 3),
		offset: stmt.span.start,
	};
}

/**
 * Finds a local variable, parameter, or module-level variable named `name`,
 * preferring the declaration in the procedure that encloses `offset`. Untyped
 * declarations still shadow globals, so callers need to know about them even
 * when there is no raw `As` type text.
 */
interface DeclaredBinding {
	asType?: string;
	isArray?: boolean;
}

function findDeclaredBinding(
	source: string,
	offset: number,
	name: string,
	ctx: MemberCompletionContext,
): DeclaredBinding | undefined {
	const module: ModuleNode = ctx.parsedModule ?? parseModule(source);
	const lower = name.toLowerCase();

	const enclosing = procedureAtOffset(module, offset);

	if (enclosing) {
		let locals = PROCEDURE_DECLARED_BINDINGS.get(enclosing);
		if (!locals) {
			locals = new Map();
			for (const param of enclosing.params) {
				const key = param.name.toLowerCase();
				if (!locals.has(key)) { locals.set(key, { asType: param.asType, ...(param.isArray ? { isArray: true } : {}) }); }
			}
			addBodyBindings(enclosing.body, locals);
			PROCEDURE_DECLARED_BINDINGS.set(enclosing, locals);
		}
		const local = locals.get(lower);
		if (local) { return local; }
	}
	let fields = MODULE_DECLARED_BINDINGS.get(module);
	if (!fields) {
		fields = new Map();
		for (const member of module.members) {
			if (member.kind === 'VariableGroup') { addGroupBindings(member, fields); }
		}
		MODULE_DECLARED_BINDINGS.set(module, fields);
	}
	const field = fields.get(lower);
	if (field) { return field; }

	return moduleProcedureBinding(module, lower) ?? exportedModuleBinding(ctx, lower);
}

/** Resolve only actual exported value names, preserving type and module qualifiers. */
function exportedModuleBinding(ctx: MemberCompletionContext, lower: string): DeclaredBinding | undefined {
	const symbols = projectSymbolsNamed(ctx.projectSymbols, lower).filter(symbol =>
		['function', 'sub', 'propertyGet', 'propertyLet', 'propertySet', 'moduleVariable', 'constant', 'enumMember'].includes(symbol.kind));
	if (!symbols.length) { return undefined; }
	if (new Set(symbols.map(symbol => symbol.moduleName.toLowerCase())).size > 1) { return {}; }
	const readable = symbols.find(symbol => ['function', 'propertyGet', 'moduleVariable', 'constant', 'enumMember'].includes(symbol.kind));
	if (!readable) { return {}; } // A Sub or setter-only property still shadows host globals.
	if (readable.asType) { return { asType: readable.asType, ...(readable.isArray ? { isArray: true } : {}) }; }
	// Untyped exports take defaults from their owning module, carried by its surface.
	const surface = projectClassMembersByName(ctx).get(readable.moduleName.toLowerCase());
	const member = surface ? projectMemberNamed(surface, readable.name, ctx) : undefined;
	return { asType: member?.returns };
}

/**
 * A module-level procedure of this name, as a receiver.
 *
 * The module's own members shadow the host's globals, and this is where the
 * two used to disagree: a module VARIABLE named `rows` resolved from the
 * declaration above, while `Public Property Get rows() As Widget` fell through
 * to Excel's global `Rows`, so `rows.Where(p)` was measured against
 * `Excel.Range` and reported member-not-found on legal code (issue #68). The
 * names that collide are the ones every workbook uses - rows, columns, cells,
 * selection, names, sheets, application.
 *
 * A Function or Property Get yields its return type. A Sub, or a Property with
 * only Let/Set, yields nothing readable - but it still shadows the global, so
 * it binds with no type rather than letting the host answer for it.
 */
// Every receiver-chain root asks for a procedure by name, and a large module
// has hundreds of them; index each module once (issue #139). The AST is
// immutable, so the index lives as long as the module node does.
const MODULE_PROCEDURE_BINDINGS = new WeakMap<ModuleNode, Map<string, DeclaredBinding>>();

function moduleProcedureBinding(module: ModuleNode, lower: string): DeclaredBinding | undefined {
	let index = MODULE_PROCEDURE_BINDINGS.get(module);
	if (!index) {
		index = new Map();
		// The first Function or Property Get of a name decides its binding; a
		// Sub or Let/Set only marks the name as a procedure.
		const decided = new Set<string>();
		for (const mem of module.members) {
			if (mem.kind !== 'Procedure') {
				continue;
			}
			const key = mem.name.toLowerCase();
			if (decided.has(key)) {
				continue;
			}
			if (mem.procKind === 'Function' || mem.procKind === 'PropertyGet') {
				index.set(key, mem.returnType ? { asType: mem.returnType } : {});
				decided.add(key);
			} else if (!index.has(key)) {
				index.set(key, {});
			}
		}
		MODULE_PROCEDURE_BINDINGS.set(module, index);
	}
	return index.get(lower);
}

// Receiver walks ask about many names in the same immutable AST. Index each
// scope once, retaining parameter/local/module precedence and the first
// declaration in the existing depth-first body traversal.
const PROCEDURE_DECLARED_BINDINGS = new WeakMap<ProcedureNode, Map<string, DeclaredBinding>>();
const MODULE_DECLARED_BINDINGS = new WeakMap<ModuleNode, Map<string, DeclaredBinding>>();

function addBodyBindings(body: BodyNode[], bindings: Map<string, DeclaredBinding>): void {
	for (const node of body) {
		if (node.kind === 'VariableGroup') {
			addGroupBindings(node, bindings);
		} else if ('body' in node && Array.isArray(node.body)) {
			addBodyBindings(node.body, bindings);
		}
	}
}

function addGroupBindings(group: VariableGroupNode, bindings: Map<string, DeclaredBinding>): void {
	for (const decl of group.declarations) {
		const key = decl.name.toLowerCase();
		if (!bindings.has(key)) { bindings.set(key, { asType: decl.asType, ...(decl.isArray ? { isArray: true } : {}) }); }
	}
}
