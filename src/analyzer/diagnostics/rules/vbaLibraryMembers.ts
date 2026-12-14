// Rule: names after `VBA.` that the VBA library does not have (issue #369),
// and after `Excel.` in an Excel project (issue #305).
// Measured in Excel 16.0, compiled with Debug > Compile:
//
//  - `VBA.Nosuch`, `VBA.Strings.Nosuch`, `VBA.VbMsgBoxResult.vbNosuch` and
//    `VBA.Global.Left$(...)` are "Method or data member not found": the
//    library, its modules, its enums and its hidden Global class are closed
//    (see runtime/vbaLibraryNames.ts, generated from VBE7.DLL).
//  - `VBA.Err.LastDllError = 5` is "Can't assign to read-only property", as
//    the unqualified `Err.LastDllError = 5` is. Err's other members are not
//    judged: `VBA.Err.Nosuch` compiles.
//
// A project that declares a name VBA of its own is not judged.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { ModuleNode, Span } from '../../parser/nodes';
import { EXCEL_LIBRARY_NAMES } from '../../host/excelLibraryNames';
import type { HostObjectModel } from '../../host/excelObjectModel';
import { VBA_ERR_READ_ONLY, VBA_LIBRARY_CONTAINERS, VBA_LIBRARY_NAMES } from '../../runtime/vbaLibraryNames';
import type { buildModuleSymbols } from '../../symbols/buildModuleSymbols';
import type { VbaSymbol } from '../../symbols/symbolModel';
import type { PushFn } from '../analysisContext';
import {
	activeModuleMembers,
	firstExecutableTokenIndex,
	forEachStatementWithHeaders,
	isInactiveNode,
	statementAndBranchSpans,
	statementTokens,
	tokenName,
	tokenText,
} from '../walker';

export function checkVbaLibraryMembers(
	source: string,
	mod: ModuleNode,
	symbols: ReturnType<typeof buildModuleSymbols>,
	projectVisibleSymbols: readonly VbaSymbol[] | undefined,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	hostName?: string,
	hostModel?: HostObjectModel,
): void {
	const shadows = (lower: string): boolean => (symbols.root.children ?? []).some((symbol) => symbol.name.toLowerCase() === lower || (symbol.children ?? []).some((child) => child.name.toLowerCase() === lower))
		|| (projectVisibleSymbols ?? []).some((symbol) => symbol.name.toLowerCase() === lower || symbol.moduleName.toLowerCase() === lower);
	if (hostName === undefined || hostName === 'Excel') {
		if (!shadows('excel')) {
			checkHostLibraryNames(source, mod, 'Excel', EXCEL_LIBRARY_NAMES, activity, push);
		}
	} else if (hostModel && (hostName === 'Word' || hostName === 'PowerPoint' || hostName === 'Access')) {
		if (!shadows(hostName.toLowerCase())) {
			checkHostLibraryNames(source, mod, hostName, hostLibraryNamesFor(hostModel), activity, push);
		}
	}
	if (shadows('vba')) {
		return;
	}
	const scanVbaSpan = (span: Span): void => {
		const toks = statementTokens(source, span);
		const at = (k: number) => ({ start: span.start + toks[k].start, end: span.start + toks[k].end });
		for (let i = 0; i + 2 < toks.length; i++) {
			if (tokenText(toks[i]) !== 'vba' || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!' || toks[i + 1].rawText !== '.') {
				continue;
			}
			const first = nameAt(toks, i + 2);
			if (!first) {
				continue;
			}
			if (!VBA_LIBRARY_NAMES.has(first.lower)) {
				push('memberNotFound', missing(first, 'the VBA library', VBA_LIBRARY_NAMES), at(i + 2));
				continue;
			}
			if (toks[first.next]?.rawText !== '.') {
				continue;
			}
			const second = nameAt(toks, first.next + 1);
			if (!second) {
				continue;
			}
			const container = VBA_LIBRARY_CONTAINERS.get(first.lower);
			if (container && !container.has(second.lower)) {
				push('memberNotFound', missing(second, `VBA.${first.shown}`, container), at(first.next + 1));
				continue;
			}
			// `VBA.Err.LastDllError = 5`, the assignment's target.
			const head = firstExecutableTokenIndex(toks);
			const startsTarget = i === head || (i === head + 1 && ['let', 'set'].includes(tokenText(toks[head])));
			if (first.lower === 'err' && startsTarget && VBA_ERR_READ_ONLY.has(second.lower) && toks[second.next]?.rawText === '=') {
				push('readonlyMemberAssignment', `Cannot assign to read-only property 'VBA.Err.${second.shown}'. This is a VBE compile error: Can't assign to read-only property.`, at(first.next + 1));
			}
		}
	};
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup' && member.isConst) {
			scanVbaSpan(member.span);
			continue;
		}
		if (member.kind === 'Enum') {
			for (const item of member.members) {
				if (!isInactiveNode(activity, item)) {
					scanVbaSpan(item.span);
				}
			}
			continue;
		}
		if (member.kind !== 'Procedure') {
			continue;
		}
		forEachStatementWithHeaders(source, member.body, (stmt) => {
			for (const span of statementAndBranchSpans(stmt)) {
				scanVbaSpan(span);
			}
		}, activity);
	}
}

const HOST_LIBRARY_NAMES_CACHE = new WeakMap<HostObjectModel, ReadonlySet<string>>();

function hostLibraryNamesFor(model: HostObjectModel): ReadonlySet<string> {
	let cached = HOST_LIBRARY_NAMES_CACHE.get(model);
	if (cached) { return cached; }
	const names = new Set<string>();
	const prefix = `${model.hostName ?? ''}.`.toLowerCase();
	for (const key of Object.keys(model.types)) {
		const lower = key.toLowerCase();
		names.add(lower.startsWith(prefix) ? lower.slice(prefix.length) : lower);
	}
	for (const key of Object.keys(model.aliases)) {
		names.add(key.toLowerCase());
	}
	for (const key of Object.keys(model.globals)) {
		names.add(key.toLowerCase());
	}
	for (const key of Object.keys(model.enums ?? {})) {
		names.add(key.toLowerCase());
	}
	for (const key of Object.keys(model.constants ?? {})) {
		names.add(key.toLowerCase());
	}
	if (model.globalType) {
		for (const member of model.types[model.globalType]?.members ?? []) {
			names.add(member.name.toLowerCase());
		}
	}
	HOST_LIBRARY_NAMES_CACHE.set(model, names);
	return names;
}

/**
 * `Excel.Nope`, `Word.Nope`, `PowerPoint.Nope`, `Access.Nope`: a name after
 * `<Host>.` that is no type, enum, constant or Global member of the host
 * library (issue #305, measured across all 4 Office 16.0 hosts).
 */
function checkHostLibraryNames(
	source: string,
	mod: ModuleNode,
	hostLabel: string,
	libraryNames: ReadonlySet<string>,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const qualifierLower = hostLabel.toLowerCase();
	const scanHostSpan = (span: Span): void => {
		const toks = statementTokens(source, span);
		for (let i = 0; i + 2 < toks.length; i++) {
			if (tokenText(toks[i]) !== qualifierLower || toks[i - 1]?.rawText === '.' || toks[i - 1]?.rawText === '!' || toks[i + 1].rawText !== '.'
				|| ['as', 'new'].includes(tokenText(toks[i - 1]) ?? '')) {
				continue;
			}
			const name = tokenName(toks[i + 2]);
			if (name && !libraryNames.has(name.toLowerCase())) {
				push('memberNotFound', `'${name}' is not a member of the ${hostLabel} library. This is a VBE compile error: Method or data member not found.`, { start: span.start + toks[i + 2].start, end: span.start + toks[i + 2].end });
			}
		}
	};
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup' && member.isConst) {
			scanHostSpan(member.span);
			continue;
		}
		if (member.kind === 'Enum') {
			for (const item of member.members) {
				if (!isInactiveNode(activity, item)) {
					scanHostSpan(item.span);
				}
			}
			continue;
		}
		if (member.kind !== 'Procedure') {
			continue;
		}
		forEachStatementWithHeaders(source, member.body, (stmt) => {
			for (const span of statementAndBranchSpans(stmt)) {
				scanHostSpan(span);
			}
		}, activity);
	}
}

/**
 * Why a name is refused: none of that name, or a `$` form of a name that has
 * none, `VBA.Asc$` (measured in Excel 16.0).
 */
function missing(name: { lower: string; shown: string }, where: string, names: ReadonlySet<string>): string {
	if (name.lower.endsWith('$') && names.has(name.lower.slice(0, -1))) {
		return `'${name.shown}' has no String form with $ in ${where}. This is a VBE compile error: Type-declaration character does not match declared data type.`;
	}
	return `'${name.shown}' is not a member of ${where}. This is a VBE compile error: Method or data member not found.`;
}

/** The name at `k`, lowercased, with a `$` glued to it, and the index after it. */
function nameAt(toks: readonly VbaToken[], k: number): { lower: string; shown: string; next: number } | undefined {
	const name = tokenName(toks[k]);
	if (!name) {
		return undefined;
	}
	const dollar = toks[k + 1]?.rawText === '$' && toks[k + 1].start === toks[k].end;
	return { lower: name.toLowerCase() + (dollar ? '$' : ''), shown: toks[k].rawText + (dollar ? '$' : ''), next: k + (dollar ? 2 : 1) };
}
