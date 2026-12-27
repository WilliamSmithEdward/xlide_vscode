import './uiI18nViewsCatalog';
import { uiT } from './uiI18n';
import {
	extractVbaRegions,
	ProjectIndex,
	type ModuleSymbolKind,
	type Span,
	type SymbolVisibility,
	type VbaSymbol,
	type VbaSymbolKind,
} from './analyzer';
import { editorModuleSymbols } from './analyzer/symbols/editorModuleSymbols';
import { lineIndexOf, lineStartOffsets } from './vbaSourceScan';

export type VbaPresentedSymbolKind = VbaSymbolKind | 'region';

export interface VbaPresentedSymbol {
	name: string;
	kind: VbaPresentedSymbolKind;
	detail: string;
	visibility?: 'Public' | 'Private' | 'Friend';
	declareKind?: 'Sub' | 'Function';
	moduleName: string;
	containerName?: string;
	nameSpan: Span;
	fullSpan: Span;
	children: VbaPresentedSymbol[];
}

export interface VbaPresentedWorkspaceSymbol {
	name: string;
	kind: VbaSymbolKind;
	detail: string;
	moduleName: string;
	containerName: string;
	nameSpan: Span;
	fullSpan: Span;
}

/** Effective Public / Friend / Private visibility for module-level VBA declarations. */
export function effectiveOutlineVisibility(
	symbol: Pick<VbaSymbol, 'kind' | 'visibility' | 'containerName'>,
): 'Public' | 'Private' | 'Friend' | undefined {
	if (symbol.containerName) {
		return undefined;
	}
	switch (symbol.kind) {
		case 'sub':
		case 'function':
		case 'propertyGet':
		case 'propertyLet':
		case 'propertySet':
		case 'enum':
		case 'type':
		case 'event':
		case 'declare':
			return normalizeOutlineVisibility(symbol.visibility, 'Public');
		case 'constant':
		case 'moduleVariable':
			return normalizeOutlineVisibility(symbol.visibility, 'Private');
		default:
			return undefined;
	}
}

function normalizeOutlineVisibility(
	visibility: SymbolVisibility | undefined,
	fallback: 'Public' | 'Private',
): 'Public' | 'Private' | 'Friend' {
	if (visibility === 'Private' || visibility === 'Dim') {
		return 'Private';
	}
	if (visibility === 'Friend') {
		return 'Friend';
	}
	if (visibility === 'Public' || visibility === 'Global') {
		return 'Public';
	}
	return fallback;
}

function formatTypeClause(
	asType: string | undefined,
	isArray: boolean | undefined,
	arrayBounds?: string,
): string | undefined {
	const arraySuffix = isArray ? (arrayBounds ? `(${arrayBounds})` : '()') : '';
	if (asType) {
		const hasTrailingParens = /\(\s*\)\s*$/.test(asType);
		return hasTrailingParens ? `As ${asType}` : `As ${asType}${arraySuffix}`;
	}
	return arraySuffix || undefined;
}

function formatParameterDetail(
	symbol: Pick<VbaSymbol, 'optional' | 'paramArray' | 'byVal' | 'byRef' | 'isArray' | 'asType' | 'defaultRaw'>,
): string {
	const parts: string[] = [];
	if (symbol.optional) {
		parts.push('Optional');
	}
	if (symbol.paramArray) {
		parts.push('ParamArray');
	} else if (symbol.byVal) {
		parts.push('ByVal');
	} else {
		// Explicit ByRef or VBA's implicit ByRef default.
		parts.push('ByRef');
	}
	const typeClause = formatTypeClause(symbol.asType, symbol.isArray);
	if (typeClause) {
		parts.push(typeClause);
	}
	const defaultText = symbol.defaultRaw?.trim();
	if (defaultText) {
		parts.push(`= ${defaultText}`);
	}
	return parts.join(' ');
}

export function symbolDetail(
	symbol: Pick<
		VbaSymbol,
		| 'kind'
		| 'asType'
		| 'declareKind'
		| 'visibility'
		| 'containerName'
		| 'optional'
		| 'paramArray'
		| 'byVal'
		| 'byRef'
		| 'isArray'
		| 'arrayBounds'
		| 'defaultRaw'
	>,
): string {
	const vis = effectiveOutlineVisibility(symbol);
	const prefix = vis ? `${vis} ` : '';
	const typeClause = formatTypeClause(symbol.asType, symbol.isArray, symbol.arrayBounds);
	switch (symbol.kind) {
		case 'module':
			return uiT('ui.views.symbols.module');
		case 'sub':
			return `${prefix}Sub`;
		case 'function':
			return typeClause ? `${prefix}Function ${typeClause}` : `${prefix}Function`;
		case 'propertyGet':
			return typeClause ? `${prefix}Property Get ${typeClause}` : `${prefix}Property Get`;
		case 'propertyLet':
			return `${prefix}Property Let`;
		case 'propertySet':
			return `${prefix}Property Set`;
		case 'parameter':
			return formatParameterDetail(symbol);
		case 'localVariable':
			return typeClause
				? uiT('ui.views.symbols.localWithType', { typeClause })
				: uiT('ui.views.symbols.local');
		case 'moduleVariable':
			return typeClause
				? uiT('ui.views.symbols.variableWithType', { prefix, typeClause })
				: uiT('ui.views.symbols.variable', { prefix });
		case 'constant':
			return symbol.asType ? `${prefix}Const As ${symbol.asType}` : `${prefix}Const`;
		case 'enum':
			return `${prefix}Enum`;
		case 'enumMember':
			return uiT('ui.views.symbols.enumMember');
		case 'type':
			return `${prefix}Type`;
		case 'typeField':
			return typeClause
				? uiT('ui.views.symbols.fieldWithType', { typeClause })
				: uiT('ui.views.symbols.field');
		case 'event':
			return `${prefix}Event`;
		case 'declare':
			return symbol.declareKind === 'Sub'
				? `${prefix}Declare Sub`
				: typeClause
					? `${prefix}Declare Function ${typeClause}`
					: `${prefix}Declare Function`;
	}
}

export function documentOutlineSymbols(
	project: ProjectIndex,
	moduleName: string,
): VbaPresentedSymbol[] {
	return (project.documentSymbols(moduleName)?.children ?? []).map(presentDocumentSymbol);
}

export function documentOutlineSymbolsForSource(
	moduleName: string,
	moduleKind: ModuleSymbolKind,
	source: string,
): VbaPresentedSymbol[] {
	const mod = editorModuleSymbols(moduleName, moduleKind, source);
	const presented = (mod.root.children ?? []).map(presentDocumentSymbol);
	return nestPresentedSymbolsInRegions(presented, source, moduleName);
}

/**
 * Groups presented outline symbols recursively into any closed custom VBA regions
 * (`'@Region` / `'@End Region`, `'#region` / `'#endregion`, or `Rem` aliases).
 *
 * - Module-level regions wrap declarations, procedures, and nested sub-regions.
 * - Procedure-internal regions nest inside their enclosing procedure and absorb
 *   any locals or nested sub-regions inside them.
 * - Modules without closed regions pass through unchanged.
 */
export function nestPresentedSymbolsInRegions(
	symbols: readonly VbaPresentedSymbol[],
	source: string,
	moduleName: string,
	untitledLabel: string = uiT('ui.views.regions.untitled'),
): VbaPresentedSymbol[] {
	const regions = extractVbaRegions(source);
	if (regions.length === 0) {
		return [...symbols];
	}

	const starts = lineStartOffsets(source);
	const lineOf = (offset: number): number =>
		lineIndexOf(starts, Math.max(0, Math.min(offset, source.length)));

	interface TreeSlot {
		symbol: VbaPresentedSymbol;
		startLine: number;
		endLine: number;
		children: TreeSlot[];
	}

	const cloneSlot = (sym: VbaPresentedSymbol): TreeSlot => ({
		symbol: { ...sym, children: [] },
		startLine: lineOf(sym.fullSpan.start),
		endLine: lineOf(Math.max(sym.fullSpan.start, sym.fullSpan.end - 1)),
		children: sym.children.map(cloneSlot),
	});

	const roots: TreeSlot[] = [];

	const insertInto = (container: TreeSlot[], slot: TreeSlot): void => {
		let bestParent: TreeSlot | undefined;
		let bestSpan = Number.POSITIVE_INFINITY;
		for (const candidate of container) {
			if (
				candidate.startLine < slot.startLine &&
				slot.endLine <= candidate.endLine &&
				!(candidate.startLine === slot.startLine && candidate.endLine === slot.endLine)
			) {
				const span = candidate.endLine - candidate.startLine;
				if (span < bestSpan) {
					bestSpan = span;
					bestParent = candidate;
				}
			}
		}

		if (bestParent) {
			insertInto(bestParent.children, slot);
			return;
		}

		const remaining: TreeSlot[] = [];
		for (const existing of container) {
			if (
				slot.startLine < existing.startLine &&
				existing.endLine <= slot.endLine &&
				!(slot.startLine === existing.startLine && slot.endLine === existing.endLine)
			) {
				insertInto(slot.children, existing);
			} else {
				remaining.push(existing);
			}
		}
		container.length = 0;
		container.push(...remaining, slot);
	};

	const regionSlots: TreeSlot[] = regions.map((region) => ({
		symbol: {
			name: region.label.length > 0 ? region.label : untitledLabel,
			kind: 'region',
			detail: uiT('ui.views.regions.lineSpan', {
				start: region.startLine + 1,
				end: region.endLine + 1,
			}),
			moduleName,
			nameSpan: { start: region.startOffset, end: region.headerEndOffset },
			fullSpan: { start: region.startOffset, end: region.endOffset },
			children: [],
		},
		startLine: region.startLine,
		endLine: region.endLine,
		children: [],
	}));

	const combined: TreeSlot[] = [...regionSlots, ...symbols.map(cloneSlot)];
	combined.sort(
		(a, b) =>
			(b.endLine - b.startLine) - (a.endLine - a.startLine) ||
			a.startLine - b.startLine,
	);

	for (const slot of combined) {
		insertInto(roots, slot);
	}

	const finalize = (slots: TreeSlot[]): VbaPresentedSymbol[] => {
		slots.sort(
			(a, b) =>
				a.startLine - b.startLine ||
				(a.symbol.kind === 'region' ? -1 : b.symbol.kind === 'region' ? 1 : 0),
		);
		return slots.map((slot) => ({
			...slot.symbol,
			children: finalize(slot.children),
		}));
	};

	return finalize(roots);
}

export function workspaceSymbols(
	project: ProjectIndex,
	query?: string,
): VbaPresentedWorkspaceSymbol[] {
	return project.workspaceSymbols(query).map((symbol) => ({
		name: symbol.name,
		kind: symbol.kind,
		detail: symbolDetail(symbol),
		moduleName: symbol.moduleName,
		containerName: symbol.containerName ?? symbol.moduleName,
		nameSpan: symbol.nameSpan,
		fullSpan: symbol.fullSpan,
	}));
}

function presentDocumentSymbol(symbol: VbaSymbol): VbaPresentedSymbol {
	return {
		name: symbol.name,
		kind: symbol.kind,
		detail: symbolDetail(symbol),
		visibility: effectiveOutlineVisibility(symbol),
		...(symbol.declareKind ? { declareKind: symbol.declareKind } : {}),
		moduleName: symbol.moduleName,
		containerName: symbol.containerName,
		nameSpan: symbol.nameSpan,
		fullSpan: symbol.fullSpan,
		children: (symbol.children ?? []).map(presentDocumentSymbol),
	};
}
