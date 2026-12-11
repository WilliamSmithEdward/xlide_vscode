import {
	ProjectIndex,
	type ModuleSymbolKind,
	type Span,
	type SymbolVisibility,
	type VbaSymbol,
	type VbaSymbolKind,
} from './analyzer';

export interface VbaPresentedSymbol {
	name: string;
	kind: VbaSymbolKind;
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

export function symbolDetail(
	symbol: Pick<VbaSymbol, 'kind' | 'asType' | 'declareKind' | 'visibility' | 'containerName'>,
): string {
	const vis = effectiveOutlineVisibility(symbol);
	const prefix = vis ? `${vis} ` : '';
	switch (symbol.kind) {
		case 'module':
			return 'Module';
		case 'sub':
			return `${prefix}Sub`;
		case 'function':
			return symbol.asType ? `${prefix}Function As ${symbol.asType}` : `${prefix}Function`;
		case 'propertyGet':
			return symbol.asType ? `${prefix}Property Get As ${symbol.asType}` : `${prefix}Property Get`;
		case 'propertyLet':
			return `${prefix}Property Let`;
		case 'propertySet':
			return `${prefix}Property Set`;
		case 'parameter':
			return symbol.asType ? `Parameter As ${symbol.asType}` : 'Parameter';
		case 'localVariable':
			return symbol.asType ? `Local As ${symbol.asType}` : 'Local';
		case 'moduleVariable':
			return symbol.asType ? `${prefix}Variable As ${symbol.asType}` : `${prefix}Variable`;
		case 'constant':
			return symbol.asType ? `${prefix}Const As ${symbol.asType}` : `${prefix}Const`;
		case 'enum':
			return `${prefix}Enum`;
		case 'enumMember':
			return 'Enum member';
		case 'type':
			return `${prefix}Type`;
		case 'typeField':
			return symbol.asType ? `Field As ${symbol.asType}` : 'Field';
		case 'event':
			return `${prefix}Event`;
		case 'declare':
			return symbol.declareKind === 'Sub'
				? `${prefix}Declare Sub`
				: symbol.asType
					? `${prefix}Declare Function As ${symbol.asType}`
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
	const project = new ProjectIndex();
	project.setModule({ moduleName, moduleKind, source });
	return documentOutlineSymbols(project, moduleName);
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
