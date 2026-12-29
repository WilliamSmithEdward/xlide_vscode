// Pure, VS Code-independent core for the XLIDE Outline view.
//
// Builds parent-linked outline nodes with stable IDs, maps every top-level
// declaration to the exact same official-Codicon + color-coded padlock SVG
// icons used in the XLIDE Explorer tree, sorts top-level symbols, and finds
// the enclosing node for cursor tracking.

import './uiI18nViewsCatalog';
import { uiT } from './uiI18n';
import { lineStartOffsets } from './vbaSourceScan';
import type { PowerQueryStepCategory } from './vba/powerQuery/sectionParser';
import type { VbaPresentedSymbol, VbaPresentedSymbolKind } from './vbaSymbolPresentation';

export type OutlineSortOrder = 'code' | 'name' | 'kind' | 'visibility';

export type OutlineIconSpec =
    | { type: 'asset'; fileName: string }
    | { type: 'theme'; icon: string; colorId?: string };

export interface VbaOutlineNode {
    readonly id: string;
    readonly symbol: VbaPresentedSymbol;
    readonly parent?: VbaOutlineNode;
    readonly children: VbaOutlineNode[];
    /** 0-based start line of the symbol's name identifier. */
    readonly nameLine: number;
    /** 0-based start column of the symbol's name identifier. */
    readonly nameCharacter: number;
    /** 0-based end line of the symbol's name identifier. */
    readonly nameEndLine: number;
    /** 0-based end column of the symbol's name identifier. */
    readonly nameEndCharacter: number;
    /** 0-based start line of the full symbol declaration/body. */
    readonly fullStartLine: number;
    /** 0-based end line of the full symbol declaration/body. */
    readonly fullEndLine: number;
}

const KIND_RANK: Record<VbaPresentedSymbolKind, number> = {
    region: -1,
    constant: 0,
    moduleVariable: 1,
    enum: 2,
    type: 3,
    event: 4,
    declare: 5,
    sub: 6,
    function: 7,
    propertyGet: 8,
    propertyLet: 8,
    propertySet: 8,
    module: 9,
    parameter: 10,
    localVariable: 11,
    enumMember: 12,
    typeField: 13,
};

const PROPERTY_PART_RANK: Partial<Record<VbaPresentedSymbolKind, number>> = {
    propertyGet: 0,
    propertyLet: 1,
    propertySet: 2,
};

const VISIBILITY_RANK: Record<'Public' | 'Friend' | 'Private', number> = {
    Public: 0,
    Friend: 1,
    Private: 2,
};

function isPropertyKind(kind: VbaPresentedSymbolKind): boolean {
    return kind === 'propertyGet' || kind === 'propertyLet' || kind === 'propertySet';
}

/**
 * Orders top-level module symbols according to the selected Outline sort mode.
 * Under `name`, `kind`, and `visibility`, a property's Get, Let, and Set stay
 * grouped together in that order; ties keep declaration order.
 */
export function orderOutlineSymbols(
    symbols: readonly VbaPresentedSymbol[],
    sort: OutlineSortOrder,
): VbaPresentedSymbol[] {
    if (sort === 'code') {
        return [...symbols];
    }

    const groups: {
        first: number;
        name: string;
        kindRank: number;
        visibilityRank: number;
        members: VbaPresentedSymbol[];
    }[] = [];
    const propertyGroups = new Map<string, (typeof groups)[number]>();

    symbols.forEach((symbol, index) => {
        const visRank = symbol.visibility ? VISIBILITY_RANK[symbol.visibility] : 3;
        if (isPropertyKind(symbol.kind)) {
            const key = symbol.name.toLowerCase();
            const existing = propertyGroups.get(key);
            if (existing) {
                existing.members.push(symbol);
                existing.visibilityRank = Math.min(existing.visibilityRank, visRank);
                return;
            }
            const created = {
                first: index,
                name: symbol.name,
                kindRank: KIND_RANK.propertyGet,
                visibilityRank: visRank,
                members: [symbol],
            };
            propertyGroups.set(key, created);
            groups.push(created);
            return;
        }
        groups.push({
            first: index,
            name: symbol.name,
            kindRank: KIND_RANK[symbol.kind] ?? 9,
            visibilityRank: visRank,
            members: [symbol],
        });
    });

    for (const group of propertyGroups.values()) {
        group.members.sort(
            (left, right) => (PROPERTY_PART_RANK[left.kind] ?? 3) - (PROPERTY_PART_RANK[right.kind] ?? 3),
        );
    }

    const byName = (left: (typeof groups)[number], right: (typeof groups)[number]): number =>
        left.name.localeCompare(right.name, undefined, { sensitivity: 'base' });

    groups.sort(
        (left, right) =>
            (sort === 'kind' ? left.kindRank - right.kindRank : 0)
            || (sort === 'visibility' ? left.visibilityRank - right.visibilityRank : 0)
            || byName(left, right)
            || left.first - right.first,
    );

    return groups.flatMap((group) =>
        group.members.map((member) =>
            member.kind === 'region' && member.children.length > 0
                ? { ...member, children: orderOutlineSymbols(member.children, sort) }
                : member,
        ),
    );
}

/**
 * Resolves the icon for a VBA Outline symbol. Top-level module declarations
 * use the shared official-Codicon + color-coded padlock SVG assets; nested
 * children (parameters, locals, enum members, type fields) use matching
 * built-in VS Code ThemeIcons.
 */
export function outlineSymbolIcon(symbol: VbaPresentedSymbol): OutlineIconSpec {
    if (symbol.visibility) {
        const vis = symbol.visibility.toLowerCase();
        switch (symbol.kind) {
            case 'sub':
                return { type: 'asset', fileName: `member-sub-${vis}.svg` };
            case 'function':
                return { type: 'asset', fileName: `member-function-${vis}.svg` };
            case 'declare':
                return {
                    type: 'asset',
                    fileName: symbol.declareKind === 'Sub'
                        ? `member-sub-${vis}.svg`
                        : `member-function-${vis}.svg`,
                };
            case 'propertyGet':
            case 'propertyLet':
            case 'propertySet':
                return { type: 'asset', fileName: `member-property-${vis}.svg` };
            case 'constant':
                return { type: 'asset', fileName: `member-const-${vis}.svg` };
            case 'enum':
                return { type: 'asset', fileName: `member-enum-${vis}.svg` };
            case 'type':
                return { type: 'asset', fileName: `member-type-${vis}.svg` };
            case 'moduleVariable':
                return { type: 'asset', fileName: `member-field-${vis}.svg` };
            case 'event':
                return { type: 'asset', fileName: `member-event-${vis}.svg` };
            default:
                break;
        }
    }

    switch (symbol.kind) {
        case 'region':
            return { type: 'theme', icon: 'fold', colorId: 'symbolIcon.namespaceForeground' };
        case 'parameter':
        case 'localVariable':
            return { type: 'theme', icon: 'symbol-variable', colorId: 'symbolIcon.variableForeground' };
        case 'constant':
            return { type: 'theme', icon: 'symbol-constant', colorId: 'symbolIcon.constantForeground' };
        case 'enumMember':
            return { type: 'theme', icon: 'symbol-enum-member', colorId: 'symbolIcon.enumeratorMemberForeground' };
        case 'typeField':
            return { type: 'theme', icon: 'symbol-field', colorId: 'symbolIcon.fieldForeground' };
        case 'moduleVariable':
            return { type: 'theme', icon: 'symbol-field', colorId: 'symbolIcon.fieldForeground' };
        case 'event':
            return { type: 'theme', icon: 'symbol-event', colorId: 'symbolIcon.eventForeground' };
        case 'enum':
            return { type: 'theme', icon: 'symbol-enum', colorId: 'symbolIcon.enumeratorForeground' };
        case 'type':
            return { type: 'theme', icon: 'symbol-structure', colorId: 'symbolIcon.structForeground' };
        case 'propertyGet':
        case 'propertyLet':
        case 'propertySet':
            return { type: 'theme', icon: 'symbol-property', colorId: 'symbolIcon.propertyForeground' };
        case 'sub':
        case 'function':
        case 'declare':
            return { type: 'theme', icon: 'symbol-method', colorId: 'symbolIcon.methodForeground' };
        default:
            return { type: 'theme', icon: 'symbol-misc' };
    }
}

function createOffsetToLineColumn(source: string): (offset: number) => { line: number; character: number } {
    const starts = lineStartOffsets(source);
    return (offset: number) => {
        const clamped = Math.max(0, Math.min(offset, source.length));
        let lo = 0;
        let hi = starts.length - 1;
        while (lo < hi) {
            const mid = (lo + hi + 1) >> 1;
            if (starts[mid] <= clamped) {
                lo = mid;
            } else {
                hi = mid - 1;
            }
        }
        return { line: lo, character: clamped - starts[lo] };
    };
}

/**
 * Builds the parent-linked Outline node tree for a module's presented symbols.
 * Computes line starts once per source snapshot so every span converts in O(log L).
 */
export function buildOutlineTree(
    symbols: readonly VbaPresentedSymbol[],
    source: string,
    sort: OutlineSortOrder,
): VbaOutlineNode[] {
    const toLineCol = createOffsetToLineColumn(source);
    const orderedTop = orderOutlineSymbols(symbols, sort);

    const buildLevel = (
        list: readonly VbaPresentedSymbol[],
        parent: VbaOutlineNode | undefined,
    ): VbaOutlineNode[] => {
        const seenCounts = new Map<string, number>();
        return list.map((symbol) => {
            const baseKey = `${symbol.kind}:${symbol.name.toLowerCase()}`;
            const ordinal = seenCounts.get(baseKey) ?? 0;
            seenCounts.set(baseKey, ordinal + 1);
            const id = parent ? `${parent.id}/${baseKey}#${ordinal}` : `${baseKey}#${ordinal}`;

            const nameStart = toLineCol(symbol.nameSpan.start);
            const nameEnd = toLineCol(symbol.nameSpan.end);
            const fullStart = toLineCol(symbol.fullSpan.start);
            const fullEnd = toLineCol(symbol.fullSpan.end);

            const node: VbaOutlineNode = {
                id,
                symbol,
                parent,
                children: [],
                nameLine: nameStart.line,
                nameCharacter: nameStart.character,
                nameEndLine: nameEnd.line,
                nameEndCharacter: nameEnd.character,
                fullStartLine: fullStart.line,
                fullEndLine: fullEnd.line,
            };
            (node.children as VbaOutlineNode[]).push(...buildLevel(symbol.children, node));
            return node;
        });
    };

    return buildLevel(orderedTop, undefined);
}

/**
 * Finds the active Outline node enclosing the given 0-based editor line.
 * Descends recursively through `'region'` container nodes so cursor tracking
 * highlights the enclosing declaration or procedure inside a region (falling
 * back to the region itself when no inner symbol spans `line`).
 */
export function findActiveOutlineNodeByLine(
    roots: readonly VbaOutlineNode[],
    line: number,
): VbaOutlineNode | undefined {
    let best: VbaOutlineNode | undefined;
    let bestSpan = Number.POSITIVE_INFINITY;
    for (const node of roots) {
        if (line >= node.fullStartLine && line <= node.fullEndLine) {
            const span = node.fullEndLine - node.fullStartLine;
            if (span < bestSpan) {
                best = node;
                bestSpan = span;
            }
        }
    }
    if (best && best.symbol.kind === 'region' && best.children.length > 0) {
        const inner = findActiveOutlineNodeByLine(best.children, line);
        if (inner) {
            return inner;
        }
    }
    return best;
}

/** Tooltip text for an XLIDE Outline row. */
export function outlineNodeTooltip(node: VbaOutlineNode): string {
    const line = node.nameLine + 1;
    if (node.symbol.kind === 'region') {
        return uiT('ui.views.regions.tooltipRegion', {
            name: node.symbol.name,
            start: node.fullStartLine + 1,
            end: node.fullEndLine + 1,
        });
    }
    if (node.id.startsWith('pq-step::')) {
        return uiT('ui.views.outline.tooltipStep', {
            name: node.symbol.name,
            detail: node.symbol.detail,
            line,
        });
    }
    if (node.symbol.kind === 'parameter') {
        return uiT('ui.views.outline.tooltipParameter', {
            name: node.symbol.name,
            detail: node.symbol.detail,
            line,
        });
    }
    const detail = node.symbol.detail;
    const typeIdx = detail.search(/(?:\(\))? As |\(\)$/);
    if (typeIdx > 0) {
        return uiT('ui.views.outline.tooltipTypedSymbol', {
            head: detail.slice(0, typeIdx),
            name: node.symbol.name,
            tail: detail.slice(typeIdx),
            line,
        });
    }
    return uiT('ui.views.outline.tooltipSymbol', {
        detail,
        name: node.symbol.name,
        line,
    });
}

/** Localizes a Power Query applied-step category for Outline and Breadcrumbs. */
export function localizedPqStepCategory(category: PowerQueryStepCategory): string {
    switch (category) {
        case 'source':
            return uiT('ui.views.outline.pqCategory.source');
        case 'filter':
            return uiT('ui.views.outline.pqCategory.filter');
        case 'transform':
            return uiT('ui.views.outline.pqCategory.transform');
        case 'join':
            return uiT('ui.views.outline.pqCategory.join');
        case 'group':
            return uiT('ui.views.outline.pqCategory.group');
        case 'sort':
            return uiT('ui.views.outline.pqCategory.sort');
        case 'type':
            return uiT('ui.views.outline.pqCategory.type');
        case 'column':
            return uiT('ui.views.outline.pqCategory.column');
        case 'pivot':
            return uiT('ui.views.outline.pqCategory.pivot');
        case 'other':
            return uiT('ui.views.outline.pqCategory.other');
    }
}
