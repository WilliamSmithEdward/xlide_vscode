// Pure, VS Code-independent core for the XLIDE Regions tree view and
// region authoring helpers (`'@Region` / `'@End Region`, `'#region` /
// `'#endregion`, and `Rem` equivalents).

import './uiI18nViewsCatalog';
import { extractVbaRegions } from './analyzer';
import { uiT } from './uiI18n';

export type RegionsViewScope = 'active' | 'all';

export interface RegionDocumentInput {
    readonly uri: string;
    readonly moduleName: string;
    readonly text: string;
    readonly isActive: boolean;
}

export interface VbaRegionTreeNode {
    readonly id: string;
    readonly kind: 'module' | 'region';
    readonly label: string;
    readonly unnamed?: boolean;
    readonly moduleName: string;
    readonly documentUri: string;
    /** 0-based inclusive start line. */
    readonly startLine: number;
    /** 0-based inclusive end line. */
    readonly endLine: number;
    /** 0-based nesting depth within other regions. */
    readonly depth: number;
    readonly isActiveModule: boolean;
    readonly regionCount?: number;
    readonly parent?: VbaRegionTreeNode;
    readonly children: VbaRegionTreeNode[];
}

/**
 * Builds a nested, parent-linked region tree for a single VBA document.
 */
export function buildRegionTreeForDocument(
    doc: RegionDocumentInput,
    untitledLabel: string = uiT('ui.views.regions.untitled'),
    parent?: VbaRegionTreeNode,
): VbaRegionTreeNode[] {
    const extracted = extractVbaRegions(doc.text);
    if (extracted.length === 0) {
        return [];
    }

    const roots: VbaRegionTreeNode[] = [];
    const stack: VbaRegionTreeNode[] = [];

    extracted.forEach((region, index) => {
        while (stack.length > 0 && stack[stack.length - 1].endLine < region.startLine) {
            stack.pop();
        }
        const enclosing = stack.length > 0 ? stack[stack.length - 1] : parent;
        const unnamed = region.label.length === 0;
        const node: VbaRegionTreeNode = {
            id: `region::${doc.uri}::${region.startLine}-${region.endLine}::${index}`,
            kind: 'region',
            label: unnamed ? untitledLabel : region.label,
            ...(unnamed ? { unnamed: true } : {}),
            moduleName: doc.moduleName,
            documentUri: doc.uri,
            startLine: region.startLine,
            endLine: region.endLine,
            depth: region.depth,
            isActiveModule: doc.isActive,
            parent: enclosing,
            children: [],
        };

        if (stack.length > 0) {
            stack[stack.length - 1].children.push(node);
        } else {
            roots.push(node);
        }
        stack.push(node);
    });

    return roots;
}

/**
 * Builds the root rows of the XLIDE Regions tree view for either the active
 * VBA module (`scope === 'active'`) or all open VBA modules (`scope === 'all'`).
 */
export function buildRegionTreeForDocuments(
    docs: readonly RegionDocumentInput[],
    scope: RegionsViewScope,
    untitledLabel: string = uiT('ui.views.regions.untitled'),
): { roots: VbaRegionTreeNode[]; totalRegions: number } {
    if (scope === 'active') {
        const active = docs.find((doc) => doc.isActive);
        if (!active) {
            return { roots: [], totalRegions: 0 };
        }
        const roots = buildRegionTreeForDocument(active, untitledLabel);
        return { roots, totalRegions: countRegionNodes(roots) };
    }

    const ordered = [...docs].sort((left, right) => {
        if (left.isActive !== right.isActive) {
            return left.isActive ? -1 : 1;
        }
        return left.moduleName.localeCompare(right.moduleName, undefined, { sensitivity: 'base' })
            || left.uri.localeCompare(right.uri);
    });

    const moduleNodes: VbaRegionTreeNode[] = [];
    let totalRegions = 0;

    for (const doc of ordered) {
        const extracted = extractVbaRegions(doc.text);
        if (extracted.length === 0) {
            continue;
        }
        const moduleNode: VbaRegionTreeNode = {
            id: `region-mod::${doc.uri}`,
            kind: 'module',
            label: doc.moduleName,
            moduleName: doc.moduleName,
            documentUri: doc.uri,
            startLine: 0,
            endLine: 0,
            depth: 0,
            isActiveModule: doc.isActive,
            regionCount: extracted.length,
            children: [],
        };
        const regionChildren = buildRegionTreeForDocument(doc, untitledLabel, moduleNode);
        moduleNode.children.push(...regionChildren);
        moduleNodes.push(moduleNode);
        totalRegions += extracted.length;
    }

    return { roots: moduleNodes, totalRegions };
}

/** Flattens a region tree in source order for QuickPick navigation. */
export function flattenRegionTree(nodes: readonly VbaRegionTreeNode[]): VbaRegionTreeNode[] {
    const out: VbaRegionTreeNode[] = [];
    const visit = (list: readonly VbaRegionTreeNode[]): void => {
        for (const node of list) {
            if (node.kind === 'region') {
                out.push(node);
            }
            if (node.children.length > 0) {
                visit(node.children);
            }
        }
    };
    visit(nodes);
    return out;
}

/** Counts every `'region'` node inside `nodes` recursively. */
export function countRegionNodes(nodes: readonly VbaRegionTreeNode[]): number {
    let count = 0;
    for (const node of nodes) {
        if (node.kind === 'region') {
            count += 1;
        }
        if (node.children.length > 0) {
            count += countRegionNodes(node.children);
        }
    }
    return count;
}

/** Formats the 1-based line-count phrase (`1 line` / `{count} lines`). */
export function regionLineCountText(startLine: number, endLine: number): string {
    const count = Math.max(1, endLine - startLine + 1);
    return count === 1
        ? uiT('ui.views.regions.lineCountOne', { count })
        : uiT('ui.views.regions.lineCountMany', { count });
}

/** Formats the tooltip shown on a region row (`Module:10-25 (16 lines)`). */
export function regionNodeTooltip(node: VbaRegionTreeNode): string {
    const start = node.startLine + 1;
    const end = node.endLine + 1;
    if (node.kind === 'module') {
        const count = node.regionCount ?? countRegionNodes(node.children);
        return count === 1
            ? uiT('ui.views.regions.summaryOne', { count })
            : uiT('ui.views.regions.summary', { count });
    }
    return uiT('ui.views.regions.location', {
        module: node.moduleName,
        start,
        end,
        lines: regionLineCountText(node.startLine, node.endLine),
    });
}

/**
 * Computes the common leading indentation of non-blank lines in `lines`,
 * falling back to the first line's indentation when every line is blank.
 */
export function minimumRegionIndent(lines: readonly string[]): string {
    let best: string | undefined;
    for (const line of lines) {
        if (line.trim().length === 0) {
            continue;
        }
        const indent = /^[ \t]*/.exec(line)?.[0] ?? '';
        if (best === undefined || indent.length < best.length) {
            best = indent;
        }
    }
    if (best !== undefined) {
        return best;
    }
    return /^[ \t]*/.exec(lines[0] ?? '')?.[0] ?? '';
}

/**
 * Wraps the selected lines in `'@Region <label>` ... `'@End Region` while
 * preserving the common leading indentation.
 */
export function wrapLinesInVbaRegion(
    lines: readonly string[],
    eol: string,
    label: string,
): string {
    const indent = minimumRegionIndent(lines);
    const trimmed = label.trim();
    const header = trimmed.length > 0 ? `${indent}'@Region ${trimmed}` : `${indent}'@Region`;
    return `${header}${eol}${lines.join(eol)}${eol}${indent}'@End Region`;
}
