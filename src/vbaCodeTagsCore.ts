// Pure, VS Code-independent structured comment tag scanner and grouping core
// for VBA modules (`TODO`, `FIXME`, `BUG`, `HACK`, `NOTE`, `TAG`, with optional
// `|Category` and `|Category|Subcategory` hierarchy; ported from xlide_vbide #352).

import './uiI18nViewsCatalog';
import { uiT } from './uiI18n';

const CANONICAL_CODE_TAGS = ['TODO', 'FIXME', 'BUG', 'HACK', 'NOTE', 'TAG'] as const;
type CanonicalCodeTag = (typeof CANONICAL_CODE_TAGS)[number];

export type CodeTagsGroupMode = 'tag' | 'module' | 'flat';
export type CodeTagsViewScope = 'active' | 'all';

export interface ScannedCodeTag {
    /** 0-based line number. */
    readonly line: number;
    /** 0-based column of the tag keyword on `line`. */
    readonly column: number;
    readonly tag: CanonicalCodeTag;
    readonly category: string | null;
    readonly subcategory: string | null;
    readonly text: string;
}

export interface CodeTagDocumentInput {
    readonly uri: string;
    readonly moduleName: string;
    readonly text: string;
    readonly isActive: boolean;
}

interface CodeTagEntry extends ScannedCodeTag {
    readonly documentUri: string;
    readonly moduleName: string;
    readonly isActiveModule: boolean;
}

export interface CodeTagTreeNode {
    readonly id: string;
    readonly kind: 'tag' | 'category' | 'subcategory' | 'module' | 'item';
    readonly label: string;
    readonly tag?: CanonicalCodeTag;
    readonly count?: number;
    readonly entry?: CodeTagEntry;
    readonly parent?: CodeTagTreeNode;
    readonly children: CodeTagTreeNode[];
}

export interface CodeTagIconSpec {
    readonly icon: string;
    readonly colorId?: string;
}

/** Rank of a base tag in canonical display order (`TODO`, `FIXME`, `BUG`, `HACK`, `NOTE`, `TAG`). */
export function codeTagRank(tag: string): number {
    const idx = (CANONICAL_CODE_TAGS as readonly string[]).indexOf(tag.toUpperCase());
    return idx >= 0 ? idx : CANONICAL_CODE_TAGS.length;
}

/** Formats the structured tag badge: `TAG`, `TAG|Category`, or `TAG|Category|Subcategory`. */
export function formatCodeTagBadge(
    item: Pick<ScannedCodeTag, 'tag' | 'category' | 'subcategory'>,
): string {
    if (item.category && item.subcategory) {
        return `${item.tag}|${item.category}|${item.subcategory}`;
    }
    if (item.category) {
        return `${item.tag}|${item.category}`;
    }
    return item.tag;
}

/** Maps a base tag keyword to its semantic VS Code Codicon and ThemeColor. */
export function codeTagIcon(tag: string): CodeTagIconSpec {
    switch (tag.toUpperCase()) {
        case 'BUG':
            return { icon: 'bug', colorId: 'problemsErrorIcon.foreground' };
        case 'FIXME':
            return { icon: 'warning', colorId: 'problemsWarningIcon.foreground' };
        case 'HACK':
            return { icon: 'tools', colorId: 'problemsWarningIcon.foreground' };
        case 'NOTE':
            return { icon: 'note', colorId: 'problemsInfoIcon.foreground' };
        case 'TAG':
            return { icon: 'tag', colorId: 'symbolIcon.namespaceForeground' };
        default:
            return { icon: 'checklist', colorId: 'problemsInfoIcon.foreground' };
    }
}

function endsWithLineContinuation(line: string): boolean {
    let i = line.length - 1;
    while (i >= 0 && (line[i] === ' ' || line[i] === '\t')) {
        i--;
    }
    if (i < 1 || line[i] !== '_') {
        return false;
    }
    return line[i - 1] === ' ' || line[i - 1] === '\t';
}

function isStatementStartBefore(line: string, index: number): boolean {
    for (let j = index - 1; j >= 0; j--) {
        const ch = line[j];
        if (ch === ' ' || ch === '\t') {
            continue;
        }
        return ch === ':';
    }
    return true;
}

function isRemCommentAt(line: string, index: number): boolean {
    if (index + 3 > line.length) {
        return false;
    }
    if (line.slice(index, index + 3).toLowerCase() !== 'rem') {
        return false;
    }
    if (index + 3 === line.length) {
        return true;
    }
    const next = line[index + 3];
    return next === ' ' || next === '\t';
}

function findCommentStart(line: string): number {
    let inString = false;
    for (let i = 0; i < line.length; i++) {
        const ch = line[i];
        if (inString) {
            if (ch === '"') {
                if (i + 1 < line.length && line[i + 1] === '"') {
                    i++;
                } else {
                    inString = false;
                }
            }
            continue;
        }
        if (ch === '"') {
            inString = true;
            continue;
        }
        if (ch === "'") {
            return i;
        }
        if ((ch === 'R' || ch === 'r') && isStatementStartBefore(line, i) && isRemCommentAt(line, i)) {
            return i;
        }
    }
    return -1;
}

function scanSegmentEnd(comment: string, start: number): number {
    let i = start;
    while (i < comment.length) {
        const ch = comment[i];
        if (ch === '|' || ch === ':' || ch === ' ' || ch === '\t') {
            break;
        }
        i++;
    }
    return i;
}

function tryParseCommentTag(
    comment: string,
    lineIndex: number,
    commentColumn: number,
): ScannedCodeTag | undefined {
    let i = 1;
    while (i < comment.length && (comment[i] === ' ' || comment[i] === '\t')) {
        i++;
    }
    if (i >= comment.length) {
        return undefined;
    }

    const tagStart = i;
    let canonicalTag: CanonicalCodeTag | undefined;
    for (const candidate of CANONICAL_CODE_TAGS) {
        if (
            comment.length - i >= candidate.length &&
            comment.slice(i, i + candidate.length).toUpperCase() === candidate
        ) {
            const after = i + candidate.length;
            if (
                after === comment.length ||
                comment[after] === '|' ||
                comment[after] === ':' ||
                comment[after] === ' ' ||
                comment[after] === '\t'
            ) {
                canonicalTag = candidate;
                i = after;
                break;
            }
        }
    }
    if (!canonicalTag) {
        return undefined;
    }

    let category: string | null = null;
    let subcategory: string | null = null;
    if (i < comment.length && comment[i] === '|') {
        const catStart = i + 1;
        const catEnd = scanSegmentEnd(comment, catStart);
        if (catEnd === catStart) {
            return undefined;
        }
        category = comment.slice(catStart, catEnd);
        i = catEnd;

        if (i < comment.length && comment[i] === '|') {
            const subStart = i + 1;
            const subEnd = scanSegmentEnd(comment, subStart);
            if (subEnd === subStart) {
                return undefined;
            }
            subcategory = comment.slice(subStart, subEnd);
            i = subEnd;
        }
    }

    if (i < comment.length && comment[i] !== ' ' && comment[i] !== '\t' && comment[i] !== ':') {
        return undefined;
    }
    if (i < comment.length && comment[i] === ':') {
        i++;
    }

    return {
        line: lineIndex,
        column: commentColumn + tagStart,
        tag: canonicalTag,
        category,
        subcategory,
        text: comment.slice(i).trim(),
    };
}

/**
 * Scans VBA source for structured single-apostrophe comment tags (`TODO`,
 * `FIXME`, `BUG`, `HACK`, `NOTE`, `TAG`) with optional `|Category|Subcategory`.
 * Skips `'''` XML doc comments, `Rem` comments, string literals, and carried
 * comment continuation lines (` _`).
 */
export function scanVbaCodeTags(source: string): ScannedCodeTag[] {
    if (!source || !source.includes("'")) {
        return [];
    }

    const lines = source.split(/\r\n|\r|\n/);
    const found: ScannedCodeTag[] = [];
    let inCarriedComment = false;

    for (let lineIndex = 0; lineIndex < lines.length; lineIndex++) {
        const line = lines[lineIndex];
        if (inCarriedComment) {
            inCarriedComment = endsWithLineContinuation(line);
            continue;
        }
        if (!line.includes("'") && !endsWithLineContinuation(line)) {
            continue;
        }
        const commentOffset = findCommentStart(line);
        if (commentOffset < 0) {
            continue;
        }
        const comment = line.slice(commentOffset);
        inCarriedComment = endsWithLineContinuation(comment);

        if (
            comment.length < 2 ||
            comment[0] !== "'" ||
            (comment.length >= 3 && comment[1] === "'" && comment[2] === "'")
        ) {
            continue;
        }

        const parsed = tryParseCommentTag(comment, lineIndex, commentOffset);
        if (parsed) {
            found.push(parsed);
        }
    }

    return found;
}

function compareEntries(left: CodeTagEntry, right: CodeTagEntry): number {
    if (left.isActiveModule !== right.isActiveModule) {
        return left.isActiveModule ? -1 : 1;
    }
    return left.moduleName.localeCompare(right.moduleName, undefined, { sensitivity: 'base' })
        || left.line - right.line
        || left.column - right.column;
}

function makeItemNode(entry: CodeTagEntry, parent: CodeTagTreeNode | undefined, idx: number): CodeTagTreeNode {
    const badge = formatCodeTagBadge(entry);
    const label = entry.text.length > 0 ? entry.text : badge;
    return {
        id: `tag-item::${entry.documentUri}::${entry.line}:${entry.column}::${idx}`,
        kind: 'item',
        label,
        tag: entry.tag,
        entry,
        parent,
        children: [],
    };
}

/**
 * Builds the XLIDE Code Tags tree for the selected scope (`active` vs `all`)
 * and grouping mode (`tag` -> Category -> Subcategory, `module`, or `flat`).
 */
export function buildCodeTagsTree(
    docs: readonly CodeTagDocumentInput[],
    options: { scope: CodeTagsViewScope; groupMode: CodeTagsGroupMode },
): { roots: CodeTagTreeNode[]; totalTags: number } {
    const targetDocs = options.scope === 'active'
        ? docs.filter((doc) => doc.isActive)
        : docs;

    const entries: CodeTagEntry[] = [];
    for (const doc of targetDocs) {
        for (const tag of scanVbaCodeTags(doc.text)) {
            entries.push({
                ...tag,
                documentUri: doc.uri,
                moduleName: doc.moduleName,
                isActiveModule: doc.isActive,
            });
        }
    }

    if (entries.length === 0) {
        return { roots: [], totalTags: 0 };
    }

    entries.sort(compareEntries);

    if (options.groupMode === 'flat') {
        return {
            roots: entries.map((entry, idx) => makeItemNode(entry, undefined, idx)),
            totalTags: entries.length,
        };
    }

    if (options.groupMode === 'module') {
        const byModule = new Map<string, CodeTagTreeNode>();
        entries.forEach((entry, idx) => {
            const key = `tag-mod::${entry.documentUri}`;
            let group = byModule.get(key);
            if (!group) {
                group = {
                    id: key,
                    kind: 'module',
                    label: entry.moduleName,
                    count: 0,
                    children: [],
                };
                byModule.set(key, group);
            }
            group.children.push(makeItemNode(entry, group, idx));
            (group as { count: number }).count = group.children.length;
        });
        return { roots: [...byModule.values()], totalTags: entries.length };
    }

    // groupMode === 'tag': Tag -> Category -> Subcategory hierarchy.
    interface SubBucket { label: string; items: CodeTagEntry[] }
    interface CatBucket { label: string; direct: CodeTagEntry[]; subs: Map<string, SubBucket> }
    interface TagBucket { tag: CanonicalCodeTag; direct: CodeTagEntry[]; cats: Map<string, CatBucket> }

    const byTag = new Map<CanonicalCodeTag, TagBucket>();
    for (const entry of entries) {
        let tb = byTag.get(entry.tag);
        if (!tb) {
            tb = { tag: entry.tag, direct: [], cats: new Map() };
            byTag.set(entry.tag, tb);
        }
        if (!entry.category) {
            tb.direct.push(entry);
            continue;
        }
        const catKey = entry.category.toLowerCase();
        let cb = tb.cats.get(catKey);
        if (!cb) {
            cb = { label: entry.category, direct: [], subs: new Map() };
            tb.cats.set(catKey, cb);
        }
        if (!entry.subcategory) {
            cb.direct.push(entry);
            continue;
        }
        const subKey = entry.subcategory.toLowerCase();
        let sb = cb.subs.get(subKey);
        if (!sb) {
            sb = { label: entry.subcategory, items: [] };
            cb.subs.set(subKey, sb);
        }
        sb.items.push(entry);
    }

    const sortedTags = [...byTag.values()].sort(
        (a, b) => codeTagRank(a.tag) - codeTagRank(b.tag) || a.tag.localeCompare(b.tag),
    );

    let seq = 0;
    const roots = sortedTags.map((tb): CodeTagTreeNode => {
        const tagNode: CodeTagTreeNode = {
            id: `tag-group::${tb.tag.toLowerCase()}`,
            kind: 'tag',
            label: tb.tag,
            tag: tb.tag,
            count: 0,
            children: [],
        };

        const directItems = tb.direct.map((entry) => makeItemNode(entry, tagNode, seq++));
        const catNodes = [...tb.cats.values()]
            .sort((a, b) => a.label.localeCompare(b.label, undefined, { sensitivity: 'base' }))
            .map((cb): CodeTagTreeNode => {
                const catNode: CodeTagTreeNode = {
                    id: `tag-cat::${tb.tag.toLowerCase()}|${cb.label.toLowerCase()}`,
                    kind: 'category',
                    label: cb.label,
                    tag: tb.tag,
                    count: 0,
                    parent: tagNode,
                    children: [],
                };
                const catDirect = cb.direct.map((entry) => makeItemNode(entry, catNode, seq++));
                const subNodes = [...cb.subs.values()]
                    .sort((a, b) => a.label.localeCompare(b.label, undefined, { sensitivity: 'base' }))
                    .map((sb): CodeTagTreeNode => {
                        const subNode: CodeTagTreeNode = {
                            id: `tag-sub::${tb.tag.toLowerCase()}|${cb.label.toLowerCase()}|${sb.label.toLowerCase()}`,
                            kind: 'subcategory',
                            label: sb.label,
                            tag: tb.tag,
                            count: sb.items.length,
                            parent: catNode,
                            children: [],
                        };
                        subNode.children.push(...sb.items.map((entry) => makeItemNode(entry, subNode, seq++)));
                        return subNode;
                    });
                catNode.children.push(...catDirect, ...subNodes);
                (catNode as { count: number }).count =
                    cb.direct.length + subNodes.reduce((sum, s) => sum + (s.count ?? 0), 0);
                return catNode;
            });

        tagNode.children.push(...directItems, ...catNodes);
        (tagNode as { count: number }).count =
            tb.direct.length + catNodes.reduce((sum, c) => sum + (c.count ?? 0), 0);
        return tagNode;
    });

    return { roots, totalTags: entries.length };
}

/** Formats the tooltip for a Code Tag tree row. */
export function codeTagNodeTooltip(node: CodeTagTreeNode): string {
    if (node.kind === 'item' && node.entry) {
        const badge = formatCodeTagBadge(node.entry);
        const location = `${node.entry.moduleName}:${node.entry.line + 1}`;
        return node.entry.text.length > 0
            ? `${badge} (${location})\n${node.entry.text}`
            : `${badge} (${location})`;
    }
    const count = node.count ?? 0;
    const summary = count === 1
        ? uiT('ui.views.tags.summaryOne', { count })
        : uiT('ui.views.tags.summary', { count });
    return `${node.label} (${summary})`;
}
