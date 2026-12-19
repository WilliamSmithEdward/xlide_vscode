import './uiI18nViewsCatalog';
import { uiT } from './uiI18n';

export interface VbaModuleDisplayInput {
    name?: string;
    moduleName?: string;
    type?: string;
    moduleType?: string;
}

const MODULE_TYPE_ORDER: Record<string, number> = {
    document: 0,
    userform: 1,
    accessform: 1,
    accessreport: 1,
    standard: 2,
    class: 3,
};

const MODULE_THEME_ICONS: Record<string, string> = {
    standard: 'symbol-module',
    class: 'symbol-class',
    document: 'symbol-namespace',
    userform: 'window',
    accessform: 'window',
    accessreport: 'book',
};

const MODULE_TYPE_BADGES: Record<string, string> = {
    document: 'D',
    userform: 'F',
    accessform: 'F',
    accessreport: 'R',
    standard: 'M',
    class: 'C',
};

export function compareVbaModulesForTreeOrder(
    left: VbaModuleDisplayInput,
    right: VbaModuleDisplayInput,
): number {
    const leftType = moduleTypeOf(left);
    const rightType = moduleTypeOf(right);
    const leftOrder = MODULE_TYPE_ORDER[leftType] ?? 4;
    const rightOrder = MODULE_TYPE_ORDER[rightType] ?? 4;
    if (leftOrder !== rightOrder) {
        return leftOrder - rightOrder;
    }
    return moduleNameOf(left).localeCompare(moduleNameOf(right));
}

export function moduleThemeIconName(moduleType: string | undefined): string {
    return MODULE_THEME_ICONS[normalizeModuleType(moduleType)] ?? 'symbol-module';
}

export function moduleTypeBadge(moduleType: string | undefined): string {
    return MODULE_TYPE_BADGES[normalizeModuleType(moduleType)] ?? 'M';
}

const MODULE_TYPE_LABEL_KEYS: Record<string, string> = {
    standard: 'ui.views.moduleDisplay.typeStandard',
    class: 'ui.views.moduleDisplay.typeClass',
    document: 'ui.views.moduleDisplay.typeDocument',
    userform: 'ui.views.moduleDisplay.typeUserform',
    accessform: 'ui.views.moduleDisplay.typeAccessform',
    accessreport: 'ui.views.moduleDisplay.typeAccessreport',
};

export function moduleTypeLabel(moduleType: string | undefined): string {
    const normalized = normalizeModuleType(moduleType);
    if (!normalized) {
        return uiT('ui.views.moduleDisplay.typeModule');
    }
    const key = MODULE_TYPE_LABEL_KEYS[normalized];
    return key ? uiT(key) : normalized;
}

export type MemberVisibility = 'Public' | 'Private' | 'Friend';

/** A module member as the explorer lists it: `Sub`, `Property Get`, `Enum`, `Const`... */
export interface ModuleMemberEntry {
    name: string;
    kind: string;
    line: number;
    visibility?: MemberVisibility;
}

export type ModuleMemberSort = 'code' | 'name' | 'kind' | 'visibility';

const MEMBER_KIND_ORDER: Record<string, number> = { const: 0, enum: 1, type: 2, sub: 3, function: 4, property: 5 };
const MEMBER_VISIBILITY_ORDER: Record<MemberVisibility, number> = { Public: 0, Friend: 1, Private: 2 };
const PROPERTY_PART_ORDER: Record<string, number> = { get: 0, let: 1, set: 2 };

export function defaultMemberVisibility(kind: string | undefined): MemberVisibility {
    const word = (kind ?? '').trim().toLowerCase().split(/\s+/)[0];
    // In VBA, bare module-level Const defaults to Private while bare Sub,
    // Function, Property, Enum, and Type default to Public.
    return word === 'const' ? 'Private' : 'Public';
}

export function effectiveMemberVisibility(
    kind: string | undefined,
    visibility: MemberVisibility | undefined,
): MemberVisibility {
    return visibility ?? defaultMemberVisibility(kind);
}

/**
 * A module's members in the order the explorer lists them (issues #1341, #1791):
 * as written (`code`), by name, by kind (Consts, Enums, Types, Subs, Functions,
 * then Properties), or by visibility (Public, Friend, then Private), each group
 * by name. Under every order a property's Get, Let and Set stay together, in
 * that order, where the first of them would sit. Members that tie keep the
 * order they are written in.
 */
export function orderModuleMembers<T extends ModuleMemberEntry>(
    members: readonly T[],
    sort: ModuleMemberSort,
): T[] {
    const groups: { first: number; name: string; kindRank: number; visibilityRank: number; members: T[] }[] = [];
    const properties = new Map<string, (typeof groups)[number]>();
    members.forEach((member, index) => {
        const word = member.kind.toLowerCase().split(/\s+/)[0];
        const visRank = MEMBER_VISIBILITY_ORDER[effectiveMemberVisibility(member.kind, member.visibility)] ?? 0;
        if (word === 'property') {
            const key = member.name.toLowerCase();
            const group = properties.get(key);
            if (group) {
                group.members.push(member);
                group.visibilityRank = Math.min(group.visibilityRank, visRank);
                return;
            }
            const created = {
                first: index,
                name: member.name,
                kindRank: MEMBER_KIND_ORDER.property,
                visibilityRank: visRank,
                members: [member],
            };
            properties.set(key, created);
            groups.push(created);
            return;
        }
        groups.push({
            first: index,
            name: member.name,
            kindRank: MEMBER_KIND_ORDER[word] ?? MEMBER_KIND_ORDER.sub,
            visibilityRank: visRank,
            members: [member],
        });
    });
    const partOf = (member: T): number => PROPERTY_PART_ORDER[member.kind.toLowerCase().split(/\s+/)[1] ?? ''] ?? 3;
    for (const group of properties.values()) {
        group.members.sort((left, right) => partOf(left) - partOf(right));
    }
    const byName = (left: (typeof groups)[number], right: (typeof groups)[number]): number =>
        left.name.localeCompare(right.name, undefined, { sensitivity: 'base' });
    groups.sort((left, right) => (sort === 'kind' ? left.kindRank - right.kindRank : 0)
        || (sort === 'visibility' ? left.visibilityRank - right.visibilityRank : 0)
        || (sort === 'code' ? 0 : byName(left, right))
        || left.first - right.first);
    return groups.flatMap((group) => group.members);
}

/** Normalized kind slug for member icon lookup. */
function memberIconKindSlug(kindOrLabel: string | undefined): 'sub' | 'function' | 'property' | 'const' | 'enum' | 'type' {
    const word = (kindOrLabel ?? '').trim().toLowerCase().split(/\s+/)[0];
    switch (word) {
        case 'const': return 'const';
        case 'enum': return 'enum';
        case 'type': return 'type';
        case 'function': return 'function';
        case 'property': return 'property';
        default: return 'sub';
    }
}

/** Custom SVG filename (under assets/icons/{dark,light}/) encoding member kind and visibility. */
export function memberIconFileName(
    kindOrLabel: string | undefined,
    visibility?: MemberVisibility,
): string {
    const kind = memberIconKindSlug(kindOrLabel);
    const vis = effectiveMemberVisibility(kindOrLabel, visibility).toLowerCase();
    return `member-${kind}-${vis}.svg`;
}

/** Fallback ThemeIcon name when custom SVG assets are unavailable. */
export function memberThemeIconName(kindOrLabel: string): string {
    switch (memberIconKindSlug(kindOrLabel)) {
        case 'const': return 'symbol-constant';
        case 'enum': return 'symbol-enum';
        case 'type': return 'symbol-struct';
        case 'property': return 'symbol-property';
        case 'function': return 'symbol-function';
        default: return 'symbol-method';
    }
}

/** Compact right-side description for a member row (keeps left-aligned names clean while distinguishing Property Get/Let/Set). */
export function memberRowDescription(kind: string | undefined): string | undefined {
    const parts = (kind ?? '').trim().split(/\s+/);
    if (parts[0]?.toLowerCase() === 'property' && parts[1]) {
        return parts[1];
    }
    return undefined;
}

/** Tooltip text for an explorer member row showing visibility, kind, name, and line. */
export function memberRowTooltip(
    name: string,
    kind: string | undefined,
    visibility: MemberVisibility | undefined,
    line: number | undefined,
): string {
    const vis = effectiveMemberVisibility(kind, visibility);
    const header = kind ? `${vis} ${kind} ${name}` : `${vis} ${name}`;
    return line !== undefined ? uiT('ui.views.moduleDisplay.memberTooltipWithLine', { header, line }) : header;
}

function moduleTypeOf(input: VbaModuleDisplayInput): string {
    return normalizeModuleType(input.type ?? input.moduleType);
}

function moduleNameOf(input: VbaModuleDisplayInput): string {
    return input.name ?? input.moduleName ?? '';
}

function normalizeModuleType(moduleType: string | undefined): string {
    return (moduleType ?? '').trim().toLowerCase();
}
