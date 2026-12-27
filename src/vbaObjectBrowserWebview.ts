import * as vscode from 'vscode';
import {
    buildObjectBrowserModel,
    defaultObjectBrowserLibraryId,
    type ObjectBrowserLibrary,
    type ObjectBrowserMember,
    type ObjectBrowserMemberKind,
    type ObjectBrowserModel,
    type ObjectBrowserType,
    type ObjectBrowserTypeKind,
} from './vbaObjectBrowserCore';
import { escapeAttr, escapeHtml, scriptJson } from './webview/html';
import { sf } from './webview/sf';
import {
    bindWebviewLanguageRefresh,
    bridgeWebviewMessages,
    createXlideWebviewPanel,
    registerOwnedPanel,
    safePostWebviewMessage,
} from './webview/panelRegistry';
import { renderStarfallWebviewHtml } from './webview/templates';
import { disposeAll } from './util/disposables';
import {
    getActiveUiLanguage,
    getCanonicalUiMessages,
    registerCanonicalUiMessages,
    uiT,
} from './uiI18n';
import './uiI18nWebviewsCatalog';

export const OBJECT_BROWSER_CANONICAL_MESSAGES: Readonly<Record<string, string>> = {
    'ui.webviews.objectBrowser.panelTitle': 'XLIDE Object Browser',
    'ui.webviews.objectBrowser.panelTitleWithProject': 'XLIDE Object Browser: {projectName}',
    'ui.webviews.objectBrowser.title': 'VBA Object Browser',
    'ui.webviews.objectBrowser.subtitleAll': '{libraries} libraries, {types} classes/types',
    'ui.webviews.objectBrowser.subtitleProject': '{projectName} ({libraries} libraries, {types} classes/types)',
    'ui.webviews.objectBrowser.refresh': 'Refresh',
    'ui.webviews.objectBrowser.refreshing': 'Refreshing...',
    'ui.webviews.objectBrowser.toolbarAria': 'Object browser filters',
    'ui.webviews.objectBrowser.librarySelectAria': 'Select library',
    'ui.webviews.objectBrowser.allLibraries': 'All Libraries',
    'ui.webviews.objectBrowser.projectLibrarySuffix': '{name} (Project)',
    'ui.webviews.objectBrowser.searchAria': 'Search types and members',
    'ui.webviews.objectBrowser.searchPlaceholder': 'Search classes, enums, methods, properties...',
    'ui.webviews.objectBrowser.kindFiltersAria': 'Filter by type kind',
    'ui.webviews.objectBrowser.filter.all': 'All',
    'ui.webviews.objectBrowser.filter.classes': 'Classes / Modules',
    'ui.webviews.objectBrowser.filter.enums': 'Enums',
    'ui.webviews.objectBrowser.filter.types': 'Types',
    'ui.webviews.objectBrowser.countSummary': '{types} types, {members} members',
    'ui.webviews.objectBrowser.pane.typesTitle': 'Classes & Modules',
    'ui.webviews.objectBrowser.pane.typesAria': 'Types, classes, modules, and enums',
    'ui.webviews.objectBrowser.pane.membersTitle': 'Members',
    'ui.webviews.objectBrowser.pane.membersForType': 'Members of {typeName}',
    'ui.webviews.objectBrowser.pane.membersAria': 'Members of selected type',
    'ui.webviews.objectBrowser.empty.types': 'No matching classes, modules, enums, or types.',
    'ui.webviews.objectBrowser.empty.members': 'No matching members.',
    'ui.webviews.objectBrowser.empty.selectType': 'Select a class, module, enum, or type to inspect its members.',
    'ui.webviews.objectBrowser.truncatedTypes':
        'Showing first {shown} of {total} matching types. Refine your search to view more.',
    'ui.webviews.objectBrowser.detail.aria': 'Symbol details',
    'ui.webviews.objectBrowser.detail.emptyTitle': 'No symbol selected',
    'ui.webviews.objectBrowser.detail.emptyDescription':
        'Choose a class, module, enum, type, or member above to inspect its VBA signature and details.',
    'ui.webviews.objectBrowser.detail.copySignature': 'Copy Signature',
    'ui.webviews.objectBrowser.detail.goToDefinition': 'Go to Definition',
    'ui.webviews.objectBrowser.detail.lineLabel': 'Line {line}',
    'ui.webviews.objectBrowser.detail.readOnly': 'Read-only',
    'ui.webviews.objectBrowser.detail.writeOnly': 'Write-only',
    'ui.webviews.objectBrowser.detail.readWrite': 'Read/write',
    'ui.webviews.objectBrowser.kind.class': 'Class',
    'ui.webviews.objectBrowser.kind.module': 'Module',
    'ui.webviews.objectBrowser.kind.document': 'Document',
    'ui.webviews.objectBrowser.kind.userform': 'UserForm',
    'ui.webviews.objectBrowser.kind.enum': 'Enum',
    'ui.webviews.objectBrowser.kind.type': 'Type',
    'ui.webviews.objectBrowser.kind.sub': 'Sub',
    'ui.webviews.objectBrowser.kind.function': 'Function',
    'ui.webviews.objectBrowser.kind.method': 'Method',
    'ui.webviews.objectBrowser.kind.property': 'Property',
    'ui.webviews.objectBrowser.kind.event': 'Event',
    'ui.webviews.objectBrowser.kind.constant': 'Const',
    'ui.webviews.objectBrowser.kind.variable': 'Var',
    'ui.webviews.objectBrowser.kind.field': 'Field',
    'ui.webviews.objectBrowser.kind.declare': 'Declare',
    'ui.webviews.objectBrowser.toast.copiedSignature': 'Copied VBA signature to clipboard.',
    'ui.webviews.objectBrowser.toast.refreshed': 'Object Browser refreshed.',
    'ui.webviews.objectBrowser.toast.navigationUnavailable': 'Go to Definition is unavailable for this symbol.',
    'ui.webviews.objectBrowser.toast.refreshUnavailable': 'Object Browser refresh is unavailable.',
    'ui.webviews.objectBrowser.toast.actionFailed': 'XLIDE Object Browser action failed.',
};

// Register canonical fallbacks only for keys not already registered in uiI18nWebviewsCatalog.
const existingCanonicalMessages = getCanonicalUiMessages();
const missingCanonicalMessages: Record<string, string> = {};
for (const [key, value] of Object.entries(OBJECT_BROWSER_CANONICAL_MESSAGES)) {
    if (!(key in existingCanonicalMessages)) {
        missingCanonicalMessages[key] = value;
    }
}
if (Object.keys(missingCanonicalMessages).length > 0) {
    registerCanonicalUiMessages(missingCanonicalMessages);
}

export interface ObjectBrowserRenderOptions {
    canRefresh?: boolean;
}

export interface ObjectBrowserWebviewOptions {
    context: vscode.ExtensionContext;
    /** Initial model to render; falls back to `onRefresh()` or built-in libraries if omitted. */
    model?: ObjectBrowserModel;
    /** Callback invoked on refresh (or when `model` is omitted on initial open). */
    onRefresh?: () => Promise<ObjectBrowserModel> | ObjectBrowserModel;
    /** Callback invoked when the user activates Go to Definition or double-clicks a project symbol. */
    onGoToSymbol?: (moduleName: string, line: number) => Promise<void> | void;
    /** Optional custom clipboard writer; defaults to `vscode.env.clipboard.writeText`. */
    onCopySignature?: (text: string) => Promise<void> | void;
    /** Optional target view column; defaults to `vscode.ViewColumn.Active`. */
    viewColumn?: vscode.ViewColumn;
}

interface ObjectBrowserClientPayload extends ObjectBrowserModel {
    activeLanguage: string;
    canRefresh: boolean;
}

interface ObjectBrowserMessage {
    type?: string;
    moduleName?: unknown;
    line?: unknown;
    text?: unknown;
}

interface OpenObjectBrowserEntry {
    panel: vscode.WebviewPanel;
    options: ObjectBrowserWebviewOptions;
    setModel: (model: ObjectBrowserModel) => void;
    postModel: () => Promise<void>;
}

const MAX_SSR_TYPES = 60;

type ObjectBrowserBadgeTone = 'info' | 'success' | 'warn' | 'error' | 'neutral';

const TYPE_KIND_BADGE: Readonly<Record<ObjectBrowserTypeKind, { tag: string; tone: ObjectBrowserBadgeTone; i18nKey: string }>> = {
    class: { tag: 'CLS', tone: 'info', i18nKey: 'ui.webviews.objectBrowser.kind.class' },
    module: { tag: 'MOD', tone: 'neutral', i18nKey: 'ui.webviews.objectBrowser.kind.module' },
    document: { tag: 'DOC', tone: 'info', i18nKey: 'ui.webviews.objectBrowser.kind.document' },
    userform: { tag: 'FRM', tone: 'info', i18nKey: 'ui.webviews.objectBrowser.kind.userform' },
    enum: { tag: 'ENUM', tone: 'warn', i18nKey: 'ui.webviews.objectBrowser.kind.enum' },
    type: { tag: 'TYPE', tone: 'info', i18nKey: 'ui.webviews.objectBrowser.kind.type' },
};

const MEMBER_KIND_BADGE: Readonly<Record<ObjectBrowserMemberKind, { tag: string; tone: ObjectBrowserBadgeTone; i18nKey: string }>> = {
    sub: { tag: 'SUB', tone: 'success', i18nKey: 'ui.webviews.objectBrowser.kind.sub' },
    function: { tag: 'FN', tone: 'success', i18nKey: 'ui.webviews.objectBrowser.kind.function' },
    method: { tag: 'MTH', tone: 'success', i18nKey: 'ui.webviews.objectBrowser.kind.method' },
    property: { tag: 'PROP', tone: 'info', i18nKey: 'ui.webviews.objectBrowser.kind.property' },
    event: { tag: 'EVT', tone: 'error', i18nKey: 'ui.webviews.objectBrowser.kind.event' },
    constant: { tag: 'CONST', tone: 'warn', i18nKey: 'ui.webviews.objectBrowser.kind.constant' },
    variable: { tag: 'VAR', tone: 'neutral', i18nKey: 'ui.webviews.objectBrowser.kind.variable' },
    field: { tag: 'FLD', tone: 'info', i18nKey: 'ui.webviews.objectBrowser.kind.field' },
    declare: { tag: 'API', tone: 'success', i18nKey: 'ui.webviews.objectBrowser.kind.declare' },
};

let activeObjectBrowserEntry: OpenObjectBrowserEntry | undefined;

function buildClientPayload(
    model: ObjectBrowserModel,
    options: ObjectBrowserRenderOptions = {},
): ObjectBrowserClientPayload {
    const resolvedDefault = defaultObjectBrowserLibraryId(model, model.projectHost);
    return {
        ...model,
        defaultLibraryId: resolvedDefault,
        activeLanguage: getActiveUiLanguage(),
        canRefresh: options.canRefresh === true,
    };
}

function panelTitleForModel(model: ObjectBrowserModel): string {
    return model.projectLabel
        ? uiT('ui.webviews.objectBrowser.panelTitleWithProject', { projectName: model.projectLabel })
        : uiT('ui.webviews.objectBrowser.panelTitle');
}

function objectBrowserI18nJson(): string {
    return scriptJson({
        title: uiT('ui.webviews.objectBrowser.title'),
        subtitleAll: uiT('ui.webviews.objectBrowser.subtitleAll'),
        subtitleProject: uiT('ui.webviews.objectBrowser.subtitleProject'),
        refresh: uiT('ui.webviews.objectBrowser.refresh'),
        refreshing: uiT('ui.webviews.objectBrowser.refreshing'),
        allLibraries: uiT('ui.webviews.objectBrowser.allLibraries'),
        projectLibrarySuffix: uiT('ui.webviews.objectBrowser.projectLibrarySuffix'),
        filterAll: uiT('ui.webviews.objectBrowser.filter.all'),
        filterClasses: uiT('ui.webviews.objectBrowser.filter.classes'),
        filterEnums: uiT('ui.webviews.objectBrowser.filter.enums'),
        filterTypes: uiT('ui.webviews.objectBrowser.filter.types'),
        countSummary: uiT('ui.webviews.objectBrowser.countSummary'),
        paneTypesTitle: uiT('ui.webviews.objectBrowser.pane.typesTitle'),
        paneMembersTitle: uiT('ui.webviews.objectBrowser.pane.membersTitle'),
        paneMembersForType: uiT('ui.webviews.objectBrowser.pane.membersForType'),
        emptyTypes: uiT('ui.webviews.objectBrowser.empty.types'),
        emptyMembers: uiT('ui.webviews.objectBrowser.empty.members'),
        emptySelectType: uiT('ui.webviews.objectBrowser.empty.selectType'),
        truncatedTypes: uiT('ui.webviews.objectBrowser.truncatedTypes'),
        detailEmptyTitle: uiT('ui.webviews.objectBrowser.detail.emptyTitle'),
        detailEmptyDescription: uiT('ui.webviews.objectBrowser.detail.emptyDescription'),
        copySignature: uiT('ui.webviews.objectBrowser.detail.copySignature'),
        goToDefinition: uiT('ui.webviews.objectBrowser.detail.goToDefinition'),
        detailLineLabel: uiT('ui.webviews.objectBrowser.detail.lineLabel'),
        detailReadOnly: uiT('ui.webviews.objectBrowser.detail.readOnly'),
        detailWriteOnly: uiT('ui.webviews.objectBrowser.detail.writeOnly'),
        detailReadWrite: uiT('ui.webviews.objectBrowser.detail.readWrite'),
        kindClass: uiT('ui.webviews.objectBrowser.kind.class'),
        kindModule: uiT('ui.webviews.objectBrowser.kind.module'),
        kindDocument: uiT('ui.webviews.objectBrowser.kind.document'),
        kindUserform: uiT('ui.webviews.objectBrowser.kind.userform'),
        kindEnum: uiT('ui.webviews.objectBrowser.kind.enum'),
        kindType: uiT('ui.webviews.objectBrowser.kind.type'),
        kindSub: uiT('ui.webviews.objectBrowser.kind.sub'),
        kindFunction: uiT('ui.webviews.objectBrowser.kind.function'),
        kindMethod: uiT('ui.webviews.objectBrowser.kind.method'),
        kindProperty: uiT('ui.webviews.objectBrowser.kind.property'),
        kindEvent: uiT('ui.webviews.objectBrowser.kind.event'),
        kindConstant: uiT('ui.webviews.objectBrowser.kind.constant'),
        kindVariable: uiT('ui.webviews.objectBrowser.kind.variable'),
        kindField: uiT('ui.webviews.objectBrowser.kind.field'),
        kindDeclare: uiT('ui.webviews.objectBrowser.kind.declare'),
        toastActionFailed: uiT('ui.webviews.objectBrowser.toast.actionFailed'),
    });
}

function initialLibraryOf(model: ObjectBrowserClientPayload): ObjectBrowserLibrary | undefined {
    return (
        model.libraries.find((lib) => lib.id === model.defaultLibraryId) ??
        model.libraries[0]
    );
}

function isClassOrModuleKind(kind: ObjectBrowserTypeKind): boolean {
    return kind === 'class' || kind === 'module' || kind === 'document' || kind === 'userform';
}

function formatSsrTypeSignature(type: ObjectBrowserType): string {
    const vis = type.visibility ? `${type.visibility} ` : '';
    if (type.kind === 'enum') {
        return `${vis}Enum ${type.name}`;
    }
    if (type.kind === 'type') {
        return `${vis}Type ${type.name}`;
    }
    if (type.kind === 'class') {
        return `Class ${type.qualifiedName ?? type.name}`;
    }
    if (type.kind === 'document') {
        return `Document Module ${type.name}`;
    }
    if (type.kind === 'userform') {
        return `UserForm ${type.name}`;
    }
    return `Module ${type.qualifiedName ?? type.name}`;
}

function renderSsrTypesHtml(types: readonly ObjectBrowserType[]): string {
    if (types.length === 0) {
        return `<div data-sf="${sf('xlide-empty')}">${escapeHtml(uiT('ui.webviews.objectBrowser.empty.types'))}</div>`;
    }
    const limit = Math.min(types.length, MAX_SSR_TYPES);
    const parts: string[] = [];
    for (let i = 0; i < limit; i += 1) {
        const type = types[i];
        const selected = i === 0;
        const badge = TYPE_KIND_BADGE[type.kind];
        const badgeSf = selected ? sf('xlide-badge', 'mono', 'inverted') : sf('xlide-badge', 'mono', badge.tone);
        parts.push(
            `<div class="listRow" data-sf="${sf('xlide-list-row')}" id="ob-type-${i}" role="option" aria-selected="${selected ? 'true' : 'false'}" data-type-index="${i}">` +
                `<span data-sf="${badgeSf}" title="${escapeAttr(uiT(badge.i18nKey))}">${badge.tag}</span>` +
                `<span class="rowName" title="${escapeAttr(type.qualifiedName ?? type.name)}">${escapeHtml(type.name)}</span>` +
                `<span class="rowCount">${type.members.length}</span>` +
                `</div>`,
        );
    }
    if (types.length > limit) {
        parts.push(
            `<div class="listTruncatedNotice">${escapeHtml(
                uiT('ui.webviews.objectBrowser.truncatedTypes', { shown: limit, total: types.length }),
            )}</div>`,
        );
    }
    return parts.join('');
}

function renderSsrMembersHtml(members: readonly ObjectBrowserMember[], hasSelectedType: boolean): string {
    if (!hasSelectedType) {
        return `<div data-sf="${sf('xlide-empty')}">${escapeHtml(uiT('ui.webviews.objectBrowser.empty.selectType'))}</div>`;
    }
    if (members.length === 0) {
        return `<div data-sf="${sf('xlide-empty')}">${escapeHtml(uiT('ui.webviews.objectBrowser.empty.members'))}</div>`;
    }
    return members
        .map((member, index) => {
            const selected = index === 0;
            const badge = MEMBER_KIND_BADGE[member.kind];
            const badgeSf = selected ? sf('xlide-badge', 'mono', 'inverted') : sf('xlide-badge', 'mono', badge.tone);
            const detailText = member.detail ?? (member.returnType ? `As ${member.returnType}` : '');
            const detailSpan = detailText
                ? `<span class="rowDetail" title="${escapeAttr(detailText)}">${escapeHtml(detailText)}</span>`
                : '';
            return (
                `<div class="listRow" data-sf="${sf('xlide-list-row')}" id="ob-member-${index}" role="option" aria-selected="${selected ? 'true' : 'false'}" data-member-index="${index}">` +
                `<span data-sf="${badgeSf}" title="${escapeAttr(uiT(badge.i18nKey))}">${badge.tag}</span>` +
                `<span class="rowName" title="${escapeAttr(member.signature)}">${escapeHtml(member.name)}</span>` +
                detailSpan +
                `</div>`
            );
        })
        .join('');
}

function accessChipText(access: ObjectBrowserMember['access']): string | undefined {
    if (access === 'read-only') {
        return uiT('ui.webviews.objectBrowser.detail.readOnly');
    }
    if (access === 'write-only') {
        return uiT('ui.webviews.objectBrowser.detail.writeOnly');
    }
    if (access === 'read/write') {
        return uiT('ui.webviews.objectBrowser.detail.readWrite');
    }
    return undefined;
}

/**
 * Renders the self-contained StarfallCSS HTML document for the VBA Object Browser.
 * Safe for live VS Code webviews, static HTML previews, and unit tests.
 */
export function renderObjectBrowserHtml(
    model: ObjectBrowserModel,
    options: ObjectBrowserRenderOptions = {},
): string {
    const clientPayload = buildClientPayload(model, options);
    const totalTypesAcrossLibraries = clientPayload.libraries.reduce(
        (sum, lib) => sum + lib.types.length,
        0,
    );
    const subtitle = clientPayload.projectLabel
        ? uiT('ui.webviews.objectBrowser.subtitleProject', {
              projectName: clientPayload.projectLabel,
              libraries: clientPayload.libraries.length,
              types: totalTypesAcrossLibraries,
          })
        : uiT('ui.webviews.objectBrowser.subtitleAll', {
              libraries: clientPayload.libraries.length,
              types: totalTypesAcrossLibraries,
          });

    const libraryOptions = [
        `<option value="all">${escapeHtml(uiT('ui.webviews.objectBrowser.allLibraries'))}</option>`,
        ...clientPayload.libraries.map((lib) => {
            const label = lib.isProject
                ? uiT('ui.webviews.objectBrowser.projectLibrarySuffix', { name: lib.name })
                : lib.name;
            const selectedAttr = lib.id === clientPayload.defaultLibraryId ? ' selected' : '';
            return `<option value="${escapeAttr(lib.id)}"${selectedAttr}>${escapeHtml(label)}</option>`;
        }),
    ].join('');

    const activeLibrary = initialLibraryOf(clientPayload);
    const activeTypes = activeLibrary?.types ?? [];
    let classesCount = 0;
    let enumsCount = 0;
    let udtsCount = 0;
    let totalMembersInActiveLibrary = 0;
    for (const type of activeTypes) {
        totalMembersInActiveLibrary += type.members.length;
        if (isClassOrModuleKind(type.kind)) {
            classesCount += 1;
        } else if (type.kind === 'enum') {
            enumsCount += 1;
        } else if (type.kind === 'type') {
            udtsCount += 1;
        }
    }

    const kindFilterDefs: ReadonlyArray<readonly [string, string, number]> = [
        ['all', uiT('ui.webviews.objectBrowser.filter.all'), activeTypes.length],
        ['classes', uiT('ui.webviews.objectBrowser.filter.classes'), classesCount],
        ['enums', uiT('ui.webviews.objectBrowser.filter.enums'), enumsCount],
        ['types', uiT('ui.webviews.objectBrowser.filter.types'), udtsCount],
    ];
    const kindFilterButtons = kindFilterDefs
        .map(([id, label, count]) => {
            const active = id === 'all';
            return `<button data-sf="${sf('xlide-btn', 'pill')}" type="button" data-kind-filter="${id}" aria-pressed="${active ? 'true' : 'false'}"><span>${escapeHtml(label)}</span><span class="filterCount">${count}</span></button>`;
        })
        .join('');

    const initialType = activeTypes[0];
    const initialMember = initialType?.members[0];

    let detailBreadcrumb = uiT('ui.webviews.objectBrowser.detail.emptyTitle');
    let detailSignature = '';
    let detailDescription = uiT('ui.webviews.objectBrowser.detail.emptyDescription');
    const detailChips: string[] = [];
    let canGoToDefinition = false;

    if (activeLibrary && initialType && initialMember) {
        detailBreadcrumb = `${activeLibrary.name} > ${initialType.name} > ${initialMember.name}`;
        detailSignature = initialMember.signature;
        detailDescription = initialMember.description ?? '';
        detailChips.push(uiT(MEMBER_KIND_BADGE[initialMember.kind].i18nKey));
        if (initialMember.visibility) {
            detailChips.push(initialMember.visibility);
        }
        const accText = accessChipText(initialMember.access);
        if (accText) {
            detailChips.push(accText);
        }
        if (initialMember.moduleName && typeof initialMember.line === 'number') {
            canGoToDefinition = true;
            detailChips.push(
                uiT('ui.webviews.objectBrowser.detail.lineLabel', { line: initialMember.line + 1 }),
            );
        }
    } else if (activeLibrary && initialType) {
        detailBreadcrumb = `${activeLibrary.name} > ${initialType.name}`;
        detailSignature = formatSsrTypeSignature(initialType);
        detailDescription = initialType.description ?? '';
        detailChips.push(uiT(TYPE_KIND_BADGE[initialType.kind].i18nKey));
        if (initialType.visibility) {
            detailChips.push(initialType.visibility);
        }
        if (initialType.moduleName && typeof initialType.line === 'number') {
            canGoToDefinition = true;
            detailChips.push(
                uiT('ui.webviews.objectBrowser.detail.lineLabel', { line: initialType.line + 1 }),
            );
        }
    }

    const detailMetaHtml = detailChips
        .map((chip) => `<span class="metaChip">${escapeHtml(chip)}</span>`)
        .join('');

    const membersPaneTitle = initialType
        ? uiT('ui.webviews.objectBrowser.pane.membersForType', { typeName: initialType.name })
        : uiT('ui.webviews.objectBrowser.pane.membersTitle');

    return renderStarfallWebviewHtml({
        htmlAssetPath: 'assets/webview/objectBrowser.html',
        title: panelTitleForModel(clientPayload),
        jsAssetPath: 'assets/webview/objectBrowser.js',
        includeCommonScript: true,
        substitutions: {
            refreshDisabled: clientPayload.canRefresh ? '' : ' disabled',
            copyDisabled: detailSignature.length > 0 ? '' : ' disabled',
            goToDefDisabled: canGoToDefinition ? '' : ' disabled',
        },
        slots: {
            headingTitle: escapeHtml(uiT('ui.webviews.objectBrowser.title')),
            subtitle: escapeHtml(subtitle),
            refreshLabel: escapeHtml(uiT('ui.webviews.objectBrowser.refresh')),
            toolbarAria: escapeAttr(uiT('ui.webviews.objectBrowser.toolbarAria')),
            librarySelectAria: escapeAttr(uiT('ui.webviews.objectBrowser.librarySelectAria')),
            libraryOptions,
            searchAria: escapeAttr(uiT('ui.webviews.objectBrowser.searchAria')),
            searchPlaceholder: escapeAttr(uiT('ui.webviews.objectBrowser.searchPlaceholder')),
            kindFiltersAria: escapeAttr(uiT('ui.webviews.objectBrowser.kindFiltersAria')),
            kindFilterButtons,
            countSummary: escapeHtml(
                uiT('ui.webviews.objectBrowser.countSummary', {
                    types: activeTypes.length,
                    members: totalMembersInActiveLibrary,
                }),
            ),
            typesPaneTitle: escapeHtml(uiT('ui.webviews.objectBrowser.pane.typesTitle')),
            typesPaneAria: escapeAttr(uiT('ui.webviews.objectBrowser.pane.typesAria')),
            typesCount: escapeHtml(String(activeTypes.length)),
            initialTypesHtml: renderSsrTypesHtml(activeTypes),
            membersPaneTitle: escapeHtml(membersPaneTitle),
            membersPaneAria: escapeAttr(uiT('ui.webviews.objectBrowser.pane.membersAria')),
            membersCount: escapeHtml(String(initialType?.members.length ?? 0)),
            initialMembersHtml: renderSsrMembersHtml(initialType?.members ?? [], Boolean(initialType)),
            detailAria: escapeAttr(uiT('ui.webviews.objectBrowser.detail.aria')),
            detailBreadcrumb: escapeHtml(detailBreadcrumb),
            detailMetaHtml,
            copySignatureLabel: escapeHtml(uiT('ui.webviews.objectBrowser.detail.copySignature')),
            goToDefinitionLabel: escapeHtml(uiT('ui.webviews.objectBrowser.detail.goToDefinition')),
            detailSignature: escapeHtml(detailSignature),
            detailDescription: escapeHtml(detailDescription),
            dataJson: scriptJson(clientPayload),
            i18nJson: objectBrowserI18nJson(),
        },
    });
}

function normalizeNonNegativeLine(value: unknown): number {
    if (typeof value !== 'number' || !Number.isFinite(value) || value < 0) {
        return 0;
    }
    return Math.floor(value);
}

/**
 * Pushes an updated model (e.g. after switching active projects) into the
 * currently open Object Browser singleton panel without stealing editor focus.
 */
export function hasOpenObjectBrowserWebview(): boolean {
    return activeObjectBrowserEntry !== undefined;
}

/**
 * Refreshes the open Object Browser panel in place with a new model and optional
 * updated callbacks (used when the sidebar Target File switches).
 */
export async function refreshOpenObjectBrowserWebview(
    model: ObjectBrowserModel,
    callbacks?: Pick<ObjectBrowserWebviewOptions, 'onRefresh' | 'onGoToSymbol' | 'onCopySignature'>,
): Promise<boolean> {
    if (!activeObjectBrowserEntry) {
        return false;
    }
    if (callbacks) {
        activeObjectBrowserEntry.options = {
            ...activeObjectBrowserEntry.options,
            ...callbacks,
        };
    }
    activeObjectBrowserEntry.setModel(model);
    await activeObjectBrowserEntry.postModel();
    return true;
}

/**
 * Opens or reveals the singleton XLIDE VBA Object Browser webview panel.
 */
export function openObjectBrowserWebview(
    options: ObjectBrowserWebviewOptions,
): vscode.WebviewPanel {
    const initialModel = options.model ?? buildObjectBrowserModel();

    if (activeObjectBrowserEntry) {
        activeObjectBrowserEntry.options = options;
        if (options.model) {
            activeObjectBrowserEntry.setModel(options.model);
        }
        activeObjectBrowserEntry.panel.reveal(options.viewColumn ?? vscode.ViewColumn.Active);
        void activeObjectBrowserEntry.postModel();
        return activeObjectBrowserEntry.panel;
    }

    let currentModel: ObjectBrowserModel = initialModel;
    let disposed = false;
    let refreshing = false;

    const panel = createXlideWebviewPanel(
        'xlideObjectBrowser',
        panelTitleForModel(currentModel),
        {
            viewColumn: options.viewColumn,
            retainContextWhenHidden: true,
        },
    );

    const renderOptions = (): ObjectBrowserRenderOptions => ({
        canRefresh: Boolean(entry.options.onRefresh),
    });

    const renderFullHtml = (): void => {
        if (disposed) {
            return;
        }
        panel.title = panelTitleForModel(currentModel);
        panel.webview.html = renderObjectBrowserHtml(currentModel, renderOptions());
    };

    const postModel = async (): Promise<void> => {
        if (disposed) {
            return;
        }
        panel.title = panelTitleForModel(currentModel);
        await safePostWebviewMessage(panel.webview, {
            type: 'model',
            model: buildClientPayload(currentModel, renderOptions()),
        });
    };

    const entry: OpenObjectBrowserEntry = {
        panel,
        options,
        setModel: (nextModel) => {
            currentModel = nextModel;
        },
        postModel,
    };
    activeObjectBrowserEntry = entry;

    const languageSub = bindWebviewLanguageRefresh(panel, renderFullHtml, {
        isBusy: () => refreshing,
    });

    const messageSub = bridgeWebviewMessages<ObjectBrowserMessage>(
        panel.webview,
        async (message) => {
            if (!message || typeof message !== 'object') {
                return;
            }

            if (message.type === 'goToSymbol') {
                const moduleName =
                    typeof message.moduleName === 'string' ? message.moduleName.trim() : '';
                if (!moduleName) {
                    return;
                }
                if (!entry.options.onGoToSymbol) {
                    await safePostWebviewMessage(panel.webview, {
                        type: 'error',
                        error: uiT('ui.webviews.objectBrowser.toast.navigationUnavailable'),
                    });
                    return;
                }
                await entry.options.onGoToSymbol(moduleName, normalizeNonNegativeLine(message.line));
                return;
            }

            if (message.type === 'copySignature') {
                const text = typeof message.text === 'string' ? message.text : '';
                if (!text.trim()) {
                    return;
                }
                if (entry.options.onCopySignature) {
                    await entry.options.onCopySignature(text);
                } else {
                    await vscode.env.clipboard.writeText(text);
                }
                await safePostWebviewMessage(panel.webview, {
                    type: 'toast',
                    message: uiT('ui.webviews.objectBrowser.toast.copiedSignature'),
                });
                return;
            }

            if (message.type === 'refresh') {
                if (!entry.options.onRefresh) {
                    await safePostWebviewMessage(panel.webview, {
                        type: 'error',
                        error: uiT('ui.webviews.objectBrowser.toast.refreshUnavailable'),
                    });
                    return;
                }
                if (refreshing) {
                    return;
                }
                refreshing = true;
                await safePostWebviewMessage(panel.webview, {
                    type: 'busy',
                    action: 'refresh',
                    running: true,
                });
                try {
                    const refreshed = await entry.options.onRefresh();
                    if (disposed) {
                        return;
                    }
                    currentModel = refreshed;
                    await postModel();
                    await safePostWebviewMessage(panel.webview, {
                        type: 'toast',
                        message: uiT('ui.webviews.objectBrowser.toast.refreshed'),
                    });
                } finally {
                    refreshing = false;
                    if (!disposed) {
                        await safePostWebviewMessage(panel.webview, {
                            type: 'busy',
                            action: 'refresh',
                            running: false,
                        });
                        languageSub.flushIfDirty();
                    }
                }
            }
        },
    );

    registerOwnedPanel(options.context.subscriptions, panel, () => {
        disposed = true;
        if (activeObjectBrowserEntry === entry) {
            activeObjectBrowserEntry = undefined;
        }
        disposeAll([messageSub, languageSub]);
    });

    renderFullHtml();
    return panel;
}
