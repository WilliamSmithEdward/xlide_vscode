import './uiI18nViewsCatalog';
import { uiT } from './uiI18n';
import * as vscode from 'vscode';
import * as path from 'path';
import { moduleIdentityKey, projectIdentityKey } from './xlideFileSystem';
import {
    memberIconFileName,
    memberRowDescription,
    memberRowTooltip,
    memberThemeIconName,
    moduleThemeIconName,
    moduleTypeLabel,
    type MemberVisibility,
} from './moduleDisplay';
import { canAddVbaProjectTo, containerAppNameForPath, containerContextValue, isVb6ProjectPath } from './macroContainerUi';
import type { PowerQueryProjectListing, PowerQuerySummary } from './vba/powerQuery/workbookPowerQuery';
import type { PowerQueryGroup } from './vba/powerQuery/dataMashup';
import {
    hasPendingAgentReview,
    isPqAgentReviewKey,
    pendingAgentReviewModules,
    pqAgentReviewKey,
    pqQueryNameFromReviewKey,
} from './xlideAgentDiff';
import type { GitChangeMarksSource } from './gitChangeMarks';
import {
    AGENT_REVIEW_COLOR_ID,
    moduleDecorationUri,
    projectDecorationUri,
} from './agentReviewDecorations';
import { osPlatform } from './util/osPlatform';
import type { ShapeRows } from './shapeRows';
import type { ShapeInfo } from './vba/shapes';

type XlideNodeKind = 'project' | 'folder' | 'module' | 'designer' | 'sub' | 'loadError' | 'empty'
    // The shape rows, drawn by ShapeRows (shapeRows.ts): a Shapes or Slides
    // folder, a slide or story, a shape, and the row an empty one shows.
    | 'shapes' | 'surface' | 'shape' | 'noShapes'
    // Power Query rows under Excel workbooks (.xlsx with DataMashup, .xlsm, .xlsb, .xlam, .xltm).
    | 'pqFolder' | 'pqGroup' | 'pqQuery';

export interface XlideNode {
    kind: XlideNodeKind;
    label: string;
    /** Absolute path to the .xlsm file. */
    filePath: string;
    /** Module name (for 'module' and 'sub' nodes). */
    moduleName?: string;
    /** Module type: 'standard' | 'class' | 'document' | 'userform' | 'accessform' | 'accessreport', or a VB6-only kind. */
    moduleType?: string;
    /**
     * The module's own file, when the container's modules are files (a VB6
     * project): opening the node opens this file, not a virtual document.
     */
    moduleFilePath?: string;
    /** 1-based line number of the procedure, Const, Enum or Type (for 'sub' nodes). */
    line?: number;
    /** Member kind (`Sub`, `Function`, `Property Get`, `Const`, `Enum`, `Type`) for 'sub' nodes. */
    memberKind?: string;
    /** Effective member visibility (`Public`, `Friend`, `Private`) for 'sub' nodes. */
    memberVisibility?: MemberVisibility;
    /**
     * sub only: which of the module's rows with this label it is, from 0.
     * Two share a label only while a duplicate procedure is being edited.
     */
    occurrence?: number;
    /**
     * The module's `@Folder` annotation, normalized; absent puts the module at
     * the project's root. Read on 'module' nodes, and the whole dotted path on
     * a 'folder' node - which is the annotation that makes that folder.
     */
    folder?: string;
    /** folder only: modules in this folder and every folder under it. */
    moduleCount?: number;
    /** Workbook only: VBA project carries a password lock. */
    isPasswordProtected?: boolean;
    /** Protected file is still waiting for session authorization. */
    isAccessLocked?: boolean;
    /** loadError only: the failure message shown in the tooltip. */
    errorMessage?: string;
    /**
     * empty only: whether the file holds a VBA project with nothing in it, as
     * opposed to holding none at all. Both list no modules; only the first can
     * take a new one, so the row says which it is.
     */
    hasVbaProject?: boolean;
    /** Workbook only: VBA project carries a digital signature. */
    isSigned?: boolean;
    /** module only: what a document module stands for (worksheet, workbook, chart, document). */
    documentType?: string;
    /** module only: the sheet the module stands for, when the workbook lists it; the row is named for it. */
    sheetName?: string;
    /** document module only: false when the module holds nothing beyond its header, which files its sheet with the bare ones. */
    hasCode?: boolean;
    /**
     * shapes only: a module's Shapes folder, a sheet row's Shapes folder
     * (surface), a presentation's Slides, a workbook's Sheets, or the folder
     * of its sheets with no module and no shapes (bareSheets).
     */
    shapeFolder?: 'module' | 'surface' | 'slides' | 'sheets' | 'bareSheets';
    /** surface and shape only: the sheet, slide or Word story, as the shape tools name it. */
    surface?: string;
    /** shape only: the shape as the file lists it. */
    shape?: ShapeInfo;
    /** shape only: its name, after the names of the groups it is in. */
    shapePath?: string[];
    /** surface and the sheets folder: how many rows are under it. */
    itemCount?: number;
    /** Power Query group id (for 'pqGroup' nodes). */
    pqGroupId?: string;
    /** Power Query query name (for 'pqQuery' nodes). */
    pqQueryName?: string;
    /** Power Query summary metadata (for 'pqQuery' nodes). */
    pqSummary?: PowerQuerySummary;
    /** Power Query group metadata (for 'pqGroup' nodes). */
    pqGroup?: PowerQueryGroup;
}

/** What listModules gives the tree for each module. */
export interface ModuleListing {
    name: string;
    type: string;
    documentType?: string;
    filePath?: string;
    folder?: string;
    hasCode?: boolean;
}

export interface ProjectExplorerItemContext {
    readonly activeModuleKey: string | undefined;
    readonly activeProjectKey: string | undefined;
    readonly assetRoot: vscode.Uri | undefined;
    readonly gitMarks: GitChangeMarksSource | undefined;
    readonly shapes: ShapeRows;
    readonly isFolderOpen: (node: XlideNode) => boolean;
    readonly moduleRenderVersion: (key: string) => number;
    readonly projectRenderVersion: (key: string) => number;
    readonly folderRenderVersion: (filePath: string, folder: string) => number;
    readonly folderHasPendingAgentReview: (node: XlideNode) => boolean;
    readonly cachedPqListing: (filePath: string) => PowerQueryProjectListing | null | undefined;
    readonly scheduleProtectionLoad: (filePath: string) => void;
}

export function buildProjectExplorerTreeItem(
    node: XlideNode,
    ctx: ProjectExplorerItemContext,
): vscode.TreeItem {
    if (isShapeRow(node)) {
        return ctx.shapes.treeItem(node);
    }
    const isActiveModule =
        node.kind === 'module' &&
        moduleNodeKey(node.filePath, node.moduleName ?? '') === ctx.activeModuleKey;
    const isActiveProject =
        node.kind === 'project' &&
        projectNodeKey(node.filePath) === ctx.activeProjectKey;
    const isOpenFolder = node.kind === 'folder' && ctx.isFolderOpen(node);
    const item = new vscode.TreeItem(
        node.label,
        node.kind === 'sub' || node.kind === 'designer'
            || node.kind === 'loadError' || node.kind === 'empty'
            || node.kind === 'pqQuery'
            || (node.kind === 'pqGroup' && (node.itemCount ?? 0) === 0)
            ? vscode.TreeItemCollapsibleState.None
            : isActiveModule || isActiveProject || isOpenFolder
                ? vscode.TreeItemCollapsibleState.Expanded
                : vscode.TreeItemCollapsibleState.Collapsed,
    );

    if (node.kind === 'module') {
        const key = moduleNodeKey(node.filePath, node.moduleName ?? '');
        item.id = `m::${key}::${ctx.moduleRenderVersion(key)}`;
    } else if (node.kind === 'sub') {
        // Not the line, which every edit above the procedure moves: a new
        // id is a new row to VS Code, and the selection on the old one,
        // the caret's procedure, went with it on each save.
        const memberKey = node.memberKind ? `${node.memberKind} ${node.label}` : node.label;
        item.id = `s::${moduleNodeKey(node.filePath, node.moduleName ?? '')}::${memberKey}::${node.occurrence ?? 0}`;
    } else if (node.kind === 'designer') {
        item.id = `d::${moduleNodeKey(node.filePath, node.moduleName ?? '')}`;
    } else if (node.kind === 'project') {
        const key = projectNodeKey(node.filePath);
        item.id = `w::${key}::${ctx.projectRenderVersion(key)}`;
    } else if (node.kind === 'folder') {
        const key = folderNodeKey(node.filePath, node.folder ?? '');
        item.id = `f::${key}::${ctx.folderRenderVersion(node.filePath, node.folder ?? '')}`;
    } else if (node.kind === 'pqFolder') {
        item.id = `pqf::${projectNodeKey(node.filePath)}`;
    } else if (node.kind === 'pqGroup') {
        item.id = `pqg::${projectNodeKey(node.filePath)}::${node.pqGroupId ?? node.label}`;
    } else if (node.kind === 'pqQuery') {
        item.id = `pqq::${projectNodeKey(node.filePath)}::${(node.pqQueryName ?? node.label).toLowerCase()}`;
    }

    switch (node.kind) {
        case 'project': {
            // A VB6 project is a manifest over files, and its icon says so.
            item.iconPath = new vscode.ThemeIcon(isVb6ProjectPath(node.filePath) ? 'project' : 'file-code');
            item.tooltip = node.filePath;
            if (!isVb6ProjectPath(node.filePath) && !/\.xlsx$/i.test(node.filePath)) {
                ctx.scheduleProtectionLoad(node.filePath);
            }
            // Always carried, so the row can light up the moment an agent
            // edit lands in it without redrawing a tree the user has open.
            item.resourceUri = projectDecorationUri(node.filePath);
            const projectFolder = vscode.workspace.getWorkspaceFolder?.(vscode.Uri.file(node.filePath))
                ?? vscode.workspace.workspaceFolders?.[0];
            item.description = path.relative(
                projectFolder?.uri.fsPath ?? '',
                path.dirname(node.filePath),
            ) || '';
            item.contextValue = containerContextValue(node.filePath);
            // Append protection/signature badges once known.
            const badges: string[] = [];
            const accessLocked = node.isAccessLocked !== false;
            if (node.isPasswordProtected) {
                const state = accessLocked ? 'locked' : 'unlocked';
                if (ctx.assetRoot) {
                    item.iconPath = {
                        light: vscode.Uri.joinPath(ctx.assetRoot, 'assets', 'icons', 'light', `file-code-${state}.svg`),
                        dark: vscode.Uri.joinPath(ctx.assetRoot, 'assets', 'icons', 'dark', `file-code-${state}.svg`),
                    };
                }
                badges.push(accessLocked ? uiT('ui.views.explorer.badgeLocked') : uiT('ui.views.explorer.badgeUnlockedSession'));
            }
            if (node.isSigned) { badges.push(uiT('ui.views.explorer.badgeSigned')); }
            if (badges.length > 0) {
                const tag = `[${badges.join(', ')}]`;
                item.description = item.description ? `${item.description}  ${tag}` : tag;
                const tip = new vscode.MarkdownString();
                if (typeof tip.appendText === 'function') {
                    tip.appendText(node.filePath);
                } else {
                    tip.appendMarkdown(node.filePath);
                }
                if (node.isPasswordProtected) {
                    tip.appendMarkdown(
                        accessLocked
                            ? `\n\n$(lock) ${uiT('ui.views.explorer.tooltipProjectLocked')}`
                            : `\n\n$(unlock) ${uiT('ui.views.explorer.tooltipProjectUnlockedSession')}`,
                    );
                }
                if (node.isSigned) {
                    tip.appendMarkdown(`\n\n$(shield) ${uiT('ui.views.explorer.tooltipProjectSigned')}`);
                }
                tip.supportThemeIcons = true;
                item.tooltip = tip;
            }
            break;
        }

        case 'folder': {
            item.contextValue = 'folder';
            // The annotation that makes the folder, so a nested one reads
            // as the whole path rather than just its last segment.
            item.tooltip = `@Folder("${node.folder}")`;
            const count = node.moduleCount === 1
                ? uiT('ui.views.explorer.oneModule')
                : uiT('ui.views.explorer.manyModules', { count: node.moduleCount });
            // A folder row gets no decoration URI: the `folder` theme icon
            // switches to the file-icon theme once a row has one. The
            // pending mark goes on the icon and the description instead.
            if (ctx.folderHasPendingAgentReview(node)) {
                item.iconPath = new vscode.ThemeIcon('folder', new vscode.ThemeColor(AGENT_REVIEW_COLOR_ID));
                item.description = uiT('ui.views.explorer.withAgentEdit', { text: count });
            } else {
                item.iconPath = new vscode.ThemeIcon('folder');
                item.description = count;
            }
            break;
        }

        case 'module': {
            const typeDesc = node.moduleType !== undefined ? moduleTypeLabel(node.moduleType) : undefined;
            item.iconPath = new vscode.ThemeIcon(moduleThemeIconName(node.moduleType));
            item.description = typeDesc;
            item.contextValue = `module-${node.moduleType ?? 'standard'}`;
            if (hasPendingAgentReview(node.filePath, node.moduleName ?? '')) {
                // An agent wrote this module and nobody has kept or
                // reverted it yet. The decoration colours the name and
                // badges it; the tinted icon and the description say the
                // same thing to a theme that ignores decoration colours.
                item.description = uiT('ui.views.explorer.withAgentEdit', { text: String(typeDesc) });
                item.contextValue += '-agent-pending';
                item.iconPath = new vscode.ThemeIcon(
                    moduleThemeIconName(node.moduleType),
                    new vscode.ThemeColor(AGENT_REVIEW_COLOR_ID),
                );
                item.resourceUri = moduleDecorationUri(node.filePath, node.moduleName ?? '');
                // Set, because a row with a resourceUri and no tooltip
                // shows the URI on hover.
                item.tooltip = uiT('ui.views.explorer.moduleAgentEditedTooltip', { label: node.label });
            } else {
                // Changed since the last commit: the decoration badges the
                // row `M` or `A` in the Explorer's colours. Asking for the
                // marks is what schedules them the first time.
                const change = ctx.gitMarks?.marksFor(node.filePath)
                    ?.byModule.get((node.moduleName ?? '').toLowerCase());
                if (change) {
                    item.resourceUri = moduleDecorationUri(node.filePath, node.moduleName ?? '');
                    item.tooltip = change === 'modified'
                        ? uiT('ui.views.explorer.moduleGitModifiedTooltip', { label: node.label })
                        : uiT('ui.views.explorer.moduleGitAddedTooltip', { label: node.label });
                }
            }
            item.command = {
                command: 'xlide.openModule',
                title: uiT('ui.views.explorer.openModuleTitle'),
                arguments: [node],
            };
            break;
        }

        case 'designer':
            // The vbide's arrangement: the design face announces itself as
            // the form's first child, above the handlers.
            item.iconPath = new vscode.ThemeIcon('symbol-color');
            item.contextValue = 'designer';
            item.tooltip = uiT('ui.views.explorer.openDesignerTooltip', { moduleName: node.moduleName ?? '' });
            item.command = {
                command: 'xlide.previewForm',
                title: uiT('ui.views.explorer.openDesignerTitle'),
                arguments: [node],
            };
            break;

        case 'sub': {
            // Distinct icons per kind (Sub, Function, Property, Const, Enum, Type)
            // and visibility (Public, Friend, Private), keeping names vertically
            // left-aligned (issues #1341, #1791, #1795).
            const kindOrLabel = node.memberKind ?? node.label;
            if (ctx.assetRoot) {
                const iconFile = memberIconFileName(kindOrLabel, node.memberVisibility);
                item.iconPath = {
                    light: vscode.Uri.joinPath(ctx.assetRoot, 'assets', 'icons', 'light', iconFile),
                    dark: vscode.Uri.joinPath(ctx.assetRoot, 'assets', 'icons', 'dark', iconFile),
                };
            } else {
                item.iconPath = new vscode.ThemeIcon(memberThemeIconName(kindOrLabel));
            }
            const desc = memberRowDescription(node.memberKind);
            if (desc) {
                item.description = desc;
            }
            item.tooltip = memberRowTooltip(node.label, node.memberKind, node.memberVisibility, node.line);
            item.contextValue = 'sub';
            item.command = {
                command: 'xlide.openModule',
                title: uiT('ui.views.explorer.goToProcedureTitle'),
                arguments: [node],
            };
            break;
        }

        case 'pqFolder': {
            const pqPending = pendingAgentReviewModules(node.filePath).some(isPqAgentReviewKey);
            item.iconPath = pqPending
                ? new vscode.ThemeIcon('database', new vscode.ThemeColor(AGENT_REVIEW_COLOR_ID))
                : new vscode.ThemeIcon('database');
            item.contextValue = 'pqFolder';
            const count = node.itemCount ?? 0;
            const countLabel = count === 1
                ? uiT('ui.views.explorer.oneQuery')
                : uiT('ui.views.explorer.manyQueries', { count });
            item.description = pqPending ? uiT('ui.views.explorer.withAgentEdit', { text: countLabel }) : countLabel;
            item.tooltip = uiT('ui.views.explorer.powerQueriesInFileTooltip', { fileName: path.basename(node.filePath) });
            break;
        }

        case 'pqGroup': {
            const pendingPqNames = new Set(
                pendingAgentReviewModules(node.filePath)
                    .filter(isPqAgentReviewKey)
                    .map((k) => pqQueryNameFromReviewKey(k).toLowerCase()),
            );
            const cachedListing = ctx.cachedPqListing(node.filePath);
            const groupId = node.pqGroup?.id ?? node.pqGroupId;
            const groupHasPending = pendingPqNames.size > 0 && Boolean(groupId) && Boolean(
                cachedListing?.queries.some(
                    (q) => q.groupId === groupId && pendingPqNames.has(q.name.toLowerCase()),
                ),
            );
            item.iconPath = groupHasPending
                ? new vscode.ThemeIcon('folder', new vscode.ThemeColor(AGENT_REVIEW_COLOR_ID))
                : new vscode.ThemeIcon('folder');
            item.contextValue = 'pqGroup';
            const count = node.itemCount ?? 0;
            const countLabel = count === 1
                ? uiT('ui.views.explorer.oneQuery')
                : uiT('ui.views.explorer.manyQueries', { count });
            item.description = groupHasPending ? uiT('ui.views.explorer.withAgentEdit', { text: countLabel }) : countLabel;
            item.tooltip = node.pqGroup?.description
                ? uiT('ui.views.explorer.pqGroupWithDescTooltip', { label: node.label, description: node.pqGroup.description })
                : uiT('ui.views.explorer.pqGroupTooltip', { label: node.label });
            break;
        }

        case 'pqQuery': {
            const s = node.pqSummary;
            const pqIconName = s?.isFunction ? 'symbol-function' : s?.isParameter ? 'symbol-constant' : 'table';
            const pqReviewKey = pqAgentReviewKey(node.pqQueryName ?? node.label);
            const hasPending = hasPendingAgentReview(node.filePath, pqReviewKey);
            item.iconPath = hasPending
                ? new vscode.ThemeIcon(pqIconName, new vscode.ThemeColor(AGENT_REVIEW_COLOR_ID))
                : new vscode.ThemeIcon(pqIconName);
            item.contextValue = hasPending ? 'pqQuery-agent-pending' : 'pqQuery';
            const tags: string[] = [];
            if (s?.isParameter) { tags.push(uiT('ui.views.explorer.pqTagParameter')); }
            else if (s?.isFunction) { tags.push(uiT('ui.views.explorer.pqTagFunction')); }
            else if (s) {
                tags.push(
                    s.stepCount === 1
                        ? uiT('ui.views.explorer.oneStep')
                        : uiT('ui.views.explorer.manySteps', { count: s.stepCount }),
                );
            }
            if (s?.isPrivate) { tags.push(uiT('ui.views.explorer.pqTagPrivate')); }
            const baseDesc = tags.join(', ');
            item.description = hasPending
                ? (baseDesc ? uiT('ui.views.explorer.withAgentEdit', { text: baseDesc }) : uiT('ui.views.explorer.agentEditOnly'))
                : baseDesc;
            if (hasPending) {
                item.resourceUri = moduleDecorationUri(node.filePath, pqReviewKey);
            }
            const tipLines = [uiT('ui.views.explorer.pqTooltipHeader', { label: node.label })];
            if (hasPending) {
                tipLines.push('', uiT('ui.views.explorer.pqAgentEditedTooltip'));
            }
            if (s?.description) { tipLines.push(s.description); }
            if (s?.dependencies.length) {
                tipLines.push(uiT('ui.views.explorer.pqDependsOnTooltip', { deps: s.dependencies.join(', ') }));
            }
            tipLines.push(uiT('ui.views.explorer.pqClickHintTooltip'));
            item.tooltip = tipLines.join('\n');
            item.command = {
                command: 'xlide.pq.openCode',
                title: uiT('ui.views.explorer.openPqCodeTitle'),
                arguments: [node],
            };
            break;
        }

        case 'loadError':
            item.iconPath = new vscode.ThemeIcon('warning', new vscode.ThemeColor('problemsWarningIcon.foreground'));
            item.contextValue = 'loadError';
            item.tooltip = uiT('ui.views.explorer.loadErrorTooltip', {
                error: node.errorMessage ?? uiT('ui.views.explorer.fileCouldNotBeRead'),
                app: containerAppNameForPath(node.filePath),
            });
            item.command = {
                command: 'xlide.retryExplorerLoad',
                title: uiT('ui.views.explorer.retryTitle'),
                arguments: [node],
            };
            break;

        case 'empty':
            // Nothing went wrong here, so nothing warns and nothing
            // offers a retry: the icon and the wording say the file is
            // empty, which is a state it is allowed to be in.
            item.iconPath = new vscode.ThemeIcon('info');
            item.contextValue = node.hasVbaProject ? 'emptyProject'
                : canAddVbaProjectTo(node.filePath) ? 'noVbaProject' : 'noVbaProjectFixed';
            if (node.hasVbaProject) {
                item.tooltip = uiT('ui.views.explorer.emptyProjectTooltip');
            } else if (osPlatform() === 'web' || !canAddVbaProjectTo(node.filePath)) {
                // The browser cannot read the templates a project starts
                // from, and a legacy file takes none from XLIDE.
                item.tooltip = uiT('ui.views.explorer.noVbaProjectFixedTooltip', {
                    app: containerAppNameForPath(node.filePath),
                });
            } else {
                item.tooltip = uiT('ui.views.explorer.noVbaProjectAddableTooltip', {
                    app: containerAppNameForPath(node.filePath),
                });
                item.command = {
                    command: 'xlide.addVbaProject',
                    title: uiT('ui.views.explorer.addVbaProjectTitle'),
                    arguments: [node],
                };
            }
            break;
    }

    return item;
}

/**
 * A row's identity: the same for every node object that draws it, and
 * unlike its TreeItem id, the same across the re-renders that fold it.
 */
export function rowIdentityOf(node: XlideNode, shapes: ShapeRows): string {
    switch (node.kind) {
        case 'project':
            return `project::${projectNodeKey(node.filePath)}`;
        case 'folder':
            return `folder::${folderNodeKey(node.filePath, node.folder ?? '')}`;
        case 'module':
            return `module::${moduleNodeKey(node.filePath, node.moduleName ?? '')}`;
        case 'shapes':
        case 'surface':
        case 'shape':
        case 'noShapes':
            // Its tree item id, which names the file, the surface and the
            // shape's place among groups.
            return `${node.kind}::${shapes.treeItem(node).id}`;
        case 'sub': {
            const memberKey = node.memberKind ? `${node.memberKind} ${node.label}` : node.label;
            return `sub::${moduleNodeKey(node.filePath, node.moduleName ?? '')}::${memberKey}`;
        }
        default:
            return `${node.kind}::${moduleNodeKey(node.filePath, node.moduleName ?? '')}::${node.label}`;
    }
}

/** Whether ShapeRows draws the row. */
export function isShapeRow(node: XlideNode): boolean {
    return node.kind === 'shapes' || node.kind === 'surface' || node.kind === 'shape' || node.kind === 'noShapes';
}

/** A row as a probe reports it: its kind, and the name it shows. */
export function describeNode(node: XlideNode): string {
    const name = node.kind === 'project' ? fileNameForDisplay(node.filePath)
        : node.kind === 'folder' ? node.folder ?? node.label
            : node.kind === 'module' ? node.moduleName ?? node.label
                : node.label;
    return `${node.kind}:${name}`;
}

export function fileNameForDisplay(filePath: string): string {
    return filePath.split(/[\\/]/).filter(Boolean).pop() ?? filePath;
}

/**
 * Every node key goes through the identity helpers, the way folderNodeKey
 * does. Using the raw path and name meant two strings naming one module
 * produced two keys: in a browser the tree's path comes from uri.fsPath
 * ('\Book.xlsm') while the active module's comes from decoding its
 * xlide-vba:// URI ('/Book.xlsm'), so the row never matched
 * _activeModuleKey and rendered collapsed. The raw name was a latent bug of
 * the same shape, since VBA module names are case-insensitive.
 *
 * Only ever used as a map key and as part of a TreeItem id, never parsed
 * back or shown.
 */
export function moduleNodeKey(filePath: string, moduleName: string): string {
    return `${projectNodeKey(filePath)}::${moduleIdentityKey(moduleName)}`;
}

export function projectNodeKey(filePath: string): string {
    return projectIdentityKey(filePath);
}

export function folderNodeKey(filePath: string, folder: string): string {
    return `${projectNodeKey(filePath)}::${folder.toLowerCase()}`;
}

/** The folder one level out, or '' for a folder already at the project's root. */
export function parentFolderPath(folder: string): string {
    const cut = folder.lastIndexOf('.');
    return cut === -1 ? '' : folder.slice(0, cut);
}

export function sameOrder(left: readonly string[], right: readonly string[]): boolean {
    return left.length === right.length && left.every((value, i) => value === right[i]);
}
