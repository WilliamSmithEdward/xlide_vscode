import * as fs from 'fs';
import * as path from 'path';
import type { ProjectEngine } from './projectEngine';
import {
    type ModuleInfo,
    computeStaleExportFiles,
    folderPathFromRelativeName,
    listVbaModuleFiles,
    loadProjectModulesWithSources,
    relativeNameForModule,
    sanitizeFileName,
} from './moduleExport';
import {
    normalizeExportMode,
    normalizeFolderLayout,
    normalizeImportMode,
    type ExportMode,
    type FolderLayout,
    type ProjectSettingSource,
} from './projectSettings';
import { measurePerformance } from './performanceTrace';
import { isVbaAttributeLine, normalizeEol, vbaHeaderBlockEnd } from './vbaSourceScan';
import { fileExists } from './util/fs';
import { decodeVbaSourceBytes } from './vba/codePages';
import { readFolderAnnotation, setFolderAnnotation } from './vba/folderAnnotation';
import { hasPollutedBinaryClassHeader } from './vba/moduleSource';
import { classifyModuleType } from './vba/projectService';
import { uiT } from './uiI18n';
import './uiI18nWebviewsCatalog';

export type ModuleSyncDirection = 'export' | 'import';
export type ImportMode = 'updateOnly' | 'trueUpStandardClass';
export type ModuleSyncFolderSource = 'project' | 'session' | 'missing';
export type ModuleSyncModeSource = ProjectSettingSource | 'session';
export type ModuleSyncItemStatus =
    | 'will-write'
    | 'unchanged'
    | 'will-create'
    | 'will-update'
    | 'will-remove'
    | 'skipping-import'
    | 'read-error';

export interface ModuleSyncDiffLine {
    leftNumber?: number;
    rightNumber?: number;
    left: string;
    right: string;
    kind: 'equal' | 'changed' | 'added' | 'removed';
}

interface SideBySideDiffOptions {
    leftOnlyKind?: ModuleSyncDiffLine['kind'];
    rightOnlyKind?: ModuleSyncDiffLine['kind'];
}

export interface ModuleSyncPlanItem {
    id: string;
    moduleName: string;
    moduleType: string;
    documentType?: string;
    relativeName: string;
    sourcePath?: string;
    targetPath?: string;
    status: ModuleSyncItemStatus;
    checked: boolean;
    selectable: boolean;
    warning?: string;
    detail?: string;
    existsInProject: boolean;
    existsInRepo: boolean;
    unsupportedDirectCreation: boolean;
    diskFolder?: string;
    annotatedFolder?: string;
    folderMismatch?: boolean;
    /** True when the project has a standard module and the file is a class (or vice versa). */
    kindMismatch?: boolean;
    leftSource?: 'repo' | 'file';
    rightSource?: 'repo' | 'file';
    hasSkippingImportWarning?: boolean;
    leftTitle: string;
    rightTitle: string;
    leftCode: string;
    rightCode: string;
    leftRawCode: string;
    rightRawCode: string;
    diff: ModuleSyncDiffLine[];
    diffWithHeaders: ModuleSyncDiffLine[];
}

export interface ModuleSyncPlan {
    direction: ModuleSyncDirection;
    projectPath: string;
    folderPath: string;
    folderPathSource?: ModuleSyncFolderSource;
    exportMode?: ExportMode;
    exportModeSource?: ModuleSyncModeSource;
    importMode?: ImportMode;
    importModeSource?: ModuleSyncModeSource;
    folderLayout?: FolderLayout;
    folderLayoutSource?: ModuleSyncModeSource;
    adjustFolderAnnotations?: boolean;
    settingsPath?: string;
    title: string;
    items: ModuleSyncPlanItem[];
    warnings: string[];
}

interface RepoModuleFile {
    file: string;
    moduleName: string;
    inferredType: string;
    subtype: 'standard' | 'class' | 'document' | 'userform';
    source: string;
    sourcePath: string;
}

export async function buildExportModuleSyncPlan(
    bridge: ProjectEngine,
    params: {
        projectPath: string;
        exportFolder: string;
        exportMode?: ExportMode;
        folderLayout?: FolderLayout;
        folderPathSource?: ModuleSyncFolderSource;
        exportModeSource?: ModuleSyncModeSource;
        folderLayoutSource?: ModuleSyncModeSource;
        settingsPath?: string;
    },
): Promise<ModuleSyncPlan> {
    return measurePerformance('moduleSync.buildExportPlan', path.basename(params.projectPath), async () => {
    const exportMode = normalizeExportMode(params.exportMode);
    const folderLayout = normalizeFolderLayout(params.folderLayout);
    const { modules, sourceFor } = await loadProjectModulesWithSources(bridge, params.projectPath);
    await fs.promises.mkdir(params.exportFolder, { recursive: true });
    const moduleEntries = await Promise.all(modules.map(async (mod) => {
        const liveSource = await sourceFor(mod.name);
        const relativeName = relativeNameForModule(mod, { folderLayout, source: liveSource });
        return { mod, liveSource, relativeName };
    }));
    const liveRelativeNames = new Set(moduleEntries.map((entry) => entry.relativeName));
    const warnings: string[] = [];
    const seenPaths = new Map<string, string>();
    for (const entry of moduleEntries) {
        const key = entry.relativeName.toLowerCase();
        const existing = seenPaths.get(key);
        if (existing) {
            warnings.push(uiT('ui.webviews.moduleSync.exportPathCollision', {
                existing,
                moduleName: entry.mod.name,
                relativeName: entry.relativeName,
            }));
        } else {
            seenPaths.set(key, entry.mod.name);
        }
    }
    const items = await Promise.all(moduleEntries.map(async ({ mod, liveSource, relativeName }): Promise<ModuleSyncPlanItem> => {
        const targetPath = path.join(params.exportFolder, relativeName);
        const existsInRepo = await fileExists(targetPath);
        const repoSource = existsInRepo
            ? decodeVbaSourceBytes(await fs.promises.readFile(targetPath))
            : '';
        const liveDisplaySource = editorPreviewSource(liveSource);
        const repoDisplaySource = editorPreviewSource(repoSource);
        const equal = existsInRepo && moduleSyncSourcesEqual(mod.type, liveSource, repoSource);
        const status: ModuleSyncItemStatus = equal
            ? 'unchanged'
            : existsInRepo
                ? 'will-write'
                : 'will-create';

        return {
            id: `export:${mod.name}`,
            moduleName: mod.name,
            moduleType: mod.type,
            documentType: mod.documentType,
            relativeName,
            targetPath,
            status,
            checked: status === 'will-write' || status === 'will-create',
            selectable: true,
            warning: undefined,
            detail: statusLabel(status),
            existsInProject: true,
            existsInRepo,
            unsupportedDirectCreation: false,
            leftSource: 'file',
            rightSource: 'repo',
            hasSkippingImportWarning: false,
            leftTitle: uiT('ui.webviews.moduleSync.leftFileTitle', { moduleName: mod.name }),
            rightTitle: exportRepoTitle(relativeName, status),
            leftCode: liveDisplaySource,
            rightCode: repoDisplaySource,
            leftRawCode: liveSource,
            rightRawCode: repoSource,
            diff: buildSideBySideDiff(liveDisplaySource, repoDisplaySource, writeDiffTones()),
            diffWithHeaders: buildSideBySideDiff(liveSource, repoSource, writeDiffTones()),
        };
    }));
    const staleItems: ModuleSyncPlanItem[] = [];

    if (exportMode === 'trueUp') {
        for (const relPath of await computeStaleExportFiles(params.exportFolder, liveRelativeNames, { recursive: folderLayout === 'folders' })) {
            const stalePath = path.join(params.exportFolder, relPath);
            let repoSource: string;
            try {
                repoSource = decodeVbaSourceBytes(await fs.promises.readFile(stalePath));
            } catch {
                // A concurrent delete between computeStaleExportFiles' existence
                // check and this read just means there is nothing left to remove;
                // drop it from the preview rather than failing the whole build.
                continue;
            }
            const repoDisplaySource = editorPreviewSource(repoSource);
            const moduleName = path.basename(relPath, path.extname(relPath));
            staleItems.push({
                id: `export-stale:${relPath}`,
                moduleName,
                moduleType: 'stale',
                relativeName: relPath,
                targetPath: stalePath,
                status: 'will-remove',
                checked: true,
                selectable: true,
                warning: uiT('ui.webviews.moduleSync.staleRepoWarning'),
                detail: statusLabel('will-remove'),
                existsInProject: false,
                existsInRepo: true,
                unsupportedDirectCreation: false,
                leftSource: 'repo',
                rightSource: 'file',
                hasSkippingImportWarning: false,
                leftTitle: uiT('ui.webviews.moduleSync.repoWillRemoveTitle', { relativeName: relPath }),
                rightTitle: uiT('ui.webviews.moduleSync.fileMissingModuleTitle'),
                leftCode: repoDisplaySource,
                rightCode: '',
                leftRawCode: repoSource,
                rightRawCode: '',
                diff: buildSideBySideDiff(repoDisplaySource, ''),
                diffWithHeaders: buildSideBySideDiff(repoSource, ''),
            });
        }
    }

    return {
        direction: 'export',
        projectPath: params.projectPath,
        folderPath: params.exportFolder,
        folderPathSource: params.folderPathSource,
        exportMode,
        exportModeSource: params.exportModeSource,
        folderLayout,
        folderLayoutSource: params.folderLayoutSource,
        settingsPath: params.settingsPath,
        title: uiT('ui.webviews.moduleSync.exportPlanTitle', { fileName: path.basename(params.projectPath) }),
        items: [...items, ...staleItems].sort(compareSyncItems),
        warnings,
    };
    });
}

export async function buildImportModuleSyncPlan(
    bridge: ProjectEngine,
    params: {
        projectPath: string;
        importFolder: string;
        importMode?: ImportMode;
        folderLayout?: FolderLayout;
        folderPathSource?: ModuleSyncFolderSource;
        importModeSource?: ModuleSyncModeSource;
        folderLayoutSource?: ModuleSyncModeSource;
        adjustFolderAnnotations?: boolean;
        settingsPath?: string;
        /**
         * False for a caller that applies the plan without showing it, such
         * as the agent tool: the side-by-side diffs are the preview's, and an
         * LCS over a large module is the cost of the whole build.
         */
        withDiffs?: boolean;
    },
): Promise<ModuleSyncPlan> {
    return measurePerformance('moduleSync.buildImportPlan', path.basename(params.projectPath), async () => {
    const importMode = normalizeImportMode(params.importMode);
    const folderLayout = normalizeFolderLayout(params.folderLayout);
    const adjustFolderAnnotations = folderLayout === 'folders' && params.adjustFolderAnnotations === true;
    const diffOf = params.withDiffs === false
        ? (): ModuleSyncDiffLine[] => []
        : buildSideBySideDiff;
    const { modules: liveModules, sourceFor, rawSourceFor } = await loadProjectModulesWithSources(bridge, params.projectPath);
    const liveByName = new Map(liveModules.map((mod) => [mod.name.toLowerCase(), mod]));
    const entries = await listVbaModuleFiles(params.importFolder, { recursive: folderLayout === 'folders' });
    const repoFiles = await Promise.all(entries.map((entry) =>
        readRepoModuleFile(params.importFolder, entry),
    ));
    const repoModuleNames = new Set(repoFiles.map((repo) => repo.moduleName.toLowerCase()));
    const filesByModuleName = new Map<string, string[]>();
    for (const repo of repoFiles) {
        const key = repo.moduleName.toLowerCase();
        const existing = filesByModuleName.get(key);
        if (existing) {
            existing.push(repo.file);
        } else {
            filesByModuleName.set(key, [repo.file]);
        }
    }
    const duplicateWarnings: string[] = [];
    for (const [, files] of filesByModuleName) {
        if (files.length > 1) {
            duplicateWarnings.push(uiT('ui.webviews.moduleSync.duplicateAcrossSubfolders', {
                files: files.join(', '),
            }));
        }
    }

    const items = await Promise.all(repoFiles.map(async (repo): Promise<ModuleSyncPlanItem> => {
        const live = liveByName.get(repo.moduleName.toLowerCase());
        const existsInProject = Boolean(live);
        const kindMismatch = Boolean(live && isReplaceableKindMismatch(live.type, repo.inferredType));
        const moduleType = kindMismatch ? repo.inferredType : (live?.type ?? repo.inferredType);
        const duplicates = filesByModuleName.get(repo.moduleName.toLowerCase()) ?? [];
        const isDuplicate = duplicates.length > 1;
        const diskFolder = folderLayout === 'folders' ? folderPathFromRelativeName(repo.file) : undefined;
        const annotatedFolder = folderLayout === 'folders' ? readFolderAnnotation(repo.source).folder : undefined;
        const folderMismatch = folderLayout === 'folders' && (diskFolder ?? '') !== (annotatedFolder ?? '');
        const effectiveSource = adjustFolderAnnotations && folderMismatch
            ? setFolderAnnotation(repo.source, diskFolder)
            : repo.source;
        const unsupportedDirectCreation =
            !existsInProject && (repo.subtype === 'document' || repo.subtype === 'userform');
        const projectSource = existsInProject
            ? await rawSourceFor(repo.moduleName)
            : '';
        const needsHeaderRepair = !isDuplicate && !kindMismatch && existsInProject
            && moduleType === 'class' && hasPollutedBinaryClassHeader(projectSource);
        const repoDisplaySource = editorPreviewSource(effectiveSource);
        const projectDisplaySource = editorPreviewSource(projectSource);
        const equal = !isDuplicate && !kindMismatch && !needsHeaderRepair && existsInProject &&
            importSourcesEqual(moduleType, effectiveSource, projectSource);
        const status: ModuleSyncItemStatus = isDuplicate
            ? 'read-error'
            : unsupportedDirectCreation
                ? 'skipping-import'
                : equal
                    ? 'unchanged'
                    : existsInProject
                        ? 'will-update'
                        : 'will-create';
        const folderNote = folderMismatch
            ? adjustFolderAnnotations
                ? uiT('ui.webviews.moduleSync.adjustingFolder', {
                    folder: diskFolder ?? uiT('ui.webviews.moduleSync.rootFolder'),
                })
                : uiT('ui.webviews.moduleSync.folderDiffers', {
                    diskFolder: diskFolder ?? uiT('ui.webviews.moduleSync.rootFolder'),
                    annotatedFolder: annotatedFolder ?? uiT('ui.webviews.moduleSync.noneFolder'),
                })
            : undefined;
        const baseWarning = isDuplicate
            ? uiT('ui.webviews.moduleSync.duplicateModuleWarning', {
                moduleName: repo.moduleName,
                files: duplicates.join(', '),
            })
            : unsupportedDirectCreation
                ? uiT('ui.webviews.moduleSync.cannotCreateWarning', {
                    kindLabel: moduleKindLabel(repo.subtype),
                })
                : kindMismatch && live
                    ? uiT('ui.webviews.moduleSync.kindMismatchWarning', {
                        liveKind: moduleKindLabel(live.type).toLowerCase(),
                        file: repo.file,
                        repoKind: moduleKindLabel(repo.inferredType).toLowerCase(),
                    })
                    : needsHeaderRepair
                        ? uiT('ui.webviews.moduleSync.headerRepairWarning')
                        : documentLike(moduleType)
                            ? uiT('ui.webviews.moduleSync.existingDocumentNote', {
                                kindLabel: moduleKindLabel(moduleType),
                            })
                            : undefined;
        const warning = [baseWarning, folderNote].filter(Boolean).join(' ') || undefined;

        return {
            id: `import:${repo.file}`,
            moduleName: repo.moduleName,
            moduleType,
            documentType: live?.documentType,
            relativeName: repo.file,
            sourcePath: repo.sourcePath,
            status,
            checked: !isDuplicate && (status === 'will-update' || status === 'will-create'),
            selectable: !isDuplicate,
            warning,
            detail: isDuplicate
                ? uiT('ui.webviews.moduleSync.detailDuplicate')
                : kindMismatch
                    ? uiT('ui.webviews.moduleSync.detailWillReplaceAs', { moduleType: repo.inferredType })
                    : needsHeaderRepair
                        ? uiT('ui.webviews.moduleSync.detailWillRepairHeader')
                        : statusLabel(status),
            existsInProject,
            existsInRepo: true,
            unsupportedDirectCreation,
            diskFolder,
            annotatedFolder,
            folderMismatch,
            kindMismatch,
            leftSource: 'repo',
            rightSource: 'file',
            hasSkippingImportWarning: unsupportedDirectCreation,
            leftTitle: uiT('ui.webviews.moduleSync.repoFileTitle', { relativeName: repo.file }),
            rightTitle: importProjectTitle(repo.moduleName, status),
            leftCode: repoDisplaySource,
            rightCode: projectDisplaySource,
            leftRawCode: effectiveSource,
            rightRawCode: projectSource,
            diff: diffOf(repoDisplaySource, projectDisplaySource, writeDiffTones()),
            diffWithHeaders: diffOf(effectiveSource, projectSource, writeDiffTones()),
        };
    }));
    const projectOnlyItems: ModuleSyncPlanItem[] = [];

    if (importMode === 'trueUpStandardClass') {
        for (const mod of liveModules) {
            if (repoModuleNames.has(mod.name.toLowerCase()) || !importTrueUpCanRemove(mod)) {
                continue;
            }
            const projectSource = await sourceFor(mod.name);
            const relativeName = relativeNameForModule(mod, { folderLayout, source: projectSource });
            const projectDisplaySource = editorPreviewSource(projectSource);
            projectOnlyItems.push({
                id: `import-stale:${mod.name}`,
                moduleName: mod.name,
                moduleType: mod.type,
                documentType: mod.documentType,
                relativeName,
                status: 'will-remove',
                checked: true,
                selectable: true,
                warning: uiT('ui.webviews.moduleSync.staleProjectModuleWarning'),
                detail: uiT('ui.webviews.moduleSync.detailWillDeleteProjectModule'),
                existsInProject: true,
                existsInRepo: false,
                unsupportedDirectCreation: false,
                leftSource: 'repo',
                rightSource: 'file',
                hasSkippingImportWarning: false,
                leftTitle: uiT('ui.webviews.moduleSync.repoMissingFileTitle'),
                rightTitle: uiT('ui.webviews.moduleSync.fileWillDeleteTitle', { moduleName: mod.name }),
                leftCode: '',
                rightCode: projectDisplaySource,
                leftRawCode: '',
                rightRawCode: projectSource,
                diff: diffOf('', projectDisplaySource, deleteDiffTones()),
                diffWithHeaders: diffOf('', projectSource, deleteDiffTones()),
            });
        }
    }

    return {
        direction: 'import',
        projectPath: params.projectPath,
        folderPath: params.importFolder,
        folderPathSource: params.folderPathSource,
        importMode,
        importModeSource: params.importModeSource,
        folderLayout,
        folderLayoutSource: params.folderLayoutSource,
        adjustFolderAnnotations,
        settingsPath: params.settingsPath,
        title: uiT('ui.webviews.moduleSync.importPlanTitle', { fileName: path.basename(params.projectPath) }),
        items: [...items, ...projectOnlyItems].sort(compareSyncItems),
        warnings: [
            ...duplicateWarnings,
            ...items
                .filter((item) => item.unsupportedDirectCreation)
                .map((item) => uiT('ui.webviews.moduleSync.skippingImportPlanWarning', { moduleName: item.moduleName })),
        ],
    };
    });
}

export function buildSideBySideDiff(
    leftText: string,
    rightText: string,
    options: SideBySideDiffOptions = {},
): ModuleSyncDiffLine[] {
    const left = splitLines(leftText);
    const right = splitLines(rightText);
    const leftOnlyKind = options.leftOnlyKind ?? 'removed';
    const rightOnlyKind = options.rightOnlyKind ?? 'added';
    const out: ModuleSyncDiffLine[] = [];
    let i = 0;
    let j = 0;
    // Common prefix/suffix lines need no LCS table, so identical texts (the
    // "unchanged" plan items) skip the O(n*m) table allocation entirely.
    let leftEnd = left.length;
    let rightEnd = right.length;
    while (i < leftEnd && j < rightEnd && left[i] === right[j]) {
        out.push({
            leftNumber: i + 1,
            rightNumber: j + 1,
            left: left[i],
            right: right[j],
            kind: 'equal',
        });
        i++;
        j++;
    }
    let suffixLength = 0;
    while (leftEnd > i && rightEnd > j && left[leftEnd - 1] === right[rightEnd - 1]) {
        leftEnd--;
        rightEnd--;
        suffixLength++;
    }
    const midLeft = left.slice(i, leftEnd);
    const midRight = right.slice(j, rightEnd);
    const table = lcsTable(midLeft, midRight);
    let mi = 0;
    let mj = 0;
    while (mi < midLeft.length && mj < midRight.length) {
        if (midLeft[mi] === midRight[mj]) {
            out.push({
                leftNumber: i + mi + 1,
                rightNumber: j + mj + 1,
                left: midLeft[mi],
                right: midRight[mj],
                kind: 'equal',
            });
            mi++;
            mj++;
        } else if (table[mi + 1][mj] >= table[mi][mj + 1]) {
            if (table[mi + 1][mj] === table[mi][mj + 1]) {
                out.push({
                    leftNumber: i + mi + 1,
                    rightNumber: j + mj + 1,
                    left: midLeft[mi],
                    right: midRight[mj],
                    kind: 'changed',
                });
                mi++;
                mj++;
            } else {
                out.push({
                    leftNumber: i + mi + 1,
                    left: midLeft[mi],
                    right: '',
                    kind: leftOnlyKind,
                });
                mi++;
            }
        } else {
            out.push({
                rightNumber: j + mj + 1,
                left: '',
                right: midRight[mj],
                kind: rightOnlyKind,
            });
            mj++;
        }
    }
    while (mi < midLeft.length) {
        out.push({ leftNumber: i + mi + 1, left: midLeft[mi], right: '', kind: leftOnlyKind });
        mi++;
    }
    while (mj < midRight.length) {
        out.push({ rightNumber: j + mj + 1, left: '', right: midRight[mj], kind: rightOnlyKind });
        mj++;
    }
    for (let k = 0; k < suffixLength; k++) {
        out.push({
            leftNumber: leftEnd + k + 1,
            rightNumber: rightEnd + k + 1,
            left: left[leftEnd + k],
            right: right[rightEnd + k],
            kind: 'equal',
        });
    }
    return out.length > 0 ? out : [{ left: '', right: '', kind: 'equal' }];
}

function writeDiffTones(): SideBySideDiffOptions {
    return { leftOnlyKind: 'added', rightOnlyKind: 'removed' };
}

function deleteDiffTones(): SideBySideDiffOptions {
    return { leftOnlyKind: 'removed', rightOnlyKind: 'removed' };
}

function exportRepoTitle(relativeName: string, status: ModuleSyncItemStatus): string {
    switch (status) {
        case 'will-create':
            return uiT('ui.webviews.moduleSync.repoWillCreateTitle', { relativeName });
        case 'will-write':
            return uiT('ui.webviews.moduleSync.repoWillOverwriteTitle', { relativeName });
        default:
            return uiT('ui.webviews.moduleSync.repoFileTitle', { relativeName });
    }
}

function importProjectTitle(moduleName: string, status: ModuleSyncItemStatus): string {
    switch (status) {
        case 'will-create':
            return uiT('ui.webviews.moduleSync.fileWillCreateTitle', { moduleName });
        case 'will-update':
            return uiT('ui.webviews.moduleSync.fileWillUpdateTitle', { moduleName });
        case 'skipping-import':
            return uiT('ui.webviews.moduleSync.fileCannotCreateTitle', { moduleName });
        default:
            return uiT('ui.webviews.moduleSync.leftFileTitle', { moduleName });
    }
}

/**
 * Whether a repo file and the live module carry the same pending-change-free
 * text. Standard and class modules compare raw: their attribute headers
 * reconstruct from project facts, so raw equality is the honest test and an
 * attribute edit is a real pending change. A form compares on the half its
 * module text can say (issue #36): the `.frm` file carries the designer
 * header the export writes - `VERSION`/`Begin...End` and the attribute
 * block - and a live side that cannot compose one (no designer storage, an
 * engine without the read) would read unequal forever, a "Will update" that
 * never clears. The stripped comparison is exactly the text the plan's own
 * default diff shows, so the status and the diff always agree.
 */
function isReplaceableKindMismatch(liveType: string, repoType: string): boolean {
    return (liveType === 'standard' && repoType === 'class')
        || (liveType === 'class' && repoType === 'standard');
}

function stripHeaderVbBase(source: string): string {
    const normalized = normalizeEol(source);
    const lines = normalized.split('\n');
    const headerEnd = vbaHeaderBlockEnd(lines);
    let i = headerEnd;
    let changed = false;
    const out: string[] = lines.slice(0, headerEnd);
    while (i < lines.length && isVbaAttributeLine(lines[i])) {
        if (/^\s*Attribute\s+VB_Base\s*=/i.test(lines[i])) {
            changed = true;
        } else {
            out.push(lines[i]);
        }
        i++;
    }
    if (!changed) {
        return normalized;
    }
    for (; i < lines.length; i++) {
        out.push(lines[i]);
    }
    return out.join('\n');
}

function normalizeClassSourceForImportComparison(source: string): string {
    const normalized = normalizeEol(source.startsWith('\uFEFF') ? source.slice(1) : source);
    const lines = normalized.split('\n');
    const headerEnd = vbaHeaderBlockEnd(lines);
    let i = headerEnd;
    const out: string[] = [];
    while (i < lines.length && isVbaAttributeLine(lines[i])) {
        if (!/^\s*Attribute\s+(?:VB_Base|VB_TemplateDerived|VB_Customizable)\s*=/i.test(lines[i])) {
            out.push(lines[i]);
        }
        i++;
    }
    for (; i < lines.length; i++) {
        out.push(lines[i]);
    }
    return out.join('\n');
}

export function importSourcesEqual(
    moduleType: string | undefined,
    repoSource: string,
    projectSource: string,
): boolean {
    if (moduleType === 'userform') {
        return editorPreviewSource(repoSource) === editorPreviewSource(projectSource);
    }
    if (moduleType === 'class') {
        return normalizeClassSourceForImportComparison(repoSource)
            === normalizeClassSourceForImportComparison(projectSource);
    }
    return normalizeEol(repoSource) === normalizeEol(projectSource);
}

function moduleSyncSourcesEqual(
    moduleType: string | undefined,
    left: string,
    right: string,
): boolean {
    if (moduleType === 'userform') {
        return editorPreviewSource(left) === editorPreviewSource(right);
    }
    if (moduleType === 'class') {
        return stripHeaderVbBase(left) === stripHeaderVbBase(right);
    }
    return normalizeEol(left) === normalizeEol(right);
}

export function editorPreviewSource(source: string): string {
    // Hiding the header has to hide the WHOLE header: a class opens with a
    // VERSION/BEGIN/END block and a UserForm with a nested designer block,
    // neither of which is an attribute line.
    const all = normalizeEol(source).split('\n');
    const lines = all
        .slice(vbaHeaderBlockEnd(all))
        .filter((line) => !isVbaAttributeLine(line));
    while (lines.length > 0 && lines[0].trim() === '') {
        lines.shift();
    }
    // The trailing run trims for the same reason the leading one does - and
    // one blank line more is exactly what the VBE's own Export appends at
    // EOF, so a real export would otherwise never compare equal (issue #37).
    while (lines.length > 0 && lines[lines.length - 1].trim() === '') {
        lines.pop();
    }
    return lines.join('\n');
}

export function statusLabel(status: ModuleSyncItemStatus): string {
    switch (status) {
        case 'will-write':
            return uiT('ui.webviews.moduleSync.status.willWrite');
        case 'will-create':
            return uiT('ui.webviews.moduleSync.status.willCreate');
        case 'will-update':
            return uiT('ui.webviews.moduleSync.status.willUpdate');
        case 'will-remove':
            return uiT('ui.webviews.moduleSync.status.willRemove');
        case 'unchanged':
            return uiT('ui.webviews.moduleSync.status.unchanged');
        case 'skipping-import':
            return uiT('ui.webviews.moduleSync.status.skippingImport');
        case 'read-error':
            return uiT('ui.webviews.moduleSync.status.readError');
    }
}

async function readRepoModuleFile(folder: string, file: string): Promise<RepoModuleFile> {
    const sourcePath = path.join(folder, file);
    const source = decodeVbaSourceBytes(await fs.promises.readFile(sourcePath));
    const ext = path.extname(file).toLowerCase();
    const moduleName = sanitizeFileName(path.basename(file, ext)) || path.basename(file, ext);
    // A .frm is a form by its name alone, the way a .bas is standard; only a
    // .cls needs its header read, since old exports named forms .cls too.
    const subtype = ext === '.bas'
        ? 'standard'
        : ext === '.frm'
            ? 'userform'
            : detectClsSubtype(moduleName, source);
    return {
        file,
        moduleName,
        inferredType: subtype === 'document' ? 'document' : subtype === 'userform' ? 'userform' : subtype,
        subtype,
        source,
        sourcePath,
    };
}

function detectClsSubtype(name: string, source: string): 'class' | 'document' | 'userform' {
    const moduleType = classifyModuleType(name, source);
    // A .cls file is a document module, a form, or a class - never a
    // standard module, which is what the classifier answers for a plain class.
    return moduleType === 'document' || moduleType === 'userform' ? moduleType : 'class';
}

function splitLines(text: string): string[] {
    if (text.length === 0) {
        return [];
    }
    return normalizeEol(text).split('\n');
}

function lcsTable(left: readonly string[], right: readonly string[]): number[][] {
    const table = Array.from({ length: left.length + 1 }, () => Array(right.length + 1).fill(0));
    for (let i = left.length - 1; i >= 0; i--) {
        for (let j = right.length - 1; j >= 0; j--) {
            table[i][j] = left[i] === right[j]
                ? table[i + 1][j + 1] + 1
                : Math.max(table[i + 1][j], table[i][j + 1]);
        }
    }
    return table;
}

function compareSyncItems(a: ModuleSyncPlanItem, b: ModuleSyncPlanItem): number {
    if (a.status !== b.status) {
        return statusSort(a.status) - statusSort(b.status);
    }
    return a.moduleName.localeCompare(b.moduleName);
}

function statusSort(status: ModuleSyncItemStatus): number {
    switch (status) {
        case 'will-write':
        case 'will-update':
        case 'will-create':
        case 'will-remove':
            return 0;
        case 'skipping-import':
            return 1;
        case 'read-error':
            return 2;
        case 'unchanged':
            return 3;
    }
}

function documentLike(moduleType: string): boolean {
    return moduleType === 'document' || moduleType === 'userform';
}

function importTrueUpCanRemove(mod: ModuleInfo): boolean {
    return mod.type === 'standard' || mod.type === 'class';
}

function moduleKindLabel(kind: string): string {
    switch (kind) {
        case 'document':
            return uiT('ui.webviews.moduleSync.kind.document');
        case 'userform':
            return uiT('ui.webviews.moduleSync.kind.userform');
        default:
            return kind;
    }
}
