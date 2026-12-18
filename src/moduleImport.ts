// Applying an import plan: the one place module files from a folder go into
// a project. The Import Modules from Folder command applies the plan the
// user checked over in the preview, and the xlide_importModules agent tool
// applies the plan its confirmation described (issue #92). Both write
// through projectModuleOperations, so open editors, the tree and a pending
// agent review follow, and both leave the same audit entries.

import * as fs from 'fs';
import * as path from 'path';
import { splitFrmSource } from './vba/formDesigner';
import { decodeVbaSourceBytes } from './vba/codePages';
import { readFolderAnnotation, setFolderAnnotation } from './vba/folderAnnotation';
import { classifyModuleType } from './vba/projectService';
import { hasPollutedBinaryClassHeader } from './vba/moduleSource';
import { folderPathFromRelativeName, withExportFolderLock } from './moduleExport';
import { runWriteWithHostCoordination } from './officeWriteCoordinator';
import { PROJECT_LOCKED_ERROR_RE } from './xlideCommandLog';
import { importSourcesEqual, type ModuleSyncPlan, type ModuleSyncPlanItem } from './moduleSyncPlan';
import { updateProjectModuleSyncSettings } from './projectModuleSyncSettings';
import {
    deleteProjectModule,
    refreshProjectState,
    writeProjectFormDesigner,
    writeProjectModule,
    type ProjectModuleOperationDeps,
} from './projectModuleOperations';
import { errorMessage } from './util/errors';
import {
    formatChangeSummaryDetails,
    recordXlideWriteAuditEvent as recordWriteAudit,
} from './xlideWriteAudit';

export interface ImportApplyOptions {
    /** The command the audit entries name. */
    command: string;
    /** Every log line is tagged `[importModules]`, as the command's always were. */
    log: (line: string) => void;
    /**
     * As in writeProjectModule: the caller presents each write for review
     * itself, from the before-images this returns.
     */
    agentReviewHandled?: boolean;
}

/** A module the import wrote, with what it held before, for a review. */
export interface ImportedModule {
    moduleName: string;
    relativeName: string;
    /** The module's code before the import, as readModule gives it; empty for a module it created. */
    before: string;
    beforeExisted: boolean;
}

export interface ImportSkip {
    moduleName: string;
    relativeName: string;
    reason: string;
}

export interface ImportApplyResult {
    summary: string;
    written: ImportedModule[];
    removed: string[];
    skipped: ImportSkip[];
    failed: string[];
}

/** The plan's items whose ids are named, in the plan's order. */
export function selectedModuleSyncItems(
    plan: ModuleSyncPlan,
    selectedIds: readonly string[],
): ModuleSyncPlanItem[] {
    const selected = new Set(selectedIds);
    return plan.items.filter((item) => selected.has(item.id));
}

/**
 * Writes, creates and (in true-up) deletes the selected modules, refreshes
 * the project once, and records the folder and mode in the project's
 * settings. One module failing does not stop the others: each is its own
 * audit entry, and the summary counts them all.
 */
async function ensureVbaProjectInitialized(
    deps: ProjectModuleOperationDeps,
    projectPath: string,
    log: (line: string) => void,
    tag: string,
): Promise<void> {
    let hasProject = true;
    try {
        const res = await deps.bridge.call<{ hasVbaProject?: boolean }>('hasVbaProject', { path: projectPath });
        if (res && res.hasVbaProject === false) {
            hasProject = false;
        }
    } catch {
        // Mock bridges or containers that do not expose hasVbaProject fall through to writeModule.
        return;
    }
    if (!hasProject) {
        log(`[${tag}] ${path.basename(projectPath)} has no VBA project yet; initializing vbaProject.bin before import`);
        await deps.bridge.call<{ ok: boolean; modules: string[] }>('addVbaProject', { path: projectPath });
    }
}

export async function applyImportModuleSyncPlan(
    deps: ProjectModuleOperationDeps,
    plan: ModuleSyncPlan,
    selectedIds: readonly string[],
    options: ImportApplyOptions,
): Promise<ImportApplyResult> {
    const { command, log } = options;
    const tag = 'importModules';
    const written: ImportedModule[] = [];
    const removed: string[] = [];
    const skipped: ImportSkip[] = [];
    const failed: string[] = [];

    const itemsToApply = selectedModuleSyncItems(plan, selectedIds);
    const hasMutations = itemsToApply.some(
        (item) => item.status !== 'unchanged'
            && item.status !== 'read-error'
            && item.status !== 'skipping-import'
            && !(item.unsupportedDirectCreation && !item.existsInProject),
    );
    let lastAttemptedItem: ModuleSyncPlanItem | undefined;
    const runBatch = async (): Promise<void> => {
        written.length = 0;
        removed.length = 0;
        skipped.length = 0;
        failed.length = 0;
        lastAttemptedItem = undefined;

        const willWriteAny = itemsToApply.some(
            (item) => (item.status === 'will-create' || item.status === 'will-update')
                && !(item.unsupportedDirectCreation && !item.existsInProject),
        );
        if (willWriteAny) {
            await ensureVbaProjectInitialized(deps, plan.projectPath, log, tag);
        }

        for (const item of itemsToApply) {
            if (item.status === 'unchanged') {
                skipped.push({ moduleName: item.moduleName, relativeName: item.relativeName, reason: 'unchanged' });
                continue;
            }
            if (item.status === 'will-remove') {
                lastAttemptedItem = item;
                try {
                    log(`[${tag}] Deleting project module ${item.moduleName} during import true-up`);
                    await deleteProjectModule(deps, {
                        filePath: plan.projectPath,
                        moduleName: item.moduleName,
                    }, { refreshProjectState: false });
                    removed.push(item.relativeName);
                    recordWriteAudit({
                        command,
                        operation: 'delete-module',
                        outcome: 'succeeded',
                        projectPath: plan.projectPath,
                        moduleName: item.moduleName,
                        summary: 'Import true-up: 1 removed',
                    });
                } catch (err) {
                    if (written.length === 0 && removed.length === 0 && PROJECT_LOCKED_ERROR_RE.test(errorMessage(err))) {
                        throw err;
                    }
                    failed.push(item.relativeName);
                    recordWriteAudit({
                        command,
                        operation: 'delete-module',
                        outcome: 'failed',
                        projectPath: plan.projectPath,
                        moduleName: item.moduleName,
                        summary: 'Import true-up: 0 removed, 1 failed',
                        error: err,
                    });
                    log(`[${tag}] Error deleting ${item.moduleName}: ${errorMessage(err)}`);
                }
                continue;
            }
            if (item.status === 'read-error') {
                skipped.push({
                    moduleName: item.moduleName,
                    relativeName: item.relativeName,
                    reason: item.detail ?? 'read error',
                });
                continue;
            }
            if (item.status === 'skipping-import' || (item.unsupportedDirectCreation && !item.existsInProject)) {
                skipped.push({
                    moduleName: item.moduleName,
                    relativeName: item.relativeName,
                    reason: `${item.moduleType} cannot be created directly`,
                });
                recordWriteAudit({
                    command,
                    operation: 'import-module',
                    outcome: 'skipped',
                    projectPath: plan.projectPath,
                    moduleName: item.moduleName,
                    sourcePath: item.sourcePath,
                    summary: 'Import module: 0 changed, 1 skipped',
                });
                continue;
            }

            lastAttemptedItem = item;
            try {
                if (!item.sourcePath) {
                    throw new Error(`Missing source path for ${item.moduleName}.`);
                }
                const sourcePath = item.sourcePath;
                const isFrm = /\.frm$/i.test(item.relativeName);
                const frxPath = isFrm ? sourcePath.replace(/\.frm$/i, '.frx') : undefined;
                // Read both .frm and sibling .frx under a single folder lock so a
                // concurrent export cannot tear the pair between reads.
                const { rawSource, frx } = await withExportFolderLock(plan.folderPath, async () => {
                    const text = decodeVbaSourceBytes(await fs.promises.readFile(sourcePath));
                    const sidecar = frxPath && item.existsInProject
                        ? await fs.promises.readFile(frxPath).catch(() => undefined)
                        : undefined;
                    return { rawSource: text, frx: sidecar };
                });
                const source = plan.adjustFolderAnnotations && item.folderMismatch
                    ? setFolderAnnotation(rawSource, item.diskFolder)
                    : rawSource;
                const before = options.agentReviewHandled
                    ? await moduleBefore(deps, plan.projectPath, item.moduleName)
                    : { before: '', beforeExisted: item.existsInProject };
                log(`[${tag}] Importing ${item.moduleName} from ${item.relativeName}`);
                await writeProjectModule(deps, {
                    filePath: plan.projectPath,
                    moduleName: item.moduleName,
                    source,
                    kind: item.moduleType,
                    replaceKindMismatch: item.kindMismatch === true,
                }, { refreshProjectState: false, agentReviewHandled: options.agentReviewHandled });
                // Record the completed code write before designer import so a
                // designer failure still refreshes project state and preserves
                // pending agent review for the code that was already written.
                written.push({ moduleName: item.moduleName, relativeName: item.relativeName, ...before });
                // A .frm carries the form's designer in a sibling .frx; when the
                // pair is present and the form exists, the designer travels too.
                if (frx && frxPath) {
                    const designerBlock = splitFrmSource(source)?.designerBlock;
                    log(`[${tag}] Importing designer for ${item.moduleName} from ${path.basename(frxPath)}`);
                    await writeProjectFormDesigner(deps, {
                        filePath: plan.projectPath,
                        moduleName: item.moduleName,
                        frx,
                        frmDesignerBlock: designerBlock,
                    }, { refreshProjectState: false });
                }
                recordWriteAudit({
                    command,
                    operation: 'import-module',
                    outcome: 'succeeded',
                    projectPath: plan.projectPath,
                    moduleName: item.moduleName,
                    sourcePath: item.sourcePath,
                    summary: 'Import module: 1 changed',
                });
            } catch (err) {
                if (written.length === 0 && removed.length === 0 && PROJECT_LOCKED_ERROR_RE.test(errorMessage(err))) {
                    throw err;
                }
                failed.push(item.relativeName);
                recordWriteAudit({
                    command,
                    operation: 'import-module',
                    outcome: 'failed',
                    projectPath: plan.projectPath,
                    moduleName: item.moduleName,
                    sourcePath: item.sourcePath,
                    summary: 'Import module: 0 changed, 1 failed',
                    error: err,
                });
                log(`[${tag}] Error importing ${item.moduleName}: ${errorMessage(err)}`);
            }
        }
    };

    try {
        if (hasMutations) {
            await runWriteWithHostCoordination(plan.projectPath, runBatch, log);
        } else {
            await runBatch();
        }
    } catch (err) {
        const target = lastAttemptedItem;
        const operation = target?.status === 'will-remove' ? 'delete-module' : 'import-module';
        const label = target?.relativeName ?? path.basename(plan.projectPath);
        failed.push(label);
        recordWriteAudit({
            command,
            operation,
            outcome: 'failed',
            projectPath: plan.projectPath,
            moduleName: target?.moduleName,
            sourcePath: target?.sourcePath,
            summary: `${operation === 'delete-module' ? 'Import true-up: 0 removed' : 'Import module: 0 changed'}, 1 failed`,
            error: err,
        });
        log(`[${tag}] Error importing ${target?.moduleName ?? path.basename(plan.projectPath)}: ${errorMessage(err)}`);
    }

    if (written.length > 0 || removed.length > 0) {
        refreshProjectState(deps, plan.projectPath);
    }
    try {
        await updateProjectModuleSyncSettings(plan.projectPath, {
            folderPath: plan.folderPath,
            exportMode: plan.exportMode,
            importMode: plan.importMode,
            folderLayout: plan.folderLayout,
        });
    } catch (err) {
        failed.push('project settings');
        recordWriteAudit({
            command,
            operation: 'configure-module-sync',
            outcome: 'failed',
            projectPath: plan.projectPath,
            targetPath: plan.folderPath,
            summary: 'Sync settings: 0 changed, 1 failed',
            error: err,
        });
    }
    const lines = formatChangeSummaryDetails({
        operation: 'Import modules',
        changed: written.map((module) => module.relativeName),
        skipped: skipped.map((skip) => `${skip.relativeName} (${skip.reason})`),
        removed,
        failed,
    });
    for (const line of lines) {
        log(`[${tag}] ${line}`);
    }
    return { summary: lines[0], written, removed, skipped, failed };
}

/** What a module holds before the import writes it; a module the import creates holds nothing. */
async function moduleBefore(
    deps: Pick<ProjectModuleOperationDeps, 'bridge'>,
    projectPath: string,
    moduleName: string,
): Promise<{ before: string; beforeExisted: boolean }> {
    try {
        const read = await deps.bridge.call<{ source: string }>('readModule', { path: projectPath, module: moduleName });
        return { before: read.source, beforeExisted: true };
    } catch {
        return { before: '', beforeExisted: false };
    }
}

export interface ImportSingleModuleFileParams {
    projectPath: string;
    folderPath: string;
    sourcePath: string;
    relativeName: string;
    moduleName: string;
    adjustFolderAnnotations?: boolean;
    command: string;
    log: (line: string) => void;
}

export interface ImportSingleModuleFileResult {
    status: 'imported' | 'unchanged' | 'skipped';
    moduleName: string;
    relativeName: string;
    created: boolean;
    reason?: string;
    writtenSource?: string;
}

/**
 * Imports a single `.bas`/`.cls`/`.frm` file from a linked export folder back
 * into its owning Office project, using the same write/designer/refresh/audit
 * pipeline as batch import.
 */
export async function importSingleModuleFile(
    deps: ProjectModuleOperationDeps,
    params: ImportSingleModuleFileParams,
): Promise<ImportSingleModuleFileResult> {
    const tag = 'linkedImport';
    const rawSource = await withExportFolderLock(params.folderPath, async () =>
        decodeVbaSourceBytes(await fs.promises.readFile(params.sourcePath)));

    const diskFolder = folderPathFromRelativeName(params.relativeName);
    const annotatedFolder = readFolderAnnotation(rawSource).folder;
    const folderMismatch = (diskFolder ?? '') !== (annotatedFolder ?? '');
    const source = params.adjustFolderAnnotations && folderMismatch
        ? setFolderAnnotation(rawSource, diskFolder)
        : rawSource;

    const ext = path.extname(params.sourcePath).toLowerCase();
    const inferredType: 'standard' | 'class' | 'document' | 'userform' = ext === '.bas'
        ? 'standard'
        : ext === '.frm'
            ? 'userform'
            : (() => {
                const kind = classifyModuleType(params.moduleName, source);
                return kind === 'document' || kind === 'userform' ? kind : 'class';
            })();

    const liveModules = await deps.bridge.call<Array<{ name: string; type: string }>>('listModules', {
        path: params.projectPath,
    });
    const live = liveModules.find((mod) => mod.name.toLowerCase() === params.moduleName.toLowerCase());
    const existsInProject = Boolean(live);
    const moduleName = live?.name ?? params.moduleName;
    const kindMismatch = Boolean(
        live && ((live.type === 'standard' && inferredType === 'class')
            || (live.type === 'class' && inferredType === 'standard')),
    );
    const moduleType = kindMismatch ? inferredType : (live?.type ?? inferredType);

    if (!existsInProject && (inferredType === 'document' || inferredType === 'userform')) {
        const reason = `${inferredType === 'document' ? 'Document module' : 'UserForm'} cannot be created directly`;
        recordWriteAudit({
            command: params.command,
            operation: 'import-module',
            outcome: 'skipped',
            projectPath: params.projectPath,
            moduleName,
            sourcePath: params.sourcePath,
            summary: `Import module: 0 changed, 1 skipped (${reason})`,
        });
        return {
            status: 'skipped',
            moduleName,
            relativeName: params.relativeName,
            created: false,
            reason,
        };
    }

    if (existsInProject && !kindMismatch) {
        try {
            const current = await deps.bridge.call<{ source: string }>('readModule', {
                path: params.projectPath,
                module: moduleName,
                full: true,
            });
            const needsHeaderRepair = live?.type === 'class' && hasPollutedBinaryClassHeader(current.source);
            const comparableSource = ext === '.frm' ? (splitFrmSource(source)?.moduleText ?? source) : source;
            if (!needsHeaderRepair && importSourcesEqual(moduleType, comparableSource, current.source)) {
                return {
                    status: 'unchanged',
                    moduleName,
                    relativeName: params.relativeName,
                    created: false,
                    writtenSource: source,
                };
            }
        } catch {
            // Fall through and write.
        }
    }

    const frxPath = ext === '.frm' && existsInProject ? params.sourcePath.replace(/\.frm$/i, '.frx') : undefined;
    const frx = frxPath
        ? await withExportFolderLock(params.folderPath, () =>
            fs.promises.readFile(frxPath).catch(() => undefined))
        : undefined;

    if (!existsInProject) {
        await ensureVbaProjectInitialized(deps, params.projectPath, params.log, tag);
    }
    params.log(`[${tag}] Importing ${moduleName} from ${params.relativeName}`);
    await writeProjectModule(deps, {
        filePath: params.projectPath,
        moduleName,
        source,
        kind: moduleType,
        replaceKindMismatch: kindMismatch,
    }, { refreshProjectState: false });

    try {
        if (frx && frxPath) {
            const designerBlock = splitFrmSource(source)?.designerBlock;
            params.log(`[${tag}] Importing designer for ${moduleName} from ${path.basename(frxPath)}`);
            await writeProjectFormDesigner(deps, {
                filePath: params.projectPath,
                moduleName,
                frx,
                frmDesignerBlock: designerBlock,
            }, { refreshProjectState: false });
        }
    } finally {
        refreshProjectState(deps, params.projectPath);
    }
    recordWriteAudit({
        command: params.command,
        operation: 'import-module',
        outcome: 'succeeded',
        projectPath: params.projectPath,
        moduleName,
        sourcePath: params.sourcePath,
        summary: 'Import module: 1 changed',
    });

    return {
        status: 'imported',
        moduleName,
        relativeName: params.relativeName,
        created: !existsInProject,
        writtenSource: source,
    };
}
