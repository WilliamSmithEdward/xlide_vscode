import { osPlatform } from './util/osPlatform';
import { workspaceFiles, type DirectoryEntry } from './util/workspaceFiles';
import * as path from 'path';
import { ProjectEngine } from './projectEngine';
import {
    normalizeExportMode,
    normalizeFolderLayout,
    type ExportMode,
    type FolderLayout,
} from './projectSettings';
import {
    effectiveProjectModuleSyncSettings,
    updateProjectModuleSyncSettings,
} from './projectModuleSyncSettings';
import { measurePerformance } from './performanceTrace';
import { fileExists, isPathInside } from './util/fs';
import { createKeyedAsyncLock } from './util/keyedAsyncLock';
import { normalizeFolderPath, readFolderAnnotation } from './vba/folderAnnotation';

const exportFolderLock = createKeyedAsyncLock();

function exportFolderKey(folder: string): string {
    const resolved = path.resolve(folder);
    return osPlatform() === 'win32' ? resolved.toLowerCase() : resolved;
}

// Windows and (default) macOS filesystems are case-insensitive, so a live module
// and its on-disk export file can legitimately differ only by case. Compare
// export filenames case-insensitively on those platforms; otherwise trueUp would
// classify the just-written export as "stale" and delete it (data loss).
function caseNormalizedRelName(name: string): string {
    const normalized = normalizeRelativePath(name);
    return osPlatform() === 'win32' || osPlatform() === 'darwin'
        ? normalized.toLowerCase()
        : normalized;
}

function normalizeRelativePath(relPath: string): string {
    return relPath.replace(/\\/g, '/');
}

/**
 * Serializes mutating operations on a given export folder so a single export, a
 * whole-project export, a sync-plan apply's deletes, and an import apply's reads
 * cannot interleave their file writes/deletes/reads (which would risk partial
 * files or deleting freshly-written content). Keyed per folder, so different
 * folders run concurrently.
 */
export function withExportFolderLock<T>(folder: string, action: () => Promise<T>): Promise<T> {
    return exportFolderLock(exportFolderKey(folder), action);
}

interface ModuleInfo {
    name: string;
    type: string;
    documentType?: string;
}

interface ExportModulesParams {
    filePath: string;
    exportFolder?: string;
    exportMode?: ExportMode;
    folderLayout?: FolderLayout;
}

interface ExportModulesResult {
    filePath: string;
    exportFolder: string;
    exportMode: ExportMode;
    folderLayout: FolderLayout;
    writtenCount: number;
    removedCount: number;
    writtenFiles: string[];
    removedFiles: string[];
    totalModules: number;
    configPath: string;
}

interface ExportModuleParams {
    filePath: string;
    moduleName: string;
    exportFolder?: string;
    exportMode?: ExportMode;
    folderLayout?: FolderLayout;
}

interface ExportModuleResult {
    filePath: string;
    moduleName: string;
    moduleType: string;
    exportFolder: string;
    exportMode: ExportMode;
    folderLayout: FolderLayout;
    relativeName: string;
    written: boolean;
    writtenFiles: string[];
    configPath: string;
}

const CLASS_EXPORT_PREAMBLE =
    'VERSION 1.0 CLASS\r\n'
    + 'BEGIN\r\n'
    + '  MultiUse = -1  \'True\r\n'
    + 'END\r\n';

/**
 * Ensures a normal VBA class module (never a document module such as
 * ThisWorkbook or a sheet) starts with the VBE's `VERSION 1.0 CLASS / BEGIN /
 * MultiUse = -1  'True / END` preamble so VBE "Import File...", Rubberduck,
 * and other tools import the `.cls` file as a class module rather than a
 * standard module (issue #1859).
 */
function ensureClassExportPreamble(source: string): string {
    const clean = source.startsWith('\uFEFF') ? source.slice(1) : source;
    if (/^VERSION\s+\d/i.test(clean)) {
        return clean;
    }
    const eol = !clean.includes('\r\n') && clean.includes('\n') ? '\n' : '\r\n';
    const preamble = eol === '\n'
        ? CLASS_EXPORT_PREAMBLE.replace(/\r\n/g, '\n')
        : CLASS_EXPORT_PREAMBLE;
    return `${preamble}${clean}`;
}

function extensionForModuleType(moduleType: string): string {
    // A form is a .frm: that is what the VBE's own exporter writes, and the
    // only name under which its designer sidecar (.frx) can travel with it.
    if (moduleType === 'userform') {
        return 'frm';
    }
    return moduleType === 'standard' ? 'bas' : 'cls';
}

const WINDOWS_RESERVED_NAME_RE = /^(?:con|prn|aux|nul|com[1-9]|lpt[1-9])$/i;
const SKIPPED_SCAN_DIRS = new Set(['.git', '.hg', '.svn', '.vscode', 'node_modules']);

function sanitizeFileName(name: string): string {
    return name.replace(/[<>:"/\\|?*\x00-\x1F]/g, '_').replace(/[. ]+$/g, '');
}

function sanitizeFolderSegment(segment: string): string {
    const trimmed = segment.trim();
    if (trimmed === '' || trimmed === '.' || trimmed === '..') {
        return '';
    }
    const cleaned = sanitizeFileName(trimmed);
    if (cleaned === '' || cleaned === '.' || cleaned === '..') {
        return '';
    }
    return WINDOWS_RESERVED_NAME_RE.test(cleaned) ? `_${cleaned}` : cleaned;
}

function folderPathToSegments(folder: string | undefined): string[] {
    if (!folder) {
        return [];
    }
    return normalizeFolderPath(folder)
        .split('.')
        .map(sanitizeFolderSegment)
        .filter((segment) => segment.length > 0);
}

function folderPathFromRelativeName(relativeName: string): string | undefined {
    const normalized = normalizeRelativePath(relativeName);
    const slash = normalized.lastIndexOf('/');
    if (slash === -1) {
        return undefined;
    }
    const folder = normalizeFolderPath(normalized.slice(0, slash).replace(/\//g, '.'));
    return folder.length > 0 ? folder : undefined;
}

function isVbaModuleFileName(value: string): boolean {
    // A .frx is NOT a module file: it is the binary designer sidecar the VBE's
    // importer reads beside a .frm, so it is neither listed nor ever removed
    // as a stale module.
    return !/[\\/]/.test(value) && /\.(bas|cls|frm)$/i.test(value);
}

async function listVbaModuleFiles(
    folder: string,
    options: { recursive?: boolean } = {},
): Promise<string[]> {
    const results: string[] = [];
    const visit = async (dir: string, prefix: string): Promise<void> => {
        let entries: DirectoryEntry[];
        try {
            entries = await workspaceFiles.listDirectory(dir);
        } catch {
            return;
        }
        for (const entry of entries) {
            if (entry.isDirectory) {
                if (!options.recursive || SKIPPED_SCAN_DIRS.has(entry.name.toLowerCase())) {
                    continue;
                }
                const nextPrefix = prefix ? `${prefix}/${entry.name}` : entry.name;
                await visit(path.join(dir, entry.name), nextPrefix);
                continue;
            }
            if (isVbaModuleFileName(entry.name)) {
                results.push(prefix ? `${prefix}/${entry.name}` : entry.name);
            }
        }
    };
    await visit(folder, '');
    return results.sort((left, right) => left.localeCompare(right));
}

// Stale repo files for trueUp export: .bas/.cls/.frm files with no live
// project module, guarded against escaping the export folder. Shared by the
// sync-plan preview and the export action so both agree on what gets removed.
async function computeStaleExportFiles(
    exportFolder: string,
    liveRelativeNames: ReadonlySet<string>,
    options: { recursive?: boolean } = {},
): Promise<string[]> {
    const stale: string[] = [];
    const liveNormalized = new Set([...liveRelativeNames].map(caseNormalizedRelName));
    for (const relPath of await listVbaModuleFiles(exportFolder, options)) {
        if (liveNormalized.has(caseNormalizedRelName(relPath))) {
            continue;
        }
        const stalePath = path.join(exportFolder, relPath);
        if (!isPathInside(exportFolder, stalePath) || !(await fileExists(stalePath))) {
            continue;
        }
        stale.push(relPath);
    }
    return stale;
}

async function pruneEmptyParentDirs(rootFolder: string, removedFilePath: string): Promise<void> {
    const resolvedRoot = path.resolve(rootFolder);
    const sameDir = (a: string, b: string): boolean => (
        process.platform === 'win32' ? a.toLowerCase() === b.toLowerCase() : a === b
    );
    let current = path.resolve(path.dirname(removedFilePath));
    while (!sameDir(current, resolvedRoot) && isPathInside(resolvedRoot, current)) {
        const removed = await workspaceFiles.removeEmptyDirectory(current);
        if (!removed) {
            break;
        }
        const parent = path.dirname(current);
        if (sameDir(parent, current)) {
            break;
        }
        current = parent;
    }
}

function relativeNameForModule(
    mod: ModuleInfo,
    options: { folderLayout?: FolderLayout; source?: string } = {},
): string {
    const safeName = sanitizeFileName(mod.name) || mod.name;
    const ext = extensionForModuleType(mod.type);
    const fileName = `${safeName}.${ext}`;
    if (options.folderLayout === 'folders' && typeof options.source === 'string') {
        const segments = folderPathToSegments(readFolderAnnotation(options.source).folder);
        if (segments.length > 0) {
            return `${segments.join('/')}/${fileName}`;
        }
    }
    return fileName;
}

async function exportModuleFile(
    bridge: ProjectEngine,
    filePath: string,
    mod: ModuleInfo,
    exportFolder: string,
    source?: string,
    folderLayout: FolderLayout = 'folders',
): Promise<{ relativeName: string; sidecarRelativeName?: string; written: boolean }> {
    // A form exports as a pair: the composed .frm and the .frx sidecar the
    // designer travels in. When the designer cannot be read, the .frm is the
    // module text alone and no sidecar is written - never a guessed one.
    if (mod.type === 'userform') {
        try {
            const pair = await bridge.call<{ frm: string; frx: { data?: number[]; type?: string } | Buffer }>(
                'readFormExport',
                { path: filePath, module: mod.name },
            );
            const relativeName = relativeNameForModule(mod, { folderLayout, source: pair.frm });
            const outPath = path.join(exportFolder, relativeName);
            if (!isPathInside(exportFolder, outPath)) {
                throw new Error(`Refusing to write outside the export folder: ${relativeName}`);
            }
            const frxBytes = Buffer.isBuffer(pair.frx)
                ? pair.frx
                : Buffer.from((pair.frx as { data?: number[] }).data ?? []);
            const sidecarRelativeName = relativeName.replace(/\.frm$/i, '.frx');
            await workspaceFiles.makeDirectory(path.dirname(outPath));
            await workspaceFiles.writeText(outPath, pair.frm);
            await workspaceFiles.writeBytes(path.join(exportFolder, sidecarRelativeName), frxBytes);
            return { relativeName, sidecarRelativeName, written: true };
        } catch {
            // Fall through to the plain module text.
        }
    }

    const rawSource = source ?? await readFullModuleSource(bridge, filePath, mod.name);
    const moduleSource = mod.type === 'class' ? ensureClassExportPreamble(rawSource) : rawSource;
    const relativeName = relativeNameForModule(mod, { folderLayout, source: moduleSource });
    const outPath = path.join(exportFolder, relativeName);
    if (!isPathInside(exportFolder, outPath)) {
        throw new Error(`Refusing to write outside the export folder: ${relativeName}`);
    }
    await workspaceFiles.makeDirectory(path.dirname(outPath));
    await workspaceFiles.writeText(outPath, moduleSource);
    return { relativeName, written: true };
}

async function readFullModuleSource(
    bridge: ProjectEngine,
    filePath: string,
    moduleName: string,
): Promise<string> {
    const result = await bridge.call<{ source: string }>('readModule', {
        path: filePath,
        module: moduleName,
        full: true,   // include VBA attribute headers so exported files round-trip cleanly
    });
    return result.source;
}

interface ProjectModulesWithSources {
    modules: ModuleInfo[];
    sourceFor: (moduleName: string) => Promise<string>;
    rawSourceFor: (moduleName: string) => Promise<string>;
}

// Full-source batch read in a single project open.
async function loadProjectModulesWithSources(
    bridge: ProjectEngine,
    filePath: string,
): Promise<ProjectModulesWithSources> {
    const rawModules = await bridge.call<Array<ModuleInfo & { source?: string }>>(
        'readModules',
        { path: filePath, full: true },
    );
    // Access databases can contain forms and reports without a VBA code-behind
    // module (`source === undefined`); exclude them from code export/sync plans.
    const modules = rawModules.filter(
        (mod) => !((mod.type === 'accessform' || mod.type === 'accessreport') && typeof mod.source !== 'string'),
    );
    const sources = new Map<string, string>();
    const rawSources = new Map<string, string>();
    for (const mod of modules) {
        if (typeof mod.source === 'string') {
            const key = mod.name.toLowerCase();
            rawSources.set(key, mod.source);
            sources.set(
                key,
                mod.type === 'class' ? ensureClassExportPreamble(mod.source) : mod.source,
            );
        }
    }
    // A form's file is the composed .frm - designer block plus code - so the
    // sync plan compares, and the exporter writes, the same text. A form whose
    // designer cannot be read keeps its raw module text, as before.
    for (const mod of modules) {
        if (mod.type !== 'userform') {
            continue;
        }
        try {
            const pair = await bridge.call<{ frm: string }>(
                'readFormExport',
                { path: filePath, module: mod.name },
            );
            sources.set(mod.name.toLowerCase(), pair.frm);
            rawSources.set(mod.name.toLowerCase(), pair.frm);
        } catch {
            // No designer storage: the raw source already in the map stands.
        }
    }
    return {
        modules: modules.map(({ name, type, documentType }) => ({ name, type, documentType })),
        sourceFor: async (moduleName) => {
            const key = moduleName.toLowerCase();
            const cached = sources.get(key);
            if (cached !== undefined) {
                return cached;
            }
            const fetched = await readFullModuleSource(bridge, filePath, moduleName);
            const mod = modules.find((candidate) => candidate.name.toLowerCase() === key);
            return mod?.type === 'class' ? ensureClassExportPreamble(fetched) : fetched;
        },
        rawSourceFor: async (moduleName) => {
            const key = moduleName.toLowerCase();
            const cached = rawSources.get(key);
            if (cached !== undefined) {
                return cached;
            }
            return readFullModuleSource(bridge, filePath, moduleName);
        },
    };
}

/**
 * Resolves the export folder and mode from the parameters and the project's
 * saved settings, then runs `body` under the folder lock with the folder
 * present.
 */
async function withExportTarget<T>(
    params: { filePath: string; exportFolder?: string; exportMode?: ExportMode; folderLayout?: FolderLayout },
    body: (exportFolder: string, exportMode: ExportMode, folderLayout: FolderLayout) => Promise<T>,
): Promise<T> {
    const existingSettings = await effectiveProjectModuleSyncSettings(params.filePath);
    const exportFolder = params.exportFolder ?? existingSettings.folderPath;
    if (!exportFolder) {
        throw new Error('No export folder configured. Choose a folder first or provide exportFolder.');
    }
    const exportMode = normalizeExportMode(params.exportMode ?? existingSettings.exportMode);
    const folderLayout = normalizeFolderLayout(params.folderLayout ?? existingSettings.folderLayout);
    return withExportFolderLock(exportFolder, async () => {
        await workspaceFiles.makeDirectory(exportFolder);
        return body(exportFolder, exportMode, folderLayout);
    });
}

async function exportProjectModule(
    bridge: ProjectEngine,
    params: ExportModuleParams,
): Promise<ExportModuleResult> {
    return measurePerformance('moduleExport.single', params.moduleName, async () => {
    const modules = await bridge.call<ModuleInfo[]>('listModules', { path: params.filePath });
    return withExportTarget(params, async (exportFolder, exportMode, folderLayout) => {


    const mod = modules.find(
        (candidate) => candidate.name.toLowerCase() === params.moduleName.toLowerCase(),
    );
    if (!mod) {
        throw new Error(`Module "${params.moduleName}" was not found in the project.`);
    }

    const exported = await exportModuleFile(bridge, params.filePath, mod, exportFolder, undefined, folderLayout);

    const updatedSettings = await updateProjectModuleSyncSettings(params.filePath, {
        folderPath: exportFolder,
        exportMode,
        folderLayout,
    });

    return {
        filePath: params.filePath,
        moduleName: mod.name,
        moduleType: mod.type,
        exportFolder,
        exportMode,
        folderLayout,
        relativeName: exported.relativeName,
        written: exported.written,
        writtenFiles: exported.written
            ? [exported.relativeName, ...(exported.sidecarRelativeName ? [exported.sidecarRelativeName] : [])]
            : [],
        configPath: updatedSettings.settingsPath,
    };
    });
    });
}

async function exportProjectModules(
    bridge: ProjectEngine,
    params: ExportModulesParams,
): Promise<ExportModulesResult> {
    return measurePerformance('moduleExport.project', path.basename(params.filePath), async () => {
    const { modules, sourceFor } = await loadProjectModulesWithSources(bridge, params.filePath);
    return withExportTarget(params, async (exportFolder, exportMode, folderLayout) => {


    const liveRelativeNames = new Set<string>();
    const writtenFiles: string[] = [];
    const removedFiles: string[] = [];

    for (const mod of modules) {
        const exported = await exportModuleFile(
            bridge,
            params.filePath,
            mod,
            exportFolder,
            await sourceFor(mod.name),
            folderLayout,
        );
        liveRelativeNames.add(exported.relativeName);
        writtenFiles.push(exported.relativeName);
        if (exported.sidecarRelativeName) {
            writtenFiles.push(exported.sidecarRelativeName);
        }
    }

    if (exportMode === 'trueUp') {
        const recursive = folderLayout === 'folders';
        for (const relPath of await computeStaleExportFiles(exportFolder, liveRelativeNames, { recursive })) {
            const stalePath = path.join(exportFolder, relPath);
            await workspaceFiles.remove(stalePath);
            if (recursive) {
                await pruneEmptyParentDirs(exportFolder, stalePath);
            }
            removedFiles.push(relPath);
        }
    }

    const updatedSettings = await updateProjectModuleSyncSettings(params.filePath, {
        folderPath: exportFolder,
        exportMode,
        folderLayout,
    });

    return {
        filePath: params.filePath,
        exportFolder,
        exportMode,
        folderLayout,
        writtenCount: writtenFiles.length,
        removedCount: removedFiles.length,
        writtenFiles,
        removedFiles,
        totalModules: modules.length,
        configPath: updatedSettings.settingsPath,
    };
    });
    });
}

export {
    type ModuleInfo,
    type ExportModulesParams,
    type ExportModulesResult,
    type ExportModuleParams,
    type ExportModuleResult,
    type ProjectModulesWithSources,
    computeStaleExportFiles,
    ensureClassExportPreamble,
    extensionForModuleType,
    folderPathFromRelativeName,
    folderPathToSegments,
    listVbaModuleFiles,
    loadProjectModulesWithSources,
    pruneEmptyParentDirs,
    relativeNameForModule,
    sanitizeFileName,
    sanitizeFolderSegment,
    exportProjectModule,
    exportProjectModules,
};
