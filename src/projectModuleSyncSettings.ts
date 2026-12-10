import { resolveProjectModuleSyncFolderPath } from './projectModuleSyncSettingsHelper';
import type { ImportMode, ModuleSyncModeSource } from './moduleSyncPlan';
import {
    normalizeExportMode,
    normalizeFolderLayout,
    normalizeImportMode,
    readProjectSettings,
    resolveProjectSetting,
    settingsPathForProject,
    updateProjectSettings,
    type ExportMode,
    type FolderLayout,
    type ProjectSettingsConfig,
} from './projectSettings';

export const DEFAULT_PROJECT_EXPORT_MODE: ExportMode = 'exportAll';
export const DEFAULT_PROJECT_IMPORT_MODE: ImportMode = 'updateOnly';
export const DEFAULT_PROJECT_FOLDER_LAYOUT: FolderLayout = 'folders';
export const DEFAULT_PROJECT_AUTO_IMPORT_ON_SAVE = false;

export type ProjectModuleSyncFolderSource = 'project' | 'session' | 'missing';
export type ProjectModuleSyncModeSource = ModuleSyncModeSource;

export interface EffectiveProjectModuleSyncSettings {
    folderPath?: string;
    folderPathSource: ProjectModuleSyncFolderSource;
    exportMode: ExportMode;
    exportModeSource: ProjectModuleSyncModeSource;
    importMode: ImportMode;
    importModeSource: ProjectModuleSyncModeSource;
    folderLayout: FolderLayout;
    folderLayoutSource: ProjectModuleSyncModeSource;
    autoImportOnSave: boolean;
    autoImportOnSaveSource: ProjectModuleSyncModeSource;
    settingsPath: string;
}

export interface ProjectModuleSyncSettingsPatch {
    folderPath?: string;
    exportMode?: ExportMode;
    importMode?: ImportMode;
    folderLayout?: FolderLayout;
    autoImportOnSave?: boolean;
}

export async function effectiveProjectModuleSyncSettings(
    projectPath: string,
): Promise<EffectiveProjectModuleSyncSettings> {
    return effectiveProjectModuleSyncSettingsFromConfig(
        projectPath,
        await readProjectSettings(projectPath, { lenient: true }),
    );
}

export function effectiveProjectModuleSyncSettingsFromConfig(
    projectPath: string,
    config: ProjectSettingsConfig,
): EffectiveProjectModuleSyncSettings {
    const exportMode = resolveProjectSetting(config.exportMode, {
        value: DEFAULT_PROJECT_EXPORT_MODE,
        source: 'default',
    });
    const importMode = resolveProjectSetting(config.importMode, {
        value: DEFAULT_PROJECT_IMPORT_MODE,
        source: 'default',
    });
    const folderLayout = resolveProjectSetting(config.folderLayout, {
        value: DEFAULT_PROJECT_FOLDER_LAYOUT,
        source: 'default',
    });
    const autoImportOnSave = resolveProjectSetting(config.autoImportOnSave, {
        value: DEFAULT_PROJECT_AUTO_IMPORT_ON_SAVE,
        source: 'default',
    });
    const exportFolder = config.exportFolder && config.exportFolder.trim() !== ''
        ? config.exportFolder
        : undefined;
    return {
        folderPath: resolveProjectModuleSyncFolderPath(
            projectPath,
            exportFolder
        ),
        folderPathSource: exportFolder ? 'project' : 'missing',
        exportMode: exportMode.value,
        exportModeSource: exportMode.source,
        importMode: importMode.value,
        importModeSource: importMode.source,
        folderLayout: folderLayout.value,
        folderLayoutSource: folderLayout.source,
        autoImportOnSave: autoImportOnSave.value,
        autoImportOnSaveSource: autoImportOnSave.source,
        settingsPath: settingsPathForProject(projectPath),
    };
}

export async function updateProjectModuleSyncSettings(
    projectPath: string,
    patch: ProjectModuleSyncSettingsPatch,
): Promise<EffectiveProjectModuleSyncSettings> {
    const updated = await updateProjectSettings(projectPath, (existing) =>
        projectSettingsWithModuleSyncPatch(existing, patch),
    );
    return effectiveProjectModuleSyncSettingsFromConfig(projectPath, updated);
}

export async function setProjectModuleSyncExportMode(
    projectPath: string,
    exportMode: ExportMode,
): Promise<EffectiveProjectModuleSyncSettings> {
    return updateProjectModuleSyncSettings(projectPath, { exportMode });
}

export async function setProjectModuleSyncAutoImportOnSave(
    projectPath: string,
    autoImportOnSave: boolean,
): Promise<EffectiveProjectModuleSyncSettings> {
    return updateProjectModuleSyncSettings(projectPath, { autoImportOnSave });
}

export function projectSettingsWithModuleSyncPatch(
    existing: ProjectSettingsConfig,
    patch: ProjectModuleSyncSettingsPatch,
): ProjectSettingsConfig {
    return {
        ...existing,
        exportFolder: patch.folderPath ?? existing.exportFolder,
        exportMode: patch.exportMode === undefined
            ? existing.exportMode
            : normalizeExportMode(patch.exportMode),
        importMode: patch.importMode === undefined
            ? existing.importMode
            : normalizeImportMode(patch.importMode),
        folderLayout: patch.folderLayout === undefined
            ? existing.folderLayout
            : normalizeFolderLayout(patch.folderLayout),
        autoImportOnSave: patch.autoImportOnSave === undefined
            ? existing.autoImportOnSave
            : Boolean(patch.autoImportOnSave),
    };
}
