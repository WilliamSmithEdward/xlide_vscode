// Which Office project an exported `.bas`/`.cls`/`.frm` file on disk belongs to.
//
// Each macro-enabled Office file can record an `exportFolder` in its sibling
// `<project>.xlide_settings.json`. Keeping that mapping ready synchronously
// lets every language surface (IntelliSense, hover, signature help,
// diagnostics, navigation, canonical casing) treat exported disk files as
// first-class members of their owning Office project without requiring a .vbp.

import * as path from 'path';
import * as vscode from 'vscode';
import { findMacroContainerFiles, onDidChangeXlideIgnore } from './macroContainerDiscovery';
import { isVb6ProjectPath } from './macroContainerUi';
import { sanitizeFileName } from './moduleExport';
import { effectiveProjectModuleSyncSettings } from './projectModuleSyncSettings';
import { projectIdentityKey } from './projectIdentity';
import type { FolderLayout } from './projectSettings';
import { isPathInside } from './util/fs';

const VBA_MODULE_EXT_RE = /\.(bas|cls|frm)$/i;
const SKIPPED_EXPORT_DIRS = new Set(['.git', '.hg', '.svn', '.vscode', 'node_modules']);

export interface LinkedExportFolderEntry {
	/** Absolute path to the owning Office file (.xlsm, .docm, .pptm, .accdb, etc.). */
	projectPath: string;
	/** Absolute path to the configured exportFolder for that project. */
	exportFolder: string;
	/** Folder layout (`folders` or `flat`). */
	folderLayout: FolderLayout;
	/** Whether saving a linked file automatically imports it back into the Office file. */
	autoImportOnSave: boolean;
}

export interface LinkedExportModuleOwner {
	projectPath: string;
	exportFolder: string;
	moduleName: string;
	relativeName: string;
	folderLayout: FolderLayout;
	autoImportOnSave: boolean;
}

export type LinkedExportResolution =
	| { kind: 'owner'; owner: LinkedExportModuleOwner }
	| { kind: 'ambiguous'; projectPaths: string[] }
	| { kind: 'none' };

/**
 * Pure resolution of a `.bas`/`.cls`/`.frm` file path against known
 * project export-folder entries. Prefers the most specific (deepest)
 * exportFolder when folders are nested; reports ambiguity when multiple
 * Office projects share the same exportFolder.
 */
export function resolveLinkedExportModule(
	fsPath: string,
	entries: readonly LinkedExportFolderEntry[],
): LinkedExportResolution {
	if (!VBA_MODULE_EXT_RE.test(fsPath) || entries.length === 0) {
		return { kind: 'none' };
	}
	const resolvedFile = path.resolve(fsPath);
	const matches: Array<{ entry: LinkedExportFolderEntry; relativeName: string; depth: number }> = [];

	for (const entry of entries) {
		const resolvedFolder = path.resolve(entry.exportFolder);
		if (resolvedFile === resolvedFolder || !isPathInside(resolvedFolder, resolvedFile)) {
			continue;
		}
		const relativeName = path.relative(resolvedFolder, resolvedFile).replace(/\\/g, '/');
		if (!relativeName || relativeName.startsWith('..')) {
			continue;
		}
		const segments = relativeName.split('/');
		if (entry.folderLayout === 'flat' && segments.length > 1) {
			continue;
		}
		if (segments.slice(0, -1).some((segment) => SKIPPED_EXPORT_DIRS.has(segment.toLowerCase()))) {
			continue;
		}
		matches.push({
			entry,
			relativeName,
			depth: resolvedFolder.split(/[\\/]/).filter(Boolean).length,
		});
	}

	if (matches.length === 0) {
		return { kind: 'none' };
	}

	const maxDepth = Math.max(...matches.map((candidate) => candidate.depth));
	const deepest = matches.filter((candidate) => candidate.depth === maxDepth);
	if (deepest.length > 1) {
		const distinctProjects = [...new Set(deepest.map((candidate) => candidate.entry.projectPath))];
		if (distinctProjects.length > 1) {
			return { kind: 'ambiguous', projectPaths: distinctProjects };
		}
	}

	const chosen = deepest[0];
	const ext = path.extname(chosen.relativeName);
	const base = path.basename(chosen.relativeName, ext);
	const moduleName = sanitizeFileName(base) || base;
	return {
		kind: 'owner',
		owner: {
			projectPath: chosen.entry.projectPath,
			exportFolder: chosen.entry.exportFolder,
			moduleName,
			relativeName: chosen.relativeName,
			folderLayout: chosen.entry.folderLayout,
			autoImportOnSave: chosen.entry.autoImportOnSave,
		},
	};
}

let linkedEntries: LinkedExportFolderEntry[] = [];
let loading: Promise<void> | undefined;
let loader: (() => Promise<void>) | undefined;
const changeEmitter = new vscode.EventEmitter<void>();

/** Fires after the linked export folder map is rebuilt. */
export const onDidChangeLinkedExportFolders: vscode.Event<void> = changeEmitter.event;

/** The Office project that owns an exported file on disk, or undefined if none or ambiguous. */
export function linkedExportModuleOwnerOf(fsPath: string): LinkedExportModuleOwner | undefined {
	const result = resolveLinkedExportModule(fsPath, linkedEntries);
	return result.kind === 'owner' ? result.owner : undefined;
}

/** Full resolution result, including ambiguity when multiple projects share an exportFolder. */
export function linkedExportResolutionOf(fsPath: string): LinkedExportResolution {
	return resolveLinkedExportModule(fsPath, linkedEntries);
}

/** The linked export folder entry for a given Office project, if configured. */
export function linkedExportEntryForProject(projectPath: string): LinkedExportFolderEntry | undefined {
	const wanted = projectIdentityKey(projectPath);
	return linkedEntries.find((entry) => projectIdentityKey(entry.projectPath) === wanted);
}

/** Refreshes the linked export folder map from workspace project settings. */
export function refreshLinkedExportFolders(): Promise<void> {
	return loader ? loader() : Promise.resolve();
}

/** Test hook: install linked export folder entries directly. */
export function setLinkedExportFoldersForTests(entries: readonly LinkedExportFolderEntry[]): void {
	linkedEntries = [...entries];
	changeEmitter.fire();
}

/**
 * Wires workspace discovery: reads `<project>.xlide_settings.json` for each
 * discovered Office macro container and reloads whenever a settings sidecar
 * or `.xlideignore` changes.
 */
export function registerLinkedExportFolderLocator(
	context: vscode.ExtensionContext,
	log?: (line: string) => void,
): void {
	let reloadRequested = false;
	loader = async (): Promise<void> => {
		if (loading) {
			reloadRequested = true;
			await loading;
			if (reloadRequested && !loading) {
				return loader!();
			}
			return;
		}
		const runOnce = async (): Promise<void> => {
			const uris = (await findMacroContainerFiles()).filter((uri) => !isVb6ProjectPath(uri.fsPath));
			const next: LinkedExportFolderEntry[] = [];
			for (const uri of uris) {
				try {
					const settings = await effectiveProjectModuleSyncSettings(uri.fsPath);
					if (settings.folderPath) {
						next.push({
							projectPath: uri.fsPath,
							exportFolder: settings.folderPath,
							folderLayout: settings.folderLayout,
							autoImportOnSave: settings.autoImportOnSave,
						});
					}
				} catch (err) {
					log?.(`[linkedExport] ${uri.fsPath}: ${err instanceof Error ? err.message : String(err)}`);
				}
			}
			linkedEntries = next;
			changeEmitter.fire();
		};
		const load = (async () => {
			do {
				reloadRequested = false;
				await runOnce();
			} while (reloadRequested);
		})().finally(() => {
			if (loading === load) {
				loading = undefined;
			}
		});
		loading = load;
		return load;
	};

	const watcher = vscode.workspace.createFileSystemWatcher('**/*.xlide_settings.json');
	const reload = (): void => {
		void loader?.().catch((err) => {
			log?.(`[linkedExport] reload failed: ${err instanceof Error ? err.message : String(err)}`);
		});
	};
	context.subscriptions.push(
		watcher,
		watcher.onDidCreate(reload),
		watcher.onDidChange(reload),
		watcher.onDidDelete(reload),
		onDidChangeXlideIgnore(reload),
	);
	reload();
}
