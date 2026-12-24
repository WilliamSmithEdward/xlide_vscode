// Reverse-workflow sync for exported `.bas`/`.cls`/`.frm` files on disk.
//
// When a file sits inside an Office project's configured `exportFolder`,
// XLIDE already resolves its IntelliSense, hover, diagnostics, and navigation
// against the owning Office project via `linkedExportFolderLocator`. This
// module adds the write-back half:
//   - a status bar indicator/toggle for `autoImportOnSave`
//   - `xlide.toggleAutoImportOnSave` to flip write-back on/off per project
//   - `xlide.importCurrentFileToProject` for one-click manual import of the
//     active disk file
//   - opt-in auto-import on explicit Ctrl+S (`onDidSaveTextDocument`) with
//     external-drift detection so workbook edits made outside the disk file
//     are never silently clobbered.

import * as path from 'path';
import * as vscode from 'vscode';
import {
	linkedExportModuleOwnerOf,
	linkedExportResolutionOf,
	onDidChangeLinkedExportFolders,
	refreshLinkedExportFolders,
	type LinkedExportModuleOwner,
} from './linkedExportFolderLocator';
import { isPathXlideIgnored } from './macroContainerDiscovery';
import { folderPathFromRelativeName } from './moduleExport';
import { importSingleModuleFile } from './moduleImport';
import { setProjectModuleSyncAutoImportOnSave } from './projectModuleSyncSettings';
import { moduleIdentityKey, projectIdentityKey } from './projectIdentity';
import { errorMessage } from './util/errors';
import { evictOldest } from './util/boundedMap';
import { readFolderAnnotation } from './vba/folderAnnotation';

const MAX_DRIFT_BASELINES = 128;
import { normalizeEol } from './vbaSourceScan';
import { registerXlideCommand } from './xlideCommandRegistration';
import { outputLogger, statusMessage, type CommandDeps } from './commands/shared';
import { uiT } from './uiI18n';
import './uiI18nCommandsCatalog';

/**
 * Tracks the last-known Office-project source for each linked module so
 * auto-import on save can detect when the Office file changed externally
 * (in Excel/VBE or `xlide-vba:`) since the file was opened or last synced.
 */
export class LinkedExportDriftTracker {
	private readonly _baselines = new Map<string, string>();

	private _key(projectPath: string, moduleName: string): string {
		return `${projectIdentityKey(projectPath)}::${moduleIdentityKey(moduleName)}`;
	}

	hasBaseline(projectPath: string, moduleName: string): boolean {
		return this._baselines.has(this._key(projectPath, moduleName));
	}

	recordBaseline(projectPath: string, moduleName: string, liveSource: string): void {
		const key = this._key(projectPath, moduleName);
		this._baselines.delete(key);
		this._baselines.set(key, normalizeEol(liveSource));
		evictOldest(this._baselines, MAX_DRIFT_BASELINES);
	}

	clearBaseline(projectPath: string, moduleName: string): void {
		this._baselines.delete(this._key(projectPath, moduleName));
	}

	clearAll(): void {
		this._baselines.clear();
	}

	/**
	 * True when we previously observed a baseline for this module, the live
	 * Office project source no longer matches that baseline, AND the live
	 * source also differs from the disk source being saved.
	 */
	hasExternalDrift(
		projectPath: string,
		moduleName: string,
		currentLiveSource: string,
		incomingDiskSource: string,
	): boolean {
		const baseline = this._baselines.get(this._key(projectPath, moduleName));
		if (baseline === undefined) {
			return false;
		}
		const normalizedLive = normalizeEol(currentLiveSource);
		if (normalizedLive === baseline) {
			return false;
		}
		return normalizedLive !== normalizeEol(incomingDiskSource);
	}
}

export function registerLinkedExportSync(deps: CommandDeps): vscode.Disposable[] {
	const { bridge, out } = deps;
	const log = outputLogger(out);
	const drift = new LinkedExportDriftTracker();

	const statusBar = vscode.window.createStatusBarItem(vscode.StatusBarAlignment.Left, 99);
	statusBar.command = 'xlide.toggleAutoImportOnSave';

	const renderStatusBar = (editor: vscode.TextEditor | undefined = vscode.window.activeTextEditor): void => {
		if (!editor || editor.document.uri.scheme !== 'file') {
			statusBar.hide();
			return;
		}
		const resolution = linkedExportResolutionOf(editor.document.uri.fsPath);
		if (resolution.kind === 'none') {
			statusBar.hide();
			return;
		}
		if (resolution.kind === 'ambiguous') {
			statusBar.text = uiT('ui.commands.linkedSync.statusBarAmbiguousText');
			statusBar.tooltip = uiT('ui.commands.linkedSync.statusBarAmbiguousTooltip', {
				projects: resolution.projectPaths.map((p) => path.basename(p)).join(', '),
			});
			statusBar.show();
			return;
		}
		const { owner } = resolution;
		const projectName = path.basename(owner.projectPath);
		if (owner.autoImportOnSave) {
			statusBar.text = uiT('ui.commands.linkedSync.statusBarAutoImportOnText', { projectName });
			statusBar.tooltip = uiT('ui.commands.linkedSync.statusBarAutoImportOnTooltip', {
				moduleName: owner.moduleName,
				projectPath: owner.projectPath,
			});
		} else {
			statusBar.text = uiT('ui.commands.linkedSync.statusBarAutoImportOffText', { projectName });
			statusBar.tooltip = uiT('ui.commands.linkedSync.statusBarAutoImportOffTooltip', {
				projectPath: owner.projectPath,
			});
		}
		statusBar.show();
	};

	const suppressedSavePaths = new Set<string>();
	const saveQueues = new Map<string, Promise<void>>();

	const seedBaseline = async (document: vscode.TextDocument): Promise<void> => {
		if (document.uri.scheme !== 'file') {
			return;
		}
		const owner = linkedExportModuleOwnerOf(document.uri.fsPath);
		if (!owner || drift.hasBaseline(owner.projectPath, owner.moduleName)) {
			return;
		}
		try {
			const read = await bridge.call<{ source: string }>('readModule', {
				path: owner.projectPath,
				module: owner.moduleName,
				full: true,
			});
			if (!drift.hasBaseline(owner.projectPath, owner.moduleName)) {
				drift.recordBaseline(owner.projectPath, owner.moduleName, read.source);
			}
		} catch {
			// New module not yet in project, or project not currently accessible.
		}
	};

	const runSingleImport = async (
		owner: LinkedExportModuleOwner,
		sourcePath: string,
		command: string,
		adjustFolderAnnotations: boolean,
	): Promise<void> => {
		await bridge.call('ensureProjectAccess', { path: owner.projectPath });
		const result = await importSingleModuleFile(deps, {
			projectPath: owner.projectPath,
			folderPath: owner.exportFolder,
			sourcePath,
			relativeName: owner.relativeName,
			moduleName: owner.moduleName,
			adjustFolderAnnotations,
			command,
			log,
		});
		if (result.writtenSource !== undefined) {
			drift.recordBaseline(owner.projectPath, result.moduleName, result.writtenSource);
		}
		const projectName = path.basename(owner.projectPath);
		if (result.status === 'imported') {
			statusMessage(
				result.created
					? uiT('ui.commands.linkedSync.createdModuleStatus', { moduleName: result.moduleName, projectName })
					: uiT('ui.commands.linkedSync.importedModuleStatus', { moduleName: result.moduleName, projectName }),
			);
		} else if (result.status === 'skipped') {
			statusMessage(
				uiT('ui.commands.linkedSync.skippedModuleStatus', {
					moduleName: result.moduleName,
					reason: result.reason ?? uiT('ui.commands.linkedSync.unsupportedReason'),
				}),
			);
		} else if (command === 'xlide.importCurrentFileToProject') {
			statusMessage(
				uiT('ui.commands.linkedSync.alreadyUpToDateStatus', {
					moduleName: result.moduleName,
					projectName,
				}),
			);
		}
	};

	const handleDocumentSave = async (document: vscode.TextDocument): Promise<void> => {
		if (document.uri.scheme !== 'file') {
			return;
		}
		const saveKey = projectIdentityKey(document.uri.fsPath);
		if (suppressedSavePaths.has(saveKey)) {
			return;
		}
		const owner = linkedExportModuleOwnerOf(document.uri.fsPath);
		if (!owner || !owner.autoImportOnSave) {
			return;
		}
		const prev = saveQueues.get(saveKey) ?? Promise.resolve();
		const run = prev.then(async () => {
			if (suppressedSavePaths.has(saveKey)) {
				return;
			}
			if (await isPathXlideIgnored(document.uri.fsPath) || await isPathXlideIgnored(owner.projectPath)) {
				log(`[linkedImport] Skipping auto-import for ignored path: ${document.uri.fsPath}`);
				return;
			}
			const diskSource = document.getText();
			let liveSource: string | undefined;
			try {
				const live = await bridge.call<{ source: string }>('readModule', {
					path: owner.projectPath,
					module: owner.moduleName,
					full: true,
				});
				liveSource = live.source;
			} catch {
				// Module may be brand new in the export folder; proceed to create/import.
			}
			try {
				if (liveSource !== undefined && drift.hasExternalDrift(owner.projectPath, owner.moduleName, liveSource, diskSource)) {
					const projectName = path.basename(owner.projectPath);
					const overwriteBtn = uiT('ui.commands.linkedSync.overwriteOfficeFileButton');
					const openPreviewBtn = uiT('ui.commands.linkedSync.openImportPreviewButton');
					const choice = await vscode.window.showWarningMessage(
						uiT('ui.commands.linkedSync.externalDriftPrompt', {
							moduleName: owner.moduleName,
							projectName,
						}),
						overwriteBtn,
						openPreviewBtn,
					);
					if (choice === overwriteBtn) {
						await runSingleImport(owner, document.uri.fsPath, 'xlide.autoImportOnSave', false);
					} else if (choice === openPreviewBtn) {
						await vscode.commands.executeCommand('xlide.importModulesFromFolder', { filePath: owner.projectPath });
					}
					return;
				}
				await runSingleImport(owner, document.uri.fsPath, 'xlide.autoImportOnSave', false);
			} catch (err) {
				const msg = errorMessage(err);
				log(`[linkedImport] Auto-import failed for ${owner.moduleName}: ${msg}`);
				vscode.window.showWarningMessage(
					uiT('ui.commands.linkedSync.autoImportFailed', { moduleName: owner.moduleName, error: msg }),
				);
			}
		});
		const settled = run.catch(() => undefined);
		saveQueues.set(saveKey, settled);
		try {
			await run;
		} finally {
			if (saveQueues.get(saveKey) === settled) {
				saveQueues.delete(saveKey);
			}
		}
	};

	// Seed baselines for already-open linked files and render initial status bar.
	for (const doc of vscode.workspace.textDocuments) {
		void seedBaseline(doc);
	}
	renderStatusBar();

	return [
		statusBar,
		vscode.window.onDidChangeActiveTextEditor((editor) => renderStatusBar(editor)),
		onDidChangeLinkedExportFolders(() => {
			renderStatusBar();
			for (const doc of vscode.workspace.textDocuments) {
				void seedBaseline(doc);
			}
		}),
		vscode.workspace.onDidOpenTextDocument((doc) => { void seedBaseline(doc); }),
		vscode.workspace.onDidCloseTextDocument((doc) => {
			if (doc.uri.scheme !== 'file') {
				return;
			}
			const owner = linkedExportModuleOwnerOf(doc.uri.fsPath);
			if (owner) {
				drift.clearBaseline(owner.projectPath, owner.moduleName);
			}
		}),
		vscode.workspace.onDidSaveTextDocument((doc) => { void handleDocumentSave(doc); }),
		new vscode.Disposable(() => drift.clearAll()),

		registerXlideCommand('xlide.toggleAutoImportOnSave', async () => {
			const editor = vscode.window.activeTextEditor;
			if (!editor || editor.document.uri.scheme !== 'file') {
				vscode.window.showInformationMessage(uiT('ui.commands.linkedSync.openExportedFileToToggle'));
				return;
			}
			const resolution = linkedExportResolutionOf(editor.document.uri.fsPath);
			if (resolution.kind === 'ambiguous') {
				vscode.window.showWarningMessage(
					uiT('ui.commands.linkedSync.ambiguousFolderForToggle', {
						projects: resolution.projectPaths.map((p) => path.basename(p)).join(', '),
					}),
				);
				return;
			}
			if (resolution.kind === 'none') {
				vscode.window.showInformationMessage(uiT('ui.commands.linkedSync.notInExportFolder'));
				return;
			}
			const { owner } = resolution;
			const next = !owner.autoImportOnSave;
			await setProjectModuleSyncAutoImportOnSave(owner.projectPath, next);
			await refreshLinkedExportFolders();
			renderStatusBar();
			const projectName = path.basename(owner.projectPath);
			statusMessage(
				next
					? uiT('ui.commands.linkedSync.autoImportEnabledStatus', { projectName })
					: uiT('ui.commands.linkedSync.autoImportDisabledStatus', { projectName }),
			);
		}, { get errorPrefix() { return uiT('ui.commands.linkedSync.toggleErrorPrefix'); }, logTag: 'linkedImport', log }),

		registerXlideCommand('xlide.importCurrentFileToProject', async () => {
			const editor = vscode.window.activeTextEditor;
			if (!editor || editor.document.uri.scheme !== 'file') {
				vscode.window.showWarningMessage(uiT('ui.commands.linkedSync.openExportedFileToImport'));
				return;
			}
			if (editor.document.isDirty) {
				const saveKey = projectIdentityKey(editor.document.uri.fsPath);
				suppressedSavePaths.add(saveKey);
				let saved: boolean;
				try {
					saved = await editor.document.save();
				} finally {
					suppressedSavePaths.delete(saveKey);
				}
				if (!saved) {
					vscode.window.showWarningMessage(uiT('ui.commands.linkedSync.saveBeforeImport'));
					return;
				}
			}
			const resolution = linkedExportResolutionOf(editor.document.uri.fsPath);
			if (resolution.kind === 'ambiguous') {
				vscode.window.showWarningMessage(
					uiT('ui.commands.linkedSync.ambiguousFolderForImport', {
						projects: resolution.projectPaths.map((p) => path.basename(p)).join(', '),
					}),
				);
				return;
			}
			if (resolution.kind === 'none') {
				vscode.window.showWarningMessage(uiT('ui.commands.linkedSync.notInExportFolder'));
				return;
			}
			const { owner } = resolution;
			if (await isPathXlideIgnored(editor.document.uri.fsPath) || await isPathXlideIgnored(owner.projectPath)) {
				vscode.window.showWarningMessage(uiT('ui.commands.linkedSync.excludedByIgnore'));
				return;
			}
			let adjustFolderAnnotations = false;
			if (owner.folderLayout === 'folders') {
				const diskFolder = folderPathFromRelativeName(owner.relativeName);
				const annotatedFolder = readFolderAnnotation(editor.document.getText()).folder;
				if ((diskFolder ?? '') !== (annotatedFolder ?? '')) {
					const adjustBtn = uiT('ui.commands.moduleSync.adjustFolderButton');
					const keepBtn = uiT('ui.commands.moduleSync.keepAsIsButton');
					const choice = await vscode.window.showInformationMessage(
						uiT('ui.commands.linkedSync.folderMismatchPrompt', {
							relativeName: owner.relativeName,
							diskFolder: diskFolder ?? uiT('ui.commands.linkedSync.rootFolderLabel'),
							annotatedFolder: annotatedFolder ?? uiT('ui.commands.linkedSync.noFolderAnnotationLabel'),
						}),
						adjustBtn,
						keepBtn,
					);
					adjustFolderAnnotations = choice === adjustBtn;
				}
			}
			await runSingleImport(owner, editor.document.uri.fsPath, 'xlide.importCurrentFileToProject', adjustFolderAnnotations);
		}, { get errorPrefix() { return uiT('ui.commands.linkedSync.importCurrentFileErrorPrefix'); }, logTag: 'linkedImport', log }),
	];
}
