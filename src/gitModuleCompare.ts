// Compare a module, or a whole project, with what git committed.
//
// A workbook is one binary blob to git, so the Source Control view can only
// say that it changed. XLIDE parses the committed bytes the same way it
// parses the file on disk, so a module can be diffed against HEAD or any
// earlier commit without exporting anything, in the same diff editor the
// agent review uses. A VB6 project keeps its modules as files, so those read
// straight from the commit.
//
// Everything git-specific is in gitFileHistory.ts; this layer is the
// commands, the picker and the read-only document the diff's left side reads.

import * as vscode from 'vscode';
import * as path from 'node:path';
import type { ProjectEngine } from './projectEngine';
import type { XlideNode } from './projectExplorer';
import { registerXlideCommand } from './xlideCommandRegistration';
import { XLIDE_SCHEME, decodeModuleUri, encodeModuleUri } from './xlideFileSystem';
import { errorMessage } from './util/errors';
import { evictOldest } from './util/boundedMap';
import { resolveProjectPath, statusMessage } from './commands/shared';
import { isVb6ProjectPath } from './macroContainerUi';
import { readModulesFromBuffer, type ModuleEntry } from './vba/projectService';
import { decodeCodePage } from './vba/codePages';
import { attributeValue } from './vba/moduleSource';
import { vb6CodePage } from './vba/vb6/vb6Project';
import { parseVbpManifest } from './vba/vb6/vbpProject';
import {
	GitUnavailableError,
	gitFileAtRevision,
	gitFileHistory,
	gitFileIsTracked,
	gitFileRef,
	gitRevisionLabel,
	gitRunner,
	isSafeGitRevision,
	type GitCommit,
	type GitFileRef,
	type GitRunner,
} from './gitFileHistory';
import { unifiedDiff } from './util/lineDiff';
import { uiT } from './uiI18n';
import './uiI18nCommandsCatalog';

export const XLIDE_GIT_SCHEME = 'xlide-vba-git';

/** A module's name and the code the editor shows for it, at one revision. */
export interface ModuleSnapshot {
	name: string;
	source: string;
	/** The module's own file, for the containers whose modules are files. */
	filePath?: string;
}

export type ModuleChangeKind = 'modified' | 'added' | 'removed';

export interface ModuleChange {
	name: string;
	kind: ModuleChangeKind;
}

export interface GitModuleCompareDeps {
	git: GitRunner;
	/** Every module the project has on disk now, as the editor would show it. */
	currentModules(projectPath: string): Promise<ModuleSnapshot[]>;
	/** Every module the project had at a revision, or undefined when the project was not in it. */
	modulesAtRevision(projectPath: string, ref: GitFileRef, revision: string): Promise<ModuleSnapshot[] | undefined>;
}

/** Modules as git holds them, keyed by lowercased name. */
type Snapshots = Map<string, ModuleSnapshot>;

const committedSources = new Map<string, string>();
let versionCounter = 0;

/** Serves the committed module text the diff view's left side reads. */
export function registerGitCompareContentProvider(): vscode.Disposable {
	return vscode.workspace.registerTextDocumentContentProvider(XLIDE_GIT_SCHEME, {
		provideTextDocumentContent(uri: vscode.Uri): string {
			return committedSources.get(uri.toString()) ?? '';
		},
	});
}

/** The deps the extension uses: the user's git, and the engine's module reads. */
export function gitModuleCompareDeps(bridge: ProjectEngine): GitModuleCompareDeps {
	return {
		get git() {
			return gitRunner(configuredGitPath());
		},
		async currentModules(projectPath) {
			const modules = await bridge.call<ModuleEntry[]>('readModules', {
				path: projectPath,
				...(isVb6ProjectPath(projectPath) ? { full: true } : {}),
			});
			return modules
				.filter((module) => module.source !== undefined)
				.map((module) => ({ name: module.name, source: module.source ?? '', filePath: module.filePath }));
		},
		async modulesAtRevision(projectPath, ref, revision) {
			if (isVb6ProjectPath(projectPath)) {
				// Read the committed .vbp manifest at `revision` so removed
				// modules and pre-project commits are reported accurately.
				const vbpBytes = await gitFileAtRevision(ref, revision, this.git);
				if (!vbpBytes) {
					return undefined;
				}
				const decodeVb6 = (bytes: Buffer): string =>
					bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf
						? bytes.subarray(3).toString('utf8')
						: decodeCodePage(bytes, vb6CodePage());
				const manifest = parseVbpManifest(decodeVb6(vbpBytes));
				const projectDir = path.dirname(path.resolve(projectPath));
				const refDir = path.posix.dirname(ref.relativePath);
				const out: ModuleSnapshot[] = [];
				for (const modRef of manifest.modules) {
					if (modRef.kind === 'relateddoc') {
						continue;
					}
					const relPosix = path.posix.normalize(
						refDir === '.'
							? modRef.file.replace(/\\/g, '/')
							: path.posix.join(refDir, modRef.file.replace(/\\/g, '/')),
					);
					if (relPosix.startsWith('../') || relPosix === '..') {
						continue;
					}
					const bytes = await gitFileAtRevision({ root: ref.root, relativePath: relPosix }, revision, this.git);
					if (!bytes) {
						continue;
					}
					const source = decodeVb6(bytes);
					const filePath = path.resolve(projectDir, modRef.file.replace(/\\/g, path.sep));
					const fallbackName = modRef.name ?? path.basename(filePath).replace(/\.[^.]+$/, '');
					const name = attributeValue(source, 'VB_Name') || fallbackName;
					out.push({ name, source, filePath });
				}
				return out;
			}
			const bytes = await gitFileAtRevision(ref, revision, this.git);
			if (!bytes) {
				return undefined;
			}
			return readModulesFromBuffer(bytes, false, projectPath)
				.filter((module) => module.source !== undefined)
				.map((module) => ({ name: module.name, source: module.source ?? '' }));
		},
	};
}

/** The git executable the user's git extension is configured with, or `git`. */
function configuredGitPath(): string {
	const configured = vscode.workspace.getConfiguration('git').get<string | string[] | null>('path');
	if (typeof configured === 'string' && configured.trim()) {
		return configured.trim();
	}
	if (Array.isArray(configured)) {
		const first = configured.find((entry) => typeof entry === 'string' && entry.trim());
		if (first) {
			return first.trim();
		}
	}
	return 'git';
}

export function registerGitCompareCommands(
	bridge: ProjectEngine,
	deps: GitModuleCompareDeps = gitModuleCompareDeps(bridge),
): vscode.Disposable[] {
	return [
		registerGitCompareContentProvider(),
		registerXlideCommand('xlide.compareModuleWithHead', async (node?: Partial<XlideNode>) => {
			const target = moduleTarget(node);
			if (!target) {
				return;
			}
			await compareModule(deps, target.projectPath, target.moduleName, 'HEAD');
		}),
		registerXlideCommand('xlide.compareModuleWithRevision', async (node?: Partial<XlideNode>) => {
			const target = moduleTarget(node);
			if (!target) {
				return;
			}
			const commit = await pickCommit(deps, target.projectPath);
			if (commit) {
				await compareModule(deps, target.projectPath, target.moduleName, commit.hash, commit);
			}
		}),
		registerXlideCommand('xlide.compareProjectWithHead', async (node?: Partial<XlideNode>) => {
			const projectPath = projectTarget(node);
			if (!projectPath) {
				return;
			}
			await compareProject(deps, projectPath, 'HEAD');
		}),
		registerXlideCommand('xlide.restoreModuleFromHead', async (node?: Partial<XlideNode>, options: RestoreModuleOptions = {}) => {
			const target = moduleTarget(node);
			if (!target) {
				return;
			}
			await restoreModule(deps, target.projectPath, target.moduleName, options);
		}),
		registerXlideCommand('xlide.moduleHistory', async (node?: Partial<XlideNode>, options: ModuleHistoryOptions = {}) => {
			const target = moduleTarget(node);
			if (!target) {
				return;
			}
			await moduleHistory(deps, target.projectPath, target.moduleName, options);
		}),
	];
}

// ---------------------------------------------------------------- history

export interface ModuleHistoryOptions {
	/** Open the diff of this commit (hash or prefix) without the picker; the integration suite has no one to pick. */
	commit?: string;
	/** How many of the file's commits to look through, newest first. */
	limit?: number;
}

export type ModuleHistoryKind = 'modified' | 'added' | 'removed';

/** One commit in which the module's text differed from the commit before it. */
export interface ModuleHistoryEntry {
	commit: GitCommit;
	kind: ModuleHistoryKind;
	/** The module in this commit; undefined when the commit removed it. */
	source: string | undefined;
	/** The module as it was before this commit; undefined when the commit added it. */
	previous: string | undefined;
	/** The commit the previous text comes from; undefined when this is the oldest commit looked at. */
	previousCommit: GitCommit | undefined;
}

const DEFAULT_HISTORY_LIMIT = 50;

/**
 * The commits that changed one module, out of the commits that touched the
 * file. `git log` can only say the file changed; this reads the module out
 * of every commit in the window and keeps the ones where its text moved.
 * Commits are compared each with the one before it in the file's history,
 * so a commit's entry is what that commit did to the module.
 */
export async function moduleHistoryEntries(
	deps: GitModuleCompareDeps,
	projectPath: string,
	ref: GitFileRef,
	moduleName: string,
	commits: readonly GitCommit[],
	options: {
		/** True when `commits` is the file's whole history, so its oldest commit is where the module first appeared. */
		windowComplete: boolean;
		progress?: (done: number, total: number, commit: GitCommit) => void;
		isCancelled?: () => boolean;
	},
): Promise<ModuleHistoryEntry[]> {
	const wanted = moduleName.toLowerCase();
	// Oldest first, so each commit's predecessor is already in hand.
	const ordered = [...commits].reverse();
	const texts: Array<string | undefined> = [];
	for (const [index, commit] of ordered.entries()) {
		if (options.isCancelled?.()) {
			return [];
		}
		options.progress?.(index + 1, ordered.length, commit);
		const modules = await snapshotsAt(deps, projectPath, ref, commit.hash);
		texts.push(modules?.get(wanted)?.source);
	}
	const entries: ModuleHistoryEntry[] = [];
	for (let i = 0; i < ordered.length; i++) {
		const source = texts[i];
		const previous = i > 0 ? texts[i - 1] : undefined;
		if (i === 0) {
			// The oldest commit read. When the window holds the whole history
			// it is where the module first appeared; when the window is cut
			// short, nothing older was read and the commit can say nothing.
			if (options.windowComplete && source !== undefined) {
				entries.push({ commit: ordered[i], kind: 'added', source, previous: undefined, previousCommit: undefined });
			}
			continue;
		}
		if (source === undefined && previous === undefined) {
			continue;
		}
		if (source === undefined) {
			entries.push({ commit: ordered[i], kind: 'removed', source, previous, previousCommit: ordered[i - 1] });
		} else if (previous === undefined) {
			entries.push({ commit: ordered[i], kind: 'added', source, previous, previousCommit: ordered[i - 1] });
		} else if (normalize(source) !== normalize(previous)) {
			entries.push({ commit: ordered[i], kind: 'modified', source, previous, previousCommit: ordered[i - 1] });
		}
	}
	return entries.reverse();
}

/**
 * The committed modules of a revision, read once per commit and kept for
 * the next question. A commit's content never changes, so an entry is valid
 * for as long as it is kept.
 */
const snapshotCache = new Map<string, Snapshots | undefined>();
const SNAPSHOT_CACHE_CAP = 64;

export function resetGitSnapshotCacheForTests(): void {
	snapshotCache.clear();
}

async function snapshotsAt(
	deps: GitModuleCompareDeps,
	projectPath: string,
	ref: GitFileRef,
	hash: string,
): Promise<Snapshots | undefined> {
	const key = `${ref.root}\u0000${ref.relativePath}\u0000${hash}`;
	if (snapshotCache.has(key)) {
		const hit = snapshotCache.get(key);
		snapshotCache.delete(key);
		snapshotCache.set(key, hit);
		return hit;
	}
	const modules = snapshotsByName(await deps.modulesAtRevision(projectPath, ref, hash));
	snapshotCache.set(key, modules);
	evictOldest(snapshotCache, SNAPSHOT_CACHE_CAP);
	return modules;
}

function changeKindLabel(kind: ModuleChangeKind | ModuleHistoryKind): string {
	switch (kind) {
		case 'modified':
			return uiT('ui.commands.git.kindModified');
		case 'added':
			return uiT('ui.commands.git.kindAdded');
		case 'removed':
			return uiT('ui.commands.git.kindRemoved');
	}
}

/** Lists the commits that changed the module and opens the diff of the one picked. */
export async function moduleHistory(
	deps: GitModuleCompareDeps,
	projectPath: string,
	moduleName: string,
	options: ModuleHistoryOptions = {},
): Promise<void> {
	const ref = await trackedRef(deps, projectPath);
	if (!ref) {
		return;
	}
	const name = path.basename(projectPath);
	const limit = options.limit ?? DEFAULT_HISTORY_LIMIT;
	const commits = await gitFileHistory(ref, deps.git, limit);
	if (commits.length === 0) {
		void vscode.window.showInformationMessage(uiT('ui.commands.git.noCommits', { name }));
		return;
	}
	let entries: ModuleHistoryEntry[];
	try {
		entries = await vscode.window.withProgress(
			{
				location: vscode.ProgressLocation.Notification,
				title: uiT('ui.commands.git.readingModuleHistoryProgress', {
					moduleName,
					count: commits.length,
					name,
				}),
				cancellable: true,
			},
			(progress, token) => moduleHistoryEntries(deps, projectPath, ref, moduleName, commits, {
				windowComplete: commits.length < limit,
				progress: (done, total, commit) => progress.report({ message: `${commit.shortHash} (${done}/${total})`, increment: 100 / total }),
				isCancelled: () => token.isCancellationRequested,
			}),
		);
	} catch (err) {
		void vscode.window.showErrorMessage(
			uiT('ui.commands.git.readHistoryFailed', { moduleName, error: errorMessage(err) }),
		);
		return;
	}
	if (entries.length === 0) {
		void vscode.window.showInformationMessage(
			commits.length === 1
				? uiT('ui.commands.git.unchangedInLastCommit', { moduleName, name })
				: uiT('ui.commands.git.unchangedInLastCommits', { moduleName, count: commits.length, name }),
		);
		return;
	}
	let picked: ModuleHistoryEntry | undefined;
	if (options.commit) {
		const prefix = options.commit.toLowerCase();
		picked = entries.find((entry) => entry.commit.hash.toLowerCase().startsWith(prefix));
		if (!picked) {
			void vscode.window.showInformationMessage(
				uiT('ui.commands.git.commitDidNotChangeModule', { commit: options.commit, moduleName }),
			);
			return;
		}
	} else {
		const icons: Record<ModuleHistoryKind, string> = {
			modified: '$(diff-modified)',
			added: '$(diff-added)',
			removed: '$(diff-removed)',
		};
		const item = await vscode.window.showQuickPick(
			entries.map((entry) => ({
				label: `${icons[entry.kind]} ${entry.commit.shortHash}  ${entry.commit.subject}`,
				description: `${entry.commit.author}, ${entry.commit.date}`,
				detail: changeKindLabel(entry.kind),
				entry,
			})),
			{
				title: entries.length === 1
					? uiT('ui.commands.git.historyPickerTitleOne', {
						moduleName,
						totalCommits: commits.length,
						name,
					})
					: uiT('ui.commands.git.historyPickerTitleMany', {
						moduleName,
						changedCount: entries.length,
						totalCommits: commits.length,
						name,
					}),
				placeHolder: uiT('ui.commands.git.historyPickerPlaceholder'),
			},
		);
		picked = item?.entry;
	}
	if (!picked) {
		return;
	}
	await openHistoryDiff(projectPath, moduleName, picked);
}

/** Two committed versions of a module side by side: before the commit, and in it. */
async function openHistoryDiff(projectPath: string, moduleName: string, entry: ModuleHistoryEntry): Promise<void> {
	const livePath = encodeModuleUri(projectPath, moduleName).path;
	versionCounter += 1;
	const leftQueryLabel = entry.previousCommit ? entry.previousCommit.shortHash : 'before';
	const leftLabel = entry.previousCommit
		? entry.previousCommit.shortHash
		: uiT('ui.commands.git.beforeInitialCommitLabel');
	const rightLabel = entry.commit.shortHash;
	const leftUri = committedSourceUri(livePath, `rev=${leftQueryLabel}`, entry.previous ?? '');
	const rightUri = committedSourceUri(livePath, `rev=${rightLabel}`, entry.source ?? '');
	evictOldest(committedSources, COMMITTED_SOURCE_CAP);
	const title = entry.kind === 'added'
		? uiT('ui.commands.git.historyDiffAddedTitle', { moduleName, rightLabel })
		: entry.kind === 'removed'
			? uiT('ui.commands.git.historyDiffRemovedTitle', { moduleName, rightLabel })
			: uiT('ui.commands.git.historyDiffModifiedTitle', { moduleName, leftLabel, rightLabel });
	await vscode.commands.executeCommand('vscode.diff', leftUri, rightUri, title, { preview: true });
}

export interface RestoreModuleOptions {
	/** Skip the confirmation; the integration suite has no one to click it. */
	withoutPrompt?: boolean;
}

/**
 * Puts one module back to its committed text without touching the rest of
 * the workbook. The committed text is applied as an edit to the module's
 * own document, so Ctrl+Z undoes it, and the document is saved through the
 * usual path when it had no unsaved edits; when it had some, the restore
 * lands on top of them and the save is left to the user.
 */
export async function restoreModule(
	deps: GitModuleCompareDeps,
	projectPath: string,
	moduleName: string,
	options: RestoreModuleOptions = {},
): Promise<void> {
	const ref = await trackedRef(deps, projectPath);
	if (!ref) {
		return;
	}
	const name = path.basename(projectPath);
	let committed: Snapshots | undefined;
	try {
		committed = snapshotsByName(await deps.modulesAtRevision(projectPath, ref, 'HEAD'));
	} catch (err) {
		void vscode.window.showErrorMessage(
			uiT('ui.commands.git.readAtRevisionFailed', { name, revision: 'HEAD', error: errorMessage(err) }),
		);
		return;
	}
	if (!committed) {
		void vscode.window.showInformationMessage(uiT('ui.commands.git.notInHeadNothingToRestore', { name }));
		return;
	}
	const before = committed.get(moduleName.toLowerCase());
	if (!before) {
		void vscode.window.showInformationMessage(uiT('ui.commands.git.moduleNotInHead', { moduleName }));
		return;
	}
	let current: ModuleSnapshot | undefined;
	try {
		current = (await deps.currentModules(projectPath)).find((module) => module.name.toLowerCase() === moduleName.toLowerCase());
	} catch (err) {
		void vscode.window.showErrorMessage(
			uiT('ui.commands.git.readProjectFailed', { name, error: errorMessage(err) }),
		);
		return;
	}
	const uri = current?.filePath ? vscode.Uri.file(current.filePath) : encodeModuleUri(projectPath, moduleName);
	const document = await vscode.workspace.openTextDocument(uri);
	if (normalize(document.getText()) === normalize(before.source)) {
		statusMessage(uiT('ui.commands.git.alreadyMatchesHeadStatus', { moduleName }));
		return;
	}
	if (!options.withoutPrompt) {
		const restoreBtn = uiT('ui.commands.git.restoreButton');
		const choice = await vscode.window.showWarningMessage(
			uiT('ui.commands.git.restoreConfirmTitle', { moduleName }),
			{
				modal: true,
				detail: uiT('ui.commands.git.restoreConfirmDetail'),
			},
			restoreBtn,
		);
		if (choice !== restoreBtn) {
			return;
		}
	}
	const eol = document.eol === vscode.EndOfLine.CRLF ? '\r\n' : '\n';
	const restored = before.source.replace(/\r\n?|\n/g, eol);
	const wasDirty = document.isDirty;
	const edit = new vscode.WorkspaceEdit();
	edit.replace(uri, new vscode.Range(document.positionAt(0), document.positionAt(document.getText().length)), restored);
	if (!(await vscode.workspace.applyEdit(edit))) {
		void vscode.window.showErrorMessage(uiT('ui.commands.git.restoreEditRefused', { moduleName }));
		return;
	}
	await vscode.window.showTextDocument(document, { preview: true });
	if (wasDirty) {
		statusMessage(uiT('ui.commands.git.restoredDirtyStatus', { moduleName, name }));
		return;
	}
	if (!(await document.save())) {
		void vscode.window.showErrorMessage(uiT('ui.commands.git.restoredSaveFailed', { moduleName }));
		return;
	}
	statusMessage(uiT('ui.commands.git.restoredStatus', { moduleName }));
}

/** The module a command was invoked on: the tree row, else the active module editor. */
function moduleTarget(node?: Partial<XlideNode>): { projectPath: string; moduleName: string } | undefined {
	if (node?.filePath && node.moduleName) {
		return { projectPath: node.filePath, moduleName: node.moduleName };
	}
	const document = vscode.window.activeTextEditor?.document;
	if (document?.uri.scheme === XLIDE_SCHEME) {
		try {
			const decoded = decodeModuleUri(document.uri);
			if (decoded.face === 'form') {
				void vscode.window.showInformationMessage(uiT('ui.commands.git.notFormMarkup'));
				return undefined;
			}
			return { projectPath: decoded.projectPath, moduleName: decoded.moduleName };
		} catch {
			// Fall through to generic guidance.
		}
	}
	void vscode.window.showInformationMessage(uiT('ui.commands.git.selectModulePrompt'));
	return undefined;
}

function projectTarget(node?: Partial<XlideNode>): string | undefined {
	const projectPath = resolveProjectPath(node);
	if (!projectPath) {
		void vscode.window.showInformationMessage(uiT('ui.commands.git.selectProjectPrompt'));
	}
	return projectPath;
}

/**
 * The repository ref for a project, after the checks every command shares:
 * git runs, the file is in a repository, and git tracks it. Each refusal
 * is told to the user, and undefined comes back.
 */
async function trackedRef(deps: GitModuleCompareDeps, projectPath: string): Promise<GitFileRef | undefined> {
	const name = path.basename(projectPath);
	try {
		const ref = await gitFileRef(projectPath, deps.git);
		if (!ref) {
			void vscode.window.showInformationMessage(uiT('ui.commands.git.notInRepo', { name }));
			return undefined;
		}
		if (!(await gitFileIsTracked(ref, deps.git))) {
			void vscode.window.showInformationMessage(uiT('ui.commands.git.notTracked', { name }));
			return undefined;
		}
		return ref;
	} catch (err) {
		if (err instanceof GitUnavailableError) {
			void vscode.window.showWarningMessage(uiT('ui.commands.git.gitUnavailable', { message: err.message }));
			return undefined;
		}
		void vscode.window.showErrorMessage(uiT('ui.commands.git.gitFailed', { name, error: errorMessage(err) }));
		return undefined;
	}
}

async function pickCommit(deps: GitModuleCompareDeps, projectPath: string): Promise<GitCommit | undefined> {
	const ref = await trackedRef(deps, projectPath);
	if (!ref) {
		return undefined;
	}
	const name = path.basename(projectPath);
	const commits = await gitFileHistory(ref, deps.git);
	if (commits.length === 0) {
		void vscode.window.showInformationMessage(uiT('ui.commands.git.noCommits', { name }));
		return undefined;
	}
	const picked = await vscode.window.showQuickPick(
		commits.map((commit) => ({
			label: `$(git-commit) ${commit.shortHash}  ${commit.subject}`,
			description: `${commit.author}, ${commit.date}`,
			commit,
		})),
		{
			title: uiT('ui.commands.git.pickCommitTitle', { name }),
			placeHolder: uiT('ui.commands.git.pickCommitPlaceholder'),
		},
	);
	return picked?.commit;
}

/** Opens the diff of one module between a revision and its current text. */
export async function compareModule(
	deps: GitModuleCompareDeps,
	projectPath: string,
	moduleName: string,
	revision: string,
	commit?: GitCommit,
): Promise<void> {
	const ref = await trackedRef(deps, projectPath);
	if (!ref) {
		return;
	}
	const name = path.basename(projectPath);
	const label = gitRevisionLabel(revision, commit);
	let committed: Snapshots | undefined;
	try {
		committed = snapshotsByName(await deps.modulesAtRevision(projectPath, ref, revision));
	} catch (err) {
		void vscode.window.showErrorMessage(
			uiT('ui.commands.git.readAtRevisionFailed', { name, revision: label, error: errorMessage(err) }),
		);
		return;
	}
	if (!committed) {
		void vscode.window.showInformationMessage(
			uiT('ui.commands.git.notInRevisionNothingToCompare', { name, revision: label }),
		);
		return;
	}
	const before = committed.get(moduleName.toLowerCase());
	let current: ModuleSnapshot | undefined;
	try {
		current = (await deps.currentModules(projectPath)).find((module) => module.name.toLowerCase() === moduleName.toLowerCase());
	} catch (err) {
		void vscode.window.showErrorMessage(uiT('ui.commands.git.readProjectFailed', { name, error: errorMessage(err) }));
		return;
	}
	await openDiff(projectPath, moduleName, label, before, current);
}

/**
 * Lists the modules that differ between a revision and the file on disk,
 * and opens the diff of the one picked.
 */
export async function compareProject(deps: GitModuleCompareDeps, projectPath: string, revision: string): Promise<void> {
	const ref = await trackedRef(deps, projectPath);
	if (!ref) {
		return;
	}
	const name = path.basename(projectPath);
	let committed: Snapshots | undefined;
	let current: Snapshots;
	try {
		committed = snapshotsByName(await deps.modulesAtRevision(projectPath, ref, revision));
		current = snapshotsByName(await deps.currentModules(projectPath)) ?? new Map();
	} catch (err) {
		void vscode.window.showErrorMessage(
			uiT('ui.commands.git.compareFailed', { name, revision, error: errorMessage(err) }),
		);
		return;
	}
	if (!committed) {
		void vscode.window.showInformationMessage(
			uiT('ui.commands.git.notInRevisionNothingToCompare', { name, revision }),
		);
		return;
	}
	const changes = moduleChanges(committed, current);
	if (changes.length === 0) {
		statusMessage(uiT('ui.commands.git.noChangesSinceStatus', { name, revision }));
		return;
	}
	const icons: Record<ModuleChangeKind, string> = {
		modified: '$(diff-modified)',
		added: '$(diff-added)',
		removed: '$(diff-removed)',
	};
	const picked = await vscode.window.showQuickPick(
		changes.map((change) => ({
			label: `${icons[change.kind]} ${change.name}`,
			description: changeKindLabel(change.kind),
			change,
		})),
		{
			title: changes.length === 1
				? uiT('ui.commands.git.projectChangesPickerTitleOne', { name, revision })
				: uiT('ui.commands.git.projectChangesPickerTitleMany', {
					name,
					count: changes.length,
					revision,
				}),
			placeHolder: uiT('ui.commands.git.projectChangesPickerPlaceholder'),
		},
	);
	if (!picked) {
		return;
	}
	await openDiff(
		projectPath,
		picked.change.name,
		revision,
		committed.get(picked.change.name.toLowerCase()),
		current.get(picked.change.name.toLowerCase()),
	);
}

/** One changed module with the diff that shows the change, for an agent or a report. */
export interface ModuleChangeWithDiff extends ModuleChange {
	/** Unified diff, committed on the left, current on the right; empty for a removed module's text. */
	diff: string;
}

/** What an agent gets when it asks what changed in a file since a revision. */
export type GitChangesReport =
	| { filePath: string; revision: string; tracked: false; reason: string; changes: [] }
	| { filePath: string; revision: string; tracked: true; head: string; changes: ModuleChangeWithDiff[] };

/**
 * The changes between a revision and the file on disk, each with its diff.
 * Refusals (no repository, untracked, absent at the revision) come back as a
 * report with `tracked: false` and a reason, never as a throw, so an agent
 * can read the answer either way.
 */
export async function gitChangesReport(
	deps: GitModuleCompareDeps,
	projectPath: string,
	revision = 'HEAD',
	moduleName?: string,
): Promise<GitChangesReport> {
	const name = path.basename(projectPath);
	const refuse = (reason: string): GitChangesReport => ({ filePath: projectPath, revision, tracked: false, reason, changes: [] });
	if (!isSafeGitRevision(revision)) {
		return refuse(`Invalid git revision "${revision}".`);
	}
	let ref: GitFileRef | undefined;
	try {
		ref = await gitFileRef(projectPath, deps.git);
	} catch (err) {
		return refuse(err instanceof GitUnavailableError ? err.message : `git failed for "${name}": ${errorMessage(err)}`);
	}
	if (!ref) {
		return refuse(`${name} is not inside a git repository.`);
	}
	if (!(await gitFileIsTracked(ref, deps.git))) {
		return refuse(`${name} is not tracked by git, so it has no committed version to compare with.`);
	}
	const committed = snapshotsByName(await deps.modulesAtRevision(projectPath, ref, revision));
	if (!committed) {
		return refuse(`${name} is not in ${revision}.`);
	}
	const current = snapshotsByName(await deps.currentModules(projectPath)) ?? new Map();
	const label = gitRevisionLabel(revision);
	const wanted = moduleName?.toLowerCase();
	const changes: ModuleChangeWithDiff[] = [];
	for (const change of moduleChanges(committed, current)) {
		if (wanted !== undefined && change.name.toLowerCase() !== wanted) {
			continue;
		}
		const before = committed.get(change.name.toLowerCase())?.source ?? '';
		const after = current.get(change.name.toLowerCase())?.source ?? '';
		changes.push({
			...change,
			diff: unifiedDiff(before, after, {
				beforeLabel: `${change.name} (${label})`,
				afterLabel: `${change.name} (current)`,
			}),
		});
	}
	return { filePath: projectPath, revision, tracked: true, head: label, changes };
}

/** Added, removed and modified modules between two snapshots, by name. */
export function moduleChanges(committed: Snapshots, current: Snapshots): ModuleChange[] {
	const changes: ModuleChange[] = [];
	for (const [key, module] of current) {
		const before = committed.get(key);
		if (!before) {
			changes.push({ name: module.name, kind: 'added' });
		} else if (normalize(before.source) !== normalize(module.source)) {
			changes.push({ name: module.name, kind: 'modified' });
		}
	}
	for (const [key, module] of committed) {
		if (!current.has(key)) {
			changes.push({ name: module.name, kind: 'removed' });
		}
	}
	return changes.sort((a, b) => a.name.localeCompare(b.name));
}

/** Snapshots keyed by lower-cased module name, the way the comparisons look them up. */
export function snapshotsByName(modules: readonly ModuleSnapshot[]): Snapshots;
export function snapshotsByName(modules: readonly ModuleSnapshot[] | undefined): Snapshots | undefined;
export function snapshotsByName(modules: readonly ModuleSnapshot[] | undefined): Snapshots | undefined {
	return modules && new Map(modules.map((module) => [module.name.toLowerCase(), module]));
}

/** The engine's own comparison: exact text, end-of-line normalized. */
function normalize(source: string): string {
	return source.replace(/\r\n?/g, '\n').trimEnd();
}

/**
 * Opens the diff: the committed text on the left, the live document on the
 * right. A module the revision lacks diffs against nothing; one the file
 * lost shows its committed text against nothing.
 */
async function openDiff(
	projectPath: string,
	moduleName: string,
	label: string,
	before: ModuleSnapshot | undefined,
	current: ModuleSnapshot | undefined,
): Promise<void> {
	const liveUri = current?.filePath ? vscode.Uri.file(current.filePath) : encodeModuleUri(projectPath, moduleName);
	versionCounter += 1;
	const leftUri = committedSourceUri(liveUri.path, `rev=${encodeURIComponent(label)}`, before?.source ?? '');
	const rightUri = current ? liveUri : committedSourceUri(liveUri.path, 'removed', '');
	evictOldest(committedSources, COMMITTED_SOURCE_CAP);
	const title = before && current
		? uiT('ui.commands.git.diffModifiedTitle', { moduleName, label })
		: before
			? uiT('ui.commands.git.diffRemovedTitle', { moduleName, label })
			: uiT('ui.commands.git.diffAddedTitle', { moduleName, label });
	await vscode.commands.executeCommand('vscode.diff', leftUri, rightUri, title, { preview: true });
}

const COMMITTED_SOURCE_CAP = 32;

/** A URI the content provider serves `text` under, beside the live module's path. */
function committedSourceUri(livePath: string, query: string, text: string): vscode.Uri {
	const uri = vscode.Uri.from({ scheme: XLIDE_GIT_SCHEME, path: livePath, query: `${query}&v=${versionCounter}` });
	committedSources.set(uri.toString(), text);
	return uri;
}
