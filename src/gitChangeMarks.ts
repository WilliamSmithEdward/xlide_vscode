// Which modules changed since the last commit, for the tree to mark.
//
// The Explorer shows a workbook as one modified file. This keeps, per tracked
// project, the modules that differ from HEAD - the same comparison Compare
// File with Git HEAD makes - so a module row can carry an `M` or `A` badge
// and the file row a count. The answer is computed once per change and
// remembered: a project's marks are keyed on the workbook's modification
// time and size, and every project's marks are dropped when the repository's
// HEAD, index or refs change.
//
// `marksFor` never blocks a row draw. It answers from the cache and, when the
// cache is stale or empty, schedules one computation and fires
// `onDidChange` when that lands, which is when the tree redraws the rows.

import * as fs from 'node:fs';
import { errorMessage } from './util/errors';
import * as path from 'node:path';
import * as vscode from 'vscode';
import {
	gitFileIsTracked,
	gitFileRef,
	type GitFileRef,
	gitRevisionHash,
} from './gitFileHistory';
import { moduleChanges, snapshotsByName, type GitModuleCompareDeps, type ModuleChangeKind } from './gitModuleCompare';
import { startPerformanceTrace } from './performanceTrace';
import { projectIdentityKey } from './projectIdentity';

export interface GitProjectMarks {
	/** Modules that differ from HEAD, keyed by lowercased module name. */
	byModule: ReadonlyMap<string, ModuleChangeKind>;
	/** Modules HEAD had that the file no longer has. */
	removed: number;
	/** The commit compared against, full hash. */
	head: string;
}

/** What the tree asks: the marks a project has, if anything is known yet. */
export interface GitChangeMarksSource {
	/**
	 * The project's marks, or undefined while nothing is known or when git has
	 * no say (no repository, not tracked). Asking schedules a computation when
	 * the cache is stale, and `onDidChange` fires with the project path once
	 * it lands.
	 */
	marksFor(projectPath: string): GitProjectMarks | undefined;
	onDidChange: vscode.Event<string>;
}

interface CacheEntry {
	/** The stat the marks were computed against; -1 for an unreadable file. */
	mtimeMs: number;
	size: number;
	marks: GitProjectMarks | undefined;
	/**
	 * The repository or the file moved on. The marks are still served, so
	 * the rows keep them until the fresh answer lands instead of blinking.
	 */
	stale: boolean;
}

export interface GitChangeMarksDeps extends GitModuleCompareDeps {
	/** The file's modification stamp, or undefined when it cannot be read. */
	stat?(projectPath: string): { mtimeMs: number; size: number } | undefined;
}

export class GitChangeMarks implements GitChangeMarksSource, vscode.Disposable {
	private readonly _emitter = new vscode.EventEmitter<string>();
	readonly onDidChange = this._emitter.event;
	private readonly _cache = new Map<string, CacheEntry>();
	private readonly _inFlight = new Map<string, Promise<void>>();
	private readonly _pending = new Set<string>();
	/** Per-microtask stat memo so rendering N module rows of one workbook stats the file once. */
	private readonly _statMemo = new Map<string, { mtimeMs: number; size: number } | undefined>();
	/** Projects whose marks the tree has asked for; only these are recomputed on a git change. */
	private readonly _wanted = new Map<string, string>();
	private _disposed = false;

	constructor(
		private readonly _deps: GitChangeMarksDeps,
		private readonly _log: (line: string) => void = () => undefined,
	) {}

	marksFor(projectPath: string): GitProjectMarks | undefined {
		const key = projectIdentityKey(projectPath);
		this._wanted.set(key, projectPath);
		const entry = this._cache.get(key);
		const stamp = this._stat(projectPath);
		if (entry && !entry.stale && stamp && entry.mtimeMs === stamp.mtimeMs && entry.size === stamp.size) {
			return entry.marks;
		}
		this._schedule(projectPath);
		return entry?.marks;
	}

	/** A project's file changed: its marks are recomputed on the next ask, or now if the tree has asked before. */
	invalidate(projectPath: string): void {
		const key = projectIdentityKey(projectPath);
		const entry = this._cache.get(key);
		if (entry) {
			entry.stale = true;
		}
		const wantedPath = this._wanted.get(key);
		if (wantedPath !== undefined) {
			this._schedule(wantedPath, true);
		}
	}

	/** The repository changed (a commit, a checkout): every project's marks are recomputed. */
	invalidateAll(): void {
		for (const entry of this._cache.values()) {
			entry.stale = true;
		}
		for (const projectPath of this._wanted.values()) {
			this._schedule(projectPath, true);
		}
	}

	dispose(): void {
		this._disposed = true;
		this._pending.clear();
		this._cache.clear();
		this._wanted.clear();
		this._emitter.dispose();
	}

	private _stat(projectPath: string): { mtimeMs: number; size: number } | undefined {
		if (this._deps.stat) {
			return this._deps.stat(projectPath);
		}
		const key = projectIdentityKey(projectPath);
		if (this._statMemo.has(key)) {
			return this._statMemo.get(key);
		}
		let stamp: { mtimeMs: number; size: number } | undefined;
		try {
			const stat = fs.statSync(projectPath);
			stamp = { mtimeMs: stat.mtimeMs, size: stat.size };
		} catch {
			stamp = undefined;
		}
		this._statMemo.set(key, stamp);
		queueMicrotask(() => { this._statMemo.delete(key); });
		return stamp;
	}

	private _schedule(projectPath: string, queueIfInFlight = false): void {
		if (this._disposed) {
			return;
		}
		const key = projectIdentityKey(projectPath);
		if (this._inFlight.has(key)) {
			if (queueIfInFlight) {
				this._pending.add(key);
			}
			return;
		}
		const run = this._compute(key, projectPath)
			.catch((err) => {
				this._log(`[git marks] ${path.basename(projectPath)}: ${errorMessage(err)}`);
			})
			.finally(() => {
				this._inFlight.delete(key);
				if (this._pending.delete(key) && !this._disposed) {
					this._schedule(this._wanted.get(key) ?? projectPath);
				}
			});
		this._inFlight.set(key, run);
	}

	private async _compute(key: string, projectPath: string): Promise<void> {
		const stamp = this._stat(projectPath);
		if (!stamp) {
			this._store(key, projectPath, { mtimeMs: -1, size: -1, marks: undefined, stale: false });
			return;
		}
		const trace = startPerformanceTrace('gitMarks', path.basename(projectPath));
		try {
			const marks = await this._marks(projectPath);
			this._store(key, projectPath, { ...stamp, marks, stale: false });
			trace.end('ok', path.basename(projectPath));
		} catch (err) {
			trace.end('failed', path.basename(projectPath));
			this._store(key, projectPath, { ...stamp, marks: undefined, stale: false });
			throw err;
		}
	}

	private async _marks(projectPath: string): Promise<GitProjectMarks | undefined> {
		const ref: GitFileRef | undefined = await gitFileRef(projectPath, this._deps.git);
		if (!ref || !(await gitFileIsTracked(ref, this._deps.git))) {
			return undefined;
		}
		const head = await gitRevisionHash(ref, 'HEAD', this._deps.git);
		if (!head) {
			return undefined;
		}
		const committed = await this._deps.modulesAtRevision(projectPath, ref, head);
		if (!committed) {
			return undefined;
		}
		const current = await this._deps.currentModules(projectPath);
		const changes = moduleChanges(snapshotsByName(committed), snapshotsByName(current));
		const byModule = new Map<string, ModuleChangeKind>();
		let removed = 0;
		for (const change of changes) {
			if (change.kind === 'removed') {
				removed++;
			} else {
				byModule.set(change.name.toLowerCase(), change.kind);
			}
		}
		return { byModule, removed, head };
	}

	private _store(key: string, projectPath: string, entry: CacheEntry): void {
		if (this._disposed) {
			return;
		}
		const previous = this._cache.get(key);
		this._cache.delete(key);
		this._cache.set(key, entry);
		while (this._cache.size > 32) {
			const oldest = this._cache.keys().next().value;
			if (oldest === undefined) {
				break;
			}
			this._cache.delete(oldest);
		}
		if (!sameMarks(previous?.marks, entry.marks)) {
			this._emitter.fire(projectPath);
		}
	}
}

function sameMarks(a: GitProjectMarks | undefined, b: GitProjectMarks | undefined): boolean {
	if (!a || !b) {
		return a === b;
	}
	if (a.head !== b.head || a.removed !== b.removed || a.byModule.size !== b.byModule.size) {
		return false;
	}
	for (const [name, kind] of a.byModule) {
		if (b.byModule.get(name) !== kind) {
			return false;
		}
	}
	return true;
}

/**
 * Drops every project's marks when the repository behind the workspace
 * changes: a commit, a checkout, a reset. HEAD and the index move on all of
 * them. The workspace's own `.git` is watched by path; a repository above the
 * workspace is only seen through VS Code's git extension when that is on.
 */
export function watchRepositoriesForMarks(marks: GitChangeMarks): vscode.Disposable[] {
	const disposables: vscode.Disposable[] = [];
	const changed = (): void => marks.invalidateAll();
	for (const glob of ['**/.git/{HEAD,index,packed-refs}', '**/.git/refs/heads/**']) {
		const watcher = vscode.workspace.createFileSystemWatcher(glob);
		disposables.push(watcher, watcher.onDidChange(changed), watcher.onDidCreate(changed), watcher.onDidDelete(changed));
	}
	let disposed = false;
	const lateDisposables: vscode.Disposable[] = [];
	disposables.push({
		dispose: () => {
			disposed = true;
			for (const item of lateDisposables.splice(0)) {
				item.dispose();
			}
		},
	});
	const attachGitApi = (exportsObj: { getAPI(version: 1): GitApiSubset } | undefined): void => {
		if (disposed || !exportsObj) {
			return;
		}
		try {
			const api = exportsObj.getAPI(1);
			const follow = (repository: GitRepositorySubset): void => {
				if (disposed) {
					return;
				}
				lateDisposables.push(repository.state.onDidChange(changed));
			};
			api.repositories.forEach(follow);
			lateDisposables.push(api.onDidOpenRepository(follow));
		} catch {
			// The path watchers above still cover the workspace's own repository.
		}
	};
	const gitExtension = vscode.extensions.getExtension<{ getAPI(version: 1): GitApiSubset }>('vscode.git');
	if (gitExtension?.isActive) {
		attachGitApi(gitExtension.exports);
	} else if (gitExtension && typeof gitExtension.activate === 'function') {
		void Promise.resolve(gitExtension.activate()).then(attachGitApi, () => undefined);
	}
	return disposables;
}

interface GitRepositorySubset {
	state: { onDidChange: vscode.Event<void> };
}

interface GitApiSubset {
	repositories: GitRepositorySubset[];
	onDidOpenRepository: vscode.Event<GitRepositorySubset>;
}
