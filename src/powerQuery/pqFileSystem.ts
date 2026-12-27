// Virtual file system for Power Query M code views (`xlide-pq://`).
//
// Keeps Power Query documents cleanly separated from `xlide-vba://` so VBA
// diagnostics/providers never run on M code while giving full native VS Code
// editor tabs, dirty tracking, Ctrl+S save (with Office lock coordination and
// write auditing), diff views, and full Power Query M IntelliSense.

import * as vscode from 'vscode';
import { ProjectEngine } from '../projectEngine';
import { runWriteWithHostCoordination } from '../officeWriteCoordinator';
import { recordXlideWriteAuditEvent } from '../xlideWriteAudit';
import { pqAgentReviewKey, trackModuleWriteForAgentReview } from '../xlideAgentDiff';
import { errorMessage } from '../util/errors';
import { isProjectLockedError, reportProjectLocked } from '../xlideFileSystem';
import { projectIdentityKey } from '../projectIdentity';
import { POWER_QUERY_LANGUAGE_ID } from '../languageIds';
import { uiT } from '../uiI18n';
import '../uiI18nPolishBatch3Catalog';
import type { PowerQueryDetail } from '../vba/powerQuery/workbookPowerQuery';
import { evictOldest } from '../util/boundedMap';

const MAX_PQ_FS_CACHE = 256;

export const XLIDE_PQ_SCHEME = 'xlide-pq';
export { POWER_QUERY_LANGUAGE_ID };

const PQ_URI_RE = /^(.*\.(?:xlsx|xlsm|xlsb|xlam|xltm))\/([^/]+)\.pq$/i;

function encodeQuerySegment(queryName: string): string {
	return queryName
		.replace(/%/g, '%25')
		.replace(/\//g, '%2F')
		.replace(/\?/g, '%3F')
		.replace(/#/g, '%23');
}

const UNC_PATH_PREFIX = '/__unc__/';

export function encodePowerQueryUri(projectPath: string, queryName: string): vscode.Uri {
	const normalized = projectPath.replace(/\\/g, '/');
	const encodedQuery = encodeQuerySegment(queryName);
	// Encode Windows UNC paths (`\\server\share\book.xlsx`) under `/__unc__/server/share/...`
	// because RFC 3986 forbids a `//`-prefixed path with an empty authority in `vscode.Uri.from`.
	const withLeadingSlash = normalized.startsWith('//')
		? `${UNC_PATH_PREFIX}${normalized.slice(2)}`
		: normalized.startsWith('/')
			? normalized
			: `/${normalized}`;
	return vscode.Uri.from({
		scheme: XLIDE_PQ_SCHEME,
		path: `${withLeadingSlash}/${encodedQuery}.pq`,
	});
}

export function decodePowerQueryUri(uri: vscode.Uri): { projectPath: string; queryName: string } | undefined {
	if (uri.scheme !== XLIDE_PQ_SCHEME) {
		return undefined;
	}
	const match = PQ_URI_RE.exec(uri.path);
	if (!match) {
		return undefined;
	}
	let rawPath = match[1];
	if (rawPath.startsWith(UNC_PATH_PREFIX)) {
		rawPath = '\\\\' + rawPath.slice(UNC_PATH_PREFIX.length).replace(/\//g, '\\');
	} else if (uri.authority) {
		rawPath = '\\\\' + uri.authority + rawPath.replace(/\//g, '\\');
	} else if (rawPath.startsWith('//')) {
		// Restore legacy Windows UNC paths (`//server/share/...` -> `\\server\share\...`)
		rawPath = '\\\\' + rawPath.slice(2).replace(/\//g, '\\');
	} else if (/^\/[A-Za-z]:\//.test(rawPath)) {
		// Strip leading `/` before Windows drive letter (`/C:/...` -> `C:\...`)
		rawPath = rawPath.slice(1).replace(/\//g, '\\');
	}
	let queryName: string;
	try {
		queryName = decodeURIComponent(match[2]);
	} catch {
		queryName = match[2];
	}
	return { projectPath: rawPath, queryName };
}

export function isPowerQueryDocument(document: vscode.TextDocument): boolean {
	return document.uri.scheme === XLIDE_PQ_SCHEME
		|| document.languageId === POWER_QUERY_LANGUAGE_ID;
}

export class XlidePowerQueryFileSystemProvider implements vscode.FileSystemProvider, vscode.Disposable {
	private readonly _onDidChangeFile = new vscode.EventEmitter<vscode.FileChangeEvent[]>();
	readonly onDidChangeFile: vscode.Event<vscode.FileChangeEvent[]> = this._onDidChangeFile.event;

	private readonly _onDidSaveQuery = new vscode.EventEmitter<{ projectPath: string; queryName: string }>();
	readonly onDidSaveQuery: vscode.Event<{ projectPath: string; queryName: string }> = this._onDidSaveQuery.event;

	private readonly _onDidNotifyQueryChanged = new vscode.EventEmitter<{ projectPath: string; queryName: string }>();
	readonly onDidNotifyQueryChanged: vscode.Event<{ projectPath: string; queryName: string }> = this._onDidNotifyQueryChanged.event;

	private readonly _mtimes = new Map<string, number>();
	private readonly _readCache = new Map<string, { at: number; formula: string }>();

	constructor(
		private readonly _bridge: ProjectEngine,
		private readonly _log: (line: string) => void = () => undefined,
	) {}

	private _cacheKey(projectPath: string, queryName: string): string {
		return `${projectIdentityKey(projectPath)}::${queryName.toLowerCase()}`;
	}

	private _bumpMtime(key: string): number {
		const prev = this._mtimes.get(key) ?? 0;
		const next = Math.max(Date.now(), prev + 1);
		this._mtimes.delete(key);
		this._mtimes.set(key, next);
		evictOldest(this._mtimes, MAX_PQ_FS_CACHE);
		return next;
	}

	private async _readFormulaCached(projectPath: string, queryName: string): Promise<string> {
		const key = this._cacheKey(projectPath, queryName);
		const cached = this._readCache.get(key);
		if (cached && Date.now() - cached.at < 1500) {
			this._readCache.delete(key);
			this._readCache.set(key, cached);
			return cached.formula;
		}
		const detail = await this._bridge.call<PowerQueryDetail>('readPowerQuery', {
			path: projectPath,
			query: queryName,
		});
		this._readCache.delete(key);
		this._readCache.set(key, { at: Date.now(), formula: detail.formula });
		evictOldest(this._readCache, MAX_PQ_FS_CACHE);
		return detail.formula;
	}

	watch(): vscode.Disposable {
		return new vscode.Disposable(() => undefined);
	}

	async stat(uri: vscode.Uri): Promise<vscode.FileStat> {
		const decoded = decodePowerQueryUri(uri);
		if (!decoded) {
			throw vscode.FileSystemError.FileNotFound(uri);
		}
		try {
			const formula = await this._readFormulaCached(decoded.projectPath, decoded.queryName);
			const size = Buffer.byteLength(formula, 'utf8');
			const key = this._cacheKey(decoded.projectPath, decoded.queryName);
			let mtime = this._mtimes.get(key);
			if (mtime === undefined) {
				mtime = Date.now();
				this._mtimes.set(key, mtime);
			}
			return { type: vscode.FileType.File, ctime: 0, mtime, size };
		} catch (err) {
			const msg = errorMessage(err);
			if (isProjectLockedError(msg)) {
				reportProjectLocked(decoded.projectPath, 'read', err);
				throw vscode.FileSystemError.Unavailable(uiT('ui.webviews.pqEditor.fs.workbookLocked', { error: msg }));
			}
			throw vscode.FileSystemError.FileNotFound(uri);
		}
	}

	readDirectory(): [string, vscode.FileType][] {
		return [];
	}

	createDirectory(): void {
		throw vscode.FileSystemError.NoPermissions(uiT('ui.webviews.pqEditor.fs.cannotCreateDirectories'));
	}

	async readFile(uri: vscode.Uri): Promise<Uint8Array> {
		const decoded = decodePowerQueryUri(uri);
		if (!decoded) {
			throw vscode.FileSystemError.FileNotFound(uri);
		}
		try {
			const formula = await this._readFormulaCached(decoded.projectPath, decoded.queryName);
			return Buffer.from(formula, 'utf8');
		} catch (err) {
			const msg = errorMessage(err);
			if (isProjectLockedError(msg)) {
				reportProjectLocked(decoded.projectPath, 'read', err);
				throw vscode.FileSystemError.Unavailable(uiT('ui.webviews.pqEditor.fs.workbookLocked', { error: msg }));
			}
			throw vscode.FileSystemError.FileNotFound(uri);
		}
	}

	async writeFile(uri: vscode.Uri, content: Uint8Array): Promise<void> {
		const decoded = decodePowerQueryUri(uri);
		if (!decoded) {
			throw vscode.FileSystemError.FileNotFound(uri);
		}
		const formula = Buffer.from(content).toString('utf8');
		try {
			await runWriteWithHostCoordination(
				decoded.projectPath,
				() => this._bridge.call('writePowerQuery', {
					path: decoded.projectPath,
					query: decoded.queryName,
					formula,
				}),
				this._log,
			);
			const key = this._cacheKey(decoded.projectPath, decoded.queryName);
			this._bumpMtime(key);
			this._readCache.set(key, { at: Date.now(), formula });
			recordXlideWriteAuditEvent({
				command: 'xlide.pq.saveQuery',
				operation: 'writePowerQuery',
				outcome: 'succeeded',
				projectPath: decoded.projectPath,
				moduleName: decoded.queryName,
				summary: uiT('ui.webviews.pqEditor.fs.savedQuery', { queryName: decoded.queryName }),
			});
			this._onDidChangeFile.fire([{ type: vscode.FileChangeType.Changed, uri }]);
			this._onDidSaveQuery.fire(decoded);
			trackModuleWriteForAgentReview(decoded.projectPath, pqAgentReviewKey(decoded.queryName), formula);
		} catch (err) {
			const msg = errorMessage(err);
			const failedMessage = uiT('ui.webviews.pqEditor.fs.saveFailed', {
				queryName: decoded.queryName,
				error: msg,
			});
			recordXlideWriteAuditEvent({
				command: 'xlide.pq.saveQuery',
				operation: 'writePowerQuery',
				outcome: 'failed',
				projectPath: decoded.projectPath,
				moduleName: decoded.queryName,
				summary: failedMessage,
				error: err,
			});
			if (isProjectLockedError(msg)) {
				reportProjectLocked(decoded.projectPath, 'write', err);
			}
			throw vscode.FileSystemError.Unavailable(failedMessage);
		}
	}

	delete(): void {
		throw vscode.FileSystemError.NoPermissions(uiT('ui.webviews.pqEditor.fs.deleteNotAllowed'));
	}

	rename(): void {
		throw vscode.FileSystemError.NoPermissions(uiT('ui.webviews.pqEditor.fs.renameNotAllowed'));
	}

	notifyQueryChanged(projectPath: string, queryName: string): void {
		const uri = encodePowerQueryUri(projectPath, queryName);
		const key = this._cacheKey(projectPath, queryName);
		this._readCache.delete(key);
		this._bumpMtime(key);
		this._onDidChangeFile.fire([{ type: vscode.FileChangeType.Changed, uri }]);
		this._onDidNotifyQueryChanged.fire({ projectPath, queryName });
	}

	dispose(): void {
		this._onDidChangeFile.dispose();
		this._onDidSaveQuery.dispose();
		this._onDidNotifyQueryChanged.dispose();
	}
}
