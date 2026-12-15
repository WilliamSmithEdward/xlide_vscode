// Workspace discovery for macro containers - the one place that decides
// which files "the workspace's Office files" means. macroContainerUi stays
// vscode-free for the pure-node surfaces; this module owns the vscode side.

import * as path from 'path';
import * as vscode from 'vscode';
import { MACRO_CONTAINER_GLOB } from './macroContainerUi';
import { hasPowerQueryInBuffer } from './vba/powerQuery/workbookPowerQuery';
import { hostPlatform } from './vba/hostPlatform';
import { workspaceUriFor } from './util/workspaceUris';
import {
    normalizeIgnorePath,
    relativePathWithin,
    XLIDE_IGNORE_FILENAME,
    XlideIgnoreMatcher,
    type XlideIgnoreFile,
    type XlideIgnoreMatchOptions,
} from './xlideIgnore';

/** Dependency folders no XLIDE surface should walk or list. */
export const MACRO_CONTAINER_FIND_EXCLUDES = '{**/node_modules/**,**/.venv/**,**/venv/**}';

/** Glob matching root and nested .xlideignore files across workspace folders. */
export const XLIDE_IGNORE_GLOB = '**/.xlideignore';

const xlideIgnoreChanged = new vscode.EventEmitter<void>();

/** Fires whenever any `.xlideignore` file or workspace folder list changes. */
export const onDidChangeXlideIgnore: vscode.Event<void> = xlideIgnoreChanged.event;

let watcherCount = 0;
/**
 * Per-directory cache of `.xlideignore` contents while the watcher is active:
 * `null` means no `.xlideignore` exists in that directory.
 */
const ignoreFileCache = new Map<string, Promise<string | null>>();

const WINDOWS_CASE_INSENSITIVE_PREFIX = /^(?:[a-zA-Z]:\/|\/\/)/;

function dirCacheKey(dir: string): string {
    return WINDOWS_CASE_INSENSITIVE_PREFIX.test(dir) ? dir.toLowerCase() : dir;
}

function sameDir(left: string, right: string): boolean {
    if (WINDOWS_CASE_INSENSITIVE_PREFIX.test(left) && WINDOWS_CASE_INSENSITIVE_PREFIX.test(right)) {
        return left.toLowerCase() === right.toLowerCase();
    }
    return left === right;
}

function uriPathForIgnore(uri: vscode.Uri): string {
    return uri.fsPath || uri.path;
}

/**
 * Returns the ancestor directories (shallowest first) that could hold a
 * `.xlideignore` file governing `targetPath`. When `targetPath` lies inside a
 * workspace folder, the walk is bounded at that workspace folder's root so
 * `.xlideignore` files outside the workspace are not consulted.
 */
function candidateIgnoreDirsFor(targetPath: string, includeSelfDir: boolean): string[] {
    const normTarget = normalizeIgnorePath(targetPath);
    if (!normTarget) {
        return [];
    }
    const lastSlash = normTarget.lastIndexOf('/');
    const leafDir = includeSelfDir
        ? normTarget
        : lastSlash > 0
            ? normTarget.slice(0, lastSlash)
            : lastSlash === 0
                ? '/'
                : '';

    // Find the deepest workspace folder containing targetPath, if any.
    let bestRoot: string | undefined;
    for (const folder of vscode.workspace.workspaceFolders ?? []) {
        const folderPath = normalizeIgnorePath(uriPathForIgnore(folder.uri));
        const rel = relativePathWithin(folderPath, normTarget);
        if (rel !== undefined) {
            if (!bestRoot || folderPath.length > bestRoot.length) {
                bestRoot = folderPath;
            }
        } else if (sameDir(leafDir, folderPath)) {
            bestRoot = folderPath;
        }
    }

    const dirs: string[] = [];
    if (bestRoot !== undefined) {
        dirs.push(bestRoot);
        const relDir = relativePathWithin(bestRoot, leafDir);
        if (relDir) {
            let current = bestRoot;
            for (const seg of relDir.split('/')) {
                current = current.endsWith('/') ? `${current}${seg}` : `${current}/${seg}`;
                dirs.push(current);
            }
        }
        return dirs;
    }

    // Outside any configured workspace folder (e.g. standalone path or unit test
    // without workspaceFolders): walk from the filesystem root down to leafDir.
    if (!leafDir) {
        return [];
    }
    const driveMatch = /^[a-zA-Z]:\//.exec(leafDir);
    const uncMatch = !driveMatch ? /^\/\/[^/]+\/[^/]+/.exec(leafDir) : null;
    const root = driveMatch
        ? driveMatch[0]
        : uncMatch
            ? uncMatch[0]
            : leafDir.startsWith('/')
                ? '/'
                : '';
    const rest = root ? leafDir.slice(root.length) : leafDir;
    let current = root;
    if (root) {
        dirs.push(root);
    }
    for (const seg of rest.split('/').filter((s) => s.length > 0)) {
        current = current && !current.endsWith('/') ? `${current}/${seg}` : `${current}${seg}`;
        dirs.push(current);
    }
    return dirs;
}

async function readIgnoreFileInDir(dir: string): Promise<string | null> {
    const readFile = vscode.workspace.fs?.readFile;
    if (typeof readFile !== 'function') {
        return null;
    }
    const ignorePath = dir.endsWith('/') ? `${dir}${XLIDE_IGNORE_FILENAME}` : `${dir}/${XLIDE_IGNORE_FILENAME}`;
    try {
        const bytes = await readFile(workspaceUriFor(ignorePath));
        return Buffer.from(bytes).toString('utf8');
    } catch {
        return null;
    }
}

function getIgnoreFileInDir(dir: string): Promise<string | null> {
    if (watcherCount > 0) {
        const key = dirCacheKey(dir);
        let pending = ignoreFileCache.get(key);
        if (!pending) {
            if (ignoreFileCache.size >= 512) {
                const oldest = ignoreFileCache.keys().next().value;
                if (oldest !== undefined) {
                    ignoreFileCache.delete(oldest);
                }
            }
            pending = readIgnoreFileInDir(dir);
            ignoreFileCache.set(key, pending);
        }
        return pending;
    }
    return readIgnoreFileInDir(dir);
}

/**
 * Loads an `XlideIgnoreMatcher` covering all `.xlideignore` files along the
 * ancestor directories of `targetPaths`, without performing any extra
 * `workspace.findFiles` workspace crawl.
 */
export async function getXlideIgnoreMatcherForPaths(
    targetPaths: readonly string[],
    options?: { includeSelfDir?: boolean },
): Promise<XlideIgnoreMatcher> {
    const readFile = vscode.workspace.fs?.readFile;
    if (typeof readFile !== 'function' || targetPaths.length === 0) {
        return new XlideIgnoreMatcher([]);
    }
    const dirSet = new Map<string, string>();
    for (const targetPath of targetPaths) {
        for (const dir of candidateIgnoreDirsFor(targetPath, options?.includeSelfDir ?? false)) {
            const key = dirCacheKey(dir);
            if (!dirSet.has(key)) {
                dirSet.set(key, dir);
            }
        }
    }
    if (dirSet.size === 0) {
        return new XlideIgnoreMatcher([]);
    }

    const files: XlideIgnoreFile[] = [];
    await Promise.all([...dirSet.values()].map(async (dir) => {
        const content = await getIgnoreFileInDir(dir);
        if (content !== null) {
            files.push({ baseDir: dir, content });
        }
    }));
    return new XlideIgnoreMatcher(files);
}

/** Clears the cached `.xlideignore` contents so the next lookup reloads from disk. */
export function invalidateXlideIgnoreCache(): void {
    ignoreFileCache.clear();
}

/**
 * Watches `.xlideignore` files and workspace folder changes, invalidating
 * the cached matcher and notifying subscribers via `onDidChangeXlideIgnore`.
 */
export function registerXlideIgnoreWatcher(): vscode.Disposable {
    const invalidateAndFire = (): void => {
        ignoreFileCache.clear();
        xlideIgnoreChanged.fire();
    };
    const subscriptions: vscode.Disposable[] = [];
    try {
        const watcher = vscode.workspace.createFileSystemWatcher(XLIDE_IGNORE_GLOB);
        subscriptions.push(
            watcher,
            watcher.onDidCreate(invalidateAndFire),
            watcher.onDidChange(invalidateAndFire),
            watcher.onDidDelete(invalidateAndFire),
            vscode.workspace.onDidChangeWorkspaceFolders(invalidateAndFire),
        );
    } catch (err) {
        subscriptions.forEach((subscription) => subscription.dispose());
        throw err;
    }
    watcherCount++;
    let disposed = false;
    return new vscode.Disposable(() => {
        if (disposed) {
            return;
        }
        disposed = true;
        watcherCount = Math.max(0, watcherCount - 1);
        ignoreFileCache.clear();
        subscriptions.forEach((subscription) => subscription.dispose());
    });
}

/** Whether `targetPath` is excluded by any `.xlideignore` file governing it. */
export async function isPathXlideIgnored(
    targetPath: string,
    options?: XlideIgnoreMatchOptions,
): Promise<boolean> {
    const matcher = await getXlideIgnoreMatcherForPaths([targetPath], {
        includeSelfDir: options?.isDirectory,
    });
    return matcher.isIgnored(targetPath, options);
}

/**
 * Lists the workspace's macro container files the way every XLIDE surface
 * agrees to see them: dependency folders excluded, `.xlideignore` rules
 * applied, Office owner-lock stubs (`~$Name.xlsm`) dropped, sorted by path.
 * The explorer, the sidebar, and the agent's xlide_listProjects all answer
 * from here, so an agent can never see a file the trees would hide.
 */
export async function findMacroContainerFiles(): Promise<vscode.Uri[]> {
    const uris = await vscode.workspace.findFiles(MACRO_CONTAINER_GLOB, MACRO_CONTAINER_FIND_EXCLUDES);
    const visible = uris
        // No scheme test: findFiles only searches the workspace folders, so
        // everything it returns is already in scope. Testing for `file:` was a
        // no-op on a desktop and hid every workbook in a browser, where a
        // virtual workspace is vscode-vfs://github or similar.
        .filter((uri) => !path.basename(uri.fsPath).startsWith('~$'));
    const matcher = await getXlideIgnoreMatcherForPaths(visible.map(uriPathForIgnore));
    return visible
        .filter((uri) => !matcher.isIgnored(uriPathForIgnore(uri)))
        .sort((left, right) => left.fsPath.localeCompare(right.fsPath));
}

const MAX_XLSX_PQ_PROBE_CACHE = 500;
const xlsxPqProbeCache = new Map<string, { mtimeMs: number; size: number; hasPq: boolean }>();

function setXlsxPqProbeCache(key: string, entry: { mtimeMs: number; size: number; hasPq: boolean }): void {
    if (xlsxPqProbeCache.has(key)) {
        xlsxPqProbeCache.delete(key);
    } else if (xlsxPqProbeCache.size >= MAX_XLSX_PQ_PROBE_CACHE) {
        const oldest = xlsxPqProbeCache.keys().next().value;
        if (oldest !== undefined) {
            xlsxPqProbeCache.delete(oldest);
        }
    }
    xlsxPqProbeCache.set(key, entry);
}

async function probeXlsxHasPowerQuery(uri: vscode.Uri): Promise<boolean> {
    const fsPath = uriPathForIgnore(uri);
    const key = dirCacheKey(normalizeIgnorePath(fsPath));
    try {
        let mtimeMs = 0;
        let size = 0;
        if (typeof vscode.workspace.fs?.stat === 'function') {
            const st = await vscode.workspace.fs.stat(uri);
            mtimeMs = st.mtime;
            size = st.size;
        } else {
            const st = hostPlatform().stat(fsPath);
            mtimeMs = st.mtimeMs;
            size = st.size;
        }
        const cached = xlsxPqProbeCache.get(key);
        if (cached && cached.mtimeMs === mtimeMs && cached.size === size) {
            return cached.hasPq;
        }
        let bytes: Buffer;
        if (typeof vscode.workspace.fs?.readFile === 'function') {
            bytes = Buffer.from(await vscode.workspace.fs.readFile(uri));
        } else {
            bytes = hostPlatform().readFile(fsPath);
        }
        const hasPq = hasPowerQueryInBuffer(bytes);
        setXlsxPqProbeCache(key, { mtimeMs, size, hasPq });
        return hasPq;
    } catch {
        return false;
    }
}

const SKIP_WALK_DIRS = new Set(['node_modules', '.venv', 'venv', '.git']);

async function walkXlsxUris(dirUri: vscode.Uri, out: vscode.Uri[], depth = 0): Promise<void> {
    if (depth > 8 || typeof vscode.workspace.fs?.readDirectory !== 'function') {
        return;
    }
    let entries: [string, vscode.FileType][];
    try {
        entries = await vscode.workspace.fs.readDirectory(dirUri);
    } catch {
        return;
    }
    for (const [name, type] of entries) {
        if (type === vscode.FileType.Directory) {
            if (!SKIP_WALK_DIRS.has(name.toLowerCase())) {
                const childDir = vscode.Uri.joinPath(dirUri, name);
                if (await isPathXlideIgnored(uriPathForIgnore(childDir), { isDirectory: true })) {
                    continue;
                }
                await walkXlsxUris(childDir, out, depth + 1);
            }
        } else if ((type & vscode.FileType.File) !== 0 && /\.xlsx$/i.test(name) && !name.startsWith('~$')) {
            out.push(vscode.Uri.joinPath(dirUri, name));
        }
    }
}

/**
 * Lists workspace `.xlsx` files that contain a Power Query DataMashup part,
 * applying the same excludes, lock-stub filtering, and `.xlideignore` rules as
 * `findMacroContainerFiles` without issuing a second `workspace.findFiles` call.
 */
export async function findPowerQueryXlsxFiles(): Promise<vscode.Uri[]> {
    const folders = vscode.workspace.workspaceFolders ?? [];
    if (folders.length === 0 || typeof vscode.workspace.fs?.readDirectory !== 'function') {
        return [];
    }
    const visible: vscode.Uri[] = [];
    for (const folder of folders) {
        await walkXlsxUris(folder.uri, visible);
    }
    if (visible.length === 0) {
        return [];
    }
    const matcher = await getXlideIgnoreMatcherForPaths(visible.map(uriPathForIgnore));
    const candidates = visible.filter((uri) => !matcher.isIgnored(uriPathForIgnore(uri)));
    const PROBE_CONCURRENCY = 6;
    const matched: vscode.Uri[] = [];
    let nextIdx = 0;
    const worker = async (): Promise<void> => {
        while (nextIdx < candidates.length) {
            const uri = candidates[nextIdx++];
            if (await probeXlsxHasPowerQuery(uri)) {
                matched.push(uri);
            }
        }
    };
    await Promise.all(
        Array.from({ length: Math.min(PROBE_CONCURRENCY, candidates.length) }, () => worker()),
    );
    return matched.sort((left, right) => left.fsPath.localeCompare(right.fsPath));
}
