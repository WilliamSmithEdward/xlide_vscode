// .xlideignore parser and matcher with .gitignore-style semantics.
//
// Pure TypeScript with no vscode or Node builtins so both the desktop and web
// builds run the exact same ignore rules. Matching uses iterative/DP wildcard
// evaluation rather than dynamic RegExp construction, so arbitrary user
// patterns cannot cause catastrophic backtracking.

export const XLIDE_IGNORE_FILENAME = '.xlideignore';

export interface XlideIgnoreFile {
    /** Directory containing the .xlideignore file (absolute or workspace-relative path). */
    baseDir: string;
    /** Raw UTF-8 text of the .xlideignore file. */
    content: string;
}

export interface XlideIgnoreRule {
    readonly negated: boolean;
    readonly directoryOnly: boolean;
    readonly anchored: boolean;
    readonly segments: readonly string[];
}

export interface XlideIgnoreMatchOptions {
    /** Treat the target path itself as a directory (e.g. an export/import folder). */
    isDirectory?: boolean;
    /** Override case sensitivity; defaults to true for Windows drive paths and false otherwise. */
    caseInsensitive?: boolean;
}

const WINDOWS_DRIVE = /^[a-zA-Z]:\//;

/**
 * Normalizes a path to forward slashes with `.` and `..` resolved and no
 * trailing slash (except for root `/` or `C:/`).
 */
export function normalizeIgnorePath(value: string): string {
    const slashed = value.replace(/\\/g, '/');
    let prefix = '';
    let rest = slashed;
    if (slashed.startsWith('//')) {
        prefix = '//';
        rest = slashed.slice(2);
    } else if (WINDOWS_DRIVE.test(slashed)) {
        prefix = slashed.slice(0, 3);
        rest = slashed.slice(3);
    } else if (slashed.startsWith('/')) {
        prefix = '/';
        rest = slashed.slice(1);
    }

    const parts: string[] = [];
    for (const part of rest.split('/')) {
        if (!part || part === '.') {
            continue;
        }
        if (part === '..') {
            if (parts.length > 0 && parts[parts.length - 1] !== '..') {
                parts.pop();
            } else if (!prefix) {
                parts.push('..');
            }
        } else {
            parts.push(part);
        }
    }
    return `${prefix}${parts.join('/')}`;
}

function isWindowsPath(normalized: string): boolean {
    return WINDOWS_DRIVE.test(normalized);
}

/**
 * Returns the POSIX-relative path of `target` inside `baseDir`, or `undefined`
 * if `target` is outside `baseDir` (or equal to `baseDir` itself).
 */
export function relativePathWithin(
    baseDir: string,
    target: string,
    caseInsensitive?: boolean,
): string | undefined {
    const normBase = normalizeIgnorePath(baseDir);
    const normTarget = normalizeIgnorePath(target);
    const fold = caseInsensitive ?? (isWindowsPath(normBase) && isWindowsPath(normTarget));
    const cmpBase = fold ? normBase.toLowerCase() : normBase;
    const cmpTarget = fold ? normTarget.toLowerCase() : normTarget;

    if (cmpBase === '' || cmpBase === '.') {
        if (!normTarget || normTarget.startsWith('/') || WINDOWS_DRIVE.test(normTarget) || normTarget === '..' || normTarget.startsWith('../')) {
            return undefined;
        }
        return normTarget;
    }

    const prefix = cmpBase.endsWith('/') ? cmpBase : `${cmpBase}/`;
    if (!cmpTarget.startsWith(prefix) || cmpTarget.length === prefix.length) {
        return undefined;
    }
    return normTarget.slice(prefix.length);
}

/**
 * Strips unescaped trailing spaces from a .gitignore/.xlideignore line,
 * keeping spaces escaped with a preceding backslash (`\ `).
 */
function stripTrailingUnescapedSpaces(line: string): string {
    let end = line.length;
    while (end > 0 && line[end - 1] === ' ') {
        let backslashes = 0;
        let idx = end - 2;
        while (idx >= 0 && line[idx] === '\\') {
            backslashes++;
            idx--;
        }
        if (backslashes % 2 === 1) {
            break;
        }
        end--;
    }
    return line.slice(0, end);
}

/** Parses one `.xlideignore` file into ordered rules. */
export function parseXlideIgnoreRules(content: string): XlideIgnoreRule[] {
    const clean = content.startsWith('\uFEFF') ? content.slice(1) : content;
    const rules: XlideIgnoreRule[] = [];

    for (const rawLine of clean.split(/\r?\n/)) {
        const line = stripTrailingUnescapedSpaces(rawLine);
        if (line.length === 0) {
            continue;
        }
        if (line.startsWith('#')) {
            continue;
        }

        let pattern = line;
        let negated = false;
        if (pattern.startsWith('!')) {
            negated = true;
            pattern = pattern.slice(1);
        }
        if (pattern.length === 0) {
            continue;
        }

        // Unescape leading \# or \! (other escapes stay for wildcard matching).
        if (pattern.startsWith('\\#') || pattern.startsWith('\\!')) {
            pattern = pattern.slice(1);
        }

        let directoryOnly = false;
        if (pattern.endsWith('/')) {
            directoryOnly = true;
            pattern = pattern.slice(0, -1);
            if (pattern.length === 0) {
                continue;
            }
        }

        let anchored = false;
        if (pattern.startsWith('/')) {
            anchored = true;
            pattern = pattern.slice(1);
            if (pattern.length === 0) {
                continue;
            }
        }

        // A slash anywhere in the middle anchors the pattern to the ignore file's directory.
        if (pattern.includes('/')) {
            anchored = true;
        }

        const segments = pattern.split('/').filter((seg) => seg.length > 0);
        if (segments.length === 0) {
            continue;
        }

        rules.push({ negated, directoryOnly, anchored, segments });
    }

    return rules;
}

interface CharClassResult {
    matched: boolean;
    nextIndex: number;
}

function foldChar(ch: string, caseInsensitive: boolean): string {
    return caseInsensitive ? ch.toLowerCase() : ch;
}

function matchCharClass(
    pattern: string,
    startIndex: number,
    targetChar: string,
    caseInsensitive: boolean,
): CharClassResult | undefined {
    let i = startIndex + 1;
    if (i >= pattern.length) {
        return undefined;
    }
    let negate = false;
    if (pattern[i] === '!' || pattern[i] === '^') {
        negate = true;
        i++;
    }
    const ch = foldChar(targetChar, caseInsensitive);
    let matched = false;
    let first = true;

    while (i < pattern.length) {
        if (pattern[i] === ']' && !first) {
            return { matched: negate ? !matched : matched, nextIndex: i + 1 };
        }
        first = false;
        let current = pattern[i];
        if (current === '\\' && i + 1 < pattern.length) {
            i++;
            current = pattern[i];
        }
        if (i + 2 < pattern.length && pattern[i + 1] === '-' && pattern[i + 2] !== ']') {
            let rangeEnd = pattern[i + 2];
            let advance = 3;
            if (rangeEnd === '\\' && i + 3 < pattern.length) {
                rangeEnd = pattern[i + 3];
                advance = 4;
            }
            const lo = foldChar(current, caseInsensitive);
            const hi = foldChar(rangeEnd, caseInsensitive);
            if (ch >= lo && ch <= hi) {
                matched = true;
            }
            i += advance;
        } else {
            if (ch === foldChar(current, caseInsensitive)) {
                matched = true;
            }
            i++;
        }
    }
    return undefined;
}

/**
 * Linear/quadratic DP glob matcher for a single path segment (no `/`).
 * Supports `*`, `?`, `[...]` character classes, and `\` escapes.
 */
function matchSegment(pattern: string, text: string, caseInsensitive: boolean): boolean {
    const pLen = pattern.length;
    const tLen = text.length;
    // Tokenize pattern into atomic match steps so DP runs in O(tokens * tLen).
    const tokens: Array<
        | { kind: 'star' }
        | { kind: 'any' }
        | { kind: 'lit'; value: string }
        | { kind: 'class'; start: number }
    > = [];

    for (let i = 0; i < pLen;) {
        const ch = pattern[i];
        if (ch === '*') {
            if (tokens.length === 0 || tokens[tokens.length - 1].kind !== 'star') {
                tokens.push({ kind: 'star' });
            }
            i++;
        } else if (ch === '?') {
            tokens.push({ kind: 'any' });
            i++;
        } else if (ch === '\\' && i + 1 < pLen) {
            tokens.push({ kind: 'lit', value: foldChar(pattern[i + 1], caseInsensitive) });
            i += 2;
        } else if (ch === '[') {
            const probe = matchCharClass(pattern, i, 'a', caseInsensitive);
            if (probe) {
                tokens.push({ kind: 'class', start: i });
                i = probe.nextIndex;
            } else {
                tokens.push({ kind: 'lit', value: '[' });
                i++;
            }
        } else {
            tokens.push({ kind: 'lit', value: foldChar(ch, caseInsensitive) });
            i++;
        }
    }

    let dp = new Uint8Array(tLen + 1);
    dp[0] = 1;
    for (const token of tokens) {
        const next = new Uint8Array(tLen + 1);
        if (token.kind === 'star') {
            let seen = 0;
            for (let j = 0; j <= tLen; j++) {
                if (dp[j]) {
                    seen = 1;
                }
                next[j] = seen;
            }
        } else {
            for (let j = 0; j < tLen; j++) {
                if (!dp[j]) {
                    continue;
                }
                const ch = text[j];
                if (token.kind === 'any') {
                    next[j + 1] = 1;
                } else if (token.kind === 'lit') {
                    if (foldChar(ch, caseInsensitive) === token.value) {
                        next[j + 1] = 1;
                    }
                } else {
                    const res = matchCharClass(pattern, token.start, ch, caseInsensitive);
                    if (res?.matched) {
                        next[j + 1] = 1;
                    }
                }
            }
        }
        dp = next;
    }
    return dp[tLen] === 1;
}

/**
 * Matches a sequence of pattern segments (supporting `**` for 0+ segments,
 * except a trailing `/**` after a prefix which requires at least 1 segment
 * beneath that prefix so `foo/**` ignores children of `foo` without ignoring
 * `foo` itself and blocking `!foo/keep.xlsm`).
 */
function matchSegments(
    patternSegs: readonly string[],
    pathSegs: readonly string[],
    caseInsensitive: boolean,
): boolean {
    const m = patternSegs.length;
    const n = pathSegs.length;
    let dp = new Uint8Array(n + 1);
    dp[0] = 1;

    for (let i = 0; i < m; i++) {
        const pSeg = patternSegs[i];
        const next = new Uint8Array(n + 1);
        if (pSeg === '**') {
            const requireOne = i === m - 1 && m > 1;
            let seen = 0;
            for (let j = 0; j <= n; j++) {
                if (requireOne) {
                    next[j] = seen;
                    if (dp[j]) {
                        seen = 1;
                    }
                } else {
                    if (dp[j]) {
                        seen = 1;
                    }
                    next[j] = seen;
                }
            }
        } else {
            for (let j = 0; j < n; j++) {
                if (dp[j] && matchSegment(pSeg, pathSegs[j], caseInsensitive)) {
                    next[j + 1] = 1;
                }
            }
        }
        dp = next;
    }
    return dp[n] === 1;
}

function ruleMatches(
    rule: XlideIgnoreRule,
    pathSegs: readonly string[],
    isDirectory: boolean,
    caseInsensitive: boolean,
): boolean {
    if (rule.directoryOnly && !isDirectory) {
        return false;
    }
    if (rule.anchored) {
        return matchSegments(rule.segments, pathSegs, caseInsensitive);
    }
    // Unanchored rules have a single segment (no internal `/`) and match any
    // basename at any depth.
    const pattern = rule.segments[0];
    if (pattern === '**') {
        return true;
    }
    return matchSegment(pattern, pathSegs[pathSegs.length - 1], caseInsensitive);
}

interface CompiledLayer {
    readonly baseDir: string;
    readonly depth: number;
    readonly rules: readonly XlideIgnoreRule[];
}

function pathDepth(normalized: string): number {
    if (!normalized || normalized === '/' || WINDOWS_DRIVE.test(normalized) && normalized.length === 3) {
        return 0;
    }
    return normalized.split('/').filter((s) => s.length > 0).length;
}

/**
 * Evaluates one or more `.xlideignore` files (including nested ones) with
 * `.gitignore`-like precedence: shallowest ignore file first, deeper ignore
 * files override shallower ones, later rules override earlier ones, and an
 * ignored parent directory excludes everything inside it.
 */
export class XlideIgnoreMatcher {
    private readonly layers: readonly CompiledLayer[];

    constructor(files: readonly XlideIgnoreFile[]) {
        const compiled: CompiledLayer[] = [];
        for (const file of files) {
            const rules = parseXlideIgnoreRules(file.content);
            if (rules.length === 0) {
                continue;
            }
            const baseDir = normalizeIgnorePath(file.baseDir);
            compiled.push({ baseDir, depth: pathDepth(baseDir), rules });
        }
        // Shallowest first; deterministic tie-break on baseDir.
        compiled.sort((a, b) => a.depth - b.depth || a.baseDir.localeCompare(b.baseDir));
        this.layers = compiled;
    }

    get isEmpty(): boolean {
        return this.layers.length === 0;
    }

    isIgnored(targetPath: string, options?: XlideIgnoreMatchOptions): boolean {
        if (this.layers.length === 0) {
            return false;
        }
        const normTarget = normalizeIgnorePath(targetPath);
        const applicable: Array<{ layer: CompiledLayer; relSegs: string[]; fold: boolean }> = [];
        for (const layer of this.layers) {
            const fold = options?.caseInsensitive ?? (isWindowsPath(layer.baseDir) && isWindowsPath(normTarget));
            const rel = relativePathWithin(layer.baseDir, normTarget, fold);
            if (rel !== undefined) {
                applicable.push({ layer, relSegs: rel.split('/'), fold });
            }
        }
        if (applicable.length === 0) {
            return false;
        }

        // Evaluate ancestor directories from shallowest to deepest so an
        // ignored directory excludes everything beneath it (matching .gitignore).
        const maxSegs = applicable[0].relSegs.length;
        for (let prefixLen = 1; prefixLen < maxSegs; prefixLen++) {
            const offsetFromTarget = maxSegs - prefixLen;
            let ignored = false;
            for (const entry of applicable) {
                const segCount = entry.relSegs.length - offsetFromTarget;
                if (segCount <= 0) {
                    continue;
                }
                const prefixSegs = entry.relSegs.slice(0, segCount);
                for (const rule of entry.layer.rules) {
                    if (ruleMatches(rule, prefixSegs, true, entry.fold)) {
                        ignored = !rule.negated;
                    }
                }
            }
            if (ignored) {
                return true;
            }
        }

        // Evaluate the target path itself.
        const targetIsDir = options?.isDirectory ?? false;
        let ignored = false;
        for (const entry of applicable) {
            for (const rule of entry.layer.rules) {
                if (ruleMatches(rule, entry.relSegs, targetIsDir, entry.fold)) {
                    ignored = !rule.negated;
                }
            }
        }
        return ignored;
    }
}
