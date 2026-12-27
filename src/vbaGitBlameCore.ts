// Pure, VS Code-independent Git blame parser, virtual-module history blame
// engine, live-buffer alignment, and inline/hover formatting helpers.

import type { GitCommit } from './gitFileHistory';
import { diffLines, splitLines } from './util/lineDiff';

const UNCOMMITTED_HASH = '0000000000000000000000000000000000000000';
const MAX_INLINE_AUTHOR_CHARS = 20;

export interface BlameRow {
    /** 1-based line number in the attributed document. */
    readonly lineNumber: number;
    /** Full 40-char commit SHA, or empty string when uncommitted. */
    readonly hash: string;
    /** Short 7-char commit SHA, or empty string when uncommitted. */
    readonly shortHash: string;
    readonly author: string;
    /** ISO date (`YYYY-MM-DD`), or empty string when uncommitted. */
    readonly date: string;
    readonly summary: string;
    readonly uncommitted: boolean;
}

export interface ParsedBlamePorcelain {
    readonly rows: readonly BlameRow[];
    /** Source lines reported by `git blame --porcelain`, in 1-based line order. */
    readonly lines: readonly string[];
}

export interface HistoryCommitSnapshot {
    readonly commit: GitCommit;
    /** Module text at this commit, or `undefined` when the module did not exist. */
    readonly source: string | undefined;
}

export interface BlameFormatLabels {
    readonly uncommitted: string;
    readonly uncommittedHover: string;
    readonly commitLabel: string;
    readonly authorLabel: string;
    readonly dateLabel: string;
    readonly truncatedNote: string;
}

export type BlameReading =
    | { readonly kind: 'ok'; readonly headLines: readonly string[]; readonly headRows: readonly BlameRow[]; readonly truncatedHistory?: boolean }
    | { readonly kind: 'untracked' }
    | { readonly kind: 'notInRepo' }
    | { readonly kind: 'unavailable'; readonly detail: string };

function uncommittedRow(lineNumber: number): BlameRow {
    return {
        lineNumber,
        hash: '',
        shortHash: '',
        author: '',
        date: '',
        summary: '',
        uncommitted: true,
    };
}

function unixSecondsToIsoDate(raw: string): string {
    const seconds = Number(raw);
    if (!Number.isFinite(seconds) || seconds <= 0) {
        return '';
    }
    return new Date(seconds * 1000).toISOString().slice(0, 10);
}

/**
 * Parses `git blame --porcelain` stdout into per-line {@link BlameRow} entries
 * alongside the exact committed source lines. Handles git's metadata elision
 * (headers are emitted only on the first appearance of a commit SHA) and the
 * all-zero uncommitted SHA.
 */
export function parseGitBlamePorcelain(porcelain: string): ParsedBlamePorcelain {
    if (!porcelain) {
        return { rows: [], lines: [] };
    }

    const rawLines = porcelain.split(/\r?\n/);
    const metaByHash = new Map<string, { author: string; date: string; summary: string }>();
    const rows: BlameRow[] = [];
    const lines: string[] = [];

    let currentHash = '';
    let currentLineNumber = 0;

    for (let i = 0; i < rawLines.length; i++) {
        const raw = rawLines[i];
        if (raw.length === 0) {
            continue;
        }
        if (raw[0] === '\t') {
            if (currentHash) {
                const uncommitted = currentHash === UNCOMMITTED_HASH;
                const meta = metaByHash.get(currentHash);
                rows.push(
                    uncommitted
                        ? uncommittedRow(currentLineNumber || rows.length + 1)
                        : {
                            lineNumber: currentLineNumber || rows.length + 1,
                            hash: currentHash,
                            shortHash: currentHash.slice(0, 7),
                            author: meta?.author ?? '',
                            date: meta?.date ?? '',
                            summary: meta?.summary ?? '',
                            uncommitted: false,
                        },
                );
                lines.push(raw.slice(1));
                currentHash = '';
            }
            continue;
        }

        const headerMatch = /^([0-9a-f]{40})\s+\d+\s+(\d+)(?:\s+\d+)?$/.exec(raw);
        if (headerMatch) {
            currentHash = headerMatch[1];
            currentLineNumber = Number(headerMatch[2]);
            if (!metaByHash.has(currentHash)) {
                metaByHash.set(currentHash, { author: '', date: '', summary: '' });
            }
            continue;
        }

        if (!currentHash) {
            continue;
        }
        const meta = metaByHash.get(currentHash);
        if (!meta) {
            continue;
        }

        if (raw.startsWith('author ')) {
            meta.author = raw.slice('author '.length).trim();
        } else if (raw.startsWith('author-time ')) {
            meta.date = unixSecondsToIsoDate(raw.slice('author-time '.length).trim());
        } else if (raw.startsWith('summary ')) {
            meta.summary = raw.slice('summary '.length).trim();
        }
    }

    return { rows, lines };
}

/**
 * Aligns a live editor buffer (`currentSource`) against a committed HEAD blame
 * baseline using Myers line diff. Equal lines retain their original commit
 * attribution; inserted or modified lines are marked `uncommitted: true`.
 */
export function alignLinesWithBaseBlame(
    headLines: readonly string[],
    headRows: readonly BlameRow[],
    currentSource: string,
): BlameRow[] {
    const currentLines = splitLines(currentSource);
    if (currentLines.length === 0) {
        return [];
    }
    if (headLines.length === 0 || headRows.length === 0) {
        return currentLines.map((_, index) => uncommittedRow(index + 1));
    }

    const ops = diffLines(headLines, currentLines);
    const out: BlameRow[] = [];
    let headIndex = 0;
    let currentLineNumber = 1;

    for (const op of ops) {
        if (op.kind === 'equal') {
            const base = headRows[headIndex];
            out.push(
                base
                    ? { ...base, lineNumber: currentLineNumber }
                    : uncommittedRow(currentLineNumber),
            );
            headIndex++;
            currentLineNumber++;
        } else if (op.kind === 'delete') {
            headIndex++;
        } else {
            out.push(uncommittedRow(currentLineNumber));
            currentLineNumber++;
        }
    }

    return out;
}

/**
 * Computes per-line blame for a virtual module stored inside a binary Office
 * container by walking its Git commit history from oldest to newest using
 * Myers line diff. Returns both the HEAD baseline lines and their rows so
 * subsequent unsaved editor edits can re-align instantaneously in memory.
 */
export function computeHistoryBlameBaseline(
    commitsOldestFirst: readonly HistoryCommitSnapshot[],
): { headLines: string[]; headRows: BlameRow[] } {
    let attributed: Array<{ line: string; commit: GitCommit }> = [];

    for (const snapshot of commitsOldestFirst) {
        if (snapshot.source === undefined) {
            attributed = [];
            continue;
        }
        const nextLines = splitLines(snapshot.source);
        if (attributed.length === 0) {
            attributed = nextLines.map((line) => ({ line, commit: snapshot.commit }));
            continue;
        }
        const prevLines = attributed.map((entry) => entry.line);
        const ops = diffLines(prevLines, nextLines);
        const nextAttributed: Array<{ line: string; commit: GitCommit }> = [];
        let oldIdx = 0;
        for (const op of ops) {
            if (op.kind === 'equal') {
                nextAttributed.push(attributed[oldIdx]);
                oldIdx++;
            } else if (op.kind === 'delete') {
                oldIdx++;
            } else {
                nextAttributed.push({ line: op.line, commit: snapshot.commit });
            }
        }
        attributed = nextAttributed;
    }

    const headLines = attributed.map((entry) => entry.line);
    const headRows: BlameRow[] = attributed.map((entry, idx) => ({
        lineNumber: idx + 1,
        hash: entry.commit.hash,
        shortHash: entry.commit.shortHash || entry.commit.hash.slice(0, 7),
        author: entry.commit.author,
        date: entry.commit.date,
        summary: entry.commit.subject,
        uncommitted: false,
    }));
    return { headLines, headRows };
}

/**
 * Computes full per-line blame for a virtual module by walking commit history
 * and aligning against the current buffer text.
 */
export function computeHistoryBlame(
    commitsOldestFirst: readonly HistoryCommitSnapshot[],
    currentSource: string,
): BlameRow[] {
    const baseline = computeHistoryBlameBaseline(commitsOldestFirst);
    return alignLinesWithBaseBlame(baseline.headLines, baseline.headRows, currentSource);
}

function truncateInlineAuthor(author: string): string {
    const trimmed = author.trim();
    if (trimmed.length <= MAX_INLINE_AUTHOR_CHARS) {
        return trimmed;
    }
    return `${trimmed.slice(0, MAX_INLINE_AUTHOR_CHARS - 1)}\u2026`;
}

/** Formats the compact inline ghost annotation shown at the end of a code line. */
export function formatBlameHint(row: BlameRow, labels: Pick<BlameFormatLabels, 'uncommitted'>): string {
    if (row.uncommitted) {
        return labels.uncommitted;
    }
    const author = truncateInlineAuthor(row.author);
    if (author && row.date) {
        return `${author}, ${row.date}`;
    }
    return author || row.date || row.shortHash;
}

/** Formats the detailed Markdown hover card for a blamed line. */
export function formatBlameHover(
    row: BlameRow,
    labels: BlameFormatLabels,
    options: { truncatedHistory?: boolean } = {},
): string {
    if (row.uncommitted) {
        return labels.uncommittedHover;
    }
    const parts: string[] = [];
    if (row.summary) {
        parts.push(`**${row.summary}**`);
    }
    const meta: string[] = [];
    if (row.shortHash) {
        meta.push(`${labels.commitLabel}: \`${row.shortHash}\``);
    }
    if (row.author) {
        meta.push(`${labels.authorLabel}: ${row.author}`);
    }
    if (row.date) {
        meta.push(`${labels.dateLabel}: ${row.date}`);
    }
    if (meta.length > 0) {
        parts.push(meta.join('  \n'));
    }
    if (options.truncatedHistory) {
        parts.push(`_${labels.truncatedNote}_`);
    }
    return parts.join('\n\n');
}
