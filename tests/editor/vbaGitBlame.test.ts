import { describe, expect, it } from 'vitest';
import {
    alignLinesWithBaseBlame,
    computeHistoryBlame,
    computeHistoryBlameBaseline,
    formatBlameHint,
    formatBlameHover,
    parseGitBlamePorcelain,
    type BlameFormatLabels,
    type HistoryCommitSnapshot,
} from '../../src/vbaGitBlameCore';

const SAMPLE_LABELS: BlameFormatLabels = {
    uncommitted: 'Not committed yet',
    uncommittedHover: 'Not committed yet',
    commitLabel: 'Commit',
    authorLabel: 'Author',
    dateLabel: 'Date',
    truncatedNote: 'History limited to the most recent 30 commits.',
};

describe('parseGitBlamePorcelain', () => {
    it('parses multi-commit porcelain output with elided repeat headers', () => {
        const sha1 = '1111111111111111111111111111111111111111';
        const sha2 = '2222222222222222222222222222222222222222';
        const porcelain = [
            `${sha1} 1 1 2`,
            'author Alice',
            'author-mail <alice@example.com>',
            'author-time 1700000000',
            'author-tz +0000',
            'summary Initial commit',
            'filename Module1.bas',
            '\tOption Explicit',
            `${sha1} 2 2`,
            '\tPublic Sub Main()',
            `${sha2} 3 3 1`,
            'author Bob',
            'author-time 1700086400',
            'summary Add greeting',
            'filename Module1.bas',
            '\t    Debug.Print "Hi"',
            `${sha1} 4 4 1`,
            '\tEnd Sub',
        ].join('\n');

        const parsed = parseGitBlamePorcelain(porcelain);
        expect(parsed.lines).toEqual([
            'Option Explicit',
            'Public Sub Main()',
            '    Debug.Print "Hi"',
            'End Sub',
        ]);
        expect(parsed.rows).toHaveLength(4);
        expect(parsed.rows[0]).toMatchObject({
            lineNumber: 1,
            shortHash: '1111111',
            author: 'Alice',
            date: '2023-11-14',
            summary: 'Initial commit',
            uncommitted: false,
        });
        expect(parsed.rows[1]).toMatchObject({
            lineNumber: 2,
            author: 'Alice',
            summary: 'Initial commit',
        });
        expect(parsed.rows[2]).toMatchObject({
            lineNumber: 3,
            shortHash: '2222222',
            author: 'Bob',
            date: '2023-11-15',
            summary: 'Add greeting',
        });
        expect(parsed.rows[3]).toMatchObject({
            lineNumber: 4,
            author: 'Alice',
            summary: 'Initial commit',
        });
    });

    it('marks all-zero SHAs as uncommitted', () => {
        const zero = '0'.repeat(40);
        const porcelain = [
            `${zero} 1 1 1`,
            'author Not Committed Yet',
            'author-time 1700000000',
            'summary Version of Module1.bas from index',
            '\tDim x As Long',
        ].join('\n');

        const parsed = parseGitBlamePorcelain(porcelain);
        expect(parsed.rows).toHaveLength(1);
        expect(parsed.rows[0].uncommitted).toBe(true);
        expect(parsed.rows[0].hash).toBe('');
    });
});

describe('computeHistoryBlame & alignLinesWithBaseBlame', () => {
    const c1 = {
        hash: 'aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa',
        shortHash: 'aaaaaaa',
        author: 'Alice',
        date: '2026-01-10',
        subject: 'Create Module1',
    };
    const c2 = {
        hash: 'bbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbbb',
        shortHash: 'bbbbbbb',
        author: 'Bob',
        date: '2026-02-15',
        subject: 'Add calculation',
    };
    const c3 = {
        hash: 'cccccccccccccccccccccccccccccccccccccccc',
        shortHash: 'ccccccc',
        author: 'Carol',
        date: '2026-03-01',
        subject: 'Refactor output',
    };

    it('attributes lines across binary workbook commits and marks uncommitted buffer edits', () => {
        const snapshots: HistoryCommitSnapshot[] = [
            { commit: c1, source: 'Option Explicit\r\nSub Run()\r\n    MsgBox 1\r\nEnd Sub\r\n' },
            { commit: c2, source: 'Option Explicit\r\nSub Run()\r\n    Dim total As Long\r\n    MsgBox 1\r\nEnd Sub\r\n' },
            { commit: c3, source: 'Option Explicit\r\nSub Run()\r\n    Dim total As Long\r\n    Debug.Print total\r\nEnd Sub\r\n' },
        ];

        const liveBuffer = [
            'Option Explicit',
            'Sub Run()',
            '    Dim total As Long',
            '    total = 42',
            '    Debug.Print total',
            'End Sub',
        ].join('\n');

        const rows = computeHistoryBlame(snapshots, liveBuffer);
        expect(rows.map((r) => [r.lineNumber, r.uncommitted ? 'UNCOMMITTED' : r.author])).toEqual([
            [1, 'Alice'],
            [2, 'Alice'],
            [3, 'Bob'],
            [4, 'UNCOMMITTED'],
            [5, 'Carol'],
            [6, 'Alice'],
        ]);
    });

    it('handles modules that did not exist in earlier commits or were recreated', () => {
        const snapshots: HistoryCommitSnapshot[] = [
            { commit: c1, source: undefined },
            { commit: c2, source: 'Sub Added()\nEnd Sub\n' },
            { commit: c3, source: undefined },
            { commit: c3, source: 'Sub Recreated()\nEnd Sub\n' },
        ];
        const rows = computeHistoryBlame(snapshots, 'Sub Recreated()\nEnd Sub\n');
        expect(rows).toHaveLength(2);
        expect(rows[0].author).toBe('Carol');
        expect(rows[1].author).toBe('Carol');
    });

    it('marks all lines uncommitted when HEAD baseline is empty', () => {
        const baseline = computeHistoryBlameBaseline([]);
        const rows = alignLinesWithBaseBlame(baseline.headLines, baseline.headRows, 'Sub BrandNew()\nEnd Sub\n');
        expect(rows).toHaveLength(2);
        expect(rows.every((r) => r.uncommitted)).toBe(true);
    });
});

describe('formatBlameHint & formatBlameHover', () => {
    it('formats committed rows with author truncation and rich Markdown hover', () => {
        const row = {
            lineNumber: 1,
            hash: 'abcdef1234567890abcdef1234567890abcdef12',
            shortHash: 'abcdef1',
            author: 'Alexandria VeryLongLastName',
            date: '2026-04-20',
            summary: 'Fix boundary check',
            uncommitted: false,
        };
        const hint = formatBlameHint(row, SAMPLE_LABELS);
        expect(hint).toContain('\u2026');
        expect(hint).toContain('2026-04-20');

        const hover = formatBlameHover(row, SAMPLE_LABELS, { truncatedHistory: true });
        expect(hover).toContain('**Fix boundary check**');
        expect(hover).toContain('`abcdef1`');
        expect(hover).toContain('Alexandria VeryLongLastName');
        expect(hover).toContain('2026-04-20');
        expect(hover).toContain('most recent 30 commits');
    });

    it('formats uncommitted rows cleanly', () => {
        const row = {
            lineNumber: 3,
            hash: '',
            shortHash: '',
            author: '',
            date: '',
            summary: '',
            uncommitted: true,
        };
        expect(formatBlameHint(row, SAMPLE_LABELS)).toBe('Not committed yet');
        expect(formatBlameHover(row, SAMPLE_LABELS)).toBe('Not committed yet');
    });
});
