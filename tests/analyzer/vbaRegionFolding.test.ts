import { describe, expect, it } from 'vitest';
import { vbaFoldingRanges, type VbaFoldingRange } from '../../src/analyzer/folding/foldingRanges';

function rangesFor(lines: string[], text?: string[]): VbaFoldingRange[] {
    return vbaFoldingRanges(lines.join('\r\n'), text?.join('\r\n'));
}

describe('custom region folding (#550)', () => {
    it('folds @Region / @End Region and #region / #endregion with kind "region"', () => {
        const atRanges = rangesFor([
            "'@Region Helpers",
            'Sub A()',
            '    x = 1',
            'End Sub',
            "'@End Region",
        ]);
        expect(atRanges).toEqual([
            { start: 0, end: 4, kind: 'region' },
            { start: 1, end: 3 },
        ]);
        expect('kind' in atRanges[1]).toBe(false);

        const hashRanges = rangesFor([
            "'#region Helpers",
            'Sub A()',
            '    x = 1',
            'End Sub',
            "'#endregion",
        ]);
        expect(hashRanges).toEqual([
            { start: 0, end: 4, kind: 'region' },
            { start: 1, end: 3 },
        ]);
    });

    it('matches markers case-insensitively with optional indentation, spacing, and labels', () => {
        const ranges = rangesFor([
            'Sub Main()',
            "    '   @region",
            '    x = 1',
            "    '   @END   REGION   done",
            "    ' #Region   Part Two",
            '    y = 2',
            "    '\t#EndRegion Part Two",
            'End Sub',
        ]);
        expect(ranges).toEqual([
            { start: 0, end: 7 },
            { start: 1, end: 3, kind: 'region' },
            { start: 4, end: 6, kind: 'region' },
        ]);
    });

    it('ignores non-marker comments, word-prefix collisions, and string literals', () => {
        const ranges = rangesFor([
            "'@Regions should not match",
            "'#regions should not match",
            "' note before @Region",
            'Sub Main()',
            '    s = "\'@Region"',
            '    t = "\'@End Region"',
            'End Sub',
            "'@End Regions",
            "'#endregions",
        ]);
        expect(ranges).toEqual([{ start: 3, end: 6 }]);
    });

    it('folds a region around multiple procedures while keeping all inner folds intact', () => {
        const ranges = rangesFor([
            "'@Region Math",
            'Function Add(ByVal a As Long, ByVal b As Long) As Long',
            '    If a > 0 Then',
            '        Add = a + b',
            '    End If',
            'End Function',
            '',
            'Function Mul(ByVal a As Long, ByVal b As Long) As Long',
            '    Mul = a * b',
            'End Function',
            "'@End Region",
        ]);
        expect(ranges).toEqual([
            { start: 0, end: 10, kind: 'region' },
            { start: 1, end: 5 },
            { start: 2, end: 4 },
            { start: 7, end: 9 },
        ]);
    });

    it('folds nested same-style and mixed-style regions cleanly', () => {
        const sameStyle = rangesFor([
            "'@Region Outer",
            "    '@Region Inner",
            '    Sub A()',
            '        x = 1',
            '    End Sub',
            "    '@End Region",
            "'@End Region",
        ]);
        expect(sameStyle).toEqual([
            { start: 0, end: 6, kind: 'region' },
            { start: 1, end: 5, kind: 'region' },
            { start: 2, end: 4 },
        ]);

        const mixedStyle = rangesFor([
            "'@Region Outer",
            "    '#region Inner",
            '    Sub A()',
            '        x = 1',
            '    End Sub',
            "    '#endregion",
            "'@End Region",
        ]);
        expect(mixedStyle).toEqual([
            { start: 0, end: 6, kind: 'region' },
            { start: 1, end: 5, kind: 'region' },
            { start: 2, end: 4 },
        ]);
    });

    it('handles unclosed regions, orphan closers, and mismatched cross-style closers without broken ranges', () => {
        const unclosed = rangesFor([
            "'@Region Unclosed",
            'Sub A()',
            '    x = 1',
            'End Sub',
        ]);
        expect(unclosed).toEqual([{ start: 1, end: 3 }]);

        const orphan = rangesFor([
            'Sub A()',
            "    '@End Region",
            "    '#endregion",
            '    x = 1',
            'End Sub',
        ]);
        expect(orphan).toEqual([{ start: 0, end: 4 }]);

        // A stray #endregion inside @Region must not prematurely close @Region.
        const strayCrossCloser = rangesFor([
            "'@Region Outer",
            'Sub A()',
            "    '#endregion",
            'End Sub',
            "'@End Region",
        ]);
        expect(strayCrossCloser).toEqual([
            { start: 0, end: 4, kind: 'region' },
            { start: 1, end: 3 },
        ]);

        // An unclosed inner #region inside a closed outer @Region closes the outer cleanly.
        const unclosedInner = rangesFor([
            "'@Region Outer",
            "    '#region UnclosedInner",
            '    Sub A()',
            '        x = 1',
            '    End Sub',
            "'@End Region",
        ]);
        expect(unclosedInner).toEqual([
            { start: 0, end: 5, kind: 'region' },
            { start: 2, end: 4 },
        ]);
    });

    it('ranks explicit regions above crossed blocks while preserving proper nesting', () => {
        const ranges = rangesFor([
            'Sub A()',
            "    '@Region Cross",
            '    x = 1',
            'End Sub',
            'Sub B()',
            '    y = 2',
            "    '@End Region",
            'End Sub',
        ]);
        expect(ranges).toContainEqual({ start: 1, end: 6, kind: 'region' });
        expect(ranges).not.toContainEqual({ start: 0, end: 3 });
        expect(ranges).not.toContainEqual({ start: 4, end: 7 });

        // Verify strict nesting and one range per first line.
        expect(new Set(ranges.map((r) => r.start)).size).toBe(ranges.length);
        const stack: VbaFoldingRange[] = [];
        for (const range of ranges) {
            while (stack.length > 0 && stack[stack.length - 1].end < range.start) {
                stack.pop();
            }
            if (stack.length > 0) {
                expect(range.end).toBeLessThanOrEqual(stack[stack.length - 1].end);
            }
            stack.push(range);
        }
    });

    it('reads regions from text even when analysisSource blanks a designer header', () => {
        const text = [
            'VERSION 5.00',
            'Begin VB.Form F',
            '   Caption = "x"',
            'End',
            "'#region Handlers",
            'Sub Form_Load()',
            '    x = 1',
            'End Sub',
            "'#endregion",
        ];
        const blanked = [
            '',
            '',
            '',
            '',
            "'#region Handlers",
            'Sub Form_Load()',
            '    x = 1',
            'End Sub',
            "'#endregion",
        ];
        expect(rangesFor(blanked, text)).toEqual([
            { start: 1, end: 2 },
            { start: 4, end: 8, kind: 'region' },
            { start: 5, end: 7 },
        ]);
    });
});
