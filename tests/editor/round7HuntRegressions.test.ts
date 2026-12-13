import { describe, expect, it, vi } from 'vitest';

vi.mock('vscode', async () => (await import('../helpers/vscodeMock')).vscodeMock());

import { psSingleQuoted } from '../../src/util/powershell';
import {
	detectSmartBlockOpener,
	resolveLoopIteratorSyncEdit,
	withMemberContinuationText,
} from '../../src/vbaSmartEnter';
import { emptyContinuedCommentMarkerStart } from '../../src/vbaSmartBackspace';
import { shadowScopesFor } from '../../src/vbaStandardModuleRename';
import { defaultInstanceSpans } from '../../src/vbaUserFormRename';

describe('round 7 hunt regressions', () => {
	describe('psSingleQuoted Unicode smart-quote escaping', () => {
		it('doubles ASCII and Unicode single-quote delimiters', () => {
			expect(psSingleQuoted("Bob's")).toBe("'Bob''s'");
			expect(psSingleQuoted('Report\u2019; calc; #.xlsm')).toBe("'Report\u2019\u2019; calc; #.xlsm'");
			expect(psSingleQuoted('\u2018\u2019\u201a\u201b')).toBe("'\u2018\u2018\u2019\u2019\u201a\u201a\u201b\u201b'");
		});
	});

	describe('vbaSmartEnter loop iterator sync & opener fixes', () => {
		it('does not corrupt For/Next keywords when iterator name is a substring of the keyword', () => {
			// Editing `For x` -> `For y` must replace `x` after `Next `, never `x` inside `Next`!
			const src1 = 'Sub Test()\n    For y = 1 To 10\n    Next x\nEnd Sub\n';
			const offset1 = src1.indexOf('For y') + 'For y'.length;
			const edit1 = resolveLoopIteratorSyncEdit(src1, offset1);
			expect(edit1).toBeDefined();
			const result1 = src1.slice(0, edit1!.span.start) + edit1!.newText + src1.slice(edit1!.span.end);
			expect(result1).toContain('Next y');
			expect(result1).not.toContain('Neyt');

			// Editing `Next r` -> `Next row` must replace `r` after `For `, never `r` inside `For`!
			const src2 = 'Sub Test()\n    For r = 1 To 10\n    Next row\nEnd Sub\n';
			const offset2 = src2.indexOf('Next row') + 'Next row'.length;
			const edit2 = resolveLoopIteratorSyncEdit(src2, offset2);
			expect(edit2).toBeDefined();
			const result2 = src2.slice(0, edit2!.span.start) + edit2!.newText + src2.slice(edit2!.span.end);
			expect(result2).toContain('For row = 1 To 10');
			expect(result2).not.toContain('Forow');
		});

		it('allows named arguments (:=) and date/time literals in block openers', () => {
			expect(detectSmartBlockOpener('If Range.Find(What:="foo") Is Nothing Then')).toEqual({
				endKeyword: 'End If',
			});
			expect(detectSmartBlockOpener('With Workbooks.Open(Filename:="a.xlsx")')).toEqual({
				endKeyword: 'End With',
				bodyPrefix: '.',
			});
			expect(detectSmartBlockOpener('If Now > #12:30:00 PM# Then')).toEqual({
				endKeyword: 'End If',
			});
		});

		it('skips incomplete openers and With-member continuation on trailing line continuation (_)', () => {
			expect(detectSmartBlockOpener('Sub Foo(ByVal a As Long, _')).toBeUndefined();
			expect(detectSmartBlockOpener('With ActiveWorkbook _')).toBeUndefined();
			expect(detectSmartBlockOpener('For i = 1 To _')).toBeUndefined();
			const withSrc = 'Sub S()\n    With ActiveSheet\n        .Range("A1").Value = _\n        \n    End With\nEnd Sub\n';
			expect(withMemberContinuationText(withSrc, 2)).toBeUndefined();
		});
	});

	describe('vbaSmartBackspace mirrored comment spacing', () => {
		it('clears continued comments with multiple spaces or tabs after the apostrophe', () => {
			expect(emptyContinuedCommentMarkerStart("    '    ", 9, "    '    hello")).toBe(4);
			expect(emptyContinuedCommentMarkerStart("    '\t", 6, "    '\thello")).toBe(4);
		});
	});

	describe('rename shadow & UserForm safety', () => {
		it('detects module-level Procedure, Type, and Enum/EnumMember shadowing in shadowScopesFor', () => {
			expect(shadowScopesFor('Private Function Helper() As Object\nEnd Function\n', 'helper').moduleLevel).toBe(true);
			expect(shadowScopesFor('Private Type Helper\n    X As Long\nEnd Type\n', 'helper').moduleLevel).toBe(true);
			expect(shadowScopesFor('Private Enum Colors\n    Helper = 1\nEnd Enum\n', 'helper').moduleLevel).toBe(true);
		});

		it('does not rewrite UDT fields, Enum members, or GoTo labels during UserForm rename', () => {
			const sourceWithEnum = [
				'Private Type TData',
				'    UserForm1 As Long',
				'End Type',
				'Private Enum EMode',
				'    UserForm1 = 1',
				'End Enum',
				'Sub Run()',
				'    On Error GoTo UserForm1',
				'    UserForm1.Show',
				'UserForm1:',
				'End Sub',
			].join('\n');
			expect(defaultInstanceSpans(sourceWithEnum, 'UserForm1')).toHaveLength(0);

			const sourceNoEnum = [
				'Private Type TData',
				'    UserForm1 As Long',
				'End Type',
				'Sub Run()',
				'    On Error GoTo UserForm1',
				'    UserForm1.Show',
				'UserForm1:',
				'End Sub',
			].join('\n');
			const spans = defaultInstanceSpans(sourceNoEnum, 'UserForm1');
			// Only `UserForm1` in `UserForm1.Show` should be renamed!
			expect(spans).toHaveLength(1);
			expect(sourceNoEnum.slice(spans[0].start, spans[0].end + 5)).toBe('UserForm1.Show');
		});
	});
});
