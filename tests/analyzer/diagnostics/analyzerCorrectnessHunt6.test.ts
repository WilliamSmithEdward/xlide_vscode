// Diagnostics tests: round-6 oracle-verified analyzer correctness hunt
// (measured in Excel 16.0 build 20625.20174 via syntax_corpus/oracle/run_vbe_oracle.mjs).

import { describe, expect, it } from 'vitest';
import { analyzeVbaModuleSource } from '../../../src/vbaModuleAnalysis';
import { buildVbaProjectIndex, projectAnalysisOptionsForModule } from '../../../src/vbaProjectAnalysis';
import { EXCEL_OBJECT_MODEL, type HostObjectModel } from '../../../src/analyzer/host/excelObjectModel';
import { WORD_OBJECT_MODEL } from '../../../src/analyzer/host/wordObjectModel';
import { POWERPOINT_OBJECT_MODEL } from '../../../src/analyzer/host/powerpointObjectModel';
import { ACCESS_OBJECT_MODEL } from '../../../src/analyzer/host/accessObjectModel';
import { VB6_OBJECT_MODEL } from '../../../src/analyzer/host/vb6ObjectModel';
import { tokenize } from '../../../src/analyzer/lexer/tokenize';
import { parseExpression } from '../../../src/analyzer/parser/parseExpression';
import { parseModule } from '../../../src/analyzer/parser/parseModule';
import { isInvalidDateString, numericStringVerdict } from '../../../src/analyzer/diagnostics/stringConversion';

const ALL_HOSTS: readonly { name: string; model: HostObjectModel }[] = [
	{ name: 'excel', model: EXCEL_OBJECT_MODEL },
	{ name: 'word', model: WORD_OBJECT_MODEL },
	{ name: 'powerpoint', model: POWERPOINT_OBJECT_MODEL },
	{ name: 'access', model: ACCESS_OBJECT_MODEL },
	{ name: 'vb6', model: VB6_OBJECT_MODEL },
];

function errorCodes(
	source: string,
	options: Partial<Parameters<typeof analyzeVbaModuleSource>[0]> = {},
): string[] {
	return analyzeVbaModuleSource({ source, ...options })
		.diagnostics
		.filter((d) => d.severity === 'error')
		.map((d) => d.code);
}

describe('VBE oracle-verified analyzer correctness hunt (round 6)', () => {
	it('ignores member calls named GoTo/Resume in procedureLabels (Application.Goto, Selection.GoTo)', () => {
		const excelSource = [
			'Option Explicit',
			'Public Sub Main()',
			'    Dim rng As Range',
			'    Set rng = ActiveSheet.Range("A1")',
			'    Application.Goto rng',
			'End Sub',
			'',
		].join('\n');
		expect(errorCodes(excelSource, { hostModel: EXCEL_OBJECT_MODEL })).not.toContain('undefined-label');

		const wordSource = [
			'Option Explicit',
			'Public Sub Main()',
			'    Selection.GoTo wdGoToLine, wdGoToFirst',
			'End Sub',
			'',
		].join('\n');
		expect(errorCodes(wordSource, { hostModel: WORD_OBJECT_MODEL })).not.toContain('undefined-label');
	});

	it('handles localDeclarationOrder edge cases (#Const/#If, continued headers, On GoTo lists, multi-declarator Const)', () => {
		const validSource = [
			'Option Explicit',
			'Const K As Long = 10',
			'Private Sub Helper( _',
			'    Optional ByVal a As Long = K _',
			')',
			'    Const K As Long = 1',
			'    Dim y As Long',
			'    y = a + K',
			'End Sub',
			'Public Sub Main()',
			'#Const FLAG = 1',
			'    Dim FLAG As Long',
			'    FLAG = 2',
			'    Dim n As Long',
			'    n = 1',
			'    On n GoTo L1, L2',
			'    Dim L2 As Long',
			'    L2 = 3',
			'L1:',
			'    Helper',
			'    Exit Sub',
			'L2:',
			'End Sub',
			'',
		].join('\n');
		for (const { name, model: hostModel } of ALL_HOSTS) {
			expect(errorCodes(validSource, { hostModel }), name).toEqual([]);
		}

		const badConst = [
			'Option Explicit',
			'Public Sub Main()',
			'    Const A = B + 1, B = 2',
			'End Sub',
			'',
		].join('\n');
		expect(errorCodes(badConst)).toContain('undeclared-variable');
	});

	it('handles lexical line continuations (non-ASCII identifier_, numbered Rem, bracketed [a _]) and For/Next suffixes', () => {
		const lexSource = [
			'Option Explicit',
			'Public Sub Main(ByVal rs As Object)',
			'10 Rem foo _ bar',
			'    Dim café_ As Long',
			'    Dim x As Variant',
			'    café_ = 1',
			'    x = café_',
			'    x = rs![a _]',
			'    Dim i%, s As Long',
			'    For i% = 1 To 3',
			'        s = s + i%',
			'    Next i%',
			'End Sub',
			'',
		].join('\n');
		for (const { name, model: hostModel } of ALL_HOSTS) {
			expect(errorCodes(lexSource, { hostModel }), name).toEqual([]);
		}

		const parsed = parseModule(lexSource);
		const proc = parsed.members.find((m) => m.kind === 'Procedure');
		const forNode = proc?.kind === 'Procedure' ? proc.body.find((n) => n.kind === 'ForBlock') : undefined;
		expect(forNode?.kind).toBe('ForBlock');
		if (forNode?.kind === 'ForBlock') {
			expect(forNode.controlVariable).toBe('i');
		}
	});

	it('evaluates #If Like [] and [!] per MS-VBAL, rejects multi-sign numbers and bad times, and parses With leading bang', () => {
		const likeSource = [
			'Option Explicit',
			'Public Sub Main()',
			'#If "" Like "[]" Then',
			'    Dim ok1 As Long',
			'#Else',
			'    Dim bad1 As NoSuchType1',
			'#End If',
			'#If "!" Like "[!]" Then',
			'    Dim ok2 As Long',
			'#Else',
			'    Dim bad2 As NoSuchType2',
			'#End If',
			'#If "a" Like "[!]" Then',
			'    Dim bad3 As NoSuchType3',
			'#Else',
			'    Dim ok3 As Long',
			'#End If',
			'End Sub',
			'',
		].join('\n');
		for (const { name, model: hostModel } of ALL_HOSTS) {
			expect(errorCodes(likeSource, { hostModel }), name).toEqual([]);
		}

		for (const bad of ['--5', '((5))', '-5-', '+-5']) {
			expect(numericStringVerdict(bad).kind, bad).toBe('invalid');
		}
		expect(isInvalidDateString('25:00')).toBe(true);
		expect(isInvalidDateString('10:60')).toBe(true);

		const parseExpr = (text: string) => {
			const toks = tokenize(text).filter((t) => t.kind !== 'newline' && t.kind !== 'comment');
			return parseExpression(toks);
		};
		for (const expr of ['!FieldName', '![First Name]']) {
			const res = parseExpr(expr);
			expect(res.diagnostics, expr).toEqual([]);
			expect(res.expr?.exprKind, expr).toBe('MemberAccessExpr');
		}
	});

	it('exports default-Public Enum members from class modules, skips inactive For Each in objectValues, and ignores ! in lateBinding', () => {
		const c1Source = [
			'Option Explicit',
			'Enum Status',
			'    StatusOk = 1',
			'End Enum',
			'',
		].join('\n');
		const m1Source = [
			'Option Explicit',
			'Public Sub Main()',
			'    Dim s As Status',
			'    Dim b As Byte',
			'    s = StatusOk',
			'    b = StatusOk',
			'End Sub',
			'',
		].join('\n');
		const index = buildVbaProjectIndex([
			{ moduleName: 'C1', moduleKind: 'class', source: c1Source },
			{ moduleName: 'M1', moduleKind: 'standard', source: m1Source },
		]);
		const m1Errors = errorCodes(m1Source, {
			moduleName: 'M1',
			moduleKind: 'standard',
			...projectAnalysisOptionsForModule(index, 'M1'),
		});
		expect(m1Errors).toEqual([]);

		// Inactive #If False For Each over plain class should not emit object-default-value
		const inactiveForEach = [
			'Option Explicit',
			'Public Sub Main()',
			'    Dim c As C1',
			'#If False Then',
			'    Dim v As Variant',
			'    For Each v In c',
			'    Next v',
			'#End If',
			'End Sub',
			'',
		].join('\n');
		const idx2 = buildVbaProjectIndex([
			{ moduleName: 'C1', moduleKind: 'class', source: 'Option Explicit\nPublic X As Long\n' },
			{ moduleName: 'M1', moduleKind: 'standard', source: inactiveForEach },
		]);
		expect(errorCodes(inactiveForEach, {
			moduleName: 'M1',
			moduleKind: 'standard',
			...projectAnalysisOptionsForModule(idx2, 'M1'),
		})).toEqual([]);
	});
});
