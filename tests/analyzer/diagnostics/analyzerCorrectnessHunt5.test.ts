// Diagnostics tests: round-5 oracle-verified analyzer correctness hunt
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

describe('VBE oracle-verified analyzer correctness hunt (round 5)', () => {
	it('parses keyword-led primaries (Me, Date, DoEvents), dotted AddressOf, dotted TypeOf, and With .Mid$', () => {
		const parseExpr = (text: string) => {
			const toks = tokenize(text).filter((t) => t.kind !== 'newline' && t.kind !== 'comment');
			return parseExpression(toks);
		};
		for (const expr of [
			'Me',
			'Me.Name',
			'Date',
			'Date$',
			'DoEvents',
			'AddressOf M1.MyCallback',
			'TypeOf o Is Excel.Worksheet',
			'.Mid$(s, 1)',
		]) {
			const result = parseExpr(expr);
			expect(result.diagnostics, expr).toEqual([]);
			expect(result.expr, expr).not.toBeNull();
		}
		const addr = parseExpr('AddressOf M1.MyCallback').expr;
		expect(addr?.exprKind).toBe('AddressOfExpr');
		if (addr?.exprKind === 'AddressOfExpr') {
			expect(addr.target.exprKind).toBe('MemberAccessExpr');
		}
		const tof = parseExpr('TypeOf o Is Excel.Worksheet').expr;
		expect(tof?.exprKind).toBe('TypeOfIsExpr');
		if (tof?.exprKind === 'TypeOfIsExpr') {
			expect(tof.typeName).toBe('Excel.Worksheet');
		}
	});

	it('respects conditional guards in handlerFlow (Err.Number = 0, GoSub guard, guarded Property Get recursion)', () => {
		const handlerSource = [
			'Option Explicit',
			'Public Sub Main()',
			'    On Error GoTo ErrHandler',
			'    Dim x As Long',
			'    x = 1',
			'ErrHandler:',
			'    If Err.Number = 0 Then Exit Sub',
			'    Err.Raise Err.Number',
			'End Sub',
			'',
		].join('\n');
		const gosubSource = [
			'Option Explicit',
			'Public Sub Main()',
			'    Dim inSub As Boolean',
			'    inSub = True',
			'    GoSub Work',
			'    inSub = False',
			'Work:',
			'    If Not inSub Then Exit Sub',
			'    Return',
			'End Sub',
			'',
		].join('\n');
		const propSource = [
			'Option Explicit',
			'Private mReady As Boolean',
			'Public Property Get Depth() As Long',
			'    If mReady Then',
			'        Depth = 42',
			'        Exit Property',
			'    End If',
			'    mReady = True',
			'    Depth = Me.Depth',
			'End Property',
			'',
		].join('\n');
		for (const { name, model: hostModel } of ALL_HOSTS) {
			expect(errorCodes(handlerSource, { hostModel }), name).not.toContain('handler-fall-through');
			expect(errorCodes(gosubSource, { hostModel }), name).not.toContain('return-without-gosub');
			expect(errorCodes(propSource, { moduleKind: 'class', hostModel }), name).not.toContain('recursive-property-accessor');
		}
	});

	it('handles parenthesized first args in Application.Run and qualified calls, plus Call Foo$(1)', () => {
		const appRunSource = [
			'Option Explicit',
			'Public Sub MyMacro(ByVal x As Long)',
			'End Sub',
			'Public Sub Main()',
			'    Application.Run ("MyMacro"), 1',
			'End Sub',
			'',
		].join('\n');
		expect(errorCodes(appRunSource, { hostModel: EXCEL_OBJECT_MODEL })).toEqual([]);

		const m2Source = [
			'Option Explicit',
			'Public Function Foo$(ByVal x As Long)',
			'    Foo$ = CStr(x)',
			'End Function',
			'Public Sub Two(a As Long, b As Long)',
			'End Sub',
			'',
		].join('\n');
		const m1Source = [
			'Option Explicit',
			'Public Sub Main()',
			'    Call M2.Foo$(1)',
			'    M2.Two (1), 2',
			'End Sub',
			'',
		].join('\n');
		const index = buildVbaProjectIndex([
			{ moduleName: 'M2', moduleType: 'standard', source: m2Source },
			{ moduleName: 'M1', moduleType: 'standard', source: m1Source },
		]);
		const m1Errors = errorCodes(m1Source, {
			moduleName: 'M1',
			moduleKind: 'standard',
			...projectAnalysisOptionsForModule(index, 'M1'),
		});
		expect(m1Errors).toEqual([]);
	});

	it('catches Private Type in public signatures of document/userform modules and allows WithEvents event handlers in classes', () => {
		const privateTypeSource = [
			'Option Explicit',
			'Private Type MyRec',
			'    x As Long',
			'End Type',
			'Public Sub S(r As MyRec)',
			'End Sub',
			'',
		].join('\n');
		for (const { name, model: hostModel } of ALL_HOSTS) {
			expect(errorCodes(privateTypeSource, { moduleName: 'ThisWorkbook', moduleKind: 'document', hostModel }), `${name}-doc`).toContain('private-type-in-public-signature');
			expect(errorCodes(privateTypeSource, { moduleName: 'UserForm1', moduleKind: 'userform', hostModel }), `${name}-uf`).toContain('private-type-in-public-signature');
		}

		const withEventsSource = [
			'Option Explicit',
			'Private WithEvents Workbook As Excel.Workbook',
			'Private Sub Workbook_Open()',
			'End Sub',
			'',
		].join('\n');
		const diags = analyzeVbaModuleSource({
			source: withEventsSource,
			moduleName: 'C1',
			moduleKind: 'class',
			hostModel: EXCEL_OBJECT_MODEL,
		}).diagnostics;
		expect(diags.map((d) => d.code)).not.toContain('event-handler-wrong-module');
	});

	it('fixes single-line If branches, loop first-mentions, unallocated array pass-through, fixed-string array bounds, filePaths, formContents, and longLongNarrowing', () => {
		// argumentShape: single-line If statement call
		const argShapeSource = [
			'Option Explicit',
			'Sub TakeScalar(ByVal x As Long)',
			'End Sub',
			'Sub Test(ByVal cond As Boolean)',
			'    Dim arr(1 To 3) As Long',
			'    If cond Then TakeScalar arr',
			'End Sub',
			'',
		].join('\n');
		expect(errorCodes(argShapeSource)).toContain('argument-shape-mismatch');

		// argumentTypes & omittedArguments: loop first-mention + unallocated array pass-through a()
		const loopSource = [
			'Option Explicit',
			'Private Sub TakeCol(ByVal c As Collection)',
			'End Sub',
			'Private Sub ReadArr(a() As Long)',
			'    Dim n As Long',
			'    n = a(1)',
			'End Sub',
			'Private Sub Alloc(arr() As Long)',
			'    ReDim arr(1 To 5)',
			'End Sub',
			'Private Sub Helper(a() As Long)',
			'    Alloc a()',
			'End Sub',
			'Public Sub Main()',
			'    Dim v As Variant, arr() As Long, x() As Long, i As Long',
			'    For i = 1 To 2',
			'        If i = 2 Then',
			'            TakeCol v',
			'            ReadArr arr',
			'        End If',
			'        Set v = New Collection',
			'        ReDim arr(1 To 3)',
			'    Next i',
			'    Helper x',
			'End Sub',
			'',
		].join('\n');
		for (const { name, model: hostModel } of ALL_HOSTS) {
			expect(errorCodes(loopSource, { hostModel }), name).toEqual([]);
		}

		// statementTypes: fixed-length string array non-constant bound
		const fixedStrArrSource = [
			'Option Explicit',
			'Public Sub Main()',
			'    Dim n As Long',
			'    Dim s(n) As String * 10',
			'End Sub',
			'',
		].join('\n');
		expect(errorCodes(fixedStrArrSource)).toContain('array-bound-not-constant');

		// filePaths: deduplicate single-line If, respect shadowed Kill, check Name newpath
		const filePathDup = [
			'Option Explicit',
			'Public Sub Main(ByVal cond As Boolean)',
			'    Dim n As Long',
			'    If cond Then n = FileLen("")',
			'End Sub',
			'',
		].join('\n');
		expect(errorCodes(filePathDup).filter((c) => c === 'empty-file-path')).toHaveLength(1);

		const shadowedKill = [
			'Option Explicit',
			'Private Sub Kill(ByVal s As String)',
			'End Sub',
			'Public Sub Main()',
			'    Kill ""',
			'End Sub',
			'',
		].join('\n');
		expect(errorCodes(shadowedKill)).toEqual([]);

		// longLongNarrowing: deduplicate single-line If, module-level array, colon on For header
		const llSource = [
			'Option Explicit',
			'Private arr(1 To 10) As Long',
			'Public Sub Main(ByVal cond As Boolean)',
			'    Dim q As LongLong, i As Long, x As Long',
			'    If cond Then x = arr(q)',
			'    For i = 1 To q: x = i: Next i',
			'End Sub',
			'',
		].join('\n');
		const llCodes = errorCodes(llSource, {
			hostModel: EXCEL_OBJECT_MODEL,
			conditionalCompilation: { compilerConstants: { Win64: true } },
		}).filter((c) => c === 'longlong-narrowing');
		expect(llCodes).toHaveLength(2);
	});
});
