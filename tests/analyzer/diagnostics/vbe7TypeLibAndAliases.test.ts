// Diagnostics tests: VBE7.DLL type-library coverage (LONG_PTR, FormShowConstants,
// VbQueryClose, VBEGlobal, VBA.RegExp, VBA standard modules) and scalar
// TKIND_ALIAS / library Enum semantics across Excel, Word, PowerPoint, and
// Access 16.0 (measured against Office 16.0.20625.20254).

import { describe, expect, it } from 'vitest';
import { AnalysisWorkerState } from '../../../src/analysisWorkerLogic';
import { classMemberValues } from '../../../src/analyzer/symbols/classMemberFacts';
import { buildModuleSymbols } from '../../../src/analyzer/symbols/buildModuleSymbols';

type Host = 'excel' | 'word' | 'powerpoint' | 'access';
const HOSTS: readonly Host[] = ['excel', 'word', 'powerpoint', 'access'];

const DEFAULT_REFERENCES: Record<Host, string[]> = {
	excel: ['VBA', 'Excel', 'stdole', 'Office'],
	word: ['VBA', 'Word', 'stdole', 'Office'],
	powerpoint: ['VBA', 'PowerPoint', 'stdole', 'Office'],
	access: ['VBA', 'Access', 'stdole', 'DAO'],
};

const PROJECT_NAMES: Record<Host, string> = {
	excel: 'VBAProject',
	word: 'Project',
	powerpoint: 'VBAProject',
	access: 'Database1',
};

function analyzeErrors(
	source: string,
	options: {
		host?: Host;
		references?: string[];
		moduleType?: 'standard' | 'class';
		moduleName?: string;
	} = {},
): Array<{ code: string; message: string }> {
	const host = options.host ?? 'excel';
	const moduleName = options.moduleName ?? 'M';
	const moduleType = options.moduleType ?? 'standard';
	const state = new AnalysisWorkerState();
	state.handle({
		kind: 'seed',
		projectKey: 'p',
		generation: 1,
		modules: [{ moduleName, source, type: moduleType }],
	});
	const result = state.handle({
		kind: 'analyze',
		requestId: 1,
		docKey: 'd',
		projectKey: 'p',
		generation: 1,
		source,
		moduleName,
		moduleType,
		host,
		referencedLibraries: options.references ?? DEFAULT_REFERENCES[host],
		projectName: PROJECT_NAMES[host],
	});
	if (result?.kind !== 'result') {
		throw new Error('the worker returned no result');
	}
	return result.diagnostics
		.filter((d) => d.severity === 'error')
		.map((d) => ({ code: d.code ?? '', message: d.message }));
}

function errorCodes(source: string, host: Host = 'excel', references?: string[]): string[] {
	return analyzeErrors(source, { host, references }).map((d) => d.code);
}

describe('VBE7.DLL type-library types across all Office hosts', () => {
	describe.each(HOSTS)('in %s', (host) => {
		it('accepts LONG_PTR and VBA.LONG_PTR including the LibJSON VBA7 conditional pattern', () => {
			const src = [
				'Option Explicit',
				'#If VBA7 = 0 Then',
				'    Private Enum LongPtr: [_]: End Enum',
				'    Private Enum LONG_PTR: [_]: End Enum',
				'#End If',
				'Private Sub WritePtrNatively(ByRef ptrs() As LONG_PTR, ByVal ptr As LongPtr)',
				'    ptrs(0) = ptr',
				'End Sub',
				'Private Function QualifiedPtr(ByVal p As VBA.LONG_PTR) As LONG_PTR',
				'    QualifiedPtr = p',
				'End Function',
				'',
			].join('\r\n');
			expect(errorCodes(src, host)).toEqual([]);
		});

		it('accepts VBE7 enums, global interfaces, and built-in RegExp types without extra references', () => {
			const src = [
				'Option Explicit',
				'Private Sub Probe()',
				'    Dim a As FormShowConstants',
				'    Dim b As VBA.FormShowConstants',
				'    Dim c As VbQueryClose',
				'    Dim d As VBA.VbQueryClose',
				'    Dim e As VBA.Global',
				'    Dim f As VBEGlobal',
				'    Dim r As New RegExp',
				'    Dim r2 As New VBA.RegExp',
				'    Dim m As Match',
				'    Dim mc As MatchCollection',
				'    Dim sm As SubMatches',
				'    Dim t As OLE_TRISTATE',
				'    Dim t2 As stdole.OLE_TRISTATE',
				'    Dim lp As LoadPictureConstants',
				'End Sub',
				'',
			].join('\r\n');
			expect(errorCodes(src, host)).toEqual([]);
		});

		it('rejects New on scalar library aliases, VBA enums, and stdole enums', () => {
			for (const typeName of [
				'LONG_PTR',
				'VBA.LONG_PTR',
				'OLE_COLOR',
				'stdole.OLE_COLOR',
				'OLE_HANDLE',
				'FONTNAME',
				'FONTSIZE',
				'FormShowConstants',
				'VBA.FormShowConstants',
				'VbQueryClose',
				'VbMsgBoxResult',
				'VBA.VbMsgBoxResult',
				'OLE_TRISTATE',
				'stdole.OLE_TRISTATE',
				'LoadPictureConstants',
			]) {
				const src = `Option Explicit\r\nPrivate Sub Probe()\r\n    Dim x As New ${typeName}\r\nEnd Sub\r\n`;
				expect(errorCodes(src, host), `${host}: New ${typeName}`).toEqual(['invalid-new-type-name']);
			}
		});

		it('rejects Set, Is, and For Each on scalar aliases and library enums', () => {
			for (const typeName of [
				'LONG_PTR',
				'VBA.LONG_PTR',
				'OLE_COLOR',
				'stdole.OLE_COLOR',
				'OLE_HANDLE',
				'FONTNAME',
				'OLE_TRISTATE',
				'stdole.OLE_TRISTATE',
				'VBA.VbMsgBoxResult',
			]) {
				const setSrc = `Option Explicit\r\nPrivate Sub Probe()\r\n    Dim x As ${typeName}\r\n    Set x = Nothing\r\nEnd Sub\r\n`;
				expect(errorCodes(setSrc, host), `${host}: Set ${typeName}`).toEqual(['set-requires-object']);
			}

			for (const typeName of ['LONG_PTR', 'OLE_COLOR', 'VbMsgBoxResult', 'OLE_TRISTATE']) {
				const isSrc = `Option Explicit\r\nPrivate Sub Probe()\r\n    Dim x As ${typeName}\r\n    If x Is Nothing Then Exit Sub\r\nEnd Sub\r\n`;
				expect(errorCodes(isSrc, host), `${host}: Is ${typeName}`).toEqual(['is-operator-non-object']);
			}

			for (const typeName of ['LONG_PTR', 'OLE_COLOR', 'VbMsgBoxResult', 'FormShowConstants', 'OLE_TRISTATE']) {
				const forEachSrc = [
					'Option Explicit',
					'Private Sub Probe()',
					`    Dim x As ${typeName}`,
					'    Dim col As New Collection',
					'    For Each x In col',
					'    Next x',
					'End Sub',
					'',
				].join('\r\n');
				expect(errorCodes(forEachSrc, host), `${host}: For Each ${typeName}`).toEqual(['for-each-control-variable-type']);
			}
		});

		it('rejects bare and VBA-qualified standard modules in As clauses with Automation type not supported', () => {
			for (const typeName of [
				'Strings',
				'VBA.Strings',
				'ColorConstants',
				'VBA.ColorConstants',
				'KeyCodeConstants',
				'SystemColorConstants',
				'Constants',
				'VBA.Constants',
				'ColorConstants.vbRed',
				'VBA.Strings.Left',
			]) {
				const src = `Option Explicit\r\nPrivate Sub Probe()\r\n    Dim x As ${typeName}\r\nEnd Sub\r\n`;
				const errs = analyzeErrors(src, { host });
				expect(errs.map((e) => e.code), `${host}: As ${typeName}`).toEqual(['invalid-as-type-name']);
				expect(errs[0].message, `${host}: As ${typeName}`).toContain('Automation type not supported in Visual Basic');
			}
		});

		it('allows a bare VBA module name when shadowed by a project Type', () => {
			const src = [
				'Option Explicit',
				'Private Type Strings',
				'    X As Long',
				'End Type',
				'Private Sub Probe()',
				'    Dim s As Strings',
				'    s.X = 1',
				'End Sub',
				'',
			].join('\r\n');
			expect(errorCodes(src, host)).toEqual([]);
		});
	});

	it('accepts Excel.Constants while rejecting bare Constants in Excel', () => {
		const qualified = 'Option Explicit\r\nPrivate Sub Probe()\r\n    Dim c As Excel.Constants\r\nEnd Sub\r\n';
		expect(errorCodes(qualified, 'excel')).toEqual([]);
	});

	it('handles Office.MsoRGBType according to whether Office is referenced', () => {
		for (const host of ['excel', 'word', 'powerpoint'] as const) {
			expect(errorCodes('Option Explicit\r\nPrivate Sub P()\r\n    Dim c As MsoRGBType\r\n    Dim c2 As Office.MsoRGBType\r\nEnd Sub\r\n', host)).toEqual([]);
			expect(errorCodes('Option Explicit\r\nPrivate Sub P()\r\n    Dim c As New MsoRGBType\r\nEnd Sub\r\n', host)).toEqual(['invalid-new-type-name']);
			expect(errorCodes('Option Explicit\r\nPrivate Sub P()\r\n    Dim c As New Office.MsoRGBType\r\nEnd Sub\r\n', host)).toEqual(['invalid-new-type-name']);
			expect(errorCodes('Option Explicit\r\nPrivate Sub P()\r\n    Dim c As MsoRGBType\r\n    Set c = Nothing\r\nEnd Sub\r\n', host)).toEqual(['set-requires-object']);
		}

		// Access does not reference Office by default.
		expect(errorCodes('Option Explicit\r\nPrivate Sub P()\r\n    Dim c As MsoRGBType\r\nEnd Sub\r\n', 'access')).toEqual(['invalid-as-type-name']);
		expect(errorCodes('Option Explicit\r\nPrivate Sub P()\r\n    Dim c As New MsoRGBType\r\nEnd Sub\r\n', 'access')).toEqual(['invalid-as-type-name']);
		expect(errorCodes('Option Explicit\r\nPrivate Sub P()\r\n    Dim c As Office.MsoRGBType\r\nEnd Sub\r\n', 'access')).toEqual(['missing-library-reference']);
		expect(errorCodes('Option Explicit\r\nPrivate Sub P()\r\n    Dim c As New Office.MsoRGBType\r\nEnd Sub\r\n', 'access')).toEqual(['missing-library-reference']);

		// Once Office is added to an Access database, MsoRGBType works just like Excel/Word/PowerPoint.
		const accessWithOffice = [...DEFAULT_REFERENCES.access, 'Office'];
		expect(errorCodes('Option Explicit\r\nPrivate Sub P()\r\n    Dim c As MsoRGBType\r\n    Dim c2 As Office.MsoRGBType\r\nEnd Sub\r\n', 'access', accessWithOffice)).toEqual([]);
		expect(errorCodes('Option Explicit\r\nPrivate Sub P()\r\n    Dim c As New MsoRGBType\r\nEnd Sub\r\n', 'access', accessWithOffice)).toEqual(['invalid-new-type-name']);
	});
});

describe('scalar alias ByRef, array assignment, narrowing, Property Set, and class facts', () => {
	it('accepts compatible scalar ByRef calls and rejects mismatched scalar ByRef calls', () => {
		const accepted = [
			'Option Explicit',
			'Private Sub TakePtr(ByRef p As LongPtr): End Sub',
			'Private Sub TakeAliasPtr(ByRef p As LONG_PTR): End Sub',
			'Private Sub TakeLong(ByRef n As Long): End Sub',
			'Private Sub TakeStr(ByRef s As String): End Sub',
			'Private Sub Caller()',
			'    Dim lp As LONG_PTR',
			'    Dim p As LongPtr',
			'    Dim c As OLE_COLOR',
			'    Dim rgbColor As MsoRGBType',
			'    Dim fn As FONTNAME',
			'    TakePtr lp',
			'    TakeAliasPtr p',
			'    TakeLong c',
			'    TakeLong rgbColor',
			'    TakeStr fn',
			'End Sub',
			'',
		].join('\r\n');
		expect(errorCodes(accepted)).toEqual([]);

		const rejected = [
			'Option Explicit',
			'Private Sub TakeInt(ByRef n As Integer): End Sub',
			'Private Sub Caller()',
			'    Dim c As OLE_COLOR',
			'    TakeInt c',
			'End Sub',
			'',
		].join('\r\n');
		expect(errorCodes(rejected)).toEqual(['byref-argument-type-mismatch']);
	});

	it('keeps array ByRef parameters strict between scalar aliases and built-in primitives', () => {
		for (const [paramType, argType] of [
			['LONG_PTR', 'LongPtr'],
			['LongPtr', 'LONG_PTR'],
			['Long', 'OLE_COLOR'],
			['Long', 'MsoRGBType'],
		]) {
			const src = [
				'Option Explicit',
				`Private Sub TakeArr(ByRef a() As ${paramType}): End Sub`,
				'Private Sub Caller()',
				`    Dim b(0 To 1) As ${argType}`,
				'    TakeArr b',
				'End Sub',
				'',
			].join('\r\n');
			expect(errorCodes(src), `${argType}() -> ByRef ${paramType}()`).toEqual(['argument-shape-mismatch']);
		}

		// Bare and library-qualified spellings of the same alias match each other.
		const sameAlias = [
			'Option Explicit',
			'Private Sub TakePtrArr(ByRef a() As LONG_PTR): End Sub',
			'Private Sub TakeColorArr(ByRef a() As OLE_COLOR): End Sub',
			'Private Sub Caller()',
			'    Dim p(0 To 1) As VBA.LONG_PTR',
			'    Dim c(0 To 1) As stdole.OLE_COLOR',
			'    TakePtrArr p',
			'    TakeColorArr c',
			'End Sub',
			'',
		].join('\r\n');
		expect(errorCodes(sameAlias)).toEqual([]);
	});

	it('accepts dynamic array assignment between a scalar alias and its underlying primitive', () => {
		const ok = [
			'Option Explicit',
			'Private Sub Caller()',
			'    Dim a() As LONG_PTR, b() As LongPtr',
			'    Dim c() As OLE_COLOR, d() As Long',
			'    Dim e() As MsoRGBType',
			'    a = b',
			'    c = d',
			'    e = d',
			'End Sub',
			'',
		].join('\r\n');
		expect(errorCodes(ok)).toEqual([]);

		const mismatch = [
			'Option Explicit',
			'Private Sub Caller()',
			'    Dim c() As OLE_COLOR, i() As Integer',
			'    c = i',
			'End Sub',
			'',
		].join('\r\n');
		expect(errorCodes(mismatch)).toEqual(['array-target-assignment']);
	});

	it('reports 64-bit LongLong narrowing involving LONG_PTR, OLE_COLOR, and MsoRGBType', () => {
		for (const [srcType, dstType] of [
			['LONG_PTR', 'Long'],
			['LongPtr', 'OLE_COLOR'],
			['LONG_PTR', 'MsoRGBType'],
		]) {
			const src = [
				'Option Explicit',
				'Private Sub Probe()',
				`    Dim a As ${srcType}`,
				`    Dim b As ${dstType}`,
				'    b = a',
				'End Sub',
				'',
			].join('\r\n');
			expect(errorCodes(src), `${srcType} -> ${dstType}`).toEqual(['longlong-narrowing']);
		}

		const wideningOk = [
			'Option Explicit',
			'Private Sub Probe()',
			'    Dim a As LONG_PTR',
			'    Dim b As LongPtr',
			'    a = b',
			'    b = a',
			'End Sub',
			'',
		].join('\r\n');
		expect(errorCodes(wideningOk)).toEqual([]);
	});

	it('matches VBE7 Property Set header rules (allows scalar aliases, rejects built-in scalars and enums)', () => {
		for (const accepted of ['LONG_PTR', 'OLE_COLOR']) {
			const src = `Option Explicit\r\nPublic Property Set P(ByVal v As ${accepted})\r\nEnd Property\r\n`;
			expect(analyzeErrors(src, { moduleType: 'class', moduleName: 'C' }).map((e) => e.code), accepted).toEqual([]);
		}
		for (const rejected of ['LongPtr', 'VbMsgBoxResult', 'OLE_TRISTATE']) {
			const src = `Option Explicit\r\nPublic Property Set P(ByVal v As ${rejected})\r\nEnd Property\r\n`;
			expect(analyzeErrors(src, { moduleType: 'class', moduleName: 'C' }).map((e) => e.code), rejected).toEqual(['property-set-scalar-value']);
		}
	});

	it('does not classify scalar-alias or library-enum class fields as always-Nothing objects', () => {
		const src = [
			'Option Explicit',
			'Public Ptr As LONG_PTR',
			'Public Color As OLE_COLOR',
			'Public Mode As VbMsgBoxResult',
			'Public Tri As OLE_TRISTATE',
			'Public Obj As Object',
			'',
		].join('\r\n');
		const symbols = buildModuleSymbols('C', 'class', src);
		const values = classMemberValues(src, symbols.root.children ?? []);
		expect(values.get('ptr')).toBeUndefined();
		expect(values.get('color')).toBeUndefined();
		expect(values.get('mode')).toBeUndefined();
		expect(values.get('tri')).toBeUndefined();
		expect(values.get('obj')).toBe('nothing');
	});
});
