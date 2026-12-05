// Issue #1743: `rst!Field1` is `rst.Fields("Field1")`, and `d!Key` is
// `d.Item("Key")`. A bang access is a member access, so the name before the
// `!` is not read whole, on either side of an operator.

import { describe, expect, it } from 'vitest';
import { analyzeVbaModuleSource } from '../../src/vbaModuleAnalysis';
import {
	buildVbaProjectIndex,
	effectiveModuleKind,
	projectAnalysisOptionsForModule,
	projectProcedureSignatures,
} from '../../src/vbaProjectAnalysis';
import { oracleModuleInput, oracleProjectReferences } from '../helpers/oracleModuleInput';

function errors(source: string, host: string): string[] {
	const modules = [oracleModuleInput({ name: 'XlideOracleModule', type: 'standard', source })];
	const project = buildVbaProjectIndex(modules, undefined, { conditionalCompilation: { projectConstants: {} } });
	const procedures = projectProcedureSignatures(project);
	return modules.flatMap((mod) => analyzeVbaModuleSource({
		source: mod.source,
		moduleName: mod.moduleName,
		moduleKind: effectiveModuleKind(mod),
		host,
		...oracleProjectReferences({ host }),
		...projectAnalysisOptionsForModule(project, mod.moduleName, procedures),
	}).diagnostics.filter((diagnostic) => diagnostic.severity === 'error' || diagnostic.severity === 'warning')
		.map((diagnostic) => `${diagnostic.code}: ${diagnostic.message}`));
}

function recordsetProbe(line: string, declare = 'Dim rst As DAO.Recordset'): string {
	return [
		'Option Explicit',
		'',
		'Public Sub Probe()',
		'    Dim s As String',
		'    Dim n As Long',
		`    ${declare}`,
		'    Set rst = CurrentDb.OpenRecordset("t")',
		`    ${line}`,
		'    Debug.Print s; n',
		'End Sub',
		'',
	].join('\r\n');
}

const ruleCodes = /^(collection-operand|object-default-value):/;

describe('a bang access read as a value (issue #1743)', () => {
	it.each([
		's = "x" & rst!Field1',
		's = "x" & rst!Field1.Value',
		's = rst!Field1 & "x"',
		's = rst!Field1',
		'n = rst!Field1 + 1',
		'n = 1 + rst!Field1',
		'n = 1 - rst!Field1 * 2',
		's = "x" & rst![Field 1]',
		's = "x" & rst.Fields("Field1")',
		's = "x" & Forms!Main!txtName',
		'If "x" = rst!Field1 Then s = "y"',
		'Debug.Print "x" & rst!Field1',
	])('Access: %s is clean', (line) => {
		expect(errors(recordsetProbe(line), 'access').filter((e) => ruleCodes.test(e))).toEqual([]);
	});

	it('Access: an unqualified Recordset and an ADODB one are clean as well', () => {
		expect(errors(recordsetProbe('s = "x" & rst!Field1', 'Dim rst As Recordset'), 'access').filter((e) => ruleCodes.test(e))).toEqual([]);
	});

	it('Access: the Recordset read whole beside an operator is still reported', () => {
		expect(errors(recordsetProbe('s = "x" & rst'), 'access').filter((e) => ruleCodes.test(e))).not.toEqual([]);
	});

	it.each(['excel', 'word', 'powerpoint', 'access'])('%s: a Dictionary held in an Object, read by key after &', (host) => {
		const source = (line: string): string => [
			'Option Explicit',
			'',
			'Public Sub Probe()',
			'    Dim s As String',
			'    Dim d As Object',
			'    Set d = CreateObject("Scripting.Dictionary")',
			`    ${line}`,
			'    Debug.Print s',
			'End Sub',
			'',
		].join('\r\n');
		for (const line of ['s = "x" & d!Key', 's = d!Key & "x"', 's = d!Key', 's = "x" & d("Key")']) {
			expect(errors(source(line), host).filter((e) => ruleCodes.test(e)), line).toEqual([]);
		}
		expect(errors(source('s = "x" & d'), host).filter((e) => ruleCodes.test(e))).not.toEqual([]);
	});

	it.each(['excel', 'word', 'powerpoint', 'access'])('%s: a Collection read by key on either side of an operator', (host) => {
		const source = (line: string): string => [
			'Option Explicit',
			'',
			'Public Sub Probe()',
			'    Dim s As String',
			'    Dim c As New Collection',
			`    ${line}`,
			'    Debug.Print s',
			'End Sub',
			'',
		].join('\r\n');
		for (const line of ['s = "x" & c!Key', 's = c!Key & "x"', 's = c!Key', 'If c!Key = "x" Then s = "y"']) {
			expect(errors(source(line), host).filter((e) => ruleCodes.test(e)), line).toEqual([]);
		}
		expect(errors(source('s = "x" & c'), host).filter((e) => ruleCodes.test(e))).not.toEqual([]);
	});
});
