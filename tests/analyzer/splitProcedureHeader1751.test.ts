// Issue #1751: a procedure whose header is written in each arm of an `#If`
// block, with one body after `#End If`, is compiled with whichever header
// is live. It was declared only when the first arm was. Measured through
// the VBE oracle in Excel, Word, PowerPoint and Access 16.0: the issue1751_*
// fixtures in syntax_corpus/oracle/vbe_oracle_cases.json.

import * as fs from 'node:fs';
import * as path from 'node:path';
import { describe, expect, it } from 'vitest';
import { buildModuleSymbols } from '../../src/analyzer/symbols/buildModuleSymbols';
import { analyzeVbaModuleSource } from '../../src/vbaModuleAnalysis';
import { buildVbaProjectIndex, effectiveModuleKind, projectAnalysisOptionsForModule, projectProcedureSignatures } from '../../src/vbaProjectAnalysis';
import { oracleModuleInput, type OracleFixtureModule } from '../helpers/oracleModuleInput';

type Constants = Record<string, number>;

interface OracleCase { id: string; expected: 'accepted' | 'rejected'; host?: string; modules: OracleFixtureModule[] }

const measured = (JSON.parse(
	fs.readFileSync(path.join(process.cwd(), 'syntax_corpus', 'oracle', 'vbe_oracle_cases.json'), 'utf8'),
) as { cases: OracleCase[] }).cases.filter((oracleCase) => oracleCase.id.startsWith('issue1751_'));

describe('the measured split headers (issue #1751)', () => {
	it('has every measured case', () => {
		expect(measured).toHaveLength(16);
	});

	it.each(measured.map((oracleCase) => [oracleCase.id, oracleCase] as const))('%s compiles, as in the VBE', (_id, oracleCase) => {
		expect(oracleCase.expected).toBe('accepted');
		const modules = oracleCase.modules.map(oracleModuleInput);
		const project = buildVbaProjectIndex(modules, undefined, { conditionalCompilation: { projectConstants: {} } });
		const procedures = projectProcedureSignatures(project);
		expect(modules.flatMap((mod) => analyzeVbaModuleSource({
			source: mod.source, moduleName: mod.moduleName, moduleKind: effectiveModuleKind(mod), host: oracleCase.host,
			...projectAnalysisOptionsForModule(project, mod.moduleName, procedures),
		}).diagnostics.filter((d) => d.severity === 'error').map((d) => `${d.code}: ${d.message}`))).toEqual([]);
	});
});

function errors(sources: Record<string, string[]>, projectConstants: Constants = {}): string[] {
	const modules = Object.entries(sources).map(([name, lines]) =>
		oracleModuleInput({ name, type: 'standard', source: [...lines, ''].join('\r\n') }));
	const conditionalCompilation = { projectConstants };
	const project = buildVbaProjectIndex(modules, undefined, { conditionalCompilation });
	const procedures = projectProcedureSignatures(project);
	return modules.flatMap((mod) => analyzeVbaModuleSource({
		source: mod.source, moduleName: mod.moduleName, moduleKind: effectiveModuleKind(mod), host: 'excel',
		...projectAnalysisOptionsForModule(project, mod.moduleName, procedures),
		conditionalCompilation,
	}).diagnostics.filter((d) => d.severity === 'error').map((d) => `${mod.moduleName}: ${d.code}: ${d.message}`));
}

const split = (constant: string[]): string[] => [
	'Option Explicit',
	...constant,
	'#If X Then',
	'Public Function F() As Long',
	'#Else',
	'Public Function F() As Integer',
	'#End If',
	'    F = 1',
	'End Function',
	'',
	'Public Sub UseIt()',
	'    Debug.Print TypeName(F)',
	'End Sub',
];

describe('a procedure header split across #If arms (issue #1751)', () => {
	it('is declared whichever arm is live', () => {
		expect(errors({ Module1: split(['#Const X = True']) })).toEqual([]);
		expect(errors({ Module1: split(['#Const X = False']) })).toEqual([]);
	});

	it('is declared when the constant is a project argument', () => {
		expect(errors({ Module1: split([]) }, { X: -1 })).toEqual([]);
		expect(errors({ Module1: split([]) }, { X: 0 })).toEqual([]);
	});

	it('is declared when an #ElseIf arm is live', () => {
		const source = [
			'Option Explicit',
			'#Const X = 0',
			'#Const Y = 1',
			'#If X Then',
			'Public Function F() As Long',
			'#ElseIf Y Then',
			'Public Function F() As Integer',
			'#Else',
			'Public Function F() As String',
			'#End If',
			'    F = 1',
			'End Function',
			'',
			'Public Sub UseIt()',
			'    Debug.Print F',
			'End Sub',
		];
		expect(errors({ Module1: source })).toEqual([]);
		const symbols = buildModuleSymbols('Module1', 'standard', [...source, ''].join('\r\n'), { conditionalCompilation: { projectConstants: {} } });
		expect(symbols.all.find((symbol) => symbol.name === 'F')?.asType).toBe('Integer');
	});

	it('takes the live header s signature', () => {
		const source = [...split(['#Const X = False']), ''].join('\r\n');
		const symbol = buildModuleSymbols('Module1', 'standard', source, { conditionalCompilation: { projectConstants: {} } })
			.all.find((candidate) => candidate.name === 'F');
		expect(symbol?.asType).toBe('Integer');
		expect(symbol?.nameSpan.start).toBe(source.indexOf('Function F() As Integer') + 'Function '.length);
	});

	it('declares a Sub split the same way, and its parameters', () => {
		const source = [
			'Option Explicit',
			'#Const X = False',
			'#If X Then',
			'Public Sub S(ByVal a As Long)',
			'#Else',
			'Public Sub S(ByVal b As Integer)',
			'#End If',
			'    Debug.Print b',
			'End Sub',
			'',
			'Public Sub UseIt()',
			'    S 1',
			'End Sub',
		];
		expect(errors({ Module1: source })).toEqual([]);
	});

	it('is declared to another module', () => {
		expect(errors({
			Module1: split(['#Const X = False']).slice(0, 10),
			Module2: ['Option Explicit', 'Public Sub Other()', '    Debug.Print F', 'End Sub'],
		})).toEqual([]);
	});

	it('still reports a use when no arm declares it', () => {
		const source = [
			'Option Explicit',
			'#Const X = 0',
			'#If X Then',
			'Public Function F() As Long',
			'    F = 1',
			'End Function',
			'#End If',
			'',
			'Public Sub UseIt()',
			'    Debug.Print F',
			'End Sub',
		];
		expect(errors({ Module1: source }).join('\n')).toMatch(/'F'/);
	});
});
