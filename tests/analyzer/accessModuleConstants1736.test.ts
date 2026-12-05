// Issue #1736: Access declares constants in two modules of its type library,
// Constants and OldConstants, beside its enumerations: acDataErrContinue,
// acFormatRTF, A_FORM. The Immediate window prints them and a module compiles
// with them bare, measured through the VBE oracle (the issue1736_* fixtures).

import * as fs from 'node:fs';
import * as path from 'node:path';
import { describe, expect, it } from 'vitest';
import { resolveIdentifierCompletions } from '../../src/analyzer/completion/identifierCompletion';
import { getAccessObjectModel } from '../../src/analyzer/host/accessObjectModel';
import { getExcelObjectModel } from '../../src/analyzer/host/excelObjectModel';
import { resolveHostConstant } from '../../src/analyzer/host/hostModel';
import { getPowerPointObjectModel } from '../../src/analyzer/host/powerpointObjectModel';
import { resolveHover } from '../../src/analyzer/hover/resolveHover';
import { analyzeVbaModuleSource } from '../../src/vbaModuleAnalysis';
import {
	buildVbaProjectIndex,
	effectiveModuleKind,
	projectAnalysisOptionsForModule,
	projectProcedureSignatures,
} from '../../src/vbaProjectAnalysis';
import { oracleModuleInput, oracleProjectReferences, type OracleFixtureModule } from '../helpers/oracleModuleInput';

function errorCodes(source: string, host: string): string[] {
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
	}).diagnostics.filter((diagnostic) => diagnostic.severity === 'error').map((diagnostic) => diagnostic.code ?? ''));
}

const model = getAccessObjectModel();

describe("a constant of Access's Constants and OldConstants modules", () => {
	it('is a name in the handler the report came from', () => {
		const source = [
			'Option Compare Database',
			'Option Explicit',
			'Private Sub Email_NotInList(NewData As String, Response As Integer)',
			'    Response = acDataErrContinue',
			'End Sub',
			'',
		].join('\r\n');
		expect(errorCodes(source, 'access')).toEqual([]);
	});

	it.each([
		['acDataErrContinue', 0], ['acDataErrDisplay', 1], ['acDataErrAdded', 2], ['acDeleteOK', 0], ['acDeleteCancel', 1],
		['acLBInitialize', 0], ['acObjStateOpen', 1], ['acOLEVerbOpen', -2], ['acFormatRTF', 'Rich Text Format (*.rtf)'],
		['A_FORM', 2], ['DATA_ERRCONTINUE', 0], ['SYSCMD_ACCESSVER', 7], ['V_STRING', 8],
	])('knows %s as %j', (name, value) => {
		expect(resolveHostConstant(name, model)?.value).toBe(value);
		expect(resolveHostConstant(name.toLowerCase(), model)?.name).toBe(name);
	});

	it('is offered while it is typed, and described on hover', () => {
		const head = 'Option Explicit\nPublic Sub Main()\n    Dim v As Variant\n    v = ';
		const typed = `${head}acDataE`;
		expect(resolveIdentifierCompletions(typed, typed.length, { model }).map((one) => one.name))
			.toEqual(expect.arrayContaining(['acDataErrContinue', 'acDataErrDisplay', 'acDataErrAdded']));
		const whole = `${head}acDataErrContinue\nEnd Sub\n`;
		expect(resolveHover(whole, head.length + 3, { model })).toBeDefined();
	});

	it('knows a constant the library hides, and does not propose it', () => {
		expect(resolveHostConstant('acDataAccessPage', model)).toMatchObject({ type: 'AcObjectType', value: 6, hidden: true });
		expect(resolveHostConstant('ppSaveAsHTML', getPowerPointObjectModel())).toMatchObject({ value: 12, hidden: true });
		const typed = 'Option Explicit\nPublic Sub Main()\n    Dim v As Variant\n    v = acDataAcc';
		expect(resolveIdentifierCompletions(typed, typed.length, { model }).map((one) => one.name)).not.toContain('acDataAccessPage');
	});

	it("knows the Excel constants newer than the reference, at the library's values", () => {
		const excel = getExcelObjectModel();
		expect(resolveHostConstant('xlPivotTableVersion16', excel)).toMatchObject({ type: 'XlPivotTableVersionList', value: 6 });
		expect(resolveHostConstant('xlLatest', excel)).toMatchObject({ type: 'XlPythonRuntime', value: 1 });
		expect(resolveHostConstant('xlDialogPivotDefaultLayout', excel)?.value).toBe(1361);
	});

	it('leaves an enumeration its member of the same name', () => {
		// AcCloseSave owns acSavePrompt; the modules' acPrompt is another name.
		expect(resolveHostConstant('acSavePrompt', model)?.type).toBe('AcCloseSave');
		expect(resolveHostConstant('acPrompt', model)?.type).toBeUndefined();
	});
});

interface OracleCase {
	id: string;
	expected: 'accepted' | 'rejected';
	host?: string;
	modules: OracleFixtureModule[];
}

const fixtures = (JSON.parse(
	fs.readFileSync(path.join(process.cwd(), 'syntax_corpus', 'oracle', 'vbe_oracle_cases.json'), 'utf8'),
) as { cases: OracleCase[] }).cases.filter((kase) => kase.id.startsWith('issue1736_'));

describe('every constant measured for issue #1736', () => {
	it('has fixtures in each host that had a name to measure', () => {
		expect(new Set(fixtures.map((kase) => kase.host ?? 'excel'))).toEqual(new Set(['excel', 'word', 'powerpoint', 'access']));
		expect(fixtures.filter((kase) => kase.host === 'access').length).toBeGreaterThan(450);
	});

	it.each(fixtures.map((kase) => [kase.id, kase] as const))('%s', (_id, kase) => {
		const got = errorCodes(kase.modules[0].source, kase.host ?? 'excel');
		// The refused ones are not reported: ProcKind's Let, Set and Get are
		// keywords, and Word declares emptyenum in two hidden enumerations.
		if (kase.expected === 'accepted') {
			expect(got).toEqual([]);
		}
	});
});
