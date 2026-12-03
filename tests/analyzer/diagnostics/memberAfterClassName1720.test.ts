// Issue #1720: a name after a type where a type is named, `New
// Collection.Count`. The VBE reads the whole dotted name as the type and
// refuses it: "Type mismatch" after a class or Enum of a library,
// "Automation type not supported in Visual Basic" after one of VBA's
// modules, and "User-defined type not defined" after a type of the project.
// XLIDE reported the first as a missing library, with the wrong compile
// error and advice to add a reference, and nothing at all where the
// project's references were not known. Measured in Excel, Word, PowerPoint
// and Access 16.0 (build 20625.20142) through the VBE oracle; the cases are
// issue1720_* there.

import { describe, expect, it } from 'vitest';
import { AnalysisWorkerState } from '../../../src/analysisWorkerLogic';
import type { WorkerSeedModule } from '../../../src/analysisWorkerProtocol';

const WIDGET = 'Option Explicit\r\nPublic Function Count() As Long\r\nEnd Function\r\n';
const HOSTS = { excel: 'Excel', word: 'Word', powerpoint: 'PowerPoint', access: 'Access' } as const;
type Host = keyof typeof HOSTS;
const HOST_NAMES = Object.keys(HOSTS) as Host[];
const HOST_ENUM: Record<Host, string> = {
	excel: 'XlDirection.xlUp', word: 'WdColor.wdColorRed', powerpoint: 'PpSlideLayout.ppLayoutBlank', access: 'AcFormView.acNormal',
};
/** What a new file of each host references by default, as the dir stream names them. */
const DEFAULT_REFERENCES: Record<Host, string[]> = {
	excel: ['VBA', 'Excel', 'stdole', 'Office'], word: ['VBA', 'Word', 'stdole', 'Office'],
	powerpoint: ['VBA', 'PowerPoint', 'stdole', 'Office'], access: ['VBA', 'Access', 'stdole', 'DAO'],
};
const PROJECT_NAME = 'VBAProject';

interface Sent {
	host?: Host;
	/** The project's references by name; absent leaves them unknown. */
	references?: string[];
	/** Module-level lines before the procedure. */
	prelude?: string[];
	/** Other modules of the project. */
	modules?: WorkerSeedModule[];
}

/** The compile errors reported for one line of a procedure, as `code: compile error`. */
function errors(line: string, sent: Sent = {}): string[] {
	const host = sent.host ?? 'excel';
	const source = ['Option Explicit', ...(sent.prelude ?? []), 'Public Sub Probe()', `    ${line}`, 'End Sub', ''].join('\r\n');
	const state = new AnalysisWorkerState();
	state.handle({
		kind: 'seed', projectKey: 'p', generation: 1,
		modules: [{ moduleName: 'Widget', source: WIDGET, type: 'class' }, ...(sent.modules ?? []), { moduleName: 'M', source, type: 'standard' }],
	});
	const result = state.handle({
		kind: 'analyze', requestId: 1, docKey: 'd', projectKey: 'p', generation: 1, source, moduleName: 'M', moduleType: 'standard', host,
		...(sent.references ? { referencedLibraries: sent.references, projectName: PROJECT_NAME } : {}),
	});
	if (result?.kind !== 'result') { throw new Error('the worker returned no result'); }
	return result.diagnostics.filter((d) => d.severity === 'error')
		.map((d) => `${d.code}: ${/This is a VBE compile error: ([^.]+)\./.exec(d.message)?.[1] ?? d.message}`);
}

const MISMATCH = ['invalid-as-type-name: Type mismatch'];
const UNDEFINED_TYPE = ['invalid-as-type-name: User-defined type not defined'];
const AUTOMATION = ['invalid-as-type-name: Automation type not supported in Visual Basic'];
const MISSING_LIBRARY = ['missing-library-reference: User-defined type not defined'];

/** Reported the same with the default references known and with none known. */
function both(line: string, host: Host, expected: string[], sent: Sent = {}): void {
	expect(errors(line, { ...sent, host, references: DEFAULT_REFERENCES[host] }), `${line} (references known)`).toEqual(expected);
	expect(errors(line, { ...sent, host }), `${line} (references unknown)`).toEqual(expected);
}

describe('a name after a type where a type is named (issue #1720)', () => {
	describe.each(HOST_NAMES)('in %s', (host) => {
		it.each([
			'Debug.Print New Collection.Count',
			'Dim n As Long: n = New Collection.Count',
			'Debug.Print New VBA.Collection.Count',
			'Dim c As New Collection.Count',
			'Dim c As Collection.Count',
			`Debug.Print New ${HOSTS[host]}.Application.Name`,
			'With New Collection.Count: End With',
			'Dim o As Object: Set o = New Collection.Item',
			'Debug.Print New Collection.Nope',
			'Debug.Print New ErrObject.Number',
			'Dim e As ErrObject.Number',
			'Dim a As Application.Name',
		])("is Type mismatch after a class of VBA or the host's library: %s", (line) => {
			both(line, host, MISMATCH);
		});

		it.each(['Dim k As VbMsgBoxResult.vbYes', `Dim k As ${HOST_ENUM[host]}`])('is Type mismatch after a library\'s Enum: %s', (line) => {
			both(line, host, MISMATCH);
		});

		it.each(['Dim p As StdPicture.Handle', 'Debug.Print New StdFont.Name', 'Debug.Print New stdole.StdFont.Name'])(
			'is Type mismatch after a class of a referenced library: %s', (line) => {
				expect(errors(line, { host, references: DEFAULT_REFERENCES[host] })).toEqual(MISMATCH);
			});

		it('is Type mismatch after a Scripting Runtime class where that is referenced', () => {
			const references = [...DEFAULT_REFERENCES[host], 'Scripting'];
			expect(errors('Debug.Print New Dictionary.Count', { host, references })).toEqual(MISMATCH);
			expect(errors('Debug.Print New Scripting.Dictionary.Count', { host, references })).toEqual(MISMATCH);
		});

		it('is Automation type not supported after one of VBA\'s modules', () => {
			both('Dim s As Strings.Left', host, AUTOMATION);
		});

		it.each([
			['Debug.Print New Widget.Count', {}],
			['Dim w As Widget.Count', {}],
			['Dim k As Colour.Red', { prelude: ['Public Enum Colour', '    Red = 1', 'End Enum'] }],
			['Dim k As Shade.Dark', { prelude: ['Private Enum Shade', '    Dark = 1', 'End Enum'] }],
			['Dim t As Point2.X', { prelude: ['Public Type Point2', '    X As Long', 'End Type'] }],
			['Dim f As UserForm1.Caption', { modules: [{ moduleName: 'UserForm1', source: 'Option Explicit\r\n', type: 'userform' }] }],
			['Debug.Print New UserForm1.Caption', { modules: [{ moduleName: 'UserForm1', source: 'Option Explicit\r\n', type: 'userform' }] }],
		] as Array<[string, Sent]>)('is User-defined type not defined after a type of the project: %s', (line, sent) => {
			both(line, host, UNDEFINED_TYPE, sent);
		});

		it('is User-defined type not defined after a class behind the project\'s name', () => {
			const sent = { host, references: DEFAULT_REFERENCES[host] };
			expect(errors(`Debug.Print New ${PROJECT_NAME}.Widget.Count`, sent)).toEqual(UNDEFINED_TYPE);
			expect(errors(`Dim w As ${PROJECT_NAME}.Widget.Count`, sent)).toEqual(UNDEFINED_TYPE);
			expect(errors(`Dim w As ${PROJECT_NAME}.Widget`, sent)).toEqual([]);
		});

		it('leaves the type alone, and a type its library qualifies', () => {
			for (const line of ['Debug.Print New Collection', 'Dim c As New Collection', 'Dim c As Collection', 'Dim c As New VBA.Collection',
				`Dim a As ${HOSTS[host]}.Application`, 'Dim w As New Widget', 'Dim w As Widget', 'Dim k As VbMsgBoxResult', 'Dim e As ErrObject',
				'Dim p As StdPicture', 'Dim p As stdole.StdPicture']) {
				both(line, host, []);
			}
		});

		it('leaves the member of a With block\'s object, on the lines after it', () => {
			both('With New Collection\r\n        .Add 1\r\n        Debug.Print .Count\r\n    End With', host, []);
		});

		it('still reports a name that is no type as a missing library', () => {
			expect(errors('Debug.Print New Nope.Thing', { host, references: DEFAULT_REFERENCES[host] })).toEqual(MISSING_LIBRARY);
		});
	});

	it.each([
		['excel', 'ThisWorkbook'], ['excel', 'Sheet1'], ['word', 'ThisDocument'],
	] as Array<[Host, string]>)('is User-defined type not defined after a document module: %s %s', (host, name) => {
		const sent: Sent = { modules: [{ moduleName: name, source: 'Option Explicit\r\n', type: 'document' }] };
		both(`Dim d As ${name}.Name`, host, UNDEFINED_TYPE, sent);
		both(`Debug.Print New ${name}.Name`, host, UNDEFINED_TYPE, sent);
	});

	it('follows the references for a class of a library the project may not have', () => {
		// A new Access database does not reference Office; the other hosts do.
		for (const host of ['excel', 'word', 'powerpoint'] as const) {
			expect(errors('Dim b As CommandBar.Name', { host, references: DEFAULT_REFERENCES[host] }), host).toEqual(MISMATCH);
			expect(errors('Dim b As Office.CommandBar.Name', { host, references: DEFAULT_REFERENCES[host] }), host).toEqual(MISMATCH);
		}
		expect(errors('Dim b As CommandBar.Name', { host: 'access', references: DEFAULT_REFERENCES.access })).toEqual(MISSING_LIBRARY);
		expect(errors('Dim b As Office.CommandBar.Name', { host: 'access', references: DEFAULT_REFERENCES.access })).toEqual(MISSING_LIBRARY);
		expect(errors('Dim b As CommandBar.Name', { host: 'access', references: [...DEFAULT_REFERENCES.access, 'Office'] })).toEqual(MISMATCH);
	});

	it('is User-defined type not defined for Dictionary where no library has one', () => {
		// Word's own library has a Dictionary class, so there it is a class.
		for (const host of ['excel', 'powerpoint', 'access'] as const) {
			expect(errors('Debug.Print New Dictionary.Count', { host, references: DEFAULT_REFERENCES[host] }), host).toEqual(MISSING_LIBRARY);
		}
		expect(errors('Debug.Print New Dictionary.Count', { host: 'word', references: DEFAULT_REFERENCES.word })).toEqual(MISMATCH);
	});

	it('names the type and the whole dotted name, and gives no advice about references', () => {
		const state = new AnalysisWorkerState();
		const source = 'Option Explicit\r\nPublic Sub Probe()\r\n    Debug.Print New Collection.Count\r\nEnd Sub\r\n';
		const result = state.handle({ kind: 'analyze', requestId: 1, docKey: 'd', source, moduleName: 'M', moduleType: 'standard', host: 'excel' });
		if (result?.kind !== 'result') { throw new Error('the worker returned no result'); }
		const [found] = result.diagnostics.filter((d) => d.code === 'invalid-as-type-name');
		expect(source.slice(found.span.start, found.span.end)).toBe('Collection.Count');
		expect(found.message).toContain("'Collection' is a class or Enum of a library");
		expect(found.message).toContain("'Collection.Count' is no type");
		expect(found.message).not.toMatch(/reference|CreateObject/i);
	});
});
