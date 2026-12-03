// Issue #1720: a member after a class where a type is named, `New
// Collection.Count`. The VBE reads the whole dotted name as the type and
// refuses it: "Type mismatch" after a library's class, "User-defined type
// not defined" after a class of the project. XLIDE reported the first as a
// missing library, with the wrong compile error and advice to add a
// reference, and nothing at all where the project's references were not
// known. Measured in Excel, Word, PowerPoint and Access 16.0 (build
// 20625.20142) through the VBE oracle; the cases are issue1720_* there.

import { describe, expect, it } from 'vitest';
import { AnalysisWorkerState } from '../../../src/analysisWorkerLogic';

const WIDGET = 'Option Explicit\r\nPublic Function Count() As Long\r\nEnd Function\r\n';
const HOSTS = { excel: 'Excel', word: 'Word', powerpoint: 'PowerPoint', access: 'Access' } as const;
type Host = keyof typeof HOSTS;

interface Sent {
	host?: Host;
	/** The project's references by name; absent leaves them unknown. */
	references?: string[];
}

/** The compile errors reported for one line of a procedure, as `code: compile error`. */
function errors(line: string, sent: Sent = {}): string[] {
	const host = sent.host ?? 'excel';
	const source = `Option Explicit\r\nPublic Sub Probe()\r\n    ${line}\r\nEnd Sub\r\n`;
	const state = new AnalysisWorkerState();
	state.handle({
		kind: 'seed', projectKey: 'p', generation: 1,
		modules: [{ moduleName: 'Widget', source: WIDGET, type: 'class' }, { moduleName: 'M', source, type: 'standard' }],
	});
	const result = state.handle({
		kind: 'analyze', requestId: 1, docKey: 'd', projectKey: 'p', generation: 1, source, moduleName: 'M', moduleType: 'standard', host,
		...(sent.references ? { referencedLibraries: sent.references, projectName: 'VBAProject' } : {}),
	});
	if (result?.kind !== 'result') { throw new Error('the worker returned no result'); }
	return result.diagnostics.filter((d) => d.severity === 'error')
		.map((d) => `${d.code}: ${/This is a VBE compile error: ([^.]+)\./.exec(d.message)?.[1] ?? d.message}`);
}

const MISMATCH = ['invalid-as-type-name: Type mismatch'];
const UNDEFINED_TYPE = ['invalid-as-type-name: User-defined type not defined'];
const references = (host: Host, ...more: string[]) => ['VBA', HOSTS[host], 'stdole', 'Office', ...more];

describe('a member after a class where a type is named (issue #1720)', () => {
	describe.each(Object.keys(HOSTS) as Host[])('in %s', (host) => {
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
		])("is Type mismatch after a library's class: %s", (line) => {
			expect(errors(line, { host, references: references(host) })).toEqual(MISMATCH);
			// The other half of the issue: with the references unknown too.
			expect(errors(line, { host })).toEqual(MISMATCH);
		});

		it.each(['Debug.Print New Widget.Count', 'Dim w As Widget.Count'])('is User-defined type not defined after a class of the project: %s', (line) => {
			expect(errors(line, { host, references: references(host) })).toEqual(UNDEFINED_TYPE);
			expect(errors(line, { host })).toEqual(UNDEFINED_TYPE);
		});

		it('is Type mismatch after a referenced library\'s class', () => {
			expect(errors('Debug.Print New Dictionary.Count', { host, references: references(host, 'Scripting') })).toEqual(MISMATCH);
		});

		it('leaves the class alone, and a type its library qualifies', () => {
			for (const line of ['Debug.Print New Collection', 'Dim c As New Collection', 'Dim c As Collection', 'Dim c As New VBA.Collection',
				`Dim a As ${HOSTS[host]}.Application`, 'Dim w As New Widget', 'Dim w As Widget']) {
				expect(errors(line, { host, references: references(host) }), line).toEqual([]);
				expect(errors(line, { host }), line).toEqual([]);
			}
		});

		it('leaves the member of a With block\'s object, on the lines after it', () => {
			const lines = 'With New Collection\r\n        .Add 1\r\n        Debug.Print .Count\r\n    End With';
			expect(errors(lines, { host, references: references(host) })).toEqual([]);
		});

		it('still reports a name that is no class as a missing library', () => {
			expect(errors('Debug.Print New Nope.Thing', { host, references: references(host) }))
				.toEqual(['missing-library-reference: User-defined type not defined']);
		});
	});

	it('is User-defined type not defined for Dictionary where no library has one', () => {
		// Word's own library has a Dictionary class, so there it is a class.
		for (const host of ['excel', 'powerpoint', 'access'] as const) {
			expect(errors('Debug.Print New Dictionary.Count', { host, references: references(host) }), host)
				.toEqual(['missing-library-reference: User-defined type not defined']);
		}
		expect(errors('Debug.Print New Dictionary.Count', { host: 'word', references: references('word') })).toEqual(MISMATCH);
	});

	it('names the class and the whole dotted name, and gives no advice about references', () => {
		const state = new AnalysisWorkerState();
		const source = 'Option Explicit\r\nPublic Sub Probe()\r\n    Debug.Print New Collection.Count\r\nEnd Sub\r\n';
		const result = state.handle({ kind: 'analyze', requestId: 1, docKey: 'd', source, moduleName: 'M', moduleType: 'standard', host: 'excel' });
		if (result?.kind !== 'result') { throw new Error('the worker returned no result'); }
		const [found] = result.diagnostics.filter((d) => d.code === 'invalid-as-type-name');
		expect(source.slice(found.span.start, found.span.end)).toBe('Collection.Count');
		expect(found.message).toContain("'Collection' is a class");
		expect(found.message).not.toMatch(/reference|CreateObject/i);
	});
});
