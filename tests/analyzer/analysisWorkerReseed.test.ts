// A re-seed with the same module list updates the project index in place:
// only the modules whose input changed are parsed again (issue #1763). Every
// module's findings after a run of edits must match the same project seeded
// fresh under a new key.

import { describe, expect, it } from 'vitest';
import { AnalysisWorkerState } from '../../src/analysisWorkerLogic';
import type { WorkerSeedModule } from '../../src/analysisWorkerProtocol';
import type { ProjectIndex } from '../../src/analyzer/symbols/projectIndex';

const COUNTER = [
	'Option Explicit',
	'Private mSize As Long',
	'Public Property Get Size() As Long',
	'    Size = mSize',
	'End Property',
	'Public Property Let Size(ByVal value As Long)',
	'    mSize = value',
	'End Property',
	'',
].join('\n');
const HELPERS = 'Option Explicit\nPublic gList As Collection\nPublic Const LIMIT As Long = 3\nPublic Sub Helper(ByVal n As Long)\nEnd Sub\n';
const CALLER = [
	'Option Explicit',
	'Public Sub Run()',
	'    Dim c As New Counter',
	'    c.Size = 5',
	'    Helper 1',
	'    Debug.Print gList.Count',
	'    Dim a(1 To LIMIT) As Long',
	'    EntryForm.NameBox.Value = "x"',
	'    Debug.Print Book.Name',
	'End Sub',
	'',
].join('\n');
const FORM = 'Option Explicit\nPrivate Sub UserForm_Initialize()\n    NameBox.Value = ""\nEnd Sub\n';

const BASE: WorkerSeedModule[] = [
	{ moduleName: 'Counter', source: COUNTER, type: 'class', predeclaredId: false },
	{ moduleName: 'Helpers', source: HELPERS, type: 'standard' },
	{ moduleName: 'Caller', source: CALLER, type: 'standard' },
	{ moduleName: 'EntryForm', source: FORM, type: 'userform', implicitMembers: [{ name: 'NameBox', type: 'TextBox' }] },
	{ moduleName: 'Book', source: '', type: 'document' },
];

type Edit = (modules: WorkerSeedModule[]) => WorkerSeedModule[];
const change = (name: string, patch: Partial<WorkerSeedModule>): Edit => (modules) =>
	modules.map((mod) => mod.moduleName === name ? { ...mod, ...patch } : mod);
const EDITS: [string, Edit][] = [
	['nothing', (modules) => modules],
	['a body edit', change('Helpers', { source: HELPERS.replace('End Sub', '    Debug.Print n\nEnd Sub') })],
	['a signature', change('Helpers', { source: HELPERS.replace('ByVal n As Long', 'ByVal n As Long, ByVal m As Long') })],
	['a setter removed', change('Counter', { source: COUNTER.replace(/Public Property Let[\s\S]*$/, '') })],
	['a public variable written', change('Helpers', { source: `${HELPERS}Public Sub Fill()\n    Set gList = New Collection\nEnd Sub\n` })],
	['a constant', change('Helpers', { source: HELPERS.replace('= 3', '= 0') })],
	['a control removed', change('EntryForm', { implicitMembers: [] })],
	['a default instance', change('Counter', { predeclaredId: true })],
	['a document type', change('Book', { documentType: 'workbook' })],
	['a module kind', change('Counter', { type: 'standard' })],
	['everything back', () => BASE],
];

const seed = (state: AnalysisWorkerState, projectKey: string, generation: number, modules: WorkerSeedModule[]) =>
	state.handle({ kind: 'seed', projectKey, generation, modules });
const findings = (state: AnalysisWorkerState, projectKey: string, generation: number, modules: WorkerSeedModule[]) =>
	modules.map((mod) => {
		const response = state.handle({
			kind: 'analyze', requestId: generation, docKey: `${projectKey}:${mod.moduleName}`, projectKey, generation,
			source: mod.source, moduleName: mod.moduleName, moduleType: mod.type,
		});
		if (response?.kind !== 'result') { throw new Error(`${mod.moduleName}: ${response?.kind}`); }
		return [mod.moduleName, response.diagnostics] as const;
	});
const indexOf = (state: AnalysisWorkerState, projectKey: string): ProjectIndex =>
	(state as unknown as { _workbooks: Map<string, { project: ProjectIndex }> })._workbooks.get(projectKey)!.project;

describe('a re-seed updates the project in place (issue #1763)', () => {
	it('answers every module as a fresh seed does, through a run of edits', () => {
		const state = new AnalysisWorkerState();
		let modules = BASE;
		seed(state, 'wb', 1, modules);
		findings(state, 'wb', 1, modules);
		const baseState = new AnalysisWorkerState();
		seed(baseState, 'base', 1, BASE);
		const baseline = JSON.stringify(findings(baseState, 'base', 1, BASE).map(([, found]) => found));
		let changed = 0;
		for (const [index, [name, edit]] of EDITS.entries()) {
			const generation = index + 2;
			modules = edit(modules);
			seed(state, 'wb', generation, modules);
			const fresh = new AnalysisWorkerState();
			seed(fresh, 'new', 1, modules);
			const expected = findings(fresh, 'new', 1, modules);
			expect(findings(state, 'wb', generation, modules), name).toEqual(expected);
			changed += Number(JSON.stringify(expected.map(([, found]) => found)) !== baseline);
		}
		// Most edits have to move some finding, or the run proves little.
		expect(changed).toBeGreaterThan(EDITS.length / 2);
	});

	it('parses again only the module that changed', () => {
		const state = new AnalysisWorkerState();
		seed(state, 'wb', 1, BASE);
		const before = indexOf(state, 'wb');
		const symbols = (index: ProjectIndex) => BASE.map((mod) => index.getModule(mod.moduleName));
		const kept = symbols(before);
		seed(state, 'wb', 2, change('Helpers', { source: `${HELPERS}' edited\n` })(BASE));
		const after = indexOf(state, 'wb');
		expect(after).toBe(before);
		symbols(after).forEach((module, i) => {
			expect(module === kept[i], BASE[i].moduleName).toBe(BASE[i].moduleName !== 'Helpers');
		});
	});

	it('builds afresh when the module list or the constants change', () => {
		const state = new AnalysisWorkerState();
		seed(state, 'wb', 1, BASE);
		const first = indexOf(state, 'wb');
		seed(state, 'wb', 2, BASE.slice(1));
		const fewer = indexOf(state, 'wb');
		expect(fewer).not.toBe(first);
		expect(fewer.getModule('Counter')).toBeUndefined();
		seed(state, 'wb', 3, [...BASE.slice(2), ...BASE.slice(1, 2)]);
		expect(indexOf(state, 'wb')).not.toBe(fewer);
		const reordered = indexOf(state, 'wb');
		state.handle({ kind: 'seed', projectKey: 'wb', generation: 4, modules: [...BASE.slice(2), ...BASE.slice(1, 2)], conditionalConstants: 'DEBUG = 1' });
		expect(indexOf(state, 'wb')).not.toBe(reordered);
	});
});
