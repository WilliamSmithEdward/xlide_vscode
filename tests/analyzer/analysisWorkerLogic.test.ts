import { describe, expect, it } from 'vitest';
import { AnalysisWorkerState, OPTIONS_KEPT } from '../../src/analysisWorkerLogic';
import { analyzeVbaModuleSource } from '../../src/vbaModuleAnalysis';
import {
	buildVbaProjectIndex,
	projectAnalysisOptionsForModule,
	projectProcedureSignatures,
} from '../../src/vbaProjectAnalysis';

const MOD_A = [
	'Option Explicit',
	'Sub Alpha()',
	'    undeclaredThing = 1',
	'End Sub',
].join('\n');

const MOD_B = [
	'Option Explicit',
	'Public Sub Helper(ByVal n As Long)',
	'End Sub',
].join('\n');

describe('AnalysisWorkerState', () => {
	it('analyzes with seeded project context and matches the in-host pass', () => {
		const state = new AnalysisWorkerState();
		state.handle({
			kind: 'seed',
			projectKey: 'wb1',
			generation: 1,
			modules: [
				{ moduleName: 'ModA', source: MOD_A, type: 'standard' },
				{ moduleName: 'ModB', source: MOD_B, type: 'standard' },
			],
		});
		const response = state.handle({
			kind: 'analyze', requestId: 1, docKey: 'doc1', projectKey: 'wb1', generation: 1,
			source: MOD_A, moduleName: 'ModA', moduleType: 'standard',
		});
		expect(response?.kind).toBe('result');
		if (response?.kind !== 'result') { return; }
		expect(response.diagnostics.some((d) => d.message.includes('undeclaredThing'))).toBe(true);
		// Second analyze with a body-only change engages incremental.
		const edited = MOD_A.replace('    undeclaredThing = 1', '    undeclaredThing = 1\n    alsoUndeclared = 2');
		const second = state.handle({
			kind: 'analyze', requestId: 2, docKey: 'doc1', projectKey: 'wb1', generation: 1,
			source: edited, moduleName: 'ModA', moduleType: 'standard',
		});
		expect(second?.kind).toBe('result');
		if (second?.kind !== 'result') { return; }
		expect(second.incrementalMode).toBe('incremental');
		expect(second.diagnostics.some((d) => d.message.includes('alsoUndeclared'))).toBe(true);
	});

	it('requests a reseed for an unknown or stale project generation', () => {
		const state = new AnalysisWorkerState();
		const unknown = state.handle({
			kind: 'analyze', requestId: 1, docKey: 'doc1', projectKey: 'nope', generation: 1,
			source: MOD_A, moduleName: 'ModA',
		});
		expect(unknown?.kind).toBe('needSeed');
		state.handle({ kind: 'seed', projectKey: 'wb1', generation: 1, modules: [{ moduleName: 'ModA', source: MOD_A }] });
		const stale = state.handle({
			kind: 'analyze', requestId: 2, docKey: 'doc1', projectKey: 'wb1', generation: 2,
			source: MOD_A, moduleName: 'ModA',
		});
		expect(stale?.kind).toBe('needSeed');
	});

	it('analyzes standalone (no project) and matches direct analysis', () => {
		const state = new AnalysisWorkerState();
		const response = state.handle({
			kind: 'analyze', requestId: 1, docKey: 'doc1',
			source: MOD_A, moduleName: 'ModA', moduleType: 'standard',
		});
		expect(response?.kind).toBe('result');
		if (response?.kind !== 'result') { return; }
		const direct = analyzeVbaModuleSource({ source: MOD_A, moduleName: 'ModA', moduleType: 'standard' });
		expect(response.diagnostics.map((d) => `${d.code}:${d.span.start}`).sort())
			.toEqual(direct.diagnostics.map((d) => `${d.code}:${d.span.start}`).sort());
	});

	it('forget clears per-document incremental state', () => {
		const state = new AnalysisWorkerState();
		state.handle({ kind: 'seed', projectKey: 'wb1', generation: 1, modules: [{ moduleName: 'ModA', source: MOD_A }] });
		state.handle({ kind: 'analyze', requestId: 1, docKey: 'doc1', projectKey: 'wb1', generation: 1, source: MOD_A, moduleName: 'ModA' });
		state.handle({ kind: 'forget', docKey: 'doc1' });
		const after = state.handle({
			kind: 'analyze', requestId: 2, docKey: 'doc1', projectKey: 'wb1', generation: 1,
			source: MOD_A.replace('= 1', '= 2'), moduleName: 'ModA',
		});
		expect(after?.kind).toBe('result');
		if (after?.kind !== 'result') { return; }
		expect(after.incrementalMode).toBe('full');
	});
});

describe('AnalysisWorkerState host-supplied implicit members', () => {
	// A form's controls are declared by the designer, and a host that seeds
	// CodeModule text (xlide_vbide reads the VBE, not a .frm file) sends source
	// with no designer header for the worker to read them out of. Without a way
	// across the boundary every control reference reads as undeclared.
	const FORM_SOURCE = [
		'Option Explicit',
		'Private Sub UserForm_Initialize()',
		'    RegionPick.AddItem "West"',
		'End Sub',
	].join('\n');
	const CONTROLS = [{ name: 'RegionPick', type: 'MSForms.ComboBox' }];
	const undeclaredNames = (diagnostics: readonly { code: string; message: string }[]): string[] =>
		diagnostics.filter((d) => d.code === 'undeclared-variable').map((d) => d.message);

	it('claims nothing about a control when NO ONE vouched for the list (issue #48)', () => {
		// A seed that carries no control list means the designer could not be
		// read, not that the form has no controls. Reading the two the same way
		// turned a form's own code-behind red the moment the VBE stopped handing
		// out its designer - which it does as soon as the form has been shown.
		const state = new AnalysisWorkerState();
		state.handle({
			kind: 'seed', projectKey: 'wb-form', generation: 1,
			modules: [{ moduleName: 'FrmPicker', source: FORM_SOURCE, type: 'userform' }],
		});
		const response = state.handle({
			kind: 'analyze', requestId: 1, docKey: 'doc-form', projectKey: 'wb-form', generation: 1,
			source: FORM_SOURCE, moduleName: 'FrmPicker', moduleType: 'userform', moduleKind: 'userform',
		});
		expect(response?.kind).toBe('result');
		if (response?.kind !== 'result') { return; }
		expect(undeclaredNames(response.diagnostics).some((m) => m.includes('RegionPick'))).toBe(false);
	});

	it('reports a control when the list is vouched for as EMPTY (issue #48)', () => {
		// The case worth protecting: the designer WAS read and the form genuinely
		// has no controls, so a name that looks like one really is undeclared.
		const state = new AnalysisWorkerState();
		state.handle({
			kind: 'seed', projectKey: 'wb-form', generation: 1,
			modules: [{
				moduleName: 'FrmPicker', source: FORM_SOURCE, type: 'userform',
				implicitMembers: [],
			}],
		});
		const response = state.handle({
			kind: 'analyze', requestId: 1, docKey: 'doc-form', projectKey: 'wb-form', generation: 1,
			source: FORM_SOURCE, moduleName: 'FrmPicker', moduleType: 'userform', moduleKind: 'userform',
		});
		expect(response?.kind).toBe('result');
		if (response?.kind !== 'result') { return; }
		expect(undeclaredNames(response.diagnostics).some((m) => m.includes('RegionPick'))).toBe(true);
	});

	it('takes implicit members from the seed and matches the in-host pass', () => {
		const state = new AnalysisWorkerState();
		state.handle({
			kind: 'seed', projectKey: 'wb-form', generation: 1,
			modules: [{
				moduleName: 'FrmPicker', source: FORM_SOURCE, type: 'userform',
				implicitMembers: CONTROLS,
			}],
		});
		const response = state.handle({
			kind: 'analyze', requestId: 1, docKey: 'doc-form', projectKey: 'wb-form', generation: 1,
			source: FORM_SOURCE, moduleName: 'FrmPicker', moduleType: 'userform', moduleKind: 'userform',
		});
		expect(response?.kind).toBe('result');
		if (response?.kind !== 'result') { return; }
		expect(undeclaredNames(response.diagnostics)).toEqual([]);

		const project = buildVbaProjectIndex([{ moduleName: 'FrmPicker', source: FORM_SOURCE, type: 'userform' }]);
		const inHost = analyzeVbaModuleSource({
			source: FORM_SOURCE, moduleName: 'FrmPicker', moduleType: 'userform', moduleKind: 'userform',
			...projectAnalysisOptionsForModule(project, 'FrmPicker', projectProcedureSignatures(project)),
			implicitMembers: CONTROLS,
		});
		expect(response.diagnostics).toEqual(inHost.diagnostics);
	});

	it('lets the analyze request override what the seed said', () => {
		// The designer is edited far more often than a module is re-seeded, so
		// the request is what a host with live designer state sends.
		const state = new AnalysisWorkerState();
		state.handle({
			kind: 'seed', projectKey: 'wb-form', generation: 1,
			modules: [{
				moduleName: 'FrmPicker', source: FORM_SOURCE, type: 'userform',
				implicitMembers: [{ name: 'StaleName', type: 'MSForms.ComboBox' }],
			}],
		});
		const response = state.handle({
			kind: 'analyze', requestId: 1, docKey: 'doc-form', projectKey: 'wb-form', generation: 1,
			source: FORM_SOURCE, moduleName: 'FrmPicker', moduleType: 'userform', moduleKind: 'userform',
			implicitMembers: CONTROLS,
		});
		expect(response?.kind).toBe('result');
		if (response?.kind !== 'result') { return; }
		expect(undeclaredNames(response.diagnostics)).toEqual([]);
	});

	it('re-analyzes when the request changes the controls', () => {
		// A renamed control changes diagnostics without changing a line of
		// code, so the control list has to reach the incremental fingerprint -
		// otherwise the first answer sticks for the rest of the session.
		const state = new AnalysisWorkerState();
		state.handle({
			kind: 'seed', projectKey: 'wb-form', generation: 1,
			modules: [{ moduleName: 'FrmPicker', source: FORM_SOURCE, type: 'userform' }],
		});
		const first = state.handle({
			kind: 'analyze', requestId: 1, docKey: 'doc-form', projectKey: 'wb-form', generation: 1,
			source: FORM_SOURCE, moduleName: 'FrmPicker', moduleType: 'userform', moduleKind: 'userform',
			implicitMembers: CONTROLS,
		});
		expect(first?.kind === 'result' ? undeclaredNames(first.diagnostics) : undefined).toEqual([]);
		const renamed = state.handle({
			kind: 'analyze', requestId: 2, docKey: 'doc-form', projectKey: 'wb-form', generation: 1,
			source: FORM_SOURCE, moduleName: 'FrmPicker', moduleType: 'userform', moduleKind: 'userform',
			implicitMembers: [{ name: 'RegionPicker', type: 'MSForms.ComboBox' }],
		});
		expect(renamed?.kind).toBe('result');
		if (renamed?.kind !== 'result') { return; }
		expect(undeclaredNames(renamed.diagnostics).some((m) => m.includes('RegionPick'))).toBe(true);
	});

	it('keeps the designer-header parse when the host supplies nothing', () => {
		// A standalone .frm still carries its control tree in its own text, and
		// the new field must not displace that.
		const withHeader = [
			'VERSION 5.00',
			'Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} FrmPicker ',
			'   Caption         =   "Pick"',
			'   Begin Forms.ComboBox.1 RegionPick ',
			'      Height          =   24',
			'   End',
			'End',
			"Attribute VB_Name = \"FrmPicker\"",
			...FORM_SOURCE.split('\n'),
		].join('\n');
		const state = new AnalysisWorkerState();
		state.handle({
			kind: 'seed', projectKey: 'wb-frm', generation: 1,
			modules: [{ moduleName: 'FrmPicker', source: withHeader, type: 'userform' }],
		});
		const response = state.handle({
			kind: 'analyze', requestId: 1, docKey: 'doc-frm', projectKey: 'wb-frm', generation: 1,
			source: withHeader, moduleName: 'FrmPicker', moduleType: 'userform', moduleKind: 'userform',
		});
		expect(response?.kind).toBe('result');
		if (response?.kind !== 'result') { return; }
		expect(undeclaredNames(response.diagnostics)).toEqual([]);
	});
});

describe('AnalysisWorkerState suppressed diagnostics', () => {
	it('returns suppressed findings alongside active ones', () => {
		// Analyze Workbook reports suppressed problems in their own panel
		// section, so the worker result must carry them across the boundary
		// rather than dropping them like the live-diagnostics path can.
		const source = [
			'Option Explicit',
			'Sub Alpha()',
			"    ' @xlide-analysis-disable-next-line undeclared-variable",
			'    silenced = 1',
			'    loudAndClear = 2',
			'End Sub',
		].join('\n');
		const state = new AnalysisWorkerState();
		state.handle({
			kind: 'seed', projectKey: 'wb-supp', generation: 1,
			modules: [{ moduleName: 'ModS', source, type: 'standard' }],
		});
		const response = state.handle({
			kind: 'analyze', requestId: 1, docKey: 'doc-supp', projectKey: 'wb-supp', generation: 1,
			source, moduleName: 'ModS', moduleType: 'standard',
		});
		expect(response?.kind).toBe('result');
		if (response?.kind !== 'result') { return; }
		expect(response.diagnostics.some((d) => d.message.includes('loudAndClear'))).toBe(true);
		expect(response.diagnostics.some((d) => d.message.includes('silenced'))).toBe(false);
		expect(response.suppressedDiagnostics.some((d) => d.message.includes('silenced'))).toBe(true);

		// Byte-for-byte the same partition the in-host pass produces.
		const project = buildVbaProjectIndex([{ moduleName: 'ModS', source, type: 'standard' }]);
		const inHost = analyzeVbaModuleSource({
			source, moduleName: 'ModS', moduleType: 'standard',
			...projectAnalysisOptionsForModule(project, 'ModS', projectProcedureSignatures(project)),
		});
		expect(response.diagnostics).toEqual(inHost.diagnostics);
		expect(response.suppressedDiagnostics).toEqual(inHost.suppressedDiagnostics);
	});
});

describe('incremental reuse keys on the project surface, not the generation (issue #42)', () => {
    const CALLER = [
        'Option Explicit',
        'Public Sub UseIt()',
        '    Helper 1, 2',
        'End Sub',
    ].join('\n');
    const oneArgument = [
        'Option Explicit',
        'Public Sub Helper(ByVal x As Long)',
        'End Sub',
    ].join('\n');
    const twoArguments = [
        'Option Explicit',
        'Public Sub Helper(ByVal x As Long, ByVal y As Long)',
        'End Sub',
    ].join('\n');
    const oneArgumentEditedBody = [
        'Option Explicit',
        'Public Sub Helper(ByVal x As Long)',
        '    Debug.Print x',
        'End Sub',
    ].join('\n');

    function codesForCaller(state: AnalysisWorkerState, helper: string, generation: number): string[] {
        state.handle({
            kind: 'seed',
            projectKey: 'wb',
            generation,
            modules: [
                { moduleName: 'Helpers', source: helper, type: 'standard' },
                { moduleName: 'Caller', source: CALLER, type: 'standard' },
            ],
        });
        const response = state.handle({
            kind: 'analyze',
            requestId: 1,
            docKey: 'doc:Caller',
            projectKey: 'wb',
            generation,
            moduleName: 'Caller',
            source: CALLER,
            moduleType: 'standard',
            moduleKind: 'standard',
        });
        return (response?.kind === 'result' ? response.diagnostics : []).map((d) => d.code);
    }

    it('re-derives a caller when the callee signature changes', () => {
        const state = new AnalysisWorkerState();
        expect(codesForCaller(state, oneArgument, 1)).toContain('argument-count');
        // The surface changed, so the stale finding must not survive.
        expect(codesForCaller(state, twoArguments, 2)).not.toContain('argument-count');
        expect(codesForCaller(state, oneArgument, 3)).toContain('argument-count');
    });

    it('keeps the finding when only a callee body changes', () => {
        const state = new AnalysisWorkerState();
        expect(codesForCaller(state, oneArgument, 1)).toContain('argument-count');
        // A body edit re-seeds and bumps the generation, but the surface the
        // caller consumes is identical, so its incremental state is kept and
        // the answer is unchanged.
        expect(codesForCaller(state, oneArgumentEditedBody, 2)).toContain('argument-count');
    });

    it('re-derives a caller when only a document module\'s document type changes', () => {
        const caller = [
            'Option Explicit',
            'Public Sub UseIt()',
            '    Dim w As BookCode',
            '    Set w = Application.ActiveWorkbook',
            'End Sub',
        ].join('\n');
        const state = new AnalysisWorkerState();
        const codes = (documentType: string | undefined, generation: number): string[] => {
            state.handle({
                kind: 'seed',
                projectKey: 'wb',
                generation,
                modules: [
                    { moduleName: 'BookCode', source: '', type: 'document', documentType },
                    { moduleName: 'Caller', source: caller, type: 'standard' },
                ],
            });
            const response = state.handle({
                kind: 'analyze',
                requestId: generation,
                docKey: 'doc:Caller',
                projectKey: 'wb',
                generation,
                moduleName: 'Caller',
                source: caller,
                moduleType: 'standard',
                moduleKind: 'standard',
            });
            return (response?.kind === 'result' ? response.diagnostics : []).map((d) => d.code);
        };
        expect(codes(undefined, 1)).toContain('assignment-object-type-mismatch');
        expect(codes('workbook', 2)).not.toContain('assignment-object-type-mismatch');
    });

    it('a re-seed with identical content re-uses the same fingerprint', () => {
        const state = new AnalysisWorkerState();
        expect(codesForCaller(state, oneArgument, 1)).toContain('argument-count');
        // Same modules, new generation: nothing about the project moved.
        expect(codesForCaller(state, oneArgument, 2)).toContain('argument-count');
        expect(codesForCaller(state, oneArgument, 3)).toContain('argument-count');
    });
});

describe('the workbook\'s sheets reach the analysis (issue #229)', () => {
	// `2024` is no identifier word, so naming it changes no other part of the surface.
	const CALLER = 'Option Explicit\nFunction Main() As Variant\n    Main = ThisWorkbook.Sheets("2024").Name\nEnd Function\n';
	const analyze = (state: AnalysisWorkerState, requestId: number, sheets: string[], others: string[] = []) => {
		state.handle({
			kind: 'seed', projectKey: 'wb', generation: requestId,
			modules: [{ moduleName: 'M1', source: CALLER, type: 'standard' }, ...others.map((source, k) => ({ moduleName: `O${k}`, source, type: 'standard' }))],
		});
		const response = state.handle({
			kind: 'analyze', requestId, docKey: 'm1', projectKey: 'wb', generation: requestId,
			source: CALLER, moduleName: 'M1', moduleType: 'standard',
			workbookSheets: sheets.map((name) => ({ name, kind: 'worksheet' as const })),
		});
		return response?.kind === 'result' ? response.diagnostics.filter((d) => d.code === 'sheet-not-in-workbook') : undefined;
	};

	it('does not infer runtime sheet existence when the snapshot changes', () => {
		const state = new AnalysisWorkerState();
		expect(analyze(state, 1, ['Data'])).toEqual([]);
		expect(analyze(state, 2, ['Data', '2024'])).toEqual([]);
		expect(analyze(state, 3, ['Data'])).toEqual([]);
	});

	it('re-analyzes when another module starts naming the sheet', () => {
		const state = new AnalysisWorkerState();
		expect(analyze(state, 1, ['Data'], ['Sub A()\n    Worksheets.Add\nEnd Sub\n'])).toEqual([]);
		expect(analyze(state, 2, ['Data'], ['Sub A()\n    Worksheets.Add.Name = "2024"\nEnd Sub\n'])).toEqual([]);
	});
});

describe('a seed keeps the options of the modules analyzed last (issue #1744)', () => {
	// Each module calls the next one's procedure with one argument too many,
	// so every module's findings depend on the project surface.
	const COUNT = OPTIONS_KEPT + 8;
	const source = (m: number, extra = ''): string => [
		'Option Explicit',
		`Public Sub Work${m}(ByVal n As Long)`,
		`    Work${(m + 1) % COUNT} n, 2`,
		`    undeclared${m} = 1${extra}`,
		'End Sub',
		`Private Sub Hidden${m}()`,
		'End Sub',
		'',
	].join('\n');
	const modules = Array.from({ length: COUNT }, (_, m) => ({ moduleName: `Mod${m}`, source: source(m), type: 'standard' as const }));
	const kept = (state: AnalysisWorkerState): string[] =>
		[...(state as unknown as { _workbooks: Map<string, { optionsByModule: Map<string, unknown> }> })._workbooks.get('wb')!.optionsByModule.keys()];
	const analyze = (state: AnalysisWorkerState, m: number, requestId: number, text = source(m)) => {
		const response = state.handle({
			kind: 'analyze', requestId, docKey: `doc${m}`, projectKey: 'wb', generation: 1,
			source: text, moduleName: `Mod${m}`, moduleType: 'standard', moduleKind: 'standard',
		});
		if (response?.kind !== 'result') { throw new Error(`Mod${m}: ${response?.kind}`); }
		return response;
	};
	const inHost = (m: number, text = source(m)) => {
		const project = buildVbaProjectIndex(modules.map((mod) => ({ ...mod })));
		return analyzeVbaModuleSource({
			source: text, moduleName: `Mod${m}`, moduleType: 'standard', moduleKind: 'standard',
			...projectAnalysisOptionsForModule(project, `Mod${m}`, projectProcedureSignatures(project)),
		});
	};

	it('holds at most OPTIONS_KEPT modules after a pass over every module, the latest last', () => {
		const state = new AnalysisWorkerState();
		state.handle({ kind: 'seed', projectKey: 'wb', generation: 1, modules });
		for (let m = 0; m < COUNT; m++) {
			analyze(state, m, m);
		}
		expect(kept(state)).toEqual(modules.slice(COUNT - OPTIONS_KEPT).map((mod) => mod.moduleName.toLowerCase()));
		// Analyzing a kept module makes it the latest, so it outlives the rest.
		analyze(state, COUNT - OPTIONS_KEPT, 100);
		analyze(state, 0, 101);
		expect(kept(state)).toHaveLength(OPTIONS_KEPT);
		expect(kept(state).slice(-2)).toEqual([`mod${COUNT - OPTIONS_KEPT}`, 'mod0']);
	});

	it('rebuilds an evicted module to the same findings, and keeps its incremental state', () => {
		const state = new AnalysisWorkerState();
		state.handle({ kind: 'seed', projectKey: 'wb', generation: 1, modules });
		const first = analyze(state, 0, 0);
		expect(first.diagnostics.map((d) => d.code)).toEqual(expect.arrayContaining(['argument-count']));
		for (let m = 1; m < COUNT; m++) {
			analyze(state, m, m);
		}
		expect(kept(state)).not.toContain('mod0');
		// An edit in the evicted module: its options are built again, the
		// surface digest is the one recorded before, so the rules reuse
		// what they kept and the answer matches the in-host pass.
		const edited = source(0, '\n    undeclaredMore = 2');
		const again = analyze(state, 0, 200, edited);
		expect(again.incrementalMode).toBe('incremental');
		expect(again.diagnostics).toEqual(inHost(0, edited).diagnostics);
		expect(again.diagnostics.some((d) => d.message.includes('undeclaredMore'))).toBe(true);
	});
});

describe('a re-seed answers as a fresh seed does (issue #1761)', () => {
	// Each case changes one module and leaves Caller's text alone, so the
	// worker is free to reuse what it kept for Caller. Whatever it reuses,
	// the answer has to be the one a project seeded under a new key gives.
	const COUNTER_GET = 'Public Property Get Size() As Long\n    Size = mSize\nEnd Property\n';
	const counter = (setter: string): string => `Option Explicit\nPrivate mSize As Long\n${COUNTER_GET}${setter}`;
	const LET = 'Public Property Let Size(ByVal value As Long)\n    mSize = value\nEnd Property\n';
	const SET = 'Public Property Set Size(ByVal value As Object)\nEnd Property\n';
	const USES_COUNTER = 'Option Explicit\nPublic Sub Run()\n    Dim c As New Counter\n    c.Size = 5\nEnd Sub\n';
	const cases: { name: string; caller: string; before: Record<string, string>; after: Record<string, string> }[] = [
		{ name: 'a Property Let removed', caller: USES_COUNTER, before: { Counter: counter(LET) }, after: { Counter: counter('') } },
		{ name: 'a Property Let added', caller: USES_COUNTER, before: { Counter: counter('') }, after: { Counter: counter(LET) } },
		{ name: 'a Property Let turned into a Set', caller: USES_COUNTER, before: { Counter: counter(LET) }, after: { Counter: counter(SET) } },
		{
			name: "a Let's value type changed",
			caller: 'Option Explicit\nPublic Sub Run()\n    Dim c As New Counter\n    c.Size = "x"\nEnd Sub\n',
			before: { Counter: counter(LET) },
			after: { Counter: counter(LET.replace('ByVal value As Long', 'ByVal value As Collection')) },
		},
		{
			name: "another module writing one of Caller's public variables",
			caller: 'Option Explicit\nPublic gList As Collection\nPublic Sub Run()\n    Debug.Print gList.Count\nEnd Sub\n',
			before: { Other: 'Option Explicit\nPublic Sub Touch()\n    Debug.Print gList Is Nothing\nEnd Sub\n' },
			after: { Other: 'Option Explicit\nPublic Sub Touch()\n    Set gList = New Collection\nEnd Sub\n' },
		},
		{
			name: "a public constant's value changed",
			caller: 'Option Explicit\nPublic Sub Run()\n    Dim a(1 To LIMIT) As Long\n    Debug.Print a(1)\nEnd Sub\n',
			before: { Other: 'Option Explicit\nPublic Const LIMIT As Long = 3\n' },
			after: { Other: 'Option Explicit\nPublic Const LIMIT As Long = 0\n' },
		},
	];
	const kinds: Record<string, 'class' | 'standard'> = { Counter: 'class', Other: 'standard' };
	const seed = (state: AnalysisWorkerState, projectKey: string, generation: number, caller: string, others: Record<string, string>) => state.handle({
		kind: 'seed', projectKey, generation,
		modules: [
			{ moduleName: 'Caller', source: caller, type: 'standard' },
			...Object.entries(others).map(([moduleName, source]) => ({ moduleName, source, type: kinds[moduleName] })),
		],
	});
	const analyze = (state: AnalysisWorkerState, projectKey: string, generation: number, caller: string) => {
		const response = state.handle({
			kind: 'analyze', requestId: generation, docKey: `doc:${projectKey}`, projectKey, generation,
			source: caller, moduleName: 'Caller', moduleType: 'standard', moduleKind: 'standard',
		});
		if (response?.kind !== 'result') { throw new Error(`Caller: ${response?.kind}`); }
		return response.diagnostics;
	};

	it.each(cases)('$name', ({ caller, before, after }) => {
		const fresh = new AnalysisWorkerState();
		seed(fresh, 'other', 1, caller, before);
		const was = analyze(fresh, 'other', 1, caller);
		seed(fresh, 'new', 1, caller, after);
		const expected = analyze(fresh, 'new', 1, caller);
		// The change has to matter, or the case proves nothing.
		expect(expected).not.toEqual(was);

		const state = new AnalysisWorkerState();
		seed(state, 'wb', 1, caller, before);
		expect(analyze(state, 'wb', 1, caller)).toEqual(was);
		seed(state, 'wb', 2, caller, after);
		expect(analyze(state, 'wb', 2, caller)).toEqual(expected);
	});

	it("keeps Caller's analysis when Counter's declarations only move, or their comments change", () => {
		const state = new AnalysisWorkerState();
		seed(state, 'wb', 1, USES_COUNTER, { Counter: counter(LET) });
		analyze(state, 'wb', 1, USES_COUNTER);
		const moved = `'''<summary>The size.</summary>\n\n\n${counter(LET)}`;
		seed(state, 'wb', 2, USES_COUNTER, { Counter: moved });
		const edited = USES_COUNTER.replace('c.Size = 5', 'c.Size = 6');
		const response = state.handle({
			kind: 'analyze', requestId: 3, docKey: 'doc:wb', projectKey: 'wb', generation: 2,
			source: edited, moduleName: 'Caller', moduleType: 'standard', moduleKind: 'standard',
		});
		expect(response?.kind === 'result' && response.incrementalMode).toBe('incremental');
	});
});
