import { describe, expect, it } from 'vitest';
import {
    buildCallHierarchy,
    buildModuleDependencyGraph,
    buildProjectCallGraph,
    findProcedureAtLine,
    formatDependencyGraphMermaid,
    isXlideHelperModule,
    stripVbaLineStringsAndComments,
    VBA_PROC_END_RE,
    VBA_PROC_START_RE,
    type CallGraphModuleInput,
} from '../../src/vbaCallGraph';
import {
    analyzeModuleComplexity,
    analyzeProjectComplexity,
    findModulesMissingOptionExplicit,
    formatComplexityReport,
} from '../../src/vbaProjectComplexity';

describe('vbaCallGraph shared helpers', () => {
    it('strips strings, apostrophe comments, and Rem comments while preserving column offsets', () => {
        const line = '    Call Foo("a""b", \'x\') \' trailing comment';
        const stripped = stripVbaLineStringsAndComments(line);
        expect(stripped.length).toBe(line.length);
        expect(stripped.indexOf('Foo')).toBe(line.indexOf('Foo'));
        expect(stripped).not.toContain('trailing');

        const remLine = 'x = 1: Rem Call Bar()';
        const remStripped = stripVbaLineStringsAndComments(remLine);
        expect(remStripped.length).toBe(remLine.length);
        expect(remStripped).not.toContain('Bar');
    });

    it('matches VBA procedure headers with Global/Static in either order and Unicode names', () => {
        const cases: [string, string | undefined, string, string][] = [
            ['Public Sub Alpha()', 'Public', 'Sub', 'Alpha'],
            ['Private Static Function Beta(ByVal x As Long) As Long', 'Private', 'Function', 'Beta'],
            ['Static Public Sub Gamma()', 'Public', 'Sub', 'Gamma'],
            ['Static Sub Delta()', undefined, 'Sub', 'Delta'],
            ['Global Static Property Get 合計() As Double', 'Global', 'Property Get', '合計'],
            ['Friend Property Set Résumé(ByVal v As Object)', 'Friend', 'Property Set', 'Résumé'],
            ['Public Function คำนวณ(ByVal n As Long) As Long', 'Public', 'Function', 'คำนวณ'],
        ];

        for (const [header, scope, kind, name] of cases) {
            const m = header.match(VBA_PROC_START_RE);
            expect(m, header).not.toBeNull();
            expect(m?.[1]).toBe(scope);
            expect(m?.[2]?.replace(/\s+/g, ' ')).toBe(kind);
            expect(m?.[3]).toBe(name);
        }

        expect('Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)').not.toMatch(VBA_PROC_START_RE);
        expect('End Sub').not.toMatch(VBA_PROC_START_RE);
        expect('    End Function').toMatch(VBA_PROC_END_RE);
        expect('End Property').toMatch(VBA_PROC_END_RE);
    });

    it('identifies XLIDE helper modules case-insensitively', () => {
        expect(isXlideHelperModule('XlideAssert')).toBe(true);
        expect(isXlideHelperModule('xlidetestdispatch')).toBe(true);
        expect(isXlideHelperModule('XlideTestRuntime')).toBe(true);
        expect(isXlideHelperModule('XlideImmediateScratch')).toBe(true);
        expect(isXlideHelperModule('XlideRun')).toBe(true);
        expect(isXlideHelperModule('XlideRun_20260401')).toBe(true);
        expect(isXlideHelperModule('ModOrders')).toBe(false);
        expect(isXlideHelperModule('XlideBusinessLogic')).toBe(false);
    });
});

describe('vbaCallGraph project call graph and call hierarchy', () => {
    const sampleModules: CallGraphModuleInput[] = [
        {
            project: 'App',
            module: 'ModMain',
            source: [
                'Option Explicit',
                '',
                'Public Sub Workbook_Open()',
                '    Debug.Print "ModMath.Compute": Call ModMath.Compute(1, 2)',
                '    RunHelper',
                'End Sub',
                '',
                'Private Sub RunHelper()',
                '    Dim Compute As Long',
                '    On Error GoTo ErrLabel',
                '    Me.InnerStep',
                '    Sheets(1).Compute',
                'ErrLabel:',
                'End Sub',
                '',
                'Private Sub InnerStep()',
                '    ModMath.加算 10, 20',
                'End Sub',
            ].join('\n'),
        },
        {
            project: 'App',
            module: 'ModMath',
            source: [
                'Option Explicit',
                '',
                'Public Function Compute( _',
                '    ByVal RunHelper As Long, _',
                '    ByVal b As Long _',
                ') As Long',
                '    Compute = RunHelper + b',
                'End Function',
                '',
                'Public Function 加算(ByVal a As Long, ByVal b As Long) As Long',
                '    加算 = a + b',
                'End Function',
            ].join('\n'),
        },
        {
            project: 'App',
            module: 'XlideAssert',
            source: [
                'Public Sub AreEqual(ByVal expected As Variant, ByVal actual As Variant)',
                'End Sub',
            ].join('\n'),
        },
    ];

    it('extracts procedures, exact 0-based call-site columns, and filters false positives', () => {
        const graph = buildProjectCallGraph(sampleModules);

        // XlideAssert is excluded by default.
        expect(graph.procedures.some((p) => p.module === 'XlideAssert')).toBe(false);

        const wbOpen = graph.procedures.find((p) => p.name === 'Workbook_Open');
        expect(wbOpen).toBeDefined();
        expect(wbOpen?.isEntryPoint).toBe(true);
        expect(wbOpen?.nameColumn).toBe('Public Sub '.length);
        expect(wbOpen?.nameEndColumn).toBe('Public Sub Workbook_Open'.length);

        const computeCall = graph.callSites.find(
            (c) => c.fromProcedure === 'Workbook_Open' && c.toProcedure === 'Compute',
        );
        expect(computeCall).toBeDefined();
        const rawCallLine = sampleModules[0]!.source.split('\n')[computeCall!.fromLine - 1]!;
        expect(rawCallLine.slice(computeCall!.fromColumn, computeCall!.fromEndColumn)).toBe('Compute');

        const unicodeCall = graph.callSites.find(
            (c) => c.fromProcedure === 'InnerStep' && c.toProcedure === '加算',
        );
        expect(unicodeCall).toBeDefined();
        const rawUnicodeLine = sampleModules[0]!.source.split('\n')[unicodeCall!.fromLine - 1]!;
        expect(rawUnicodeLine.slice(unicodeCall!.fromColumn, unicodeCall!.fromEndColumn)).toBe('加算');

        // False positives skipped: Dim Compute, Sheets(1).Compute, Compute = ..., multi-line param named RunHelper.
        expect(
            graph.callSites.some(
                (c) => c.fromProcedure === 'RunHelper' && c.toProcedure === 'Compute',
            ),
        ).toBe(false);
        expect(
            graph.callSites.some(
                (c) => c.fromProcedure === 'Compute' && c.toProcedure === 'RunHelper',
            ),
        ).toBe(false);
        expect(
            graph.callSites.some(
                (c) => c.fromProcedure === 'Compute' && c.toProcedure === 'Compute',
            ),
        ).toBe(false);
    });

    it('respects local variable shadowing while still resolving explicitly qualified calls', () => {
        const modules: CallGraphModuleInput[] = [
            {
                module: 'ModLib',
                source: 'Public Function Total() As Long\n    Total = 42\nEnd Function',
            },
            {
                module: 'ModCaller',
                source: [
                    'Public Sub Demo(ByVal Total As Long)',
                    '    Debug.Print Total',
                    '    Debug.Print ModLib.Total()',
                    'End Sub',
                ].join('\n'),
            },
        ];

        const graph = buildProjectCallGraph(modules);
        expect(graph.callSites).toHaveLength(1);
        expect(graph.callSites[0]?.fromLine).toBe(3);
        expect(graph.callSites[0]?.toModule).toBe('ModLib');
        expect(graph.callSites[0]?.toProcedure).toBe('Total');
    });

    it('includes XLIDE helper modules when includeHelperModules is true', () => {
        const graph = buildProjectCallGraph(sampleModules, { includeHelperModules: true });
        expect(graph.procedures.some((p) => p.module === 'XlideAssert')).toBe(true);
    });

    it('detects multi-host entry points across Excel, Word, PowerPoint, Access, and VB6', () => {
        const hostsSource = [
            'Public Sub Workbook_BeforeSave(): End Sub',
            'Private Sub Worksheet_SelectionChange(): End Sub',
            'Public Sub Document_Open(): End Sub',
            'Public Sub AutoExec(): End Sub',
            'Public Sub AutoOpen(): End Sub',
            'Public Sub AutoNew(): End Sub',
            'Public Sub AutoClose(): End Sub',
            'Private Sub App_SlideShowBegin(): End Sub',
            'Private Sub Form_Load(): End Sub',
            'Private Sub Form_Current(): End Sub',
            'Private Sub Report_Open(): End Sub',
            'Private Sub UserForm_Initialize(): End Sub',
            'Private Sub btnSave_Click(): End Sub',
            'Public Sub NormalUtility(): End Sub',
        ].join('\n');

        const graph = buildProjectCallGraph([{ module: 'ModHosts', source: hostsSource }]);
        const entryNames = graph.procedures.filter((p) => p.isEntryPoint).map((p) => p.name);
        expect(entryNames).toContain('Workbook_BeforeSave');
        expect(entryNames).toContain('Worksheet_SelectionChange');
        expect(entryNames).toContain('Document_Open');
        expect(entryNames).toContain('AutoExec');
        expect(entryNames).toContain('AutoOpen');
        expect(entryNames).toContain('AutoNew');
        expect(entryNames).toContain('AutoClose');
        expect(entryNames).toContain('App_SlideShowBegin');
        expect(entryNames).toContain('Form_Load');
        expect(entryNames).toContain('Form_Current');
        expect(entryNames).toContain('Report_Open');
        expect(entryNames).toContain('UserForm_Initialize');
        expect(entryNames).toContain('btnSave_Click');
        expect(entryNames).not.toContain('NormalUtility');
    });

    it('locates procedures by 1-based line via findProcedureAtLine', () => {
        const graph = buildProjectCallGraph(sampleModules);
        expect(findProcedureAtLine(graph, 'ModMain', 1)).toBeNull();
        expect(findProcedureAtLine(graph, 'ModMain', 3)?.name).toBe('Workbook_Open');
        expect(findProcedureAtLine(graph, 'ModMain', 6)?.name).toBe('Workbook_Open');
        expect(findProcedureAtLine(graph, 'ModMain', 7)).toBeNull();
        expect(findProcedureAtLine(graph, 'modmain', 11)?.name).toBe('RunHelper');
    });

    it('builds incoming and outgoing call hierarchies with cycle detection', () => {
        const cyclicModules: CallGraphModuleInput[] = [
            {
                module: 'ModCycle',
                source: [
                    'Public Sub Entry()',
                    '    Alpha',
                    'End Sub',
                    'Public Sub Alpha()',
                    '    Beta',
                    'End Sub',
                    'Public Sub Beta()',
                    '    Alpha',
                    'End Sub',
                ].join('\n'),
            },
        ];

        const graph = buildProjectCallGraph(cyclicModules);
        const outgoing = buildCallHierarchy(graph, 'ModCycle', 'Entry', 'outgoing');
        expect(outgoing?.procedure).toBe('Entry');
        expect(outgoing?.children).toHaveLength(1);
        const alphaNode = outgoing!.children[0]!;
        expect(alphaNode.procedure).toBe('Alpha');
        expect(alphaNode.callSiteLine).toBe(2);
        expect(alphaNode.callSiteColumn).toBe(4);
        expect(alphaNode.callSiteEndColumn).toBe(9);
        const betaNode = alphaNode.children[0]!;
        expect(betaNode.procedure).toBe('Beta');
        const cycleNode = betaNode.children[0]!;
        expect(cycleNode.procedure).toBe('Alpha');
        expect(cycleNode.isCycle).toBe(true);
        expect(cycleNode.children).toHaveLength(0);

        const incoming = buildCallHierarchy(graph, 'ModCycle', 'Beta', 'incoming');
        expect(incoming?.procedure).toBe('Beta');
        expect(incoming?.children[0]?.procedure).toBe('Alpha');
    });
});

describe('vbaCallGraph module dependency graph and Mermaid export', () => {
    const depModules: CallGraphModuleInput[] = [
        {
            module: 'ModA',
            source: 'Public Sub A()\n    ModB.B\n    ModHub.H\nEnd Sub',
        },
        {
            module: 'ModB',
            source: 'Public Sub B()\n    ModA.A\n    ModHub.H\nEnd Sub',
        },
        {
            module: 'ModHub',
            source: 'Public Sub H()\n    ModLeaf.L\nEnd Sub',
        },
        {
            module: 'ModLeaf',
            source: 'Public Sub L()\nEnd Sub',
        },
        {
            module: 'ModOrphan',
            source: 'Public Sub Alone()\nEnd Sub',
        },
        {
            module: 'XlideTestDispatch',
            source: 'Public Sub DispatchAll()\n    ModOrphan.Alone\nEnd Sub',
        },
    ];

    it('detects circular dependencies via Tarjan SCC, hub/isolated nodes, and filters helpers by default', () => {
        const depGraph = buildModuleDependencyGraph(depModules);

        expect(depGraph.nodes.some((n) => n.module === 'XlideTestDispatch')).toBe(false);
        expect(depGraph.cycles).toEqual([['ModA', 'ModB']]);

        const byMod = new Map(depGraph.nodes.map((n) => [n.module, n]));
        expect(byMod.get('ModA')?.inCycle).toBe(true);
        expect(byMod.get('ModB')?.inCycle).toBe(true);
        expect(byMod.get('ModHub')?.isHub).toBe(true);
        expect(byMod.get('ModHub')?.inDegree).toBe(2);
        expect(byMod.get('ModHub')?.outDegree).toBe(1);
        expect(byMod.get('ModOrphan')?.isIsolated).toBe(true);

        const cycleEdge = depGraph.edges.find((e) => e.from === 'ModA' && e.to === 'ModB');
        const acyclicEdge = depGraph.edges.find((e) => e.from === 'ModHub' && e.to === 'ModLeaf');
        expect(cycleEdge?.inCycle).toBe(true);
        expect(acyclicEdge?.inCycle).toBe(false);

        const withHelpers = buildModuleDependencyGraph(depModules, { includeHelperModules: true });
        expect(withHelpers.nodes.some((n) => n.module === 'XlideTestDispatch')).toBe(true);
    });

    it('formats collision-free Mermaid node IDs for non-ASCII module names', () => {
        const unicodeModules: CallGraphModuleInput[] = [
            {
                module: '売上管理',
                source: 'Public Sub Run()\n    顧客管理.Load\n    M1.Ping\nEnd Sub',
            },
            {
                module: '顧客管理',
                source: 'Public Sub Load()\n    売上管理.Run\nEnd Sub',
            },
            {
                module: 'M1',
                source: 'Public Sub Ping()\nEnd Sub',
            },
        ];

        const depGraph = buildModuleDependencyGraph(unicodeModules);
        const mermaid = formatDependencyGraphMermaid(depGraph);

        expect(mermaid).toContain('flowchart LR');
        expect(mermaid).toContain('["売上管理 (1)"]');
        expect(mermaid).toContain('["顧客管理 (1)"]');
        expect(mermaid).toContain('["M1 (1)"]');
        expect(mermaid).toContain('-.->|1 call|');

        // Verify all emitted node IDs are unique valid ASCII identifiers.
        const declIds = [...mermaid.matchAll(/^ {2}([A-Za-z][A-Za-z0-9_]*)\[/gm)].map((m) => m[1]);
        expect(declIds).toHaveLength(3);
        expect(new Set(declIds).size).toBe(3);
    });
});

describe('vbaProjectComplexity', () => {
    it('computes complexity, nesting, LOC, multi-line params, and Unicode error labels', () => {
        const source = [
            'Option Explicit',
            '',
            'Global Static Function 評価処理( _',
            '    ByVal items() As Long, _',
            '    Optional ByVal bounds As Variant = Array(1, 2), _',
            '    Optional ByVal flag As Boolean = False _',
            ') As Long()',
            '    On Error GoTo エラー処理',
            '    On Error GoTo 0',
            '    Dim i As Long',
            '    For i = 1 To 10',
            '        If i > 2 And flag Or i = 9 Then',
            '            Select Case i',
            '                Case 3',
            '                    Debug.Print IIf(flag, 1, 0)',
            '                Case Else',
            '            End Select',
            '        ElseIf i = 1 Then',
            '            Debug.Print i',
            '        End If',
            '    Next i',
            'エラー処理:',
            'End Function',
        ].join('\n');

        const rows = analyzeModuleComplexity('ModEval', source, 'Proj');
        expect(rows).toHaveLength(1);
        const row = rows[0]!;
        expect(row.procedure).toBe('評価処理');
        expect(row.line).toBe(3);
        expect(row.params).toBe(3);
        // Base 1 + On Error GoTo label (1) + For (1) + If (1) + And (1) + Or (1) + Case 3 (1) + IIf (1) + ElseIf (1) = 9
        expect(row.complexity).toBe(9);
        // For (1) -> If (2) -> Select Case (3)
        expect(row.maxNesting).toBe(3);
        expect(row.rating).toBe('warn');
    });

    it('filters XLIDE helper modules by default and sorts project hotspots descending', () => {
        const modules = [
            {
                module: 'ModSimple',
                source: 'Public Sub Simple()\n    Debug.Print 1\nEnd Sub',
            },
            {
                module: 'ModComplex',
                source: [
                    'Public Sub Branchy(ByVal x As Long)',
                    '    If x = 1 Then',
                    '        If x = 2 Then',
                    '            If x = 3 Then',
                    '                Debug.Print x',
                    '            End If',
                    '        End If',
                    '    End If',
                    'End Sub',
                ].join('\n'),
            },
            {
                module: 'XlideRun_tmp1',
                source: 'Public Sub Launch()\n    If True Then Debug.Print 1\nEnd Sub',
            },
        ];

        const rows = analyzeProjectComplexity(modules);
        expect(rows.map((r) => `${r.module}.${r.procedure}`)).toEqual([
            'ModComplex.Branchy',
            'ModSimple.Simple',
        ]);

        const withHelpers = analyzeProjectComplexity(modules, { includeHelperModules: true });
        expect(withHelpers.some((r) => r.module === 'XlideRun_tmp1')).toBe(true);

        const md = formatComplexityReport(rows, 'markdown');
        expect(md).toContain('| Module | Procedure |');
        expect(md).toContain('| ModComplex | Branchy |');

        const csv = formatComplexityReport(rows, 'csv');
        expect(csv.split('\n')[0]).toBe('Module,Procedure,Line,Complexity,MaxNesting,LOC,Params,Rating');
        expect(csv).toContain('ModComplex,Branchy,');
    });

    it('finds modules with code missing Option Explicit while skipping empty, header-only, and helper modules', () => {
        const modules = [
            {
                module: 'ModGood',
                source: 'Option Explicit\nPublic Sub Ok()\nEnd Sub',
            },
            {
                module: 'ModBad',
                source: 'Attribute VB_Name = "ModBad"\nPublic Sub Oops()\n    x = 1\nEnd Sub',
            },
            {
                module: 'Sheet1',
                source: 'VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1\nEND\nAttribute VB_Name = "Sheet1"\n',
            },
            {
                module: 'ModCommentsOnly',
                source: "' Only notes here\n",
            },
            {
                module: 'XlideAssert',
                source: 'Public Sub Helper()\nEnd Sub',
            },
        ];

        const missing = findModulesMissingOptionExplicit(modules);
        expect(missing.map((m) => m.module)).toEqual(['ModBad']);

        const missingWithHelpers = findModulesMissingOptionExplicit(modules, {
            includeHelperModules: true,
        });
        expect(missingWithHelpers.map((m) => m.module)).toEqual(['ModBad', 'XlideAssert']);
    });
});
