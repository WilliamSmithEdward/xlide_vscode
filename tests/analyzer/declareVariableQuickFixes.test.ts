import { describe, expect, it } from 'vitest';
import {
    analyzeModule,
    applyVbaTextEdits,
    createLazyModuleParser,
    declareLoopVariableData,
    declareUndeclaredVariableData,
    repositionDeclareVariableEdit,
    resolveDiagnosticCodeActions,
    setAnalyzerMessages,
    resetAnalyzerMessages,
    t,
    type AnalyzeModuleOptions,
    type DeclareVariablePosition,
    type VbaDiagnostic,
} from '../../src/analyzer';

function undeclaredDiagnostics(
    source: string,
    opts: AnalyzeModuleOptions = {},
): VbaDiagnostic[] {
    return analyzeModule(source, {
        knownIdentifiers: new Set(),
        ...opts,
    }).filter((d) => d.code === 'undeclared-variable');
}

function findDeclareAction(
    source: string,
    diagnostic: VbaDiagnostic,
    position?: DeclareVariablePosition,
) {
    return resolveDiagnosticCodeActions(source, {
        ...diagnostic,
        declareVariablePosition: position,
    }).find((action) => action.title.startsWith('Declare'));
}

function applyDeclareFix(
    lines: string[],
    targetName: string,
    options?: {
        position?: DeclareVariablePosition;
        eol?: string;
        analyzeOpts?: AnalyzeModuleOptions;
        diagnosticIndex?: number;
    },
): { title: string; result: string } | undefined {
    const eol = options?.eol ?? '\n';
    const source = lines.join(eol) + eol;
    const matches = undeclaredDiagnostics(source, options?.analyzeOpts).filter(
        (d) => source.slice(d.span.start, d.span.end).toLowerCase() === targetName.toLowerCase(),
    );
    const diag = matches[options?.diagnosticIndex ?? 0];
    expect(diag, `expected undeclared-variable diagnostic for '${targetName}'`).toBeDefined();
    const action = findDeclareAction(source, diag!, options?.position);
    if (!action) {
        return undefined;
    }
    expect(action.kind).toBe('quickfix');
    expect(action.isPreferred).toBe(true);
    return {
        title: action.title,
        result: applyVbaTextEdits(source, action.edits),
    };
}

describe('undeclared variable quick fixes (#539, #540, #542)', () => {
    describe('general statement and expression synthesis (#539)', () => {
        it('infers types from comparisons on either side of the operator', () => {
            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    If x = 1 Then', '    End If', 'End Sub'],
                    'x',
                )?.title,
            ).toBe("Declare 'x' As Long in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    If 1 = x Then', '    End If', 'End Sub'],
                    'x',
                )?.title,
            ).toBe("Declare 'x' As Long in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    If x = "abc" Then', '    End If', 'End Sub'],
                    'x',
                )?.title,
            ).toBe("Declare 'x' As String in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    If x = #1/1/2020# Then', '    End If', 'End Sub'],
                    'x',
                )?.title,
            ).toBe("Declare 'x' As Date in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    If x = True Then', '    End If', 'End Sub'],
                    'x',
                )?.title,
            ).toBe("Declare 'x' As Boolean in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    Do While x < 5', '    Loop', 'End Sub'],
                    'x',
                )?.title,
            ).toBe("Declare 'x' As Long in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    If x >= 1.5 Then', '    End If', 'End Sub'],
                    'x',
                )?.title,
            ).toBe("Declare 'x' As Double in this procedure");
        });

        it('infers Select Case selector types from uniform literal Case arms', () => {
            expect(
                applyDeclareFix(
                    [
                        'Option Explicit',
                        'Sub T()',
                        '    Select Case code',
                        '        Case 1, 2',
                        '        Case Is > 10',
                        '        Case Else',
                        '    End Select',
                        'End Sub',
                    ],
                    'code',
                )?.title,
            ).toBe("Declare 'code' As Long in this procedure");

            expect(
                applyDeclareFix(
                    [
                        'Option Explicit',
                        'Sub T()',
                        '    Select Case taxRate',
                        '        Case 1',
                        '        Case 2.5',
                        '    End Select',
                        'End Sub',
                    ],
                    'taxRate',
                )?.title,
            ).toBe("Declare 'taxRate' As Double in this procedure");

            expect(
                applyDeclareFix(
                    [
                        'Option Explicit',
                        'Sub T()',
                        '    Select Case kind',
                        '        Case "A", "B"',
                        '        Case "C"',
                        '    End Select',
                        'End Sub',
                    ],
                    'kind',
                )?.title,
            ).toBe("Declare 'kind' As String in this procedure");

            expect(
                applyDeclareFix(
                    [
                        'Option Explicit',
                        'Sub T()',
                        '    Select Case mixed',
                        '        Case 1',
                        '        Case "A"',
                        '    End Select',
                        'End Sub',
                    ],
                    'mixed',
                )?.title,
            ).toBe("Declare 'mixed' As Variant in this procedure");
        });

        it('infers types for call arguments including Excel row/column indexers', () => {
            expect(
                applyDeclareFix(['Option Explicit', 'Sub T()', '    MsgBox msg', 'End Sub'], 'msg')
                    ?.title,
            ).toBe("Declare 'msg' As Variant in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    Cells(rowIdx, 1).Value = 1', 'End Sub'],
                    'rowIdx',
                )?.title,
            ).toBe("Declare 'rowIdx' As Long in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    Cells(1, colArg).Value = 1', 'End Sub'],
                    'colArg',
                )?.title,
            ).toBe("Declare 'colArg' As Variant in this procedure");

            expect(
                applyDeclareFix(
                    [
                        'Option Explicit',
                        'Sub T()',
                        '    Dim r As Range',
                        '    Debug.Print r.Offset(dr, dc).Address',
                        'End Sub',
                    ],
                    'dr',
                )?.title,
            ).toBe("Declare 'dr' As Long in this procedure");

            expect(
                applyDeclareFix(
                    [
                        'Option Explicit',
                        'Sub T()',
                        '    Dim r As Range',
                        '    Debug.Print r.Resize(rowsN, colsN).Address',
                        'End Sub',
                    ],
                    'colsN',
                )?.title,
            ).toBe("Declare 'colsN' As Long in this procedure");
        });

        it('infers types from arithmetic and string concatenation expressions', () => {
            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    Dim a As Long', '    a = x + 1', 'End Sub'],
                    'x',
                )?.title,
            ).toBe("Declare 'x' As Long in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    Dim a As Double', '    a = x + 1.5', 'End Sub'],
                    'x',
                )?.title,
            ).toBe("Declare 'x' As Double in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    Dim a As Double', '    a = x / 2', 'End Sub'],
                    'x',
                )?.title,
            ).toBe("Declare 'x' As Double in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    Dim s As String', '    s = "hi " & who', 'End Sub'],
                    'who',
                )?.title,
            ).toBe("Declare 'who' As String in this procedure");
        });

        it('handles single-line If assignments, member receivers, With, indexed targets, and string statements', () => {
            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    If True Then x = 1 Else y = "ok"', 'End Sub'],
                    'x',
                )?.title,
            ).toBe("Declare 'x' As Long in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    If True Then x = 1 Else y = "ok"', 'End Sub'],
                    'y',
                )?.title,
            ).toBe("Declare 'y' As String in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    If True Then Set c = New Collection', 'End Sub'],
                    'c',
                )?.title,
            ).toBe("Declare 'c' As Object in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    obj.Value = 1', 'End Sub'],
                    'obj',
                )?.title,
            ).toBe("Declare 'obj' As Object in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    rs!Field = 1', 'End Sub'],
                    'rs',
                )?.title,
            ).toBe("Declare 'rs' As Object in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    rs![My Field] = 1', 'End Sub'],
                    'rs',
                )?.title,
            ).toBe("Declare 'rs' As Object in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    With target', '        .Name = "a"', '    End With', 'End Sub'],
                    'target',
                )?.title,
            ).toBe("Declare 'target' As Object in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    arr(1) = 5', 'End Sub'],
                    'arr',
                )?.title,
            ).toBe("Declare 'arr' As Variant in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    Line Input #1, buf', 'End Sub'],
                    'buf',
                )?.title,
            ).toBe("Declare 'buf' As String in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    Mid(textVal, 1, 2) = "ab"', 'End Sub'],
                    'textVal',
                )?.title,
            ).toBe("Declare 'textVal' As String in this procedure");
        });

        it('respects explicit VBA type-declaration suffixes', () => {
            const cases: Array<[string, string, string]> = [
                ['    s$ = "a"', 's', 'String'],
                ['    n% = 1', 'n', 'Integer'],
                ['    k& = 1', 'k', 'Long'],
                ['    f! = 1.5', 'f', 'Single'],
                ['    d# = 1.5', 'd', 'Double'],
                ['    c@ = 1.5', 'c', 'Currency'],
                ['    q^ = 1', 'q', 'LongLong'],
            ];
            for (const [stmt, name, expectedType] of cases) {
                const source = ['Option Explicit', 'Sub T()', stmt, 'End Sub', ''].join('\n');
                const start = source.indexOf(name, source.indexOf('Sub T()'));
                const actions = resolveDiagnosticCodeActions(source, {
                    code: 'undeclared-variable',
                    span: { start, end: start + name.length },
                });
                expect(actions, stmt).toHaveLength(1);
                expect(actions[0].title, stmt).toBe(`Declare '${name}' As ${expectedType} in this procedure`);
            }
        });

        it('infers Long for counted For bounds and Boolean for standalone conditions', () => {
            expect(
                applyDeclareFix(
                    [
                        'Option Explicit',
                        'Sub T()',
                        '    Dim i As Long',
                        '    For i = startVal To limitVal Step stepVal',
                        '    Next i',
                        'End Sub',
                    ],
                    'limitVal',
                )?.title,
            ).toBe("Declare 'limitVal' As Long in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    If flag Then', '    End If', 'End Sub'],
                    'flag',
                )?.title,
            ).toBe("Declare 'flag' As Boolean in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    If Not flag Then', '    End If', 'End Sub'],
                    'flag',
                )?.title,
            ).toBe("Declare 'flag' As Boolean in this procedure");

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    Do Until done', '    Loop', 'End Sub'],
                    'done',
                )?.title,
            ).toBe("Declare 'done' As Boolean in this procedure");
        });

        it('handles loop variable synthesis directly, including Next i and loop suffixes, while rejecting illegal loop suffixes', () => {
            const nextSource = [
                'Option Explicit',
                'Sub T()',
                '    For idx = 1 To 10',
                '    Next idx',
                'End Sub',
                '',
            ].join('\n');
            const nextIdxStart = nextSource.lastIndexOf('idx');
            const nextData = declareLoopVariableData(
                nextSource,
                { start: nextIdxStart, end: nextIdxStart + 3 },
                createLazyModuleParser(nextSource),
            );
            expect(nextData?.variableName).toBe('idx');
            expect(nextData?.declaredType).toBe('Long');

            const pctSource = [
                'Option Explicit',
                'Sub T()',
                '    For n% = 1 To 5',
                '    Next n',
                'End Sub',
                '',
            ].join('\n');
            const pctStart = pctSource.indexOf('n%');
            const pctActions = resolveDiagnosticCodeActions(pctSource, {
                code: 'undeclared-variable',
                span: { start: pctStart, end: pctStart + 1 },
            });
            expect(pctActions[0]?.title).toBe("Declare 'n' As Integer in this procedure");

            const illegalStrFor = [
                'Option Explicit',
                'Sub T()',
                '    For s$ = 1 To 5',
                '    Next s',
                'End Sub',
                '',
            ].join('\n');
            const sStart = illegalStrFor.indexOf('s$');
            expect(
                resolveDiagnosticCodeActions(illegalStrFor, {
                    code: 'undeclared-variable',
                    span: { start: sStart, end: sStart + 1 },
                }),
            ).toEqual([]);

            const illegalForEach = [
                'Option Explicit',
                'Sub T()',
                '    Dim col As Collection',
                '    For Each x% In col',
                '    Next x',
                'End Sub',
                '',
            ].join('\n');
            const xStart = illegalForEach.indexOf('x%');
            expect(
                resolveDiagnosticCodeActions(illegalForEach, {
                    code: 'undeclared-variable',
                    span: { start: xStart, end: xStart + 1 },
                }),
            ).toEqual([]);
        });
    });

    describe('non-ASCII Unicode identifiers including combining marks (#542)', () => {
        it('declares Japanese, Thai, Devanagari, Cyrillic, and decomposed Latin identifiers', () => {
            const thaiName = 'ค่า'; // U+0E04 + U+0E48 (combining mark) + U+0E32
            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', `    If ${thaiName} = 1 Then`, '    End If', 'End Sub'],
                    thaiName,
                )?.result,
            ).toContain(`    Dim ${thaiName} As Long\n`);

            const devanagariName = 'मान'; // U+092E + U+093E (Mc combining mark) + U+0928
            expect(
                applyDeclareFix(
                    [
                        'Option Explicit',
                        'Sub T()',
                        `    For ${devanagariName} = 1 To 5`,
                        `    Next ${devanagariName}`,
                        'End Sub',
                    ],
                    devanagariName,
                )?.result,
            ).toContain(`    Dim ${devanagariName} As Long\n`);

            const decomposed = 'e\u0301tat';
            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', `    ${decomposed} = "ok"`, 'End Sub'],
                    decomposed,
                )?.result,
            ).toContain(`    Dim ${decomposed} As String\n`);

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    If 売上 > 0 Then', '    End If', 'End Sub'],
                    '売上',
                )?.result,
            ).toContain('    Dim 売上 As Long\n');

            expect(
                applyDeclareFix(
                    ['Option Explicit', 'Sub T()', '    If счёт = 2 Then', '    End If', 'End Sub'],
                    'счёт',
                )?.result,
            ).toContain('    Dim счёт As Long\n');
        });
    });

    describe('non-declarable guards', () => {
        it('does not offer Declare for host libraries or project names used without a dot', () => {
            const source = [
                'Option Explicit',
                'Sub T()',
                '    Dim v As Variant',
                '    v = VBA',
                '    v = Excel',
                '    v = MyCustomProject',
                'End Sub',
                '',
            ].join('\n');
            const diags = undeclaredDiagnostics(source, { projectName: 'MyCustomProject' });
            expect(diags).toHaveLength(3);
            for (const diag of diags) {
                expect(resolveDiagnosticCodeActions(source, diag)).toEqual([]);
            }
        });

        it('respects localized libraryUsedWithoutDot messages when suppressing Declare', () => {
            setAnalyzerMessages({
                'vba.diag.libraryUsedWithoutDot': "ライブラリ '{name}' にはドットが必要です。",
            });
            try {
                const source = [
                    'Option Explicit',
                    'Sub T()',
                    '    Dim v As Variant',
                    '    v = CustomLib',
                    'End Sub',
                    '',
                ].join('\n');
                const start = source.indexOf('CustomLib');
                const actions = resolveDiagnosticCodeActions(source, {
                    code: 'undeclared-variable',
                    message: t('vba.diag.libraryUsedWithoutDot', { name: 'CustomLib' }),
                    span: { start, end: start + 'CustomLib'.length },
                });
                expect(actions).toEqual([]);
            } finally {
                resetAnalyzerMessages();
            }
        });

        it('never offers Declare for Const values, Optional defaults, member names, or module-level code', () => {
            const constSource = ['Option Explicit', 'Sub T()', '    Const K = missingConst', 'End Sub', ''].join('\n');
            const constDiag = undeclaredDiagnostics(constSource)[0];
            expect(constDiag).toBeDefined();
            expect(resolveDiagnosticCodeActions(constSource, constDiag)).toEqual([]);

            const colonConstSource = ['Option Explicit', 'Sub T()', '    Dim a As Long: a = 1: Const K = missingConst', 'End Sub', ''].join('\n');
            const colonStart = colonConstSource.indexOf('missingConst');
            expect(
                declareUndeclaredVariableData(
                    colonConstSource,
                    { start: colonStart, end: colonStart + 'missingConst'.length },
                    createLazyModuleParser(colonConstSource),
                ),
            ).toBeUndefined();

            const optSource = ['Option Explicit', 'Sub T(Optional x As Long = missingDefault)', 'End Sub', ''].join('\n');
            const optDiag = undeclaredDiagnostics(optSource)[0];
            expect(optDiag).toBeDefined();
            expect(resolveDiagnosticCodeActions(optSource, optDiag)).toEqual([]);

            const enumSource = ['Option Explicit', 'Enum E', '    A = missingVal', 'End Enum', ''].join('\n');
            const enumDiag = undeclaredDiagnostics(enumSource)[0];
            expect(enumDiag).toBeDefined();
            expect(resolveDiagnosticCodeActions(enumSource, enumDiag)).toEqual([]);

            const memberSource = ['Option Explicit', 'Sub T()', '    Dim obj As Object', '    obj.missing = 1', 'End Sub', ''].join('\n');
            const memberStart = memberSource.indexOf('missing');
            expect(
                declareUndeclaredVariableData(
                    memberSource,
                    { start: memberStart, end: memberStart + 'missing'.length },
                    createLazyModuleParser(memberSource),
                ),
            ).toBeUndefined();
        });
    });

    describe('declaration placement: top vs aboveUsage (#540)', () => {
        it('places Dim directly above the usage line matching its indentation', () => {
            const res = applyDeclareFix(
                [
                    'Option Explicit',
                    'Sub Demo()',
                    '    Dim existing As Long',
                    '    existing = 1',
                    '    If existing > 0 Then',
                    '        total = 42',
                    '    End If',
                    'End Sub',
                ],
                'total',
                { position: 'aboveUsage' },
            );
            expect(res?.result).toBe(
                [
                    'Option Explicit',
                    'Sub Demo()',
                    '    Dim existing As Long',
                    '    existing = 1',
                    '    If existing > 0 Then',
                    '        Dim total As Long',
                    '        total = 42',
                    '    End If',
                    'End Sub',
                    '',
                ].join('\n'),
            );
        });

        it('places Dim above the FIRST usage even when invoked on a later usage, ignoring member/named-arg/label tokens', () => {
            const res = applyDeclareFix(
                [
                    'Option Explicit',
                    'Sub Demo()',
                    '    Dim obj As Object',
                    'item:',
                    '    Debug.Print obj.item',
                    '    Call Helper(item:=1)',
                    '    If item = 1 Then',
                    '        item = 2',
                    '    End If',
                    'End Sub',
                    'Sub Helper(ByVal item As Long)',
                    'End Sub',
                ],
                'item',
                { position: 'aboveUsage', diagnosticIndex: 1 },
            );
            expect(res?.result).toContain('    Dim item As Long\n    If item = 1 Then\n');
            expect(res?.result).not.toContain('Dim item As Long\nitem:');
        });

        it('repositions upstream typed For Each and array declarations when position is aboveUsage', () => {
            const res = applyDeclareFix(
                [
                    'Option Explicit',
                    'Sub Walk()',
                    '    Dim title As String',
                    '    title = "go"',
                    '    For Each wb In Workbooks',
                    '        Debug.Print wb.Name',
                    '    Next wb',
                    'End Sub',
                ],
                'wb',
                { position: 'aboveUsage' },
            );
            expect(res?.title).toBe("Declare 'wb' As Workbook in this procedure");
            expect(res?.result).toBe(
                [
                    'Option Explicit',
                    'Sub Walk()',
                    '    Dim title As String',
                    '    title = "go"',
                    '    Dim wb As Workbook',
                    '    For Each wb In Workbooks',
                    '        Debug.Print wb.Name',
                    '    Next wb',
                    'End Sub',
                    '',
                ].join('\n'),
            );

            // Array variable repositioning keeps `arr()`.
            const arrSource = [
                'Option Explicit',
                'Sub Fill()',
                '    Dim seed As Long',
                '    seed = 1',
                '    arr = Array(1, 2)',
                'End Sub',
                '',
            ].join('\n');
            const arrOffset = arrSource.indexOf('arr =');
            const repositioned = repositionDeclareVariableEdit(
                arrSource,
                { start: arrOffset, end: arrOffset + 3 },
                {
                    variableName: 'arr()',
                    declaredType: 'Long',
                    edit: { span: { start: 0, end: 0 }, newText: '    Dim arr() As Long\n' },
                },
                createLazyModuleParser(arrSource),
                'aboveUsage',
            );
            expect(repositioned.variableName).toBe('arr()');
            expect(applyVbaTextEdits(arrSource, [repositioned.edit])).toContain(
                '    seed = 1\n    Dim arr() As Long\n    arr = Array(1, 2)\n',
            );
        });

        it('walks above line continuations so Dim never splits a continued statement', () => {
            const res = applyDeclareFix(
                [
                    'Option Explicit',
                    'Sub Demo()',
                    '    Dim a As Long',
                    '    If a = 1 And _',
                    '        x = 2 Then',
                    '        Debug.Print x',
                    '    End If',
                    'End Sub',
                ],
                'x',
                { position: 'aboveUsage' },
            );
            expect(res?.result).toBe(
                [
                    'Option Explicit',
                    'Sub Demo()',
                    '    Dim a As Long',
                    '    Dim x As Long',
                    '    If a = 1 And _',
                    '        x = 2 Then',
                    '        Debug.Print x',
                    '    End If',
                    'End Sub',
                    '',
                ].join('\n'),
            );
        });

        it('lifts above Select Case when first usage is in a Case arm header', () => {
            const res = applyDeclareFix(
                [
                    'Option Explicit',
                    'Sub Demo()',
                    '    Dim n As Long',
                    '    Select Case n',
                    '        Case target',
                    '            Debug.Print target',
                    '    End Select',
                    'End Sub',
                ],
                'target',
                { position: 'aboveUsage' },
            );
            expect(res?.result).toBe(
                [
                    'Option Explicit',
                    'Sub Demo()',
                    '    Dim n As Long',
                    '    Dim target As Variant',
                    '    Select Case n',
                    '        Case target',
                    '            Debug.Print target',
                    '    End Select',
                    'End Sub',
                    '',
                ].join('\n'),
            );
        });

        it('lifts above If when first usage is in an ElseIf condition, including nested Case/ElseIf', () => {
            const res = applyDeclareFix(
                [
                    'Option Explicit',
                    'Sub Demo()',
                    '    Dim a As Boolean',
                    '    If a Then',
                    '        Debug.Print 1',
                    '    ElseIf level = 2 Then',
                    '        Debug.Print level',
                    '    End If',
                    'End Sub',
                ],
                'level',
                { position: 'aboveUsage' },
            );
            expect(res?.result).toBe(
                [
                    'Option Explicit',
                    'Sub Demo()',
                    '    Dim a As Boolean',
                    '    Dim level As Long',
                    '    If a Then',
                    '        Debug.Print 1',
                    '    ElseIf level = 2 Then',
                    '        Debug.Print level',
                    '    End If',
                    'End Sub',
                    '',
                ].join('\n'),
            );
        });

        it('inserts inline inside single-line procedures for both top and aboveUsage', () => {
            const lines = ['Option Explicit', 'Sub Foo(): a = 1: b = 2: End Sub'];
            const topRes = applyDeclareFix(lines, 'b', { position: 'top' });
            expect(topRes?.result).toBe('Option Explicit\nSub Foo(): Dim b As Long: a = 1: b = 2: End Sub\n');

            const aboveRes = applyDeclareFix(lines, 'b', { position: 'aboveUsage' });
            expect(aboveRes?.result).toBe('Option Explicit\nSub Foo(): a = 1: Dim b As Long: b = 2: End Sub\n');
        });

        it('preserves CRLF and CR line endings in aboveUsage mode', () => {
            for (const eol of ['\r\n', '\r']) {
                const res = applyDeclareFix(
                    ['Option Explicit', 'Sub Demo()', '    Dim a As Long', '    a = 1', '    b = 2', 'End Sub'],
                    'b',
                    { position: 'aboveUsage', eol },
                );
                expect(res?.result).toBe(
                    ['Option Explicit', 'Sub Demo()', '    Dim a As Long', '    a = 1', '    Dim b As Long', '    b = 2', 'End Sub', ''].join(eol),
                );
            }
        });
    });
});
