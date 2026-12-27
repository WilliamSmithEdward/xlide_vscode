import { describe, expect, it } from 'vitest';
import * as fs from 'fs';
import * as path from 'path';
import { documentOutlineSymbolsForSource } from '../../src/vbaSymbolPresentation';
import {
    buildOutlineTree,
    findActiveOutlineNodeByLine,
    orderOutlineSymbols,
    outlineNodeTooltip,
    outlineSymbolIcon,
} from '../../src/vbaOutlineCore';

const SAMPLE_CLASS = [
    'Option Explicit',
    'Public Const MAX_ITEMS As Long = 10',
    'Const INTERNAL_KEY As String = "k"',
    'Private mCount As Long',
    'Public Event Changed(ByVal value As Long)',
    'Private Declare PtrSafe Function GetTickCount64 Lib "kernel32" () As LongLong',
    'Private Declare PtrSafe Sub CopyMemory Lib "kernel32" (ByVal dst As LongPtr)',
    'Public Enum Mode',
    '    ModeFast = 1',
    '    ModeSafe = 2',
    'End Enum',
    'Private Type Point',
    '    X As Long',
    '    Y As Long',
    'End Type',
    'Property Let Total(ByVal v As Long)',
    '    mCount = v',
    'End Property',
    'Friend Function Compute(ByVal n As Long) As Long',
    '    Dim acc As Long',
    '    Const STEP_SIZE As Long = 2',
    '    acc = n * STEP_SIZE',
    '    Compute = acc',
    'End Function',
    'Property Get Total() As Long',
    '    Total = mCount',
    'End Property',
    'Public Sub RunDemo()',
    '    Dim item As Long',
    '    item = 1',
    'End Sub',
].join('\r\n');

describe('vbaOutlineCore', () => {
    it('maps every top-level declaration to its matching member kind + visibility SVG asset', () => {
        const symbols = documentOutlineSymbolsForSource('DemoClass', 'class', SAMPLE_CLASS);
        const byName = new Map(symbols.map((s) => [`${s.kind}:${s.name}`, s]));

        expect(outlineSymbolIcon(byName.get('constant:MAX_ITEMS')!)).toEqual({
            type: 'asset',
            fileName: 'member-const-public.svg',
        });
        expect(outlineSymbolIcon(byName.get('constant:INTERNAL_KEY')!)).toEqual({
            type: 'asset',
            fileName: 'member-const-private.svg',
        });
        expect(outlineSymbolIcon(byName.get('moduleVariable:mCount')!)).toEqual({
            type: 'asset',
            fileName: 'member-field-private.svg',
        });
        expect(outlineSymbolIcon(byName.get('event:Changed')!)).toEqual({
            type: 'asset',
            fileName: 'member-event-public.svg',
        });
        expect(outlineSymbolIcon(byName.get('declare:GetTickCount64')!)).toEqual({
            type: 'asset',
            fileName: 'member-function-private.svg',
        });
        expect(outlineSymbolIcon(byName.get('declare:CopyMemory')!)).toEqual({
            type: 'asset',
            fileName: 'member-sub-private.svg',
        });
        expect(outlineSymbolIcon(byName.get('enum:Mode')!)).toEqual({
            type: 'asset',
            fileName: 'member-enum-public.svg',
        });
        expect(outlineSymbolIcon(byName.get('type:Point')!)).toEqual({
            type: 'asset',
            fileName: 'member-type-private.svg',
        });
        expect(outlineSymbolIcon(byName.get('function:Compute')!)).toEqual({
            type: 'asset',
            fileName: 'member-function-friend.svg',
        });
        expect(outlineSymbolIcon(byName.get('propertyGet:Total')!)).toEqual({
            type: 'asset',
            fileName: 'member-property-public.svg',
        });
        expect(outlineSymbolIcon(byName.get('sub:RunDemo')!)).toEqual({
            type: 'asset',
            fileName: 'member-sub-public.svg',
        });

        // Nested child symbols use native VS Code symbol ThemeIcons (no visibility padlock).
        const compute = byName.get('function:Compute')!;
        expect(compute.children.map((c) => [c.name, outlineSymbolIcon(c)])).toEqual([
            ['n', { type: 'theme', icon: 'symbol-variable', colorId: 'symbolIcon.variableForeground' }],
            ['acc', { type: 'theme', icon: 'symbol-variable', colorId: 'symbolIcon.variableForeground' }],
            ['STEP_SIZE', { type: 'theme', icon: 'symbol-constant', colorId: 'symbolIcon.constantForeground' }],
        ]);
        const modeEnum = byName.get('enum:Mode')!;
        expect(outlineSymbolIcon(modeEnum.children[0])).toEqual({
            type: 'theme',
            icon: 'symbol-enum-member',
            colorId: 'symbolIcon.enumeratorMemberForeground',
        });
        const pointType = byName.get('type:Point')!;
        expect(outlineSymbolIcon(pointType.children[0])).toEqual({
            type: 'theme',
            icon: 'symbol-field',
            colorId: 'symbolIcon.fieldForeground',
        });
    });

    it('ships dark and light SVG assets for module fields and events across all visibilities', () => {
        const iconsRoot = path.resolve(__dirname, '..', '..', 'assets', 'icons');
        const expectedBadgeColors = {
            dark: { public: '#4ec968', friend: '#e5b545', private: '#f14c4c' },
            light: { public: '#16825d', friend: '#b07800', private: '#c72e2e' },
        } as const;
        for (const kind of ['field', 'event'] as const) {
            for (const vis of ['public', 'friend', 'private'] as const) {
                for (const theme of ['dark', 'light'] as const) {
                    const fullPath = path.join(iconsRoot, theme, `member-${kind}-${vis}.svg`);
                    expect(fs.existsSync(fullPath), `${theme}/member-${kind}-${vis}.svg`).toBe(true);
                    const svg = fs.readFileSync(fullPath, 'utf8');
                    expect(svg).toContain('maskUnits="userSpaceOnUse"');
                    expect(svg).toContain(expectedBadgeColors[theme][vis]);
                }
            }
        }
    });

    it('sorts top-level symbols by code, name, kind, and visibility while grouping property accessors', () => {
        const symbols = documentOutlineSymbolsForSource('DemoClass', 'class', SAMPLE_CLASS);

        expect(orderOutlineSymbols(symbols, 'code').map((s) => `${s.kind}:${s.name}`)).toEqual([
            'constant:MAX_ITEMS',
            'constant:INTERNAL_KEY',
            'moduleVariable:mCount',
            'event:Changed',
            'declare:GetTickCount64',
            'declare:CopyMemory',
            'enum:Mode',
            'type:Point',
            'propertyLet:Total',
            'function:Compute',
            'propertyGet:Total',
            'sub:RunDemo',
        ]);

        expect(orderOutlineSymbols(symbols, 'name').map((s) => `${s.kind}:${s.name}`)).toEqual([
            'event:Changed',
            'function:Compute',
            'declare:CopyMemory',
            'declare:GetTickCount64',
            'constant:INTERNAL_KEY',
            'constant:MAX_ITEMS',
            'moduleVariable:mCount',
            'enum:Mode',
            'type:Point',
            'sub:RunDemo',
            'propertyGet:Total',
            'propertyLet:Total',
        ]);

        expect(orderOutlineSymbols(symbols, 'kind').map((s) => `${s.kind}:${s.name}`)).toEqual([
            'constant:INTERNAL_KEY',
            'constant:MAX_ITEMS',
            'moduleVariable:mCount',
            'enum:Mode',
            'type:Point',
            'event:Changed',
            'declare:CopyMemory',
            'declare:GetTickCount64',
            'sub:RunDemo',
            'function:Compute',
            'propertyGet:Total',
            'propertyLet:Total',
        ]);

        expect(orderOutlineSymbols(symbols, 'visibility').map((s) => `${s.visibility}:${s.kind}:${s.name}`)).toEqual([
            'Public:event:Changed',
            'Public:constant:MAX_ITEMS',
            'Public:enum:Mode',
            'Public:sub:RunDemo',
            'Public:propertyGet:Total',
            'Public:propertyLet:Total',
            'Friend:function:Compute',
            'Private:declare:CopyMemory',
            'Private:declare:GetTickCount64',
            'Private:constant:INTERNAL_KEY',
            'Private:moduleVariable:mCount',
            'Private:type:Point',
        ]);
    });

    it('builds parent-linked nodes with accurate line ranges, tooltips, and cursor lookup', () => {
        const symbols = documentOutlineSymbolsForSource('DemoClass', 'class', SAMPLE_CLASS);
        const roots = buildOutlineTree(symbols, SAMPLE_CLASS, 'code');

        const compute = roots.find((n) => n.symbol.name === 'Compute')!;
        expect(compute.parent).toBeUndefined();
        expect(compute.nameLine).toBe(18); // 0-based line 18 => 1-based line 19
        expect(compute.children.every((child) => child.parent === compute)).toBe(true);
        expect(outlineNodeTooltip(compute)).toBe('Friend Function Compute As Long (line 19)');
        expect(compute.children[0].symbol.detail).toBe('ByVal As Long');
        expect(outlineNodeTooltip(compute.children[0])).toBe('Parameter n: ByVal As Long (line 19)');

        // Cursor inside Compute body resolves to Compute; cursor on Option Explicit resolves to undefined.
        expect(findActiveOutlineNodeByLine(roots, 0)).toBeUndefined();
        expect(findActiveOutlineNodeByLine(roots, 20)?.symbol.name).toBe('Compute');
        expect(findActiveOutlineNodeByLine(roots, 28)?.symbol.name).toBe('RunDemo');
    });

    it('groups module symbols and procedure-internal locals recursively inside custom regions', () => {
        const source = [
            'Option Explicit', // 0
            "'@Region Declarations", // 1
            'Private Type MyRec', // 2
            '    Id As Long', // 3
            'End Type', // 4
            "'@End Region", // 5
            '', // 6
            "'@Region Helper Functions", // 7
            'Public Sub Main()', // 8
            "    '@Region Setup", // 9
            '    Dim x As Long', // 10
            "    '@Region Inner", // 11
            '    x = 1', // 12
            "    '@End Region", // 13
            "    '@End Region", // 14
            'End Sub', // 15
            '', // 16
            'Private Function Calc() As Long', // 17
            '    Calc = 1', // 18
            'End Function', // 19
            "'@End Region", // 20
            '', // 21
            "'#region", // 22
            'Public Sub 集計()', // 23
            'End Sub', // 24
            "'#endregion", // 25
            '', // 26
            'Public Sub Outside()', // 27
            'End Sub', // 28
        ].join('\r\n');

        const symbols = documentOutlineSymbolsForSource('RegionMod', 'standard', source);
        expect(symbols.map((s) => [s.kind, s.name])).toEqual([
            ['region', 'Declarations'],
            ['region', 'Helper Functions'],
            ['region', '(unnamed region)'],
            ['sub', 'Outside'],
        ]);
        expect(symbols[0].children.map((c) => [c.kind, c.name])).toEqual([['type', 'MyRec']]);
        expect(symbols[1].children.map((c) => [c.kind, c.name])).toEqual([
            ['sub', 'Main'],
            ['function', 'Calc'],
        ]);

        // Procedure-internal region Setup nests inside Main and absorbs Local x and Inner sub-region.
        const main = symbols[1].children[0];
        expect(main.children.map((c) => [c.kind, c.name])).toEqual([['region', 'Setup']]);
        expect(main.children[0].children.map((c) => [c.kind, c.name])).toEqual([
            ['localVariable', 'x'],
            ['region', 'Inner'],
        ]);
        expect(symbols[2].children.map((c) => [c.kind, c.name])).toEqual([['sub', '集計']]);

        // Region icon, tooltip, recursive sorting, and cursor lookup through region wrappers.
        const roots = buildOutlineTree(symbols, source, 'code');
        expect(outlineSymbolIcon(roots[0].symbol)).toEqual({
            type: 'theme',
            icon: 'fold',
            colorId: 'symbolIcon.namespaceForeground',
        });
        expect(outlineNodeTooltip(roots[0])).toBe('Region Declarations (lines 2-6)');
        // Cursor inside Calc resolves to Calc (not the outer Helper Functions region).
        expect(findActiveOutlineNodeByLine(roots, 18)?.symbol.name).toBe('Calc');
        // Cursor on blank line between Main and Calc resolves to the enclosing region.
        expect(findActiveOutlineNodeByLine(roots, 16)?.symbol.name).toBe('Helper Functions');
        // Cursor on Outside resolves directly to Outside.
        expect(findActiveOutlineNodeByLine(roots, 27)?.symbol.name).toBe('Outside');

        // Sorting by name sorts top-level regions AND members inside each region.
        const byName = orderOutlineSymbols(symbols, 'name');
        expect(byName.map((s) => s.name)).toEqual([
            '(unnamed region)',
            'Declarations',
            'Helper Functions',
            'Outside',
        ]);
        const helpersSorted = byName.find((s) => s.name === 'Helper Functions')!;
        expect(helpersSorted.children.map((c) => c.name)).toEqual(['Calc', 'Main']);
    });
});
