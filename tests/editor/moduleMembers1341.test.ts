import { describe, expect, it } from 'vitest';
import * as fs from 'fs';
import * as path from 'path';
import { listModuleMembers, listProcedures } from '../../src/vba/moduleSource';
import {
    memberIconFileName,
    memberRowDescription,
    memberRowTooltip,
    memberThemeIconName,
    orderModuleMembers,
    type MemberVisibility,
    type ModuleMemberEntry,
} from '../../src/moduleDisplay';

// Issue #1341: the explorer lists a module's Enums and Types beside its
// procedures, in an order the user picks.

const BODY = [
    'Option Explicit',
    'Private Type Point',
    '    X As Long',
    'End Type',
    'Public Enum Colors \' the palette',
    '    Red',
    'End Enum',
    'Property Let Total(ByVal v As Long)',
    'End Property',
    'Sub Run()',
    '    Type = 1',
    'End Sub',
    'Property Get Total() As Long',
    'End Property',
    'Enum Answer',
    '    Yes',
    'End Enum',
    'Function Area() As Long',
    'End Function',
    'Property Set Total(ByVal v As Object)',
    'End Property',
    '\' Type Commented',
].join('\r\n');

const labels = (members: readonly ModuleMemberEntry[]): string[] => members.map((m) => `${m.kind} ${m.name}`);

describe('listModuleMembers', () => {
    it('lists Enums and Types beside the procedures, with effective visibility, in the order they are written', () => {
        expect(listModuleMembers(BODY)).toEqual([
            { name: 'Point', kind: 'Type', line: 2, visibility: 'Private' },
            { name: 'Colors', kind: 'Enum', line: 5, visibility: 'Public' },
            { name: 'Total', kind: 'Property Let', line: 8, visibility: 'Public' },
            { name: 'Run', kind: 'Sub', line: 10, visibility: 'Public' },
            { name: 'Total', kind: 'Property Get', line: 13, visibility: 'Public' },
            { name: 'Answer', kind: 'Enum', line: 15, visibility: 'Public' },
            { name: 'Area', kind: 'Function', line: 18, visibility: 'Public' },
            { name: 'Total', kind: 'Property Set', line: 20, visibility: 'Public' },
        ]);
    });

    it('captures Public, Friend, Private, and default visibility for procedures and constants', () => {
        const source = [
            'Option Explicit',
            'Public Const MAX_ITEMS As Long = 10',
            'Const SECRET As String = "x"',
            'Friend Function Compute() As Long',
            'End Function',
            'Private Static Sub Helper()',
            'End Sub',
            'Sub EntryPoint()',
            'End Sub',
        ].join('\r\n');
        expect(listModuleMembers(source)).toEqual([
            { name: 'MAX_ITEMS', kind: 'Const', line: 2, visibility: 'Public' },
            { name: 'SECRET', kind: 'Const', line: 3, visibility: 'Private' },
            { name: 'Compute', kind: 'Function', line: 4, visibility: 'Friend' },
            { name: 'Helper', kind: 'Sub', line: 6, visibility: 'Private' },
            { name: 'EntryPoint', kind: 'Sub', line: 8, visibility: 'Public' },
        ]);
    });

    it('leaves the procedure list alone', () => {
        expect(listProcedures(BODY).map((m) => m.kind)).toEqual(['Property Let', 'Sub', 'Property Get', 'Function', 'Property Set']);
    });
});

describe('orderModuleMembers', () => {
    const members = listModuleMembers(BODY);

    it('keeps the code order, with a property\'s Get, Let and Set together where the first sits', () => {
        expect(labels(orderModuleMembers(members, 'code'))).toEqual([
            'Type Point', 'Enum Colors',
            'Property Get Total', 'Property Let Total', 'Property Set Total',
            'Sub Run', 'Enum Answer', 'Function Area',
        ]);
    });

    it('sorts by name, case aside', () => {
        const mixed = [...members, { name: 'apply', kind: 'Sub', line: 30 }];
        expect(labels(orderModuleMembers(mixed, 'name'))).toEqual([
            'Enum Answer', 'Sub apply', 'Function Area', 'Enum Colors', 'Type Point', 'Sub Run',
            'Property Get Total', 'Property Let Total', 'Property Set Total',
        ]);
    });

    it('sorts by kind: Enums, Types, Subs, Functions, then Properties, each by name', () => {
        expect(labels(orderModuleMembers(members, 'kind'))).toEqual([
            'Enum Answer', 'Enum Colors', 'Type Point', 'Sub Run', 'Function Area',
            'Property Get Total', 'Property Let Total', 'Property Set Total',
        ]);
    });

    it('keeps two rows of one label in the order they are written', () => {
        const twice = [{ name: 'Post', kind: 'Sub', line: 3 }, { name: 'Post', kind: 'Sub', line: 9 }];
        expect(orderModuleMembers(twice, 'name').map((m) => m.line)).toEqual([3, 9]);
    });

    it('sorts by visibility: Public, Friend, then Private, each group by name', () => {
        const mixed: ModuleMemberEntry[] = [
            { name: 'ZPrivate', kind: 'Sub', line: 1, visibility: 'Private' },
            { name: 'BFriend', kind: 'Function', line: 2, visibility: 'Friend' },
            { name: 'APrivate', kind: 'Const', line: 3, visibility: 'Private' },
            { name: 'CPublic', kind: 'Sub', line: 4, visibility: 'Public' },
            { name: 'APublic', kind: 'Const', line: 5, visibility: 'Public' },
        ];
        expect(orderModuleMembers(mixed, 'visibility').map((m) => `${m.visibility} ${m.name}`)).toEqual([
            'Public APublic',
            'Public CPublic',
            'Friend BFriend',
            'Private APrivate',
            'Private ZPrivate',
        ]);
    });
});

describe('member icons and row presentation', () => {
    it('gives Const, Enum, Type, Sub, Function, and Property distinct fallback ThemeIcons', () => {
        expect(['Const MAX', 'Enum Colors', 'Type Point', 'Sub Run', 'Function Calc', 'Property Get Total'].map(memberThemeIconName))
            .toEqual(['symbol-constant', 'symbol-enum', 'symbol-struct', 'symbol-method', 'symbol-function', 'symbol-property']);
    });

    it('ships dark and light SVG assets for every member kind and visibility combination', () => {
        const iconsRoot = path.resolve(__dirname, '..', '..', 'assets', 'icons');
        const kinds = ['Sub', 'Function', 'Property Get', 'Const', 'Enum', 'Type'];
        const visibilities: MemberVisibility[] = ['Public', 'Friend', 'Private'];
        const expectedBadgeColors: Record<'dark' | 'light', Record<MemberVisibility, string>> = {
            dark: { Public: '#4ec968', Friend: '#e5b545', Private: '#f14c4c' },
            light: { Public: '#16825d', Friend: '#b07800', Private: '#c72e2e' },
        };
        for (const kind of kinds) {
            for (const vis of visibilities) {
                const file = memberIconFileName(kind, vis);
                for (const theme of ['dark', 'light'] as const) {
                    const fullPath = path.join(iconsRoot, theme, file);
                    expect(fs.existsSync(fullPath), `${theme}/${file}`).toBe(true);
                    const svg = fs.readFileSync(fullPath, 'utf8');
                    expect(svg, `${theme}/${file} mask`).toContain('maskUnits="userSpaceOnUse"');
                    expect(svg, `${theme}/${file} visibility badge color`).toContain(expectedBadgeColors[theme][vis]);
                }
            }
        }
    });

    it('uses compact Get/Let/Set descriptions for properties and full visibility tooltips', () => {
        expect(memberRowDescription('Property Get')).toBe('Get');
        expect(memberRowDescription('Property Let')).toBe('Let');
        expect(memberRowDescription('Property Set')).toBe('Set');
        expect(memberRowDescription('Sub')).toBeUndefined();
        expect(memberRowDescription('Function')).toBeUndefined();
        expect(memberRowTooltip('Compute', 'Function', 'Friend', 42)).toBe('Friend Function Compute (line 42)');
    });
});
