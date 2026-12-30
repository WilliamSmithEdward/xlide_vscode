import { describe, it, expect } from 'vitest';
import {
	resolveTypeCompletions,
	type ProjectTypeName,
	type TypeCompletionContext,
} from '../../src/analyzer';
import { getAccessObjectModel } from '../../src/analyzer/host/accessObjectModel';
import { getExcelObjectModel } from '../../src/analyzer/host/excelObjectModel';
import { getPowerPointObjectModel } from '../../src/analyzer/host/powerpointObjectModel';
import { getWordObjectModel } from '../../src/analyzer/host/wordObjectModel';

/** Offset just past the end of the first occurrence of `marker`. */
function endOf(src: string, marker: string): number {
	const idx = src.indexOf(marker);
	if (idx < 0) {
		throw new Error(`marker not found: ${marker}`);
	}
	return idx + marker.length;
}

function names(src: string, marker: string, ctx: TypeCompletionContext = {}): string[] {
	return resolveTypeCompletions(src, endOf(src, marker), ctx).map((t) => t.name);
}

describe('type-position detection', () => {
	it('offers types immediately after "As "', () => {
		const result = names('Dim ws As ', 'As ');
		expect(result).toContain('Long');
		expect(result).toContain('String');
		expect(result).toContain('Worksheet');
		expect(result).toContain('Workbook');
	});

	it('offers only creatable project types after "As New "', () => {
		const result = names('Dim c As New ', 'As New ', {
			projectTypes: [
				{ name: 'Person', kind: 'class' },
				{ name: 'CustomerForm', kind: 'userform' },
				{ name: 'Sheet1', kind: 'document' },
				{ name: 'Status', kind: 'enum' },
				{ name: 'TPoint', kind: 'userType' },
			],
		});
		expect(result).toEqual(['Person', 'CustomerForm']);
		expect(result).not.toContain('Long');
		expect(result).not.toContain('Worksheet');
	});

	it('offers creatable project types after expression-level "New"', () => {
		const result = resolveTypeCompletions(
			'Sub T()\n    Set p = New Pe\nEnd Sub\n',
			endOf('Sub T()\n    Set p = New Pe\nEnd Sub\n', 'New Pe'),
			{
				projectTypes: [
					{ name: 'Person', kind: 'class' },
					{ name: 'CustomerForm', kind: 'userform' },
					{ name: 'Sheet1', kind: 'document' },
					{ name: 'Status', kind: 'enum' },
					{ name: 'TPoint', kind: 'userType' },
				],
			},
		);
		// Of the PROJECT types, only the creatable one is offered. Host types are
		// offered too - the next test is that contract - so this asserts the
		// project side rather than the whole list, which otherwise depends on
		// which host type names happen to start with "Pe".
		const offered = result.map((t) => t.name);
		expect(offered).toContain('Person');
		expect(offered).not.toContain('CustomerForm');
		expect(offered).not.toContain('Sheet1');
		expect(offered).not.toContain('Status');
		expect(offered).not.toContain('TPoint');
		expect(result.filter((t) => t.kind !== 'host' && t.kind !== 'external').map((t) => t.name))
			.toEqual(['Person']);
	});

	it('offers host types after expression-level "New" as deferred-creatability candidates', () => {
		const result = names('Sub T()\n    Set p = New ', 'New ', {
			projectTypes: [
				{ name: 'Person', kind: 'class' },
				{ name: 'CustomerForm', kind: 'userform' },
				{ name: 'Sheet1', kind: 'document' },
				{ name: 'Status', kind: 'enum' },
				{ name: 'TPoint', kind: 'userType' },
			],
		});
		expect(result).toContain('Person');
		expect(result).toContain('CustomerForm');
		expect(result).toContain('Worksheet');
		expect(result).toContain('Workbook');
		expect(result).not.toContain('Long');
		expect(result).not.toContain('Sheet1');
		expect(result).not.toContain('Status');
		expect(result).not.toContain('TPoint');
	});

	it('offers host types immediately after a lower-case expression-level "new"', () => {
		const result = names(
			'Sub T()\n    Dim wb As Workbook\n    Set wb = new\nEnd Sub\n',
			'new',
		);

		expect(result).toContain('Workbook');
		expect(result).toContain('Worksheet');
		expect(result).not.toContain('Long');
	});

	it('filters by the partial type text typed', () => {
		const result = names('Dim x As Lo', 'As Lo');
		expect(result).toContain('Long');
		expect(result).toContain('LongLong');
		expect(result).toContain('LongPtr');
		expect(result).not.toContain('String');
		expect(result).not.toContain('Workbook');
	});

	it('is case-insensitive on the partial', () => {
		expect(names('Dim x As wOrK', 'As wOrK')).toContain('Workbook');
	});

	it('offers types for a function return type', () => {
		const result = names('Function F() As ', 'As ');
		expect(result).toContain('Long');
		expect(result).toContain('Range');
	});

	it('offers types for a parameter declaration', () => {
		const result = names('Sub S(ByVal x As ', 'As ');
		expect(result).toContain('Long');
	});

	it('offers types after a comma in a Dim list', () => {
		const result = names('Dim a As Long, b As ', 'b As ');
		expect(result).toContain('String');
	});
});

describe('non-type positions return nothing', () => {
	it('does not offer types before "As" is typed', () => {
		expect(resolveTypeCompletions('Dim ws ', 7)).toEqual([]);
	});

	it('does not offer types at the start of a line', () => {
		expect(resolveTypeCompletions('Dim ', 4)).toEqual([]);
	});

	it('does not treat an identifier named like a keyword as As', () => {
		// "AsName" tokenizes as a single identifier, not the As keyword.
		expect(resolveTypeCompletions('Dim AsName', 10)).toEqual([]);
	});

	it('does not offer types inside a comment', () => {
		expect(resolveTypeCompletions("' Dim x As ", 11)).toEqual([]);
	});
});

describe('project-defined types', () => {
	const projectTypes: ProjectTypeName[] = [
		{ name: 'Customer', kind: 'class' },
		{ name: 'TPoint', kind: 'userType' },
		{ name: 'Color', kind: 'enum' },
	];

	it('includes user classes, types, and enums', () => {
		const result = names('Dim x As ', 'As ', { projectTypes });
		expect(result).toContain('Customer');
		expect(result).toContain('TPoint');
		expect(result).toContain('Color');
	});

	it('lists project types before built-ins', () => {
		const result = names('Dim x As ', 'As ', { projectTypes });
		expect(result.indexOf('Customer')).toBeLessThan(result.indexOf('Long'));
	});

	it('lets a user type shadow a built-in of the same name', () => {
		const result = resolveTypeCompletions('Dim x As ', endOf('Dim x As ', 'As '), {
			projectTypes: [{ name: 'Long', kind: 'class' }],
		});
		const longs = result.filter((t) => t.name.toLowerCase() === 'long');
		expect(longs).toHaveLength(1);
		expect(longs[0].kind).toBe('class');
	});

	it('keeps colliding project type names generic', () => {
		const result = resolveTypeCompletions('Dim x As ', endOf('Dim x As ', 'As '), {
			projectTypes: [
				{ name: 'Status', kind: 'class' },
				{ name: 'Status', kind: 'enum' },
			],
		});
		const status = result.find((t) => t.name === 'Status');
		expect(status?.kind).toBe('ambiguous');
		expect(status?.detail).toBe('Ambiguous project type');
	});

	it('keeps duplicate project type names generic even when their kind matches', () => {
		const result = resolveTypeCompletions('Dim x As ', endOf('Dim x As ', 'As '), {
			projectTypes: [
				{ name: 'Payload', kind: 'userType' },
				{ name: 'Payload', kind: 'userType' },
			],
		});
		const payload = result.find((t) => t.name === 'Payload');
		expect(payload?.kind).toBe('ambiguous');
		expect(payload?.detail).toBe('Ambiguous project type');
	});

	it('tags each candidate with an origin detail', () => {
		const result = resolveTypeCompletions('Dim x As ', endOf('Dim x As ', 'As '), {
			projectTypes,
		});
		const byName = new Map(result.map((t) => [t.name, t]));
		expect(byName.get('Long')?.detail).toBe('VBA type');
		expect(byName.get('IUnknown')?.detail).toBe('OLE Automation type');
		expect(byName.get('Worksheet')?.detail).toBe('Excel type');
		expect(byName.get('Customer')?.detail).toBe('Class');
		expect(byName.get('Color')?.detail).toBe('Enum');
	});

	it('tags host type candidates with the module host (issue #28)', () => {
		const result = resolveTypeCompletions('Dim x As ', endOf('Dim x As ', 'As '), {
			model: getWordObjectModel(),
		});
		const byName = new Map(result.map((t) => [t.name, t]));
		expect(byName.get('Document')?.detail).toBe('Word type');
		expect(byName.get('Long')?.detail).toBe('VBA type');
	});

	it('offers OLE Automation interfaces directly and through stdole', () => {
		const unqualified = resolveTypeCompletions('Dim unk As IUn', endOf('Dim unk As IUn', 'IUn'));
		expect(unqualified.map((item) => `${item.name}:${item.kind}:${item.moduleName}`)).toEqual([
			'IUnknown:external:stdole',
		]);

		const qualifier = resolveTypeCompletions('Dim unk As std', endOf('Dim unk As std', 'std'));
		expect(qualifier.map((item) => `${item.name}:${item.kind}:${item.detail}`)).toContain(
			'stdole:module:External type-library qualifier',
		);

		const qualified = resolveTypeCompletions('Dim unk As stdole.', endOf('Dim unk As stdole.', 'stdole.'));
		expect(qualified.map((item) => `${item.name}:${item.kind}:${item.moduleName}`)).toEqual([
			'IUnknown:external:stdole',
		]);
	});

	it('includes rendered documentation for documented project types', () => {
		const result = resolveTypeCompletions('Dim x As ', endOf('Dim x As ', 'As '), {
			projectTypes: [
				{
					name: 'Person',
					kind: 'class',
					doc: {
						summary: 'Represents a person.',
						remarks: 'Stored in the workbook domain model.',
						params: [],
						source: 'inline',
					},
				},
			],
		});
		const person = result.find((t) => t.name === 'Person');
		expect(person?.documentation).toContain('Represents a person.');
		expect(person?.documentation).toContain('Stored in the workbook domain model.');
	});

	it('offers module qualifiers and qualified project types in declaration type positions', () => {
		const projectTypes: ProjectTypeName[] = [
			{ name: 'TPoint', kind: 'userType', moduleName: 'Geometry' },
			{ name: 'Status', kind: 'enum', moduleName: 'Workflow' },
			{ name: 'Person', kind: 'class', moduleName: 'Person' },
		];

		const modules = resolveTypeCompletions('Dim x As Geo', endOf('Dim x As Geo', 'Geo'), {
			projectTypes,
		});
		expect(modules.find((item) => item.name === 'Geometry')).toMatchObject({
			kind: 'module',
			detail: 'Module qualifier',
		});

		const qualified = resolveTypeCompletions('Dim x As Geometry.', endOf('Dim x As Geometry.', 'Geometry.'), {
			projectTypes,
		});
		expect(qualified.map((item) => `${item.name}:${item.kind}:${item.moduleName}`)).toEqual([
			'TPoint:userType:Geometry',
		]);

		const filtered = names('Dim x As Geometry.TP', 'Geometry.TP', { projectTypes });
		expect(filtered).toEqual(['TPoint']);
	});

	it('resolves qualified project type names to the named module', () => {
		const result = resolveTypeCompletions('Dim x As Workflow.Status', endOf('Dim x As Workflow.Status', 'Status'), {
			projectTypes: [
				{ name: 'Status', kind: 'enum', moduleName: 'Workflow' },
				{ name: 'Status', kind: 'class', moduleName: 'Status' },
			],
		});

		expect(result.map((item) => `${item.name}:${item.kind}:${item.moduleName}`)).toEqual([
			'Status:enum:Workflow',
		]);
	});
});

describe('verified candidate set', () => {
	it('does not offer Decimal (not directly declarable in VBA)', () => {
		expect(names('Dim x As ', 'As ')).not.toContain('Decimal');
	});

	it('offers the core VBA primitive types', () => {
		const result = names('Dim x As ', 'As ');
		for (const t of [
			'Boolean',
			'Byte',
			'Currency',
			'Date',
			'Double',
			'Integer',
			'Long',
			'Object',
			'Single',
			'String',
			'Variant',
		]) {
			expect(result).toContain(t);
		}
	});
});

describe('TypeOf ... Is and Implements type positions (#1944)', () => {
	it('offers object types and library qualifiers after TypeOf <expr> Is, excluding scalars/enums/UDTs', () => {
		const ctx = {
			projectTypes: [
				{ name: 'Widget', kind: 'class' as const, moduleName: 'Widget' },
				{ name: 'Status', kind: 'enum' as const, moduleName: 'Mod1' },
				{ name: 'Point', kind: 'userType' as const, moduleName: 'Mod1' },
			],
		};
		const got = names('Sub T(ByVal ctrl As Object)\n    If TypeOf ctrl Is \nEnd Sub\n', 'Is ', ctx);
		expect(got).toContain('Range');
		expect(got).toContain('Object');
		expect(got).toContain('Widget');
		expect(got).toContain('Excel');
		expect(got).not.toContain('Long');
		expect(got).not.toContain('String');
		expect(got).not.toContain('Status');
		expect(got).not.toContain('Point');

		const deep = names(
			'Sub T(ByVal ctrl As Object)\n    If TypeOf ctrl.Parent.ActiveControl Is Ra\nEnd Sub\n',
			'Is Ra',
			ctx,
		);
		expect(deep).toContain('Range');

		const qualified = names(
			'Sub T(ByVal ctrl As Object)\n    If TypeOf ctrl Is Excel.Ra\nEnd Sub\n',
			'Excel.Ra',
			ctx,
		);
		expect(qualified).toContain('Range');
	});

	it('does not treat an ordinary object comparison Is as a type position', () => {
		expect(resolveTypeCompletions('Sub T()\n    If obj Is Ra\nEnd Sub\n', endOf('Sub T()\n    If obj Is Ra\nEnd Sub\n', 'Is Ra'))).toEqual([]);
	});

	it('offers classes, host interfaces, and library qualifiers after Implements', () => {
		const ctx = {
			projectTypes: [
				{ name: 'IRepository', kind: 'class' as const, moduleName: 'IRepository' },
				{ name: 'Status', kind: 'enum' as const, moduleName: 'Mod1' },
				{ name: 'Point', kind: 'userType' as const, moduleName: 'Mod1' },
			],
		};
		const got = names('Option Explicit\nImplements \n', 'Implements ', ctx);
		expect(got).toContain('IRepository');
		expect(got).toContain('Excel');
		expect(got).not.toContain('Long');
		expect(got).not.toContain('Status');
		expect(got).not.toContain('Point');
	});

	it('offers VBA.Collection, VBA.ErrObject, VBA enums, and the VBA qualifier in type positions', () => {
		const asTypes = resolveTypeCompletions('Dim x As ', endOf('Dim x As ', 'As '));
		const byName = new Map(asTypes.map((item) => [item.name, item]));
		expect(byName.get('Collection')).toMatchObject({ kind: 'host', detail: 'VBA type', moduleName: 'VBA' });
		expect(byName.get('ErrObject')).toMatchObject({ kind: 'host', detail: 'VBA type', moduleName: 'VBA' });
		expect(byName.get('VbMsgBoxResult')).toMatchObject({ kind: 'enum', detail: 'VBA enum', moduleName: 'VBA' });
		expect(byName.get('VBA')).toMatchObject({ kind: 'module', detail: 'Type-library qualifier', moduleName: 'VBA' });

		// PowerPoint also has a Collection type, but VBA precedes it in reference order.
		const pptCollection = resolveTypeCompletions('Dim c As Coll', endOf('Dim c As Coll', 'Coll'), {
			model: getPowerPointObjectModel(),
		}).find((item) => item.name === 'Collection');
		expect(pptCollection).toMatchObject({ kind: 'host', detail: 'VBA type', moduleName: 'VBA' });

		const vbaQualified = names('Dim x As VBA.', 'VBA.');
		expect(vbaQualified).toEqual(expect.arrayContaining(['Long', 'String', 'Collection', 'ErrObject', 'VbMsgBoxResult']));

		const newExpr = names('Sub T()\n    Set c = New Coll\nEnd Sub\n', 'New Coll');
		expect(newExpr).toContain('Collection');
		const newVba = names('Sub T()\n    Set c = New VBA.\nEnd Sub\n', 'New VBA.');
		expect(newVba).toEqual(['Collection']);
		expect(names('Sub T()\n    Set e = New ErrObj\nEnd Sub\n', 'New ErrObj')).not.toContain('ErrObject');

		const typeOfVba = names('Sub T(ByVal x As Object)\n    If TypeOf x Is VBA.\nEnd Sub\n', 'VBA.');
		expect(typeOfVba).toEqual(expect.arrayContaining(['Object', 'Collection', 'ErrObject']));
		expect(typeOfVba).not.toContain('VbMsgBoxResult');
	});

	it.each([
		['excel', getExcelObjectModel(), 'Excel', 'XlHAlign', 'Excel enum'],
		['word', getWordObjectModel(), 'Word', 'WdColor', 'Word enum'],
		['powerpoint', getPowerPointObjectModel(), 'PowerPoint', 'PpSlideLayout', 'PowerPoint enum'],
		['access', getAccessObjectModel(), 'Access', 'AcObjectType', 'Access enum'],
	] as const)('offers qualified host and Office enums in As declarations on %s and excludes them from New', (_host, model, lib, enumName, expectedDetail) => {
		const src = `Dim a As ${lib}.${enumName.slice(0, 4)}`;
		const items = resolveTypeCompletions(src, src.length, { model });
		expect(items.find((item) => item.name === enumName)).toMatchObject({
			kind: 'enum',
			detail: expectedDetail,
		});

		const officeSrc = 'Dim t As Office.MsoTri';
		const officeItems = resolveTypeCompletions(officeSrc, officeSrc.length, { model });
		expect(officeItems.find((item) => item.name === 'MsoTriState')).toMatchObject({
			kind: 'enum',
			detail: 'Office enum',
		});

		const newSrc = `Sub T()\n    Set a = New ${lib}.${enumName.slice(0, 4)}\nEnd Sub\n`;
		expect(names(newSrc, `${lib}.${enumName.slice(0, 4)}`, { model })).not.toContain(enumName);
	});
});
