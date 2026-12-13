import * as fs from 'node:fs';
import * as path from 'node:path';
import { describe, expect, it } from 'vitest';
import {
	deletePowerQueryFromBuffer,
	hasPowerQueryInBuffer,
	listPowerQueriesFromBuffer,
	managePowerQueryGroupInBuffer,
	readPowerQueryFromBuffer,
	renamePowerQueryInBuffer,
	writePowerQueryToBuffer,
} from '../../src/vba/powerQuery/workbookPowerQuery';
import {
	buildLetFormula,
	extractAppliedSteps,
	extractQueryDependencies,
	formatMIdentifier,
	parseSection1,
	renameIdentifierInMExpression,
	serializeSection1,
	unquoteMIdentifier,
} from '../../src/vba/powerQuery/sectionParser';

const FIXTURES = path.resolve(__dirname, '../fixtures/binaries');

describe('Power Query binary DataMashup engine', () => {
	it.each(['PqFixture.xlsx', 'PqFixture.xlsm'])('reads real Excel-authored %s queries, steps, and dependencies', (file) => {
		const buf = fs.readFileSync(path.join(FIXTURES, file));
		expect(hasPowerQueryInBuffer(buf)).toBe(true);

		const listing = listPowerQueriesFromBuffer(buf);
		expect(listing.hasDataMashup).toBe(true);
		expect(listing.queries.map((q) => q.name)).toEqual(['SalesData', 'DoubledSales']);
		expect(listing.queries[0].description).toBe('Sample sales table');
		expect(listing.queries[0].stepCount).toBe(2);
		expect(listing.queries[1].dependencies).toEqual(['SalesData']);

		const detail = readPowerQueryFromBuffer(buf, 'SalesData');
		expect(detail.steps.map((s) => s.name)).toEqual(['Source', 'Filtered']);
		expect(detail.steps[0].category).toBe('source');
		expect(detail.steps[1].category).toBe('filter');
		expect(detail.steps[1].isResult).toBe(true);
	});

	it('creates, updates, renames (with downstream references), groups, and deletes queries cleanly', () => {
		const base = fs.readFileSync(path.join(FIXTURES, 'PqFixture.xlsx'));

		// Create a query with spaces in its name (requires #"..." quoting)
		const withNew = writePowerQueryToBuffer(
			base,
			'Sales Summary',
			'let\r\n    Source = SalesData,\r\n    Grouped = Table.Group(Source, {"Name"}, {{"Total", each List.Sum([Amount]), Int64.Type}})\r\nin\r\n    Grouped',
			{ description: 'Grouped totals', isPrivate: true },
		);
		const created = readPowerQueryFromBuffer(withNew, 'Sales Summary');
		expect(created.name).toBe('Sales Summary');
		expect(created.description).toBe('Grouped totals');
		expect(created.isPrivate).toBe(true);
		expect(created.dependencies).toEqual(['SalesData']);
		expect(created.steps.map((s) => s.category)).toEqual(['source', 'group']);

		// Rename SalesData -> RawSales and confirm dependent queries update references
		const renamed = renamePowerQueryInBuffer(withNew, 'SalesData', 'Raw Sales', true);
		const doubled = readPowerQueryFromBuffer(renamed, 'DoubledSales');
		expect(doubled.formula).toContain('#"Raw Sales"');
		expect(doubled.dependencies).toEqual(['Raw Sales']);

		// Create a group and assign a query to it
		const grouped = managePowerQueryGroupInBuffer(renamed, 'upsert', { name: 'Staging', description: 'Raw inputs' });
		expect(grouped.groups).toHaveLength(1);
		const groupId = grouped.groups[0].id;
		const assigned = writePowerQueryToBuffer(grouped.buffer, 'Raw Sales', readPowerQueryFromBuffer(grouped.buffer, 'Raw Sales').formula, { groupId });
		const listing = listPowerQueriesFromBuffer(assigned);
		expect(listing.groups[0].name).toBe('Staging');
		expect(listing.queries.find((q) => q.name === 'Raw Sales')?.groupId).toBe(groupId);

		// Delete a query
		const deleted = deletePowerQueryFromBuffer(assigned, 'Sales Summary');
		expect(listPowerQueriesFromBuffer(deleted).queries.map((q) => q.name)).toEqual(['Raw Sales', 'DoubledSales']);
	});

	it('bootstraps a brand-new DataMashup part into a workbook that has none', () => {
		const plain = fs.readFileSync(path.join(FIXTURES, 'SheetsFixture.xlsm'));
		expect(hasPowerQueryInBuffer(plain)).toBe(false);

		const withPq = writePowerQueryToBuffer(
			plain,
			'FirstQuery',
			'let\r\n    Source = Excel.CurrentWorkbook()\r\nin\r\n    Source',
			{ description: 'Bootstrapped' },
		);
		expect(hasPowerQueryInBuffer(withPq)).toBe(true);
		const listing = listPowerQueriesFromBuffer(withPq);
		expect(listing.queries.map((q) => q.name)).toEqual(['FirstQuery']);
		expect(readPowerQueryFromBuffer(withPq, 'FirstQuery').description).toBe('Bootstrapped');
	});

	it('handles Section1 quoted identifiers, step building, and safe identifier renaming', () => {
		expect(formatMIdentifier('SalesData')).toBe('SalesData');
		expect(formatMIdentifier('Sales Data')).toBe('#"Sales Data"');
		expect(formatMIdentifier('let')).toBe('#"let"');
		expect(unquoteMIdentifier('#"Sales ""Q1"""')).toBe('Sales "Q1"');

		const formula = buildLetFormula([
			{ name: 'Source', expression: 'Excel.CurrentWorkbook()' },
			{ name: 'Filtered Rows', expression: 'Table.SelectRows(Source, each [Name] <> "Source")' },
		]);
		const steps = extractAppliedSteps(formula);
		expect(steps.map((s) => s.name)).toEqual(['Source', 'Filtered Rows']);
		expect(steps[1].isResult).toBe(true);

		// Renaming `Source` must not touch string literal `"Source"` or `[Source]` field access
		const renamedExpr = renameIdentifierInMExpression(
			'Table.SelectRows(Source, each [Source] <> "Source" and Source <> null)',
			'Source',
			'Raw Input',
		);
		expect(renamedExpr).toBe('Table.SelectRows(#"Raw Input", each [Source] <> "Source" and #"Raw Input" <> null)');

		const sectionText = serializeSection1([
			{ name: 'Q1', rawName: 'Q1', shared: true, formula, description: 'Test "desc"', isParameter: false, isFunction: false },
		]);
		const parsed = parseSection1(sectionText);
		expect(parsed.queries[0].name).toBe('Q1');
		expect(parsed.queries[0].description).toBe('Test "desc"');
		expect(extractQueryDependencies('let A = Q1, B = Q2 in B', 'Q3', ['Q1', 'Q2', 'Q3'])).toEqual(['Q1', 'Q2']);
	});
});
