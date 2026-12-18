import * as fs from 'node:fs';
import * as path from 'node:path';
import { describe, expect, it } from 'vitest';
import {
	deletePowerQueryFromBuffer,
	hasPowerQueryInBuffer,
	listPowerQueriesFromBuffer,
	managePowerQueryGroupInBuffer,
	readAllPowerQueriesFromBuffer,
	readPowerQueryFromBuffer,
	renamePowerQueryInBuffer,
	writePowerQueryToBuffer,
} from '../../src/vba/powerQuery/workbookPowerQuery';
import {
	createEmptyDataMashup,
	parseDataMashup,
	serializeDataMashup,
} from '../../src/vba/powerQuery/dataMashup';
import {
	buildLetFormula,
	extractAppliedSteps,
	extractQueryDependencies,
	formatMIdentifier,
	formatMString,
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

	it('preserves section metadata, extra member metadata fields, and handles [in]/[let], record keys, and lambda shadowing', () => {
		const rawSection = [
			'[ Description = "Workbook section" ]',
			'section Section1;',
			'',
			'[ Description = "Old", CustomFlag = true ]',
			'shared Q1 = let',
			'    Source = #table({"in", "let"}, {{1, 2}}),',
			'    Filtered = Table.SelectRows(Source, each [in] > 0 and [let] > 0)',
			'in',
			'    Filtered;',
		].join('\r\n');
		const parsed = parseSection1(rawSection);
		expect(parsed.sectionMetadataRaw).toBe('[ Description = "Workbook section" ]');
		expect(parsed.queries[0].description).toBe('Old');
		expect(parsed.queries[0].metadataRaw).toContain('CustomFlag = true');

		// Update description and re-serialize: both section metadata and CustomFlag survive
		parsed.queries[0].description = 'Updated';
		const roundTripped = serializeSection1(parsed.queries, parsed.sectionName, parsed.sectionMetadataRaw);
		expect(roundTripped).toContain('[ Description = "Workbook section" ]');
		expect(roundTripped).toContain('Description = "Updated"');
		expect(roundTripped).toContain('CustomFlag = true');

		// [in] and [let] inside brackets do not break extractAppliedSteps
		const steps = extractAppliedSteps(parsed.queries[0].formula);
		expect(steps.map((s) => s.name)).toEqual(['Source', 'Filtered']);

		// Record literal keys and lambda-shadowed params are not rewritten or treated as dependencies
		const expr = '[A = 1, Source = 2, Val = Source] & ((Source) => Source + 1)(Source)';
		const renamed = renameIdentifierInMExpression(expr, 'Source', 'Raw');
		expect(renamed).toBe('[A = 1, Source = 2, Val = Raw] & ((Source) => Source + 1)(Raw)');

		const deps = extractQueryDependencies(
			'let R = [A = 1, Other = 2], F = (Other) => Other + 1 in R',
			'Curr',
			['Curr', 'Other'],
		);
		expect(deps).toEqual([]);
	});

	it('preserves extra DataMashup StableEntries, reversed Entry attributes, and step-level metadata items', () => {
		const mashup = createEmptyDataMashup();
		const customXml = [
			'<?xml version="1.0" encoding="utf-8"?>',
			'<LocalPackageMetadataFile xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">',
			'<Items>',
			'<Item><ItemLocation><ItemType>AllFormulas</ItemType><ItemPath /></ItemLocation><StableEntries><Entry Value="sCustom" Type="HostHint" /></StableEntries></Item>',
			'<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>Section1/Q1</ItemPath></ItemLocation><StableEntries><Entry Value="l1" Type="FillEnabled" /><Entry Value="sMyTag" Type="CustomEntry" /></StableEntries></Item>',
			'<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>Section1/Q1/Source</ItemPath></ItemLocation><StableEntries><Entry Type="StepHint" Value="sKeepMe" /></StableEntries></Item>',
			'</Items>',
			'</LocalPackageMetadataFile>',
		].join('');
		mashup.queries = [{
			name: 'Q1',
			rawName: 'Q1',
			shared: true,
			formula: 'let\r\n    Source = 1\r\nin\r\n    Source',
			isParameter: false,
			isFunction: false,
		}];
		mashup.packageZip.write('Formulas/Section1.m', Buffer.from(serializeSection1(mashup.queries), 'utf8'));
		const metaXmlBytes = Buffer.from(customXml, 'utf8');
		const metaHeader = Buffer.alloc(8);
		metaHeader.writeUInt32LE(0, 0);
		metaHeader.writeUInt32LE(metaXmlBytes.length, 4);
		const pkgBytes = mashup.packageZip.toBytes();
		const u32 = (n: number): Buffer => { const b = Buffer.alloc(4); b.writeUInt32LE(n >>> 0, 0); return b; };
		const rawBin = Buffer.concat([
			u32(0),
			u32(pkgBytes.length),
			pkgBytes,
			u32(0),
			u32(metaHeader.length + metaXmlBytes.length),
			metaHeader,
			metaXmlBytes,
		]);

		const parsed = parseDataMashup(rawBin);
		expect(parsed.queryMetadata.get('Q1')?.fillEnabled).toBe(true);
		expect(parsed.allFormulasExtraEntries?.get('HostHint')).toBe('sCustom');
		expect(parsed.queryMetadata.get('Q1')?.extraEntries?.get('CustomEntry')).toBe('sMyTag');
		expect(parsed.preservedMetadataItems?.length).toBe(1);

		const reserialized = serializeDataMashup(parsed);
		const reparsed = parseDataMashup(reserialized);
		expect(reparsed.allFormulasExtraEntries?.get('HostHint')).toBe('sCustom');
		expect(reparsed.queryMetadata.get('Q1')?.extraEntries?.get('CustomEntry')).toBe('sMyTag');
		expect(reparsed.preservedMetadataItems?.some((item) => item.xml.includes('StepHint'))).toBe(true);
	});

	it('reads all formulas in one pass, safely escapes metadata descriptions, and renames identifiers in record comparisons', () => {
		const buf = fs.readFileSync(path.join(FIXTURES, 'PqFixture.xlsx'));
		const batch = readAllPowerQueriesFromBuffer(buf);
		expect(batch.hasDataMashup).toBe(true);
		expect(batch.queries.length).toBeGreaterThan(0);
		for (const q of batch.queries) {
			expect(typeof batch.formulas[q.name]).toBe('string');
			expect(batch.formulas[q.name].length).toBeGreaterThan(0);
		}

		// P1 #8: formatMString escapes `#(` and control chars; `$1` / `$&` in description updates do not corrupt metadata
		expect(formatMString('Line1\nLine2 #(1)\t"q"')).toBe('"Line1#(lf)Line2 #(#)(1)#(tab)""q"""');
		const firstQuery = batch.queries[0].name;
		const withDesc1 = writePowerQueryToBuffer(buf, firstQuery, batch.formulas[firstQuery], {
			description: 'Initial desc',
		});
		const withDesc2 = writePowerQueryToBuffer(withDesc1, firstQuery, batch.formulas[firstQuery], {
			description: 'Revenue ($1M) & $& #(1)\nLine2',
		});
		const detail = readPowerQueryFromBuffer(withDesc2, firstQuery);
		expect(detail.description).toContain('Revenue ($1M)');
		expect(detail.description).toContain('$&');

		// P1 #7: renameIdentifierInMExpression rewrites value refs on left of `=` inside `[...]` records
		const expr = '[Flag = if Source = null then 0 else 1, Source = 42]';
		const renamed = renameIdentifierInMExpression(expr, 'Source', 'RawData');
		expect(renamed).toBe('[Flag = if RawData = null then 0 else 1, Source = 42]');
	});

	it('preserves nested Power Query subgroups (ParentId and extra fields) across writeback, rename, and group deletion', () => {
		const buf = fs.readFileSync(path.join(FIXTURES, 'PqFixture.xlsx'));
		const parentRes = managePowerQueryGroupInBuffer(buf, 'upsert', { name: 'Analytics', description: 'Top level' });
		const parentId = parentRes.groups[0].id;
		const childRes = managePowerQueryGroupInBuffer(parentRes.buffer, 'upsert', {
			name: 'Monthly',
			description: 'Nested subgroup',
			parentId,
		});
		const childId = childRes.groups.find((g) => g.name === 'Monthly')?.id;
		expect(childId).toBeTruthy();

		// Write a query into the nested subgroup, then edit its formula without passing groupId.
		const withQuery = writePowerQueryToBuffer(
			childRes.buffer,
			'MonthlyRollup',
			'let\r\n    Source = 1\r\nin\r\n    Source',
			{ groupId: childId },
		);
		const afterEdit = writePowerQueryToBuffer(
			withQuery,
			'MonthlyRollup',
			'let\r\n    Source = 2\r\nin\r\n    Source',
		);
		const batch1 = readAllPowerQueriesFromBuffer(afterEdit);
		expect(batch1.groups.find((g) => g.id === childId)?.parentId).toBe(parentId);
		expect(batch1.queries.find((q) => q.name === 'MonthlyRollup')?.groupId).toBe(childId);

		// Renaming the child group preserves its parentId.
		const afterRename = managePowerQueryGroupInBuffer(afterEdit, 'upsert', {
			id: childId,
			name: 'MonthlyReports',
		});
		expect(afterRename.groups.find((g) => g.id === childId)?.parentId).toBe(parentId);

		// Deleting the parent group promotes the child subgroup to top-level rather than orphaning it.
		const afterDeleteParent = managePowerQueryGroupInBuffer(afterRename.buffer, 'delete', { id: parentId });
		expect(afterDeleteParent.groups.find((g) => g.id === parentId)).toBeUndefined();
		expect(afterDeleteParent.groups.find((g) => g.id === childId)?.parentId).toBeUndefined();
		expect(readAllPowerQueriesFromBuffer(afterDeleteParent.buffer).queries.find((q) => q.name === 'MonthlyRollup')?.groupId).toBe(childId);
	});
});
