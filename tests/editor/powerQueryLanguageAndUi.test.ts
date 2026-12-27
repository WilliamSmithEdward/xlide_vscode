import * as fs from 'node:fs';
import * as path from 'node:path';
import { describe, expect, it, vi } from 'vitest';

vi.mock('vscode', () => ({
	Uri: {
		from: (parts: { scheme: string; path: string }) => ({
			scheme: parts.scheme,
			path: parts.path,
			toString: () => `${parts.scheme}:${parts.path}`,
		}),
	},
	EventEmitter: class {
		event = () => ({ dispose() {} });
		fire() {}
		dispose() {}
	},
	Disposable: class {
		constructor(public readonly dispose: () => void = () => undefined) {}
	},
	FileType: { File: 1 },
	FileSystemError: {
		FileNotFound: (u: unknown) => new Error(`FileNotFound: ${String(u)}`),
		NoPermissions: (m: string) => new Error(m),
		Unavailable: (m: string) => new Error(m),
	},
}));

import {
	M_STDLIB_BY_NAME,
	M_STDLIB_BY_NAMESPACE,
	M_STDLIB_ENTRIES,
} from '../../src/powerQuery/mStdLib';
import {
	analyzeMFormula,
	analyzePowerQueryGraph,
	computeMFoldingRanges,
	findMIdentifierOccurrences,
	formatMFormula,
	inferKnownColumns,
	resolveMCallAtOffset,
	tryExtractLiteralTablePreview,
} from '../../src/powerQuery/mLanguage';
import { decodePowerQueryUri, encodePowerQueryUri, XlidePowerQueryFileSystemProvider } from '../../src/powerQuery/pqFileSystem';
import {
	buildDatabaseQueryFormula,
	escapeMStringLiteral,
	formatMFieldRef,
	formatMFilterValue,
	insertStepAfter,
	swapAdjacentSteps,
} from '../../src/powerQuery/pqEditorWebview';
import {
	buildExcelPowerQueryPreviewScript,
	buildExcelPreviewWorkerScript,
	computeColumnProfiles,
	formatExcelComPreviewError,
	sliceFormulaToStep,
	wrapFormulaForTablePreview,
} from '../../src/powerQuery/pqLivePreview';
import { containerContextValue } from '../../src/macroContainerUi';
import { READ_ONLY_AGENT_TOOLS } from '../../src/agentMcpServer';

describe('Power Query M language intelligence & Excel surface', () => {
	it('covers the core Excel Power Query standard library namespaces', () => {
		expect(M_STDLIB_ENTRIES.length).toBeGreaterThan(250);
		for (const expected of [
			'Excel.CurrentWorkbook',
			'Excel.Workbook',
			'Table.SelectRows',
			'Table.NestedJoin',
			'Table.TransformColumnTypes',
			'List.Transform',
			'Record.FieldOrDefault',
			'Text.Combine',
			'Number.Round',
			'Date.AddMonths',
			'Csv.Document',
			'Json.Document',
			'Web.Contents',
			'Sql.Database',
			'JoinKind.LeftOuter',
			'Order.Descending',
			'Int64.Type',
			'#table',
		]) {
			expect(M_STDLIB_BY_NAME.has(expected), `missing ${expected}`).toBe(true);
		}
		expect(M_STDLIB_BY_NAMESPACE.get('Table')?.length).toBeGreaterThan(70);
	});

	it('reports accurate diagnostics for syntax errors, unknown stdlib members, argument counts, and unused steps', () => {
		const valid = [
			'let',
			'    Source = #table({"Name", "Amount"}, {{"A", 10}}),',
			'    Filtered = Table.SelectRows(Source, each [Amount] > 5)',
			'in',
			'    Filtered',
		].join('\n');
		expect(analyzeMFormula(valid)).toEqual([]);

		// Unknown member on known namespace with suggestion
		const typoDiags = analyzeMFormula('let S = Table.SelectRow(Source, each true) in S');
		expect(typoDiags.some((d) => d.code === 'pq-unknown-stdlib-member' && d.message.includes('Table.SelectRows'))).toBe(true);

		// Wrong argument count
		const arityDiags = analyzeMFormula('let S = Table.SelectRows(Source) in S');
		expect(arityDiags.some((d) => d.code === 'pq-argument-count')).toBe(true);

		// Trailing comma before `in`
		const commaDiags = analyzeMFormula('let\n    Source = 1,\nin\n    Source');
		expect(commaDiags.some((d) => d.code === 'pq-trailing-comma')).toBe(true);

		// Duplicate step & unused intermediate step
		const dupDiags = analyzeMFormula('let\n    A = 1,\n    B = 2,\n    A = 3\nin\n    A');
		expect(dupDiags.some((d) => d.code === 'pq-duplicate-step')).toBe(true);
		expect(dupDiags.some((d) => d.code === 'pq-unused-step' && d.message.includes('B'))).toBe(true);

		// Unclosed string and `let` without `in`
		const unclosed = analyzeMFormula('let\n    S = "oops');
		expect(unclosed.some((d) => d.code === 'pq-unterminated')).toBe(true);
		expect(unclosed.some((d) => d.code === 'pq-unclosed-let')).toBe(true);
	});

	it('resolves active call signature parameter index, inferred columns, formatting, and literal table preview', () => {
		const callText = 'Table.TransformColumns(Source, {{"Amount", each _ * 2}}, ';
		const ctx = resolveMCallAtOffset(callText, callText.length);
		expect(ctx?.calleeName).toBe('Table.TransformColumns');
		expect(ctx?.activeParameter).toBe(2);

		const formula = [
			'let',
			'    Source = #table({"Region", "Sales"}, {{"North", 100}, {"South", 250}}),',
			'    Added = Table.AddColumn(Source, "Tax", each [Sales] * 0.1)',
			'in',
			'    Added',
		].join('\n');
		expect(inferKnownColumns(formula)).toEqual(['Region', 'Sales', 'Tax']);
		expect(findMIdentifierOccurrences(formula, 'Source')).toHaveLength(2);

		const preview = tryExtractLiteralTablePreview(formula);
		expect(preview).toEqual({
			columns: ['Region', 'Sales'],
			rows: [['North', '100'], ['South', '250']],
		});

		const formatted = formatMFormula('let Source = 1, Next = Source + 1 in Next');
		expect(formatted).toContain('let\r\n    Source = 1,\r\n    Next = Source + 1\r\nin\r\n    Next');
	});

	it('round-trips xlide-pq URIs and builds safe read-only Excel COM preview scripts', () => {
		const uri = encodePowerQueryUri('C:\\Work\\Sales Report.xlsx', 'Q1 Revenue & Margin');
		const decoded = decodePowerQueryUri(uri);
		expect(decoded).toEqual({
			projectPath: 'C:\\Work\\Sales Report.xlsx',
			queryName: 'Q1 Revenue & Margin',
		});

		const script = buildExcelPowerQueryPreviewScript('C:\\Work\\Book.xlsx', 'SalesData', 50);
		expect(script).toContain('[System.IO.File]::Copy($targetPath, $shadowPath, $true)');
		expect(script).toContain('$wb = $excel.Workbooks.Open($shadowPath, 0, $true)');
		expect(script).not.toContain('$excel.Workbooks.Open($targetPath');
		expect(script).toContain('Remove-Item -LiteralPath $shadowPath');
		expect(script).toContain('Microsoft.Mashup.OleDb.1');
		expect(script).toContain('$wb.Close($false)');

		const workerScript = buildExcelPreviewWorkerScript();
		expect(workerScript).toContain('[System.IO.File]::Copy($targetPath, $shadowPath, $true)');
		expect(workerScript).toContain('$wb = $excel.Workbooks.Open($shadowPath, 0, $true)');
		expect(workerScript).not.toContain('$excel.Workbooks.Open($targetPath');
		expect(workerScript).toContain('Remove-Item -LiteralPath $shadowPath');
	});

	it('registers Power Query language, grammar, commands, and MCP tools in package.json', () => {
		const pkg = JSON.parse(fs.readFileSync(path.resolve(__dirname, '../../package.json'), 'utf8'));
		expect(pkg.contributes.languages.some((l: { id: string }) => l.id === 'powerquery')).toBe(true);
		expect(pkg.contributes.grammars.some((g: { scopeName: string }) => g.scopeName === 'source.powerquery')).toBe(true);
		for (const tool of ['xlide_listQueries', 'xlide_readQuery', 'xlide_writeQuery', 'xlide_renameQuery', 'xlide_deleteQuery', 'xlide_previewQuery']) {
			expect(pkg.contributes.languageModelTools.some((t: { name: string }) => t.name === tool)).toBe(true);
		}
		expect(READ_ONLY_AGENT_TOOLS.has('xlide_listQueries')).toBe(true);
		expect(READ_ONLY_AGENT_TOOLS.has('xlide_readQuery')).toBe(true);
		expect(READ_ONLY_AGENT_TOOLS.has('xlide_previewQuery')).toBe(true);
		expect(READ_ONLY_AGENT_TOOLS.has('xlide_writeQuery')).toBe(false);
	});

	it('handles [in]/[let] fields, nested let inside calls and in-clauses, record keys, comments, and complex #table cells', () => {
		// [in] and [let] inside brackets + nested let inside Table.AddColumn must produce 0 diagnostics
		const complex = [
			'// Leading comment',
			'let',
			'    // Step comment',
			'    Source = #table({"in", "let"}, {{1, 2}}),',
			'    Added = Table.AddColumn(Source, "T", each let a = [in], b = [let] in a + b)',
			'in',
			'    let x = Added in x',
		].join('\n');
		expect(analyzeMFormula(complex)).toEqual([]);

		// SignatureHelp activeParameter inside nested `let a = 1, b = 2 in ...` stays at parameter 2
		const nestedCall = 'Table.AddColumn(Source, "T", each let a = 1, b = 2 in a + ';
		const callCtx = resolveMCallAtOffset(nestedCall, nestedCall.length);
		expect(callCtx?.calleeName).toBe('Table.AddColumn');
		expect(callCtx?.activeParameter).toBe(2);

		// findMIdentifierOccurrences skips record literal keys and lambda-shadowed parameters
		const occs = findMIdentifierOccurrences(
			'let Source = 1, R = [A = 1, Source = 2, V = Source], F = (Source) => Source + 1 in R',
			'Source',
		);
		expect(occs).toHaveLength(2); // step declaration + `V = Source`

		// Literal #table preview preserves commas, braces, and escaped quotes inside string cells
		const litPreview = tryExtractLiteralTablePreview(
			'#table({"Name", "Meta", "Note"}, {{"Smith, John", "{a, b}", "He said ""hi"""}, {"Jane", "ok", 42}})',
		);
		expect(litPreview).toEqual({
			columns: ['Name', 'Meta', 'Note'],
			rows: [
				['Smith, John', '{a, b}', 'He said "hi"'],
				['Jane', 'ok', '42'],
			],
		});

		// formatMFormula preserves comments and nested let in the `in` clause
		const formatted = formatMFormula(complex);
		expect(formatted).toContain('// Leading comment');
		expect(formatted).toContain('// Step comment');
		expect(formatted).toContain('in\r\n    let x = Added in x');
	});

	it('escapes special characters in Excel COM preview scripts, distinguishes xlsx contextValue, and caches PQ FS reads', async () => {
		const script = buildExcelPowerQueryPreviewScript('C:\\Work\\Book.xlsx', 'Q1] "Sales"', 25);
		expect(script).toContain('$oledbLoc = $found.Name -replace \'"\', \'""\'');
		expect(script).toContain('$sqlIdent = $found.Name -replace \']\', \']]\'');
		expect(containerContextValue('C:\\Work\\Book.xlsx')).toBe('xlsx');
		expect(containerContextValue('C:\\Work\\Book.xlsm')).toBe('xlsm');

		let readCalls = 0;
		const fakeBridge = {
			call: async () => {
				readCalls++;
				return { formula: 'let Source = 1 in Source' };
			},
		};
		const provider = new XlidePowerQueryFileSystemProvider(fakeBridge as never);
		const uri = encodePowerQueryUri('C:\\Work\\Book.xlsx', 'SalesData');
		const st1 = await provider.stat(uri);
		const st2 = await provider.stat(uri);
		const bytes = await provider.readFile(uri);
		expect(st1.mtime).toBe(st2.mtime);
		expect(Buffer.from(bytes).toString('utf8')).toBe('let Source = 1 in Source');
		expect(readCalls).toBe(1);
		provider.dispose();
	});

	it('slices formulas to intermediate steps, wraps non-table expressions, computes column profiles, and formats COM errors', () => {
		const multiStep = [
			'let',
			'    Source = #table({"Name", "Amount"}, {{"A", 10}, {"B", 20}}),',
			'    Filtered = Table.SelectRows(Source, each [Amount] > 15),',
			'    Sorted = Table.Sort(Filtered, {{"Amount", Order.Descending}})',
			'in',
			'    Sorted',
		].join('\r\n');
		const sliced = sliceFormulaToStep(multiStep, 'Filtered');
		expect(sliced).toContain('Source = #table');
		expect(sliced).toContain('Filtered = Table.SelectRows');
		expect(sliced).not.toContain('Sorted =');
		expect(sliced.trim().endsWith('in\r\n    Filtered')).toBe(true);

		const wrapped = wrapFormulaForTablePreview('42');
		expect(wrapped).toContain('Value.Is(__xlide_res, type table)');
		expect(wrapped).toContain('Table.FromList');
		expect(wrapped).toContain('Record.ToTable');

		const profiles = computeColumnProfiles(
			['Amount', 'Active', 'When', 'Note'],
			[
				['10', 'true', '2026-01-01', 'alpha'],
				['25', 'false', '2026-02-01', ''],
				['#DIV/0!', 'true', '2026-01-01', 'beta'],
			],
		);
		expect(profiles[0]).toMatchObject({ inferredType: 'number', nonNullCount: 2, errorCount: 1, min: '10', max: '25' });
		expect(profiles[1]).toMatchObject({ inferredType: 'logical', nonNullCount: 3, distinctCount: 2 });
		expect(profiles[2]).toMatchObject({ inferredType: 'date', nonNullCount: 3, distinctCount: 2 });
		expect(profiles[3]).toMatchObject({ inferredType: 'text', nonNullCount: 2, emptyCount: 1 });

		expect(formatExcelComPreviewError('Formula.Firewall: Query references other queries')).toContain('Privacy Levels');
		expect(formatExcelComPreviewError('80040154 Class not registered')).toContain('Microsoft Excel desktop');
		expect(buildExcelPreviewWorkerScript()).toContain('XLIDE_PQ_WORKER_READY');
		expect(buildExcelPowerQueryPreviewScript('C:\\Work\\Book.xlsx', 'Q1', 50, '42')).toContain('$overrideFormula = \'42\'');
	});

	it('reports static analysis diagnostics for empty let, step cycles, duplicate keys/columns, folding, O(N^2) counts, dynamic URLs, and query graph cycles', () => {
		expect(analyzeMFormula('let in 1').some((d) => d.code === 'pq-empty-let')).toBe(true);
		expect(analyzeMFormula('let A = B + 1, B = A + 1 in A').some((d) => d.code === 'pq-cyclic-step')).toBe(true);
		expect(analyzeMFormula('let A = A + 1 in A').some((d) => d.code === 'pq-cyclic-step')).toBe(true);
		// Explicit `@Fact` recursion is valid M and must NOT trigger pq-cyclic-step
		expect(analyzeMFormula('let Fact = (n) => if n <= 1 then 1 else n * @Fact(n - 1) in Fact').some((d) => d.code === 'pq-cyclic-step')).toBe(false);

		expect(analyzeMFormula('[A = 1, A = 2]').some((d) => d.code === 'pq-duplicate-record-key')).toBe(true);
		expect(analyzeMFormula('#table({"X", "X"}, {{1, 2}})').some((d) => d.code === 'pq-duplicate-table-column')).toBe(true);
		expect(analyzeMFormula('Table.RenameColumns(S, {{"A", "Z"}, {"B", "Z"}})').some((d) => d.code === 'pq-duplicate-table-column')).toBe(true);
		expect(analyzeMFormula('let X = 10 / 0 in X').some((d) => d.code === 'pq-division-by-zero')).toBe(true);

		const earlyBuf = [
			'let',
			'    Source = Excel.CurrentWorkbook(),',
			'    Buf = Table.Buffer(Source),',
			'    Filtered = Table.SelectRows(Buf, each [Name] <> null)',
			'in',
			'    Filtered',
		].join('\n');
		expect(analyzeMFormula(earlyBuf).some((d) => d.code === 'pq-table-buffer-early')).toBe(true);

		expect(analyzeMFormula('Table.AddColumn(S, "N", each Table.RowCount(S))').some((d) => d.code === 'pq-count-in-each')).toBe(true);
		expect(analyzeMFormula('Web.Contents("https://api.example.com/" & id)').some((d) => d.code === 'pq-web-contents-dynamic-url')).toBe(true);
		expect(analyzeMFormula('File.Contents("C:\\Users\\Alice\\Desktop\\data.csv")').some((d) => d.code === 'pq-hardcoded-local-path')).toBe(true);

		const cycles = analyzePowerQueryGraph([
			{ name: 'QueryA', dependencies: ['QueryB'] },
			{ name: 'QueryB', dependencies: ['QueryA'] },
			{ name: 'QueryC', dependencies: ['QueryA'] },
		]);
		expect(cycles.length).toBeGreaterThanOrEqual(1);
		expect(cycles[0].message).toContain('Cyclic query dependency');
		expect(analyzePowerQueryGraph([
			{ name: 'Raw', dependencies: [] },
			{ name: 'Clean', dependencies: ['Raw'] },
		])).toEqual([]);
	});

	it('avoids analyzer false positives on Table.Group RowCount(_), unrelated Table.Buffer, nested let in records, case-sensitive columns, and record value comparisons', () => {
		// Table.Group with `each Table.RowCount(_)` and `each List.Count([Items])` are idiomatic, NOT O(N^2)
		expect(analyzeMFormula('Table.Group(S, {"K"}, {{"N", each Table.RowCount(_), Int64.Type}})').some((d) => d.code === 'pq-count-in-each')).toBe(false);
		expect(analyzeMFormula('Table.AddColumn(S, "Len", each List.Count([Items]))').some((d) => d.code === 'pq-count-in-each')).toBe(false);

		// Table.Buffer on an unrelated lookup table must NOT warn when filtering a different table
		const unrelatedBuf = [
			'let',
			'    Lookup = Table.Buffer(OtherTable),',
			'    Facts = Excel.CurrentWorkbook(),',
			'    Filtered = Table.SelectRows(Facts, each [Name] <> null),',
			'    Joined = Table.NestedJoin(Filtered, {"K"}, Lookup, {"K"}, "L")',
			'in',
			'    Joined',
		].join('\n');
		expect(analyzeMFormula(unrelatedBuf).some((d) => d.code === 'pq-table-buffer-early')).toBe(false);

		// Standard deduplication idiom: Table.Buffer(Table.Sort(...)) followed by Table.Distinct
		const dedupIdiom = [
			'let',
			'    Source = Excel.CurrentWorkbook(),',
			'    Sorted = Table.Buffer(Table.Sort(Source, {{"Name", Order.Ascending}})),',
			'    Dedup = Table.Distinct(Sorted, {"Name"})',
			'in',
			'    Dedup',
		].join('\n');
		expect(analyzeMFormula(dedupIdiom).some((d) => d.code === 'pq-table-buffer-early')).toBe(false);

		// Nested `let` inside record literal must NOT trigger pq-duplicate-record-key
		expect(analyzeMFormula('[A = let X = 1, A = 2 in X + A]').some((d) => d.code === 'pq-duplicate-record-key')).toBe(false);

		// M table columns are case-sensitive (`id` vs `ID` is valid); Table.RenameColumns ignores 1st arg
		expect(analyzeMFormula('#table({"id", "ID"}, {{1, 2}})').some((d) => d.code === 'pq-duplicate-table-column')).toBe(false);
		expect(analyzeMFormula('Table.RenameColumns(#table({"A", "B"}, {}), {{"A", "B"}})').some((d) => d.code === 'pq-duplicate-table-column')).toBe(false);

		// Parenthesized dynamic URL in Web.Contents is caught
		expect(analyzeMFormula('Web.Contents(("https://api.example.com/" & id))').some((d) => d.code === 'pq-web-contents-dynamic-url')).toBe(true);

		// `[Flag = if Source = null then 0 else 1]` keeps `Source` as a real reference (not unused)
		const recValCmp = 'let\n    Source = 1,\n    Out = [Flag = if Source = null then 0 else 1]\nin\n    Out';
		expect(analyzeMFormula(recValCmp).some((d) => d.code === 'pq-unused-step')).toBe(false);
	});

	it('formats M field refs, filter values, string escapes, step swaps, intermediate step inserts, and UNC PQ URIs safely', () => {
		expect(formatMFieldRef('Amount')).toBe('[Amount]');
		expect(formatMFieldRef('Price ($)')).toBe('[#"Price ($)"]');
		expect(formatMFieldRef('Rate [%]')).toBe('[#"Rate [%]"]');

		expect(formatMFilterValue('00123')).toBe('"00123"');
		expect(formatMFilterValue(' 42 ')).toBe('" 42 "');
		expect(formatMFilterValue('12.')).toBe('"12."');
		expect(formatMFilterValue('.5')).toBe('".5"');
		expect(formatMFilterValue('42', 'text')).toBe('"42"');
		expect(formatMFilterValue('42', 'number')).toBe('42');
		expect(formatMFilterValue('true', 'logical')).toBe('true');
		expect(escapeMStringLiteral('Item #(1)\n"ok"')).toBe('"Item #(#)(1)#(lf)""ok"""');

		// swapAdjacentSteps rewires the pipeline cleanly
		const steps = [
			{ name: 'Source', expression: '#table({"A"}, {{1}})' },
			{ name: 'Filtered', expression: 'Table.SelectRows(Source, each [A] > 0)' },
			{ name: 'Sorted', expression: 'Table.Sort(Filtered, {{"A", Order.Ascending}})' },
			{ name: 'Final', expression: 'Table.FirstN(Sorted, 5)' },
		];
		swapAdjacentSteps(steps, 1);
		expect(steps.map((s) => s.name)).toEqual(['Source', 'Sorted', 'Filtered', 'Final']);
		expect(steps[1].expression).toContain('Table.Sort(Source,');
		expect(steps[2].expression).toContain('Table.SelectRows(Sorted,');
		expect(steps[3].expression).toContain('Table.FirstN(Filtered,');

		// insertStepAfter splices at intermediate index and rewires downstream
		const insertedAt = insertStepAfter(steps, 1, { name: 'Added', expression: 'Table.AddColumn(Sorted, "X", each 1)' });
		expect(insertedAt).toBe(2);
		expect(steps.map((s) => s.name)).toEqual(['Source', 'Sorted', 'Added', 'Filtered', 'Final']);
		expect(steps[3].expression).toContain('Table.SelectRows(Added,');

		// sliceFormulaToStep slices even when last step is not the `in` result
		const nonResultLast = 'let\r\n    A = 1,\r\n    B = A + 1\r\nin\r\n    A';
		expect(sliceFormulaToStep(nonResultLast, 'B').trim().endsWith('in\r\n    B')).toBe(true);

		// UNC path round-trip in xlide-pq URI
		const uncUri = encodePowerQueryUri('\\\\fileserver\\share\\Book.xlsx', 'Sales');
		expect(decodePowerQueryUri(uncUri)).toEqual({
			projectPath: '\\\\fileserver\\share\\Book.xlsx',
			queryName: 'Sales',
		});
	});

	it('uses "Query Excel" button label and widened CSP-safe Query Settings layout', async () => {
		const fs = await import('fs');
		const path = await import('path');
		const root = path.resolve(__dirname, '..', '..');
		const html = fs.readFileSync(path.join(root, 'assets', 'webview', 'pqEditor.html'), 'utf8');
		const css = fs.readFileSync(path.join(root, 'assets', 'webview', 'xlide.starfall.css'), 'utf8');
		const js = fs.readFileSync(path.join(root, 'assets', 'webview', 'pqEditor.js'), 'utf8');
		expect(html).toContain('>Query Excel</button>');
		expect(html).not.toContain('>Preview in Excel</button>');
		expect(css).toContain('grid-template-columns: var(--left-w, 240px) 6px minmax(240px, 1fr) 6px var(--right-w, 320px);');
		expect(css).toContain('.prop-row-check');
		expect(css).toContain('.step-label');
		expect(html).toContain('id="btnNewDbQuery"');
		expect(html + js).not.toContain('style="width:');
		expect(html + js).not.toContain('style="display:none;"');
		expect(html + js).not.toContain('style="cursor:pointer"');
	});

	it('covers database connectors in M IntelliSense and builds escaped database query templates', () => {
		const expectedConnectors = [
			'Odbc.DataSource',
			'Odbc.Query',
			'OleDb.DataSource',
			'OleDb.Query',
			'PostgreSQL.Database',
			'MySQL.Database',
			'Oracle.Database',
			'Snowflake.Databases',
			'AnalysisServices.Database',
			'AnalysisServices.Databases',
			'GoogleBigQuery.Database',
			'AmazonRedshift.Database',
			'Databricks.Catalogs',
			'SapHana.Database',
			'DB2.Database',
			'Teradata.Database',
			'Sybase.Database',
			'Informix.Database',
		];
		for (const name of expectedConnectors) {
			expect(M_STDLIB_BY_NAME.has(name), `missing stdlib entry ${name}`).toBe(true);
		}
		expect(M_STDLIB_BY_NAMESPACE.get('Odbc')?.map((e) => e.name)).toContain('Odbc.Query');
		expect(M_STDLIB_BY_NAMESPACE.get('PostgreSQL')?.map((e) => e.name)).toContain('PostgreSQL.Database');

		const sqlNative = buildDatabaseQueryFormula({
			kind: 'sqlServer',
			server: 'SRV\\SQLEXPRESS',
			database: 'Sales',
			sqlQuery: 'SELECT "a", #(1)\nFROM dbo.Orders',
		});
		expect(sqlNative).toContain('Sql.Database("SRV\\SQLEXPRESS", "Sales", [Query="SELECT ""a"", #(#)(1)#(lf)FROM dbo.Orders"])');

		const sqlTable = buildDatabaseQueryFormula({
			kind: 'sqlServer',
			server: 'localhost',
			database: 'Sales',
			schema: 'dbo',
			table: 'Orders',
		});
		expect(sqlTable).toContain('Source{[Schema="dbo",Item="Orders"]}[Data]');

		const sqliteBrowse = buildDatabaseQueryFormula({
			kind: 'sqlite',
			filePath: 'C:\\data\\app.db',
		});
		expect(sqliteBrowse).toContain('Odbc.DataSource("Driver={SQLite3 ODBC Driver};Database=C:\\data\\app.db;", [HierarchicalNavigation=true])');

		const sqliteQuery = buildDatabaseQueryFormula({
			kind: 'sqlite',
			filePath: 'C:\\data\\app.db',
			sqlQuery: 'SELECT * FROM items',
		});
		expect(sqliteQuery).toContain('Odbc.Query("Driver={SQLite3 ODBC Driver};Database=C:\\data\\app.db;", "SELECT * FROM items")');

		expect(buildDatabaseQueryFormula({ kind: 'odbc', connectionString: 'dsn=MyDsn' }))
			.toContain('Odbc.DataSource("dsn=MyDsn", [HierarchicalNavigation=true])');
		expect(buildDatabaseQueryFormula({ kind: 'oledb', connectionString: 'Provider=SQLOLEDB;', sqlQuery: 'SELECT 1' }))
			.toContain('OleDb.Query("Provider=SQLOLEDB;", "SELECT 1")');
		expect(buildDatabaseQueryFormula({ kind: 'access', filePath: 'C:\\db\\northwind.accdb' }))
			.toContain('Access.Database(File.Contents("C:\\db\\northwind.accdb"), [CreateNavigationProperties=true])');
		expect(buildDatabaseQueryFormula({ kind: 'postgresql', server: 'pg.local', database: 'analytics', sqlQuery: 'SELECT 1' }))
			.toContain('Value.NativeQuery(Source, "SELECT 1")');
		expect(buildDatabaseQueryFormula({ kind: 'mysql', server: 'my.local', database: 'shop' }))
			.toContain('MySQL.Database("my.local", "shop")');
		expect(buildDatabaseQueryFormula({ kind: 'oracle', server: 'ora:1521/ORCL', sqlQuery: 'SELECT 1 FROM DUAL' }))
			.toContain('Oracle.Database("ora:1521/ORCL", [HierarchicalNavigation=true, Query="SELECT 1 FROM DUAL"])');
	});

	it('hardens COM preview macro security, UNC/space URIs, step swaps, formatter comments, and chained field access', () => {
		// P0 #1: Both COM preview scripts disable VBA macros and events before opening workbooks
		const oneShot = buildExcelPowerQueryPreviewScript('C:\\work\\Book.xlsm', 'Q1', 50);
		const worker = buildExcelPreviewWorkerScript();
		for (const script of [oneShot, worker]) {
			expect(script).toContain('$excel.AutomationSecurity = 3');
			expect(script).toContain('$excel.EnableEvents = $false');
		}

		// P0 #2: UNC paths do not start with `//` (RFC 3986 safe), spaces stay readable, `/` and `%` round-trip
		const uncUri = encodePowerQueryUri('\\\\fileserver\\share\\Book.xlsx', 'Sales 100% A/B');
		expect(uncUri.path.startsWith('//')).toBe(false);
		expect(uncUri.path).toContain('Sales 100%25 A%2FB.pq');
		expect(decodePowerQueryUri(uncUri)).toEqual({
			projectPath: '\\\\fileserver\\share\\Book.xlsx',
			queryName: 'Sales 100% A/B',
		});

		// P1 #6: swapAdjacentSteps blocks moving a dependent step above step 0
		const depSteps = [
			{ name: 'Source', expression: '#table({"A"}, {{1}})' },
			{ name: 'Filtered', expression: 'Table.SelectRows(Source, each [A] > 0)' },
		];
		expect(swapAdjacentSteps(depSteps, 0)).toBe(false);
		expect(depSteps.map((s) => s.name)).toEqual(['Source', 'Filtered']);

		// P1 #9: formatMFormula does not comment out step commas after trailing `//` comments
		const withComment = 'let\n    Source = 1 // raw\n    ,\n    Next = Source + 1\nin\n    Next';
		const formatted = formatMFormula(withComment);
		expect(formatted).toContain('Source = 1 // raw\r\n    ,');
		expect(analyzeMFormula(formatted).filter((d) => d.severity === 'error')).toHaveLength(0);

		// P2 #15: Chained record access like `Config.File.Path` does not trigger pq-unknown-stdlib-member
		const chainedFormula = 'let\r\n    Config = [File = [Path = "a.csv"]],\r\n    Out = Config.File.Path\r\nin\r\n    Out';
		expect(analyzeMFormula(chainedFormula).filter((d) => d.code === 'pq-unknown-stdlib-member')).toHaveLength(0);
	});

	it('computes M folding ranges, maps Excel CVErr/InvariantCulture in preview scripts, and upgrades PQ editor UX', () => {
		const multiLine = [
			'/* Header',
			'   block comment */',
			'let',
			'    Source = #table(',
			'        {"A", "B"},',
			'        {',
			'            {1, 2}',
			'        }',
			'    ),',
			'    Rec = [',
			'        X = 1',
			'    ]',
			'in',
			'    Source',
		].join('\n');
		const folds = computeMFoldingRanges(multiLine);
		expect(folds.some((f) => f.kind === 'comment' && f.startLine === 0 && f.endLine === 1)).toBe(true);
		expect(folds.some((f) => f.startLine === 2 && f.endLine === 11)).toBe(true);
		expect(folds.some((f) => f.startLine === 9 && f.endLine === 10)).toBe(true);

		// CVErr mapping + InvariantCulture DateTime formatting in COM preview scripts
		const script = buildExcelPowerQueryPreviewScript('C:\\work\\Book.xlsm', 'Q1', 50);
		expect(script).toContain('$cvErrMap');
		expect(script).toContain('#DIV/0!');
		expect(script).toContain('#N/A');
		expect(script).toContain('[System.Globalization.CultureInfo]::InvariantCulture');

		// Webview UX & perf upgrades: expandable textarea fx bar, collapsible groups, delegated grid menu, unique name prompt
		const root = path.resolve(__dirname, '..', '..');
		const webviewSrc = fs.readFileSync(path.join(root, 'src', 'powerQuery', 'pqEditorWebview.ts'), 'utf8');
		const webviewHtml = fs.readFileSync(path.join(root, 'assets', 'webview', 'pqEditor.html'), 'utf8');
		const webviewJs = fs.readFileSync(path.join(root, 'assets', 'webview', 'pqEditor.js'), 'utf8');
		expect(webviewHtml).toContain('<textarea id="fxInput"');
		expect(webviewHtml).toContain('id="btnExpandFx"');
		expect(webviewSrc).toContain("case 'renameGroup':");
		expect(webviewSrc).toContain("case 'deleteGroup':");
		expect(webviewJs).toContain('collapsedGroups');
		expect(webviewSrc).toContain('_promptUniqueQueryName');
		expect(webviewHtml + webviewJs).not.toContain('data-val="');
	});

	it('recognizes the full Excel Power Query stdlib catalog without false pq-unknown-stdlib-member warnings', () => {
		const validQuery = [
			'let',
			'    Zoned = DateTime.AddZone(DateTime.LocalNow(), -5),',
			'    Parsed = DateTimeZone.FromText("2026-01-15T10:30:00-05:00"),',
			'    Hours = DateTimeZone.ZoneHours(Parsed),',
			'    Rec = DateTime.ToRecord(DateTime.LocalNow()),',
			'    Compressed = Binary.Compress(Binary.FromText("hi"), Compression.Brotli),',
			'    Ranked = Table.AddRankColumn(#table({"N"}, {{1}, {2}}), "Rank", {{"N", Order.Descending}})',
			'in',
			'    {Zoned, Parsed, Hours, Rec, Compressed, Ranked}',
		].join('\n');
		const validDiags = analyzeMFormula(validQuery).filter((d) => d.code === 'pq-unknown-stdlib-member');
		expect(validDiags).toEqual([]);

		// Genuinely unknown members still warn, and case mismatches suggest the canonical spelling.
		const badQuery = [
			'let',
			'    A = DateTime.NotARealFunction(DateTime.LocalNow()),',
			'    B = DateTime.addzone(DateTime.LocalNow(), 0)',
			'in',
			'    {A, B}',
		].join('\n');
		const badDiags = analyzeMFormula(badQuery).filter((d) => d.code === 'pq-unknown-stdlib-member');
		expect(badDiags).toHaveLength(2);
		expect(badDiags[0].message).toContain('DateTime.NotARealFunction');
		expect(badDiags[1].message).toContain("Did you mean 'DateTime.AddZone'?");

		// Newly merged catalog entries also expose full signatures for hover/signature help.
		expect(M_STDLIB_BY_NAME.get('DateTime.AddZone')?.parameters.map((p) => p.name)).toEqual([
			'dateTime',
			'timezoneHours',
			'timezoneMinutes',
		]);
		expect(M_STDLIB_BY_NAME.get('DateTimeZone.FromText')?.returnType).toBe('nullable datetimezone');
	});

	it('wires standard grip-handle resizers across all PQ editor surfaces, sidebar alignment, and step click preview', () => {
		const root = path.resolve(__dirname, '..', '..');
		const webviewHtml = fs.readFileSync(path.join(root, 'assets', 'webview', 'pqEditor.html'), 'utf8');
		const webviewJs = fs.readFileSync(path.join(root, 'assets', 'webview', 'pqEditor.js'), 'utf8');
		const webviewCss = fs.readFileSync(path.join(root, 'assets', 'webview', 'xlide.starfall.css'), 'utf8');
		const combinedMarkup = webviewHtml + '\n' + webviewJs;
		// Standard sashes with grip-dot glyphs on formula bar, left sidebar, right settings, and diagnostics panel
		expect(combinedMarkup).toContain('id="sashFx"');
		expect(combinedMarkup).toContain('id="sashLeft"');
		expect(combinedMarkup).toContain('id="sashRight"');
		expect(combinedMarkup).toContain('id="sashDiag"');
		expect(combinedMarkup).toContain('class="sash-grip"');
		expect(webviewCss).toContain('cursor: col-resize');
		expect(webviewCss).toContain('cursor: row-resize');
		expect(webviewJs).toContain('layoutStore.patch(savedLayout)');

		// Left sidebar alignment: single-line ellipsis on query names, grouped indentation, singular "1 step"
		expect(webviewJs).toContain('class="q-name"');
		expect(webviewCss).toContain('.q-item:not([data-depth="0"])');
		expect(webviewJs).toContain('1 step');

		// Clicking an Applied Step both loads the formula bar and previews that step when auto-refresh is on
		expect(webviewJs).toContain("triggerPreview(targetStep.isResult ? '' : targetStep.name)");
	});
});
