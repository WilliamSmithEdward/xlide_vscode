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
	findMIdentifierOccurrences,
	formatMFormula,
	inferKnownColumns,
	resolveMCallAtOffset,
	tryExtractLiteralTablePreview,
} from '../../src/powerQuery/mLanguage';
import { decodePowerQueryUri, encodePowerQueryUri, XlidePowerQueryFileSystemProvider } from '../../src/powerQuery/pqFileSystem';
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
		expect(script).toContain('$wb = $excel.Workbooks.Open($targetPath, 0, $true)');
		expect(script).toContain('Microsoft.Mashup.OleDb.1');
		expect(script).toContain('$wb.Close($false)');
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
});
