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
	findMIdentifierOccurrences,
	formatMFormula,
	inferKnownColumns,
	resolveMCallAtOffset,
	tryExtractLiteralTablePreview,
} from '../../src/powerQuery/mLanguage';
import { decodePowerQueryUri, encodePowerQueryUri } from '../../src/powerQuery/pqFileSystem';
import { buildExcelPowerQueryPreviewScript } from '../../src/powerQuery/pqLivePreview';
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
});
