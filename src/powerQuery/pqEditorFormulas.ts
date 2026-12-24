// Pure Power Query M formula helpers and Applied Step reordering/insertion utilities.

import {
	formatMIdentifier,
	renameIdentifierInMExpression,
} from '../vba/powerQuery/sectionParser';

export function escapeMStringLiteral(value: string): string {
	const escaped = value
		.replace(/#\(/g, '#(#)(')
		.replace(/"/g, '""')
		.replace(/\r/g, '#(cr)')
		.replace(/\n/g, '#(lf)')
		.replace(/\t/g, '#(tab)');
	return `"${escaped}"`;
}

export type DatabaseQueryKind =
	| 'sqlServer'
	| 'sqlite'
	| 'odbc'
	| 'oledb'
	| 'access'
	| 'postgresql'
	| 'mysql'
	| 'oracle';

export interface DatabaseQuerySpec {
	kind: DatabaseQueryKind;
	server?: string;
	database?: string;
	filePath?: string;
	driver?: string;
	connectionString?: string;
	sqlQuery?: string;
	schema?: string;
	table?: string;
}

export function buildDatabaseQueryFormula(spec: DatabaseQuerySpec): string {
	const sql = spec.sqlQuery?.trim();
	switch (spec.kind) {
		case 'sqlServer': {
			const server = escapeMStringLiteral(spec.server?.trim() || 'localhost');
			const database = escapeMStringLiteral(spec.database?.trim() || 'master');
			if (sql) {
				return [
					'let',
					`    Source = Sql.Database(${server}, ${database}, [Query=${escapeMStringLiteral(sql)}])`,
					'in',
					'    Source',
				].join('\r\n');
			}
			if (spec.table?.trim()) {
				const schema = escapeMStringLiteral(spec.schema?.trim() || 'dbo');
				const item = escapeMStringLiteral(spec.table.trim());
				return [
					'let',
					`    Source = Sql.Database(${server}, ${database}),`,
					`    TableData = Source{[Schema=${schema},Item=${item}]}[Data]`,
					'in',
					'    TableData',
				].join('\r\n');
			}
			return [
				'let',
				`    Source = Sql.Database(${server}, ${database})`,
				'in',
				'    Source',
			].join('\r\n');
		}
		case 'sqlite': {
			const driver = (spec.driver?.trim() || 'SQLite3 ODBC Driver').replace(/[{}]/g, '');
			const filePath = spec.filePath?.trim() || 'C:\\path\\to\\database.db';
			const connStr = escapeMStringLiteral(`Driver={${driver}};Database=${filePath};`);
			if (sql) {
				return [
					'let',
					`    Source = Odbc.Query(${connStr}, ${escapeMStringLiteral(sql)})`,
					'in',
					'    Source',
				].join('\r\n');
			}
			return [
				'let',
				`    Source = Odbc.DataSource(${connStr}, [HierarchicalNavigation=true])`,
				'in',
				'    Source',
			].join('\r\n');
		}
		case 'odbc': {
			const connStr = escapeMStringLiteral(spec.connectionString?.trim() || 'dsn=MyDataSource');
			if (sql) {
				return [
					'let',
					`    Source = Odbc.Query(${connStr}, ${escapeMStringLiteral(sql)})`,
					'in',
					'    Source',
				].join('\r\n');
			}
			return [
				'let',
				`    Source = Odbc.DataSource(${connStr}, [HierarchicalNavigation=true])`,
				'in',
				'    Source',
			].join('\r\n');
		}
		case 'oledb': {
			const connStr = escapeMStringLiteral(
				spec.connectionString?.trim() || 'Provider=MSOLEDBSQL;Data Source=localhost;Initial Catalog=master;',
			);
			if (sql) {
				return [
					'let',
					`    Source = OleDb.Query(${connStr}, ${escapeMStringLiteral(sql)})`,
					'in',
					'    Source',
				].join('\r\n');
			}
			return [
				'let',
				`    Source = OleDb.DataSource(${connStr})`,
				'in',
				'    Source',
			].join('\r\n');
		}
		case 'access': {
			const filePath = escapeMStringLiteral(spec.filePath?.trim() || 'C:\\path\\to\\database.accdb');
			if (spec.table?.trim()) {
				const item = escapeMStringLiteral(spec.table.trim());
				return [
					'let',
					`    Source = Access.Database(File.Contents(${filePath}), [CreateNavigationProperties=true]),`,
					`    TableData = Source{[Schema="",Item=${item}]}[Data]`,
					'in',
					'    TableData',
				].join('\r\n');
			}
			return [
				'let',
				`    Source = Access.Database(File.Contents(${filePath}), [CreateNavigationProperties=true])`,
				'in',
				'    Source',
			].join('\r\n');
		}
		case 'postgresql': {
			const server = escapeMStringLiteral(spec.server?.trim() || 'localhost');
			const database = escapeMStringLiteral(spec.database?.trim() || 'postgres');
			if (sql) {
				return [
					'let',
					`    Source = PostgreSQL.Database(${server}, ${database}),`,
					`    QueryResult = Value.NativeQuery(Source, ${escapeMStringLiteral(sql)})`,
					'in',
					'    QueryResult',
				].join('\r\n');
			}
			return [
				'let',
				`    Source = PostgreSQL.Database(${server}, ${database})`,
				'in',
				'    Source',
			].join('\r\n');
		}
		case 'mysql': {
			const server = escapeMStringLiteral(spec.server?.trim() || 'localhost');
			const database = escapeMStringLiteral(spec.database?.trim() || 'mydb');
			if (sql) {
				return [
					'let',
					`    Source = MySQL.Database(${server}, ${database}),`,
					`    QueryResult = Value.NativeQuery(Source, ${escapeMStringLiteral(sql)})`,
					'in',
					'    QueryResult',
				].join('\r\n');
			}
			return [
				'let',
				`    Source = MySQL.Database(${server}, ${database})`,
				'in',
				'    Source',
			].join('\r\n');
		}
		case 'oracle': {
			const server = escapeMStringLiteral(spec.server?.trim() || 'localhost:1521/ORCL');
			if (sql) {
				return [
					'let',
					`    Source = Oracle.Database(${server}, [HierarchicalNavigation=true, Query=${escapeMStringLiteral(sql)}])`,
					'in',
					'    Source',
				].join('\r\n');
			}
			return [
				'let',
				`    Source = Oracle.Database(${server}, [HierarchicalNavigation=true])`,
				'in',
				'    Source',
			].join('\r\n');
		}
	}
}

export function formatMFilterValue(raw: string, inferredType?: string): string {
	if (inferredType === 'text') {
		return escapeMStringLiteral(raw);
	}
	if (raw !== raw.trim()) {
		return escapeMStringLiteral(raw);
	}
	const lower = raw.toLowerCase();
	if (raw === '' || lower === 'null') {
		return 'null';
	}
	if (lower === 'true' || lower === 'false') {
		return lower;
	}
	// Strict M numeric literal: no leading zeros (keeps ZIP/ID codes like "00123" as text), digits on both sides of `.`
	if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(raw)) {
		return raw;
	}
	return escapeMStringLiteral(raw);
}

export function formatMFieldRef(columnName: string): string {
	if (/^[A-Za-z_][A-Za-z0-9_ ]*$/.test(columnName) && columnName.trim() === columnName) {
		return `[${columnName}]`;
	}
	return `[${formatMIdentifier(columnName)}]`;
}

export const ALLOWED_M_COLUMN_TYPES = new Set([
	'type text',
	'Int64.Type',
	'type number',
	'type date',
	'type datetime',
	'type time',
	'type logical',
	'Currency.Type',
	'Percentage.Type',
	'type any',
]);

/**
 * Rewires adjacent steps when swapping `steps[i]` (`A`) and `steps[i + 1]` (`B`),
 * so reordering steps in an M `let` expression updates the dataflow chain safely.
 * Returns `false` if swapping at index 0 is blocked because `B` depends on `A`.
 */
export function swapAdjacentSteps(
	steps: Array<{ name: string; expression: string }>,
	firstIdx: number,
): boolean {
	if (firstIdx < 0 || firstIdx >= steps.length - 1) {
		return false;
	}
	const a = steps[firstIdx];
	const b = steps[firstIdx + 1];
	const predName = firstIdx > 0 ? steps[firstIdx - 1].name : undefined;
	const refProbe = '__XLIDE_REF_PROBE__';
	const bRefsA = renameIdentifierInMExpression(b.expression, a.name, refProbe) !== b.expression;
	const aRefsPred = !!predName && renameIdentifierInMExpression(a.expression, predName, refProbe) !== a.expression;

	if (bRefsA && (!predName || !aRefsPred)) {
		// Cannot move step B before step A when B depends on A and A cannot be rewired around B.
		return false;
	}
	if (predName && bRefsA && aRefsPred) {
		const placeholder = '__XLIDE_SWAP_TMP__';
		b.expression = renameIdentifierInMExpression(b.expression, a.name, predName);
		a.expression = renameIdentifierInMExpression(a.expression, predName, placeholder);
		a.expression = renameIdentifierInMExpression(a.expression, placeholder, b.name);
		for (let j = firstIdx + 2; j < steps.length; j++) {
			steps[j].expression = renameIdentifierInMExpression(steps[j].expression, b.name, a.name);
		}
	}
	steps[firstIdx] = b;
	steps[firstIdx + 1] = a;
	return true;
}

/**
 * Inserts a new step immediately after `afterIndex` (default: end of list) and
 * rewires any subsequent steps referencing `steps[afterIndex].name` to the new step.
 */
export function insertStepAfter(
	steps: Array<{ name: string; expression: string }>,
	afterIndex: number,
	newStep: { name: string; expression: string },
): number {
	const clamped = Math.max(0, Math.min(afterIndex, steps.length - 1));
	const prevName = steps[clamped]?.name;
	const insertAt = clamped + 1;
	steps.splice(insertAt, 0, newStep);
	if (prevName && insertAt < steps.length - 1) {
		for (let j = insertAt + 1; j < steps.length; j++) {
			steps[j].expression = renameIdentifierInMExpression(steps[j].expression, prevName, newStep.name);
		}
	}
	return insertAt;
}
