// Interactive VS Code prompts and Applied Step mutation helpers for the
// Power Query Editor webview.

import * as path from 'path';
import * as vscode from 'vscode';
import { uiT } from '../uiI18n';
import '../uiI18nWebviewsCatalog';
import '../uiI18nPolishBatch3Catalog';
import {
	formatMIdentifier,
	renameIdentifierInMExpression,
} from '../vba/powerQuery/sectionParser';
import {
	ALLOWED_M_COLUMN_TYPES,
	type DatabaseQueryKind,
	type DatabaseQuerySpec,
	escapeMStringLiteral,
	formatMFieldRef,
	formatMFilterValue,
	insertStepAfter,
	swapAdjacentSteps,
} from './pqEditorFormulas';

export async function promptDatabaseQuerySpec(): Promise<{
	spec: DatabaseQuerySpec;
	suggestedName: string;
} | undefined> {
	const dbItems: Array<vscode.QuickPickItem & { dbKind: DatabaseQueryKind; defaultName: string }> = [
		{
			label: 'SQL Server',
			description: 'Sql.Database(server, database)',
			dbKind: 'sqlServer',
			defaultName: 'SqlServerQuery',
		},
		{
			label: uiT('ui.webviews.pqEditor.db.connectorSqliteLabel'),
			description: uiT('ui.webviews.pqEditor.db.connectorSqliteDesc'),
			dbKind: 'sqlite',
			defaultName: 'SqliteQuery',
		},
		{
			label: uiT('ui.webviews.pqEditor.db.connectorOdbcLabel'),
			description: 'Odbc.DataSource / Odbc.Query',
			dbKind: 'odbc',
			defaultName: 'OdbcQuery',
		},
		{
			label: 'OLE DB',
			description: 'OleDb.DataSource / OleDb.Query',
			dbKind: 'oledb',
			defaultName: 'OleDbQuery',
		},
		{
			label: 'Microsoft Access (.accdb / .mdb)',
			description: 'Access.Database(File.Contents(path))',
			dbKind: 'access',
			defaultName: 'AccessQuery',
		},
		{
			label: 'PostgreSQL',
			description: 'PostgreSQL.Database(server, database)',
			dbKind: 'postgresql',
			defaultName: 'PostgresQuery',
		},
		{
			label: 'MySQL',
			description: 'MySQL.Database(server, database)',
			dbKind: 'mysql',
			defaultName: 'MySqlQuery',
		},
		{
			label: 'Oracle',
			description: 'Oracle.Database(server)',
			dbKind: 'oracle',
			defaultName: 'OracleQuery',
		},
	];
	const dbChoice = await vscode.window.showQuickPick(dbItems, {
		title: uiT('ui.webviews.pqEditor.newDbQueryTitle'),
		placeHolder: uiT('ui.webviews.pqEditor.selectDbConnectorPlaceholder'),
	});
	if (!dbChoice) { return undefined; }

	const spec: DatabaseQuerySpec = { kind: dbChoice.dbKind };
	let suggestedName = dbChoice.defaultName;

	if (dbChoice.dbKind === 'sqlServer' || dbChoice.dbKind === 'postgresql' || dbChoice.dbKind === 'mysql') {
		const server = await vscode.window.showInputBox({
			title: uiT('ui.webviews.pqEditor.promptServerTitle', { connector: dbChoice.label }),
			prompt: uiT('ui.webviews.pqEditor.promptServer'),
			value: 'localhost',
			placeHolder: dbChoice.dbKind === 'sqlServer'
				? uiT('ui.webviews.pqEditor.db.placeholderSqlServerHost')
				: uiT('ui.webviews.pqEditor.db.placeholderServerHost'),
		});
		if (server === undefined || !server.trim()) { return undefined; }
		const database = await vscode.window.showInputBox({
			title: uiT('ui.webviews.pqEditor.promptDatabaseTitle', { connector: dbChoice.label }),
			prompt: uiT('ui.webviews.pqEditor.promptDatabase'),
			placeHolder: uiT('ui.webviews.pqEditor.db.placeholderDatabase'),
		});
		if (database === undefined || !database.trim()) { return undefined; }
		const sqlQuery = await vscode.window.showInputBox({
			title: uiT('ui.webviews.pqEditor.promptOptionalSqlTitle', { connector: dbChoice.label }),
			prompt: uiT('ui.webviews.pqEditor.promptOptionalNativeSql'),
			placeHolder: uiT('ui.webviews.pqEditor.db.placeholderSqlServerQuery'),
		});
		if (sqlQuery === undefined) { return undefined; }
		spec.server = server.trim();
		spec.database = database.trim();
		if (sqlQuery.trim()) { spec.sqlQuery = sqlQuery.trim(); }
		suggestedName = database.trim();
	} else if (dbChoice.dbKind === 'sqlite') {
		const picked = await vscode.window.showOpenDialog({
			title: uiT('ui.webviews.pqEditor.selectSqliteTitle'),
			canSelectMany: false,
			filters: {
				[uiT('ui.webviews.pqEditor.db.filterSqlite')]: ['db', 'sqlite', 'sqlite3'],
				[uiT('ui.webviews.pqEditor.db.filterAllFiles')]: ['*'],
			},
		});
		if (!picked || picked.length === 0) { return undefined; }
		const filePath = picked[0].fsPath;
		const sqlQuery = await vscode.window.showInputBox({
			title: uiT('ui.webviews.pqEditor.promptOptionalSqlTitle', { connector: 'SQLite (ODBC)' }),
			prompt: uiT('ui.webviews.pqEditor.promptOptionalSql'),
			placeHolder: uiT('ui.webviews.pqEditor.db.placeholderSqliteQuery'),
		});
		if (sqlQuery === undefined) { return undefined; }
		spec.filePath = filePath;
		if (sqlQuery.trim()) { spec.sqlQuery = sqlQuery.trim(); }
		suggestedName = path.basename(filePath, path.extname(filePath)) || dbChoice.defaultName;
	} else if (dbChoice.dbKind === 'access') {
		const picked = await vscode.window.showOpenDialog({
			title: uiT('ui.webviews.pqEditor.selectAccessTitle'),
			canSelectMany: false,
			filters: {
				[uiT('ui.webviews.pqEditor.db.filterAccess')]: ['accdb', 'mdb'],
				[uiT('ui.webviews.pqEditor.db.filterAllFiles')]: ['*'],
			},
		});
		if (!picked || picked.length === 0) { return undefined; }
		const filePath = picked[0].fsPath;
		spec.filePath = filePath;
		suggestedName = path.basename(filePath, path.extname(filePath)) || dbChoice.defaultName;
	} else if (dbChoice.dbKind === 'odbc' || dbChoice.dbKind === 'oledb') {
		const connectionString = await vscode.window.showInputBox({
			title: uiT('ui.webviews.pqEditor.promptConnStrTitle', { connector: dbChoice.label }),
			prompt: dbChoice.dbKind === 'odbc'
				? uiT('ui.webviews.pqEditor.promptOdbcConnStr')
				: uiT('ui.webviews.pqEditor.promptOleDbConnStr'),
			placeHolder: dbChoice.dbKind === 'odbc'
				? uiT('ui.webviews.pqEditor.db.placeholderOdbcConnStr')
				: uiT('ui.webviews.pqEditor.db.placeholderOleDbConnStr'),
		});
		if (connectionString === undefined || !connectionString.trim()) { return undefined; }
		const sqlQuery = await vscode.window.showInputBox({
			title: uiT('ui.webviews.pqEditor.promptOptionalSqlTitle', { connector: dbChoice.label }),
			prompt: uiT('ui.webviews.pqEditor.promptOptionalSql'),
			placeHolder: uiT('ui.webviews.pqEditor.db.placeholderGenericSqlQuery'),
		});
		if (sqlQuery === undefined) { return undefined; }
		spec.connectionString = connectionString.trim();
		if (sqlQuery.trim()) { spec.sqlQuery = sqlQuery.trim(); }
	} else if (dbChoice.dbKind === 'oracle') {
		const server = await vscode.window.showInputBox({
			title: uiT('ui.webviews.pqEditor.promptServerTitle', { connector: 'Oracle' }),
			prompt: uiT('ui.webviews.pqEditor.promptOracleServer'),
			placeHolder: uiT('ui.webviews.pqEditor.db.placeholderOracleServer'),
		});
		if (server === undefined || !server.trim()) { return undefined; }
		const sqlQuery = await vscode.window.showInputBox({
			title: uiT('ui.webviews.pqEditor.promptOptionalSqlTitle', { connector: 'Oracle' }),
			prompt: uiT('ui.webviews.pqEditor.promptOptionalNativeSql'),
			placeHolder: uiT('ui.webviews.pqEditor.db.placeholderOracleQuery'),
		});
		if (sqlQuery === undefined) { return undefined; }
		spec.server = server.trim();
		if (sqlQuery.trim()) { spec.sqlQuery = sqlQuery.trim(); }
	}

	return { spec, suggestedName };
}

export type StepMutationResult =
	| { status: 'noop' }
	| { status: 'error'; message: string }
	| { status: 'applied'; focusStepIndex: number; resultStepName?: string };

export async function applyStepMutationOp(
	msg: Record<string, unknown>,
	detailFormula: string,
	steps: Array<{ name: string; expression: string }>,
	initialResultStepName: string | undefined,
): Promise<StepMutationResult> {
	const op = String(msg.op ?? '');
	let resultStepName = initialResultStepName;
	const idx = typeof msg.index === 'number' ? msg.index : steps.length - 1;
	let focusStepIndex = idx;

	if (op === 'updateExpression') {
		if (idx < 0 || idx >= steps.length) { return { status: 'noop' }; }
		const nextExpr = String(msg.expression ?? steps[idx].expression);
		if (nextExpr === steps[idx].expression) { return { status: 'noop' }; }
		steps[idx].expression = nextExpr;
	} else if (op === 'renameStep') {
		if (idx < 0 || idx >= steps.length) { return { status: 'noop' }; }
		const oldStep = steps[idx].name;
		const newStep = (await vscode.window.showInputBox({
			prompt: uiT('ui.webviews.pqEditor.promptRenameStepTo', { oldStep }),
			value: oldStep,
		}))?.trim();
		if (!newStep || newStep === oldStep) { return { status: 'noop' }; }
		if (steps.some((s, i) => i !== idx && s.name.toLowerCase() === newStep.toLowerCase())) {
			return { status: 'error', message: uiT('ui.webviews.pqEditor.stepAlreadyExists', { stepName: newStep }) };
		}
		steps[idx].name = newStep;
		if (resultStepName === oldStep) {
			resultStepName = newStep;
		}
		for (let j = 0; j < steps.length; j++) {
			if (j === idx) { continue; }
			steps[j].expression = renameIdentifierInMExpression(steps[j].expression, oldStep, newStep);
		}
	} else if (op === 'deleteStep') {
		if (idx < 0 || idx >= steps.length || steps.length <= 1) { return { status: 'noop' }; }
		const removed = steps[idx].name;
		const fallback = idx > 0 ? steps[idx - 1].name : undefined;
		if (!fallback) {
			const refProbe = '__XLIDE_REF_PROBE__';
			const referencedBy = steps.find(
				(s, j) => j !== idx && renameIdentifierInMExpression(s.expression, removed, refProbe) !== s.expression,
			);
			if (referencedBy) {
				return {
					status: 'error',
					message: uiT('ui.webviews.pqEditor.cannotDeleteFirstStep', {
						stepName: removed,
						referencedBy: referencedBy.name,
					}),
				};
			}
		}
		steps.splice(idx, 1);
		if (resultStepName === removed) {
			resultStepName = fallback;
		}
		if (fallback) {
			for (let j = idx; j < steps.length; j++) {
				steps[j].expression = renameIdentifierInMExpression(steps[j].expression, removed, fallback);
			}
		}
		focusStepIndex = Math.max(0, Math.min(idx, steps.length - 1));
	} else if (op === 'moveUp') {
		if (idx <= 0 || idx >= steps.length) { return { status: 'noop' }; }
		if (!swapAdjacentSteps(steps, idx - 1)) {
			return {
				status: 'error',
				message: uiT('ui.webviews.pqEditor.cannotMoveStepAbove', {
					stepName: steps[idx].name,
					otherStep: steps[idx - 1].name,
				}),
			};
		}
		focusStepIndex = idx - 1;
	} else if (op === 'moveDown') {
		if (idx < 0 || idx >= steps.length - 1) { return { status: 'noop' }; }
		if (!swapAdjacentSteps(steps, idx)) {
			return {
				status: 'error',
				message: uiT('ui.webviews.pqEditor.cannotMoveStepBelow', {
					stepName: steps[idx].name,
					otherStep: steps[idx + 1].name,
				}),
			};
		}
		focusStepIndex = idx + 1;
	} else if (op === 'addQuickStep') {
		if (steps.length === 0) {
			steps.push({ name: 'Source', expression: detailFormula.trim() || '#table({}, {})' });
		}
		const afterIdx = typeof msg.afterStepIndex === 'number' && msg.afterStepIndex >= 0 && msg.afterStepIndex < steps.length
			? msg.afterStepIndex
			: steps.length - 1;
		const template = String(msg.template ?? 'custom');
		const prevIdent = formatMIdentifier(steps[afterIdx].name);
		const uniqueName = (base: string): string => {
			let candidate = base;
			let n = 1;
			while (steps.some((s) => s.name.toLowerCase() === candidate.toLowerCase())) {
				candidate = `${base}${n++}`;
			}
			return candidate;
		};
		const stepDefs: Record<string, { name: string; expr: string }> = {
			filter: { name: uniqueName('Filtered Rows'), expr: `Table.SelectRows(${prevIdent}, each true)` },
			addColumn: { name: uniqueName('Added Custom'), expr: `Table.AddColumn(${prevIdent}, "Custom", each null)` },
			selectCols: { name: uniqueName('Removed Other Columns'), expr: `Table.SelectColumns(${prevIdent}, Table.ColumnNames(${prevIdent}))` },
			removeCols: { name: uniqueName('Removed Columns'), expr: `Table.RemoveColumns(${prevIdent}, {})` },
			sort: { name: uniqueName('Sorted Rows'), expr: `Table.Sort(${prevIdent}, {})` },
			group: { name: uniqueName('Grouped Rows'), expr: `Table.Group(${prevIdent}, {}, {{"Count", each Table.RowCount(_), Int64.Type}})` },
			changeType: { name: uniqueName('Changed Type'), expr: `Table.TransformColumnTypes(${prevIdent}, {})` },
			renameCols: { name: uniqueName('Renamed Columns'), expr: `Table.RenameColumns(${prevIdent}, {})` },
			custom: { name: uniqueName('Custom1'), expr: prevIdent },
		};
		const chosen = stepDefs[template] ?? stepDefs.custom;
		focusStepIndex = insertStepAfter(steps, afterIdx, { name: chosen.name, expression: chosen.expr });
	} else if (op === 'gridAction') {
		if (steps.length === 0) {
			steps.push({ name: 'Source', expression: detailFormula.trim() || '#table({}, {})' });
		}
		const afterIdx = typeof msg.afterStepIndex === 'number' && msg.afterStepIndex >= 0 && msg.afterStepIndex < steps.length
			? msg.afterStepIndex
			: steps.length - 1;
		const action = String(msg.action ?? '');
		const col = String(msg.column ?? '');
		if (!col) { return { status: 'noop' }; }
		const prevIdent = formatMIdentifier(steps[afterIdx].name);
		const uniqueName = (base: string): string => {
			let candidate = base;
			let n = 1;
			while (steps.some((s) => s.name.toLowerCase() === candidate.toLowerCase())) {
				candidate = `${base}${n++}`;
			}
			return candidate;
		};
		const colLit = escapeMStringLiteral(col);
		const fieldRef = formatMFieldRef(col);
		let newStep: { name: string; expression: string } | undefined;
		if (action === 'removeColumn') {
			newStep = { name: uniqueName('Removed Columns'), expression: `Table.RemoveColumns(${prevIdent}, {${colLit}})` };
		} else if (action === 'renameColumn') {
			const nextName = (await vscode.window.showInputBox({
				prompt: uiT('ui.webviews.pqEditor.promptRenameColumnTo', { column: col }),
				value: col,
			}))?.trim();
			if (!nextName || nextName === col) { return { status: 'noop' }; }
			newStep = {
				name: uniqueName('Renamed Columns'),
				expression: `Table.RenameColumns(${prevIdent}, {{${colLit}, ${escapeMStringLiteral(nextName)}}})`,
			};
		} else if (action === 'sortAsc') {
			newStep = { name: uniqueName('Sorted Rows'), expression: `Table.Sort(${prevIdent}, {{${colLit}, Order.Ascending}})` };
		} else if (action === 'sortDesc') {
			newStep = { name: uniqueName('Sorted Rows'), expression: `Table.Sort(${prevIdent}, {{${colLit}, Order.Descending}})` };
		} else if (action === 'removeDuplicates') {
			newStep = { name: uniqueName('Removed Duplicates'), expression: `Table.Distinct(${prevIdent}, {${colLit}})` };
		} else if (action === 'filterNonEmpty') {
			newStep = {
				name: uniqueName('Filtered Rows'),
				expression: `Table.SelectRows(${prevIdent}, each ${fieldRef} <> null and ${fieldRef} <> "")`,
			};
		} else if (action === 'changeType') {
			const rawType = String(msg.mType ?? 'type text').trim();
			const mType = ALLOWED_M_COLUMN_TYPES.has(rawType) ? rawType : 'type text';
			newStep = {
				name: uniqueName('Changed Type'),
				expression: `Table.TransformColumnTypes(${prevIdent}, {{${colLit}, ${mType}}})`,
			};
		} else if (action === 'filterEquals' || action === 'filterNotEquals') {
			const opSym = action === 'filterEquals' ? '=' : '<>';
			const inferredType = typeof msg.inferredType === 'string' ? msg.inferredType : undefined;
			const valExpr = formatMFilterValue(String(msg.value ?? ''), inferredType);
			newStep = {
				name: uniqueName('Filtered Rows'),
				expression: `Table.SelectRows(${prevIdent}, each ${fieldRef} ${opSym} ${valExpr})`,
			};
		} else {
			return { status: 'noop' };
		}
		focusStepIndex = insertStepAfter(steps, afterIdx, newStep);
	} else {
		return { status: 'noop' };
	}

	return { status: 'applied', focusStepIndex, resultStepName };
}
