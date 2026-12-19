// Full Modal Power Query Explorer & Editor Webview + VS Code Power Query
// commands (Open Editor, Open M Code, New/Rename/Duplicate/Delete/Preview).
//
// Modeled after Excel's Power Query Editor:
//   - Top Ribbon (New Query, New Parameter, New Group, Quick-Add Steps,
//     Open M Code with IntelliSense, Live Preview in Excel, Save)
//   - Formula Bar (live editing of the selected Applied Step)
//   - Left Pane (Queries & Groups tree with search)
//   - Center Pane (Data Preview grid / Dependencies SVG graph / M Formula tab)
//   - Right Pane (Query Properties & interactive Applied Steps list)

import * as path from 'path';
import * as vscode from 'vscode';
import { ProjectEngine } from '../projectEngine';
import { ProjectExplorer, type XlideNode } from '../projectExplorer';
import { registerXlideCommand } from '../xlideCommandRegistration';
import { runWriteWithHostCoordination } from '../officeWriteCoordinator';
import { recordXlideWriteAuditEvent } from '../xlideWriteAudit';
import {
	discardPendingAgentReview,
	pqAgentReviewKey,
	renamePendingAgentReview,
	trackModuleWriteForAgentReview,
} from '../xlideAgentDiff';
import { errorMessage } from '../util/errors';
import { escapeAttr, escapeHtml, randomNonce, scriptJson } from '../webview/html';
import { projectIdentityKey } from '../projectIdentity';
import { getActiveUiLanguage, getActiveUiTextDirection, getUiMessageSlice, hasActiveUiMessages, onDidChangeUiLanguage, uiT } from '../uiI18n';
import '../uiI18nWebviewsCatalog';
import {
	buildLetFormula,
	extractAppliedSteps,
	formatMIdentifier,
	renameIdentifierInMExpression,
} from '../vba/powerQuery/sectionParser';
import {
	isPowerQueryExcelPath,
	type PowerQueryDetail,
	type PowerQueryProjectListing,
} from '../vba/powerQuery/workbookPowerQuery';
import {
	analyzeMFormula,
	analyzePowerQueryGraph,
	formatMFormula,
	tryExtractLiteralTablePreview,
	type PowerQueryGraphCycle,
} from './mLanguage';
import {
	cancelActivePowerQueryPreview,
	computeColumnProfiles,
	disposeExcelPreviewSession,
	previewPowerQuery,
	type PowerQueryPreviewResult,
} from './pqLivePreview';
import {
	decodePowerQueryUri,
	encodePowerQueryUri,
	XlidePowerQueryFileSystemProvider,
} from './pqFileSystem';

const openPanels = new Map<string, PowerQueryEditorPanel>();

interface WebviewStatePayload {
	filePath: string;
	fileName: string;
	listing: PowerQueryProjectListing;
	selectedQuery?: PowerQueryDetail;
	preview?: PowerQueryPreviewResult;
	diagnosticCount?: number;
	graphCycles?: PowerQueryGraphCycle[];
	statusMessage?: string;
	focusStepIndex?: number;
	activateTab?: 'preview' | 'deps' | 'code';
}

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

const ALLOWED_M_COLUMN_TYPES = new Set([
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

class PowerQueryEditorPanel implements vscode.Disposable {
	private readonly _panel: vscode.WebviewPanel;
	private _selectedQueryName: string | undefined;
	private _lastPreview: PowerQueryPreviewResult | undefined;
	private _pendingAutoPreview = false;
	private _isDirty = false;
	private _selfWriting = false;
	private _stateSeq = 0;
	private _previewSeq = 0;
	private _msgQueue: Promise<void> = Promise.resolve();
	private _disposed = false;
	private readonly _disposables: vscode.Disposable[] = [];

	constructor(
		private readonly _projectPath: string,
		private readonly _bridge: ProjectEngine,
		private readonly _explorer: ProjectExplorer,
		private readonly _pqFs: XlidePowerQueryFileSystemProvider,
		private readonly _log: (line: string) => void,
		initialQuery?: string,
		autoPreview = false,
	) {
		this._selectedQueryName = initialQuery;
		this._pendingAutoPreview = autoPreview;
		this._panel = vscode.window.createWebviewPanel(
			'xlide.powerQueryEditor',
			uiT('ui.webviews.pqEditor.panelTitle', { fileName: path.basename(_projectPath) }),
			vscode.ViewColumn.Active,
			{ enableScripts: true, retainContextWhenHidden: true },
		);
		this._panel.webview.html = this._renderShellHtml();
		this._panel.onDidDispose(() => this.dispose(), null, this._disposables);
		this._panel.webview.onDidReceiveMessage((msg) => {
			const record = msg as Record<string, unknown>;
			const t = String(record.type ?? '');
			// Allow cancelPreview, dirtyChanged, and analyzeFormula immediately without waiting on queued mutations
			if (t === 'cancelPreview' || t === 'dirtyChanged' || t === 'analyzeFormula') {
				void this._handleMessage(record);
				return;
			}
			this._msgQueue = this._msgQueue.then(
				() => this._handleMessage(record),
				() => this._handleMessage(record),
			);
		}, null, this._disposables);
		const onExternalChange = (ev: { projectPath: string; queryName: string }, sourceLabel: string) => {
			if (this._selfWriting || projectIdentityKey(ev.projectPath) !== projectIdentityKey(this._projectPath)) {
				return;
			}
			if (this._isDirty && this._selectedQueryName?.toLowerCase() === ev.queryName.toLowerCase()) {
				this._post({
					type: 'status',
					message: uiT('ui.webviews.pqEditor.externalChangedDirty', {
						queryName: ev.queryName,
						sourceLabel,
					}),
				});
				return;
			}
			void this.refreshState(uiT('ui.webviews.pqEditor.externalSynced', {
				sourceLabel,
				queryName: ev.queryName,
			}));
		};
		this._pqFs.onDidSaveQuery((ev) => onExternalChange(ev, uiT('ui.webviews.pqEditor.sourceMCodeEditor')), null, this._disposables);
		this._pqFs.onDidNotifyQueryChanged((ev) => onExternalChange(ev, uiT('ui.webviews.pqEditor.sourceWorkbookUpdate')), null, this._disposables);
		const langSub = onDidChangeUiLanguage(() => this._refreshLanguage());
		this._disposables.push({ dispose: () => langSub.dispose() });
		void this.refreshState();
	}

	private _refreshLanguage(): void {
		if (this._disposed) { return; }
		const fileName = path.basename(this._projectPath);
		this._panel.title = uiT(
			this._isDirty ? 'ui.webviews.pqEditor.panelTitleDirty' : 'ui.webviews.pqEditor.panelTitle',
			{ fileName },
		);
		this._post({
			type: 'i18n',
			lang: getActiveUiLanguage(),
			dir: getActiveUiTextDirection(),
			htmlTitle: uiT('ui.webviews.pqEditor.htmlTitle', { fileName }),
			i18n: getUiMessageSlice('ui.webviews.pqEditor.'),
		});
	}

	private _post(message: Record<string, unknown>): void {
		if (this._disposed) { return; }
		void this._panel.webview.postMessage(message).then(undefined, () => undefined);
	}

	reveal(queryName?: string, autoPreview = false): void {
		this._panel.reveal(vscode.ViewColumn.Active);
		if (
			this._isDirty
			&& queryName
			&& this._selectedQueryName
			&& queryName.toLowerCase() !== this._selectedQueryName.toLowerCase()
		) {
			this._post({
				type: 'status',
				message: uiT('ui.webviews.pqEditor.saveBeforeSwitching', {
					currentQuery: this._selectedQueryName,
					targetQuery: queryName,
				}),
			});
			return;
		}
		if (queryName) {
			this._selectedQueryName = queryName;
			this._lastPreview = undefined;
		}
		if (autoPreview && this._selectedQueryName) {
			void this._runLivePreview(this._selectedQueryName);
		} else {
			void this.refreshState();
		}
	}

	async refreshState(
		statusMessage?: string,
		opts?: { focusStepIndex?: number; activateTab?: 'preview' | 'deps' | 'code' },
	): Promise<void> {
		if (this._disposed) { return; }
		const seq = ++this._stateSeq;
		try {
			const listing = await this._bridge.call<PowerQueryProjectListing>('listPowerQueries', {
				path: this._projectPath,
			});
			if (this._disposed || seq !== this._stateSeq) { return; }
			if (!this._selectedQueryName || !listing.queries.some((q) => q.name.toLowerCase() === this._selectedQueryName!.toLowerCase())) {
				this._selectedQueryName = listing.queries[0]?.name;
			}
			let selectedQuery: PowerQueryDetail | undefined;
			if (this._selectedQueryName) {
				selectedQuery = await this._bridge.call<PowerQueryDetail>('readPowerQuery', {
					path: this._projectPath,
					query: this._selectedQueryName,
				});
			}
			if (this._disposed || seq !== this._stateSeq) { return; }
			let preview = this._lastPreview;
			if (!preview && selectedQuery) {
				const lit = tryExtractLiteralTablePreview(selectedQuery.formula);
				if (lit) {
					preview = {
						source: 'offline-literal',
						columns: lit.columns,
						rows: lit.rows,
						totalRowCount: lit.rows.length,
						profiles: computeColumnProfiles(lit.columns, lit.rows),
					};
				}
			}
			const diagnosticCount = selectedQuery ? analyzeMFormula(selectedQuery.formula).length : 0;
			const graphCycles = analyzePowerQueryGraph(listing.queries);
			const payload: WebviewStatePayload = {
				filePath: this._projectPath,
				fileName: path.basename(this._projectPath),
				listing,
				selectedQuery,
				preview,
				diagnosticCount,
				graphCycles,
				statusMessage,
				...(opts?.focusStepIndex !== undefined ? { focusStepIndex: opts.focusStepIndex } : {}),
				...(opts?.activateTab !== undefined ? { activateTab: opts.activateTab } : {}),
			};
			this._post({ type: 'state', payload });
		} catch (err) {
			if (this._disposed || seq !== this._stateSeq) { return; }
			this._post({
				type: 'error',
				message: errorMessage(err),
			});
		}
	}

	private async _runLivePreview(
		queryName: string,
		opts: { draftFormula?: string; stepName?: string; maxRows?: number } = {},
	): Promise<void> {
		if (this._disposed) { return; }
		const pSeq = ++this._previewSeq;
		this._post({
			type: 'previewLoading',
			queryName,
			stepName: opts.stepName,
		});
		try {
			let formula = opts.draftFormula;
			if (formula === undefined) {
				const detail = await this._bridge.call<PowerQueryDetail>('readPowerQuery', {
					path: this._projectPath,
					query: queryName,
				});
				formula = detail.formula;
			}
			const result = await previewPowerQuery(this._projectPath, queryName, formula, {
				maxRows: opts.maxRows ?? 100,
				stepName: opts.stepName,
				useDraftFormula: opts.draftFormula !== undefined,
			});
			if (this._disposed || pSeq !== this._previewSeq || this._selectedQueryName?.toLowerCase() !== queryName.toLowerCase()) {
				return;
			}
			this._lastPreview = result;
			const stepSuffix = opts.stepName ? ` @ step "${opts.stepName}"` : '';
			const timing = result.elapsedMs !== undefined
				? ` in ${result.elapsedMs}ms${result.sessionReused ? ' (warm)' : ''}`
				: '';
			const statusMessage = result.source === 'excel-com'
				? `Previewed "${queryName}"${stepSuffix} (${result.totalRowCount ?? result.rows.length} rows${timing}).`
				: result.message ?? uiT('ui.webviews.pqEditor.previewComplete');
			this._post({
				type: 'previewResult',
				preview: result,
				statusMessage,
				activateTab: 'preview',
			});
		} catch (err) {
			if (this._disposed || pSeq !== this._previewSeq) { return; }
			this._post({ type: 'previewDone' });
			this._post({ type: 'error', message: errorMessage(err) });
		}
	}

	private async _promptUniqueQueryName(
		prompt: string,
		base: string,
		options?: { title?: string; numericSuffix?: boolean },
	): Promise<string | undefined> {
		const existingLower = new Set<string>();
		try {
			const listing = await this._bridge.call<PowerQueryProjectListing>('listPowerQueries', {
				path: this._projectPath,
			});
			for (const q of listing.queries) {
				existingLower.add(q.name.toLowerCase());
			}
		} catch {
			// Best-effort uniqueness lookup
		}
		let suggested = base;
		if (options?.numericSuffix) {
			let n = 1;
			while (existingLower.has(`${base}${n}`.toLowerCase())) {
				n++;
			}
			suggested = `${base}${n}`;
		} else if (existingLower.has(suggested.toLowerCase())) {
			let n = 2;
			while (existingLower.has(`${base} (${n})`.toLowerCase())) {
				n++;
			}
			suggested = `${base} (${n})`;
		}
		const name = await vscode.window.showInputBox({
			...(options?.title ? { title: options.title } : {}),
			prompt,
			value: suggested,
			validateInput: (val) => {
				const trimmed = val.trim();
				if (!trimmed) { return uiT('ui.webviews.pqEditor.queryNameEmpty'); }
				if (existingLower.has(trimmed.toLowerCase())) {
					return uiT('ui.webviews.pqEditor.queryNameExists', { name: trimmed });
				}
				return undefined;
			},
		});
		return name?.trim() || undefined;
	}

	private async _writeQuery(
		queryName: string,
		formula: string,
		options: { description?: string; groupId?: string | null; isPrivate?: boolean } = {},
	): Promise<void> {
		await runWriteWithHostCoordination(
			this._projectPath,
			() => this._bridge.call('writePowerQuery', {
				path: this._projectPath,
				query: queryName,
				formula,
				...options,
			}),
			this._log,
		);
		recordXlideWriteAuditEvent({
			command: 'xlide.pq.editorWrite',
			operation: 'writePowerQuery',
			outcome: 'succeeded',
			projectPath: this._projectPath,
			moduleName: queryName,
			summary: `Saved Power Query "${queryName}".`,
		});
		this._selfWriting = true;
		try {
			this._pqFs.notifyQueryChanged(this._projectPath, queryName);
		} finally {
			this._selfWriting = false;
		}
		this._explorer.refreshPowerQueries(this._projectPath);
		trackModuleWriteForAgentReview(this._projectPath, pqAgentReviewKey(queryName), formula);
	}

	private async _handleMessage(msg: Record<string, unknown>): Promise<void> {
		if (this._disposed) { return; }
		const type = String(msg.type ?? '');
		try {
			switch (type) {
				case 'ready':
					this._lastPreview = undefined;
					if (this._pendingAutoPreview && this._selectedQueryName) {
						this._pendingAutoPreview = false;
						await this.refreshState(undefined, { activateTab: 'preview' });
						if (this._disposed) { return; }
						await this._runLivePreview(this._selectedQueryName);
					} else {
						await this.refreshState(uiT('ui.webviews.pqEditor.refreshedFromWorkbook'));
					}
					return;

				case 'refresh':
					this._lastPreview = undefined;
					await this.refreshState(uiT('ui.webviews.pqEditor.refreshedFromWorkbook'));
					return;

				case 'dirtyChanged': {
					if (this._disposed) { return; }
					this._isDirty = msg.dirty === true;
					this._panel.title = uiT(
						this._isDirty ? 'ui.webviews.pqEditor.panelTitleDirty' : 'ui.webviews.pqEditor.panelTitle',
						{ fileName: path.basename(this._projectPath) },
					);
					return;
				}

				case 'confirmDiscard': {
					const requestId = String(msg.requestId ?? '');
					const queryName = String(msg.queryName ?? this._selectedQueryName ?? 'current query');
					const saveLabel = uiT('ui.webviews.pqEditor.save');
					const discardLabel = uiT('ui.webviews.pqEditor.discardButton');
					const choice = await vscode.window.showWarningMessage(
						uiT('ui.webviews.pqEditor.unsavedPrompt', { queryName }),
						{ modal: true },
						saveLabel,
						discardLabel,
					);
					this._post({
						type: 'confirmDiscardResult',
						requestId,
						choice: choice === saveLabel ? 'save' : choice === discardLabel ? 'discard' : 'cancel',
					});
					return;
				}

				case 'analyzeFormula': {
					const formula = String(msg.formula ?? '');
					const diags = analyzeMFormula(formula).map((d) => {
						const prefix = formula.slice(0, d.start);
						const lines = prefix.split(/\r?\n/);
						return {
							code: d.code,
							severity: d.severity,
							message: d.message,
							start: d.start,
							end: d.end,
							line: lines.length,
							col: lines[lines.length - 1].length + 1,
						};
					});
					this._post({ type: 'diagnostics', diagnostics: diags });
					return;
				}

				case 'selectQuery':
					this._previewSeq++;
					cancelActivePowerQueryPreview();
					this._selectedQueryName = String(msg.queryName ?? '');
					this._lastPreview = undefined;
					await this.refreshState();
					return;

				case 'saveQuery': {
					const saveId = typeof msg.saveId === 'string' ? msg.saveId : undefined;
					const queryName = String(msg.queryName ?? this._selectedQueryName ?? '').trim();
					const formula = String(msg.formula ?? '');
					const description = typeof msg.description === 'string' ? msg.description : undefined;
					const groupId = msg.groupId === null ? null : typeof msg.groupId === 'string' ? msg.groupId : undefined;
					const isPrivate = typeof msg.isPrivate === 'boolean' ? msg.isPrivate : undefined;
					if (!queryName) {
						if (saveId) { this._post({ type: 'saveResult', saveId, ok: false }); }
						return;
					}
					await this._writeQuery(queryName, formula, { description, groupId, isPrivate });
					this._selectedQueryName = queryName;
					this._lastPreview = undefined;
					if (saveId) { this._post({ type: 'saveResult', saveId, ok: true }); }
					await this.refreshState(uiT('ui.webviews.pqEditor.savedStatus', { queryName }));
					return;
				}

				case 'formatFormula': {
					const formula = String(msg.formula ?? '');
					this._post({ type: 'formatted', formula: formatMFormula(formula) });
					return;
				}

				case 'openCodeView': {
					const queryName = String(msg.queryName ?? this._selectedQueryName ?? '');
					if (!queryName) { return; }
					const uri = encodePowerQueryUri(this._projectPath, queryName);
					const doc = await vscode.workspace.openTextDocument(uri);
					await vscode.languages.setTextDocumentLanguage(doc, 'powerquery');
					await vscode.window.showTextDocument(doc, { preview: false });
					return;
				}

				case 'previewInExcel': {
					const queryName = String(msg.queryName ?? this._selectedQueryName ?? '');
					if (!queryName) { return; }
					const draftFormula = typeof msg.draftFormula === 'string' ? msg.draftFormula : undefined;
					const stepName = typeof msg.stepName === 'string' && msg.stepName.trim() ? msg.stepName.trim() : undefined;
					const maxRows = typeof msg.maxRows === 'number' && msg.maxRows > 0 ? msg.maxRows : 100;
					await this._runLivePreview(queryName, { draftFormula, stepName, maxRows });
					return;
				}

				case 'cancelPreview': {
					cancelActivePowerQueryPreview();
					this._post({ type: 'previewDone', statusMessage: uiT('ui.webviews.pqEditor.previewCancelled') });
					return;
				}

				case 'copyPreviewText': {
					const text = String(msg.text ?? '');
					const label = String(msg.label ?? 'data');
					await vscode.env.clipboard.writeText(text);
					this._post({ type: 'status', message: uiT('ui.webviews.pqEditor.copiedToClipboard', { label }) });
					return;
				}

				case 'newQuery': {
					const kind = msg.kind === 'parameter' ? 'parameter' : 'query';
					const name = await this._promptUniqueQueryName(
						kind === 'parameter'
							? uiT('ui.webviews.pqEditor.promptNewParameterName')
							: uiT('ui.webviews.pqEditor.promptNewQueryName'),
						kind === 'parameter' ? 'Param' : 'Query',
						{ numericSuffix: true },
					);
					if (!name) { return; }
					const formula = kind === 'parameter'
						? '"Value" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]'
						: 'let\r\n    Source = #table({"Column1", "Column2"}, {{"A", 1}, {"B", 2}})\r\nin\r\n    Source';
					await this._writeQuery(name, formula);
					this._selectedQueryName = name;
					this._lastPreview = undefined;
					await this.refreshState(uiT('ui.webviews.pqEditor.createdQueryStatus', { name }));
					return;
				}

				case 'newDatabaseQuery': {
					const dbItems: Array<vscode.QuickPickItem & { dbKind: DatabaseQueryKind; defaultName: string }> = [
						{
							label: 'SQL Server',
							description: 'Sql.Database(server, database)',
							dbKind: 'sqlServer',
							defaultName: 'SqlServerQuery',
						},
						{
							label: 'SQLite (via ODBC)',
							description: 'Odbc.DataSource / Odbc.Query (requires SQLite3 ODBC Driver)',
							dbKind: 'sqlite',
							defaultName: 'SqliteQuery',
						},
						{
							label: 'ODBC (DSN / Connection String)',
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
					if (!dbChoice) { return; }

					const spec: DatabaseQuerySpec = { kind: dbChoice.dbKind };
					let suggestedName = dbChoice.defaultName;

					if (dbChoice.dbKind === 'sqlServer' || dbChoice.dbKind === 'postgresql' || dbChoice.dbKind === 'mysql') {
						const server = await vscode.window.showInputBox({
							title: uiT('ui.webviews.pqEditor.promptServerTitle', { connector: dbChoice.label }),
							prompt: uiT('ui.webviews.pqEditor.promptServer'),
							value: 'localhost',
							placeHolder: dbChoice.dbKind === 'sqlServer' ? 'e.g. localhost or SERVER\\SQLEXPRESS' : 'e.g. localhost',
						});
						if (server === undefined || !server.trim()) { return; }
						const database = await vscode.window.showInputBox({
							title: uiT('ui.webviews.pqEditor.promptDatabaseTitle', { connector: dbChoice.label }),
							prompt: uiT('ui.webviews.pqEditor.promptDatabase'),
							placeHolder: 'e.g. SalesDB',
						});
						if (database === undefined || !database.trim()) { return; }
						const sqlQuery = await vscode.window.showInputBox({
							title: uiT('ui.webviews.pqEditor.promptOptionalSqlTitle', { connector: dbChoice.label }),
							prompt: uiT('ui.webviews.pqEditor.promptOptionalNativeSql'),
							placeHolder: 'e.g. SELECT TOP 100 * FROM dbo.Orders',
						});
						if (sqlQuery === undefined) { return; }
						spec.server = server.trim();
						spec.database = database.trim();
						if (sqlQuery.trim()) { spec.sqlQuery = sqlQuery.trim(); }
						suggestedName = database.trim();
					} else if (dbChoice.dbKind === 'sqlite') {
						const picked = await vscode.window.showOpenDialog({
							title: uiT('ui.webviews.pqEditor.selectSqliteTitle'),
							canSelectMany: false,
							filters: { 'SQLite Databases': ['db', 'sqlite', 'sqlite3'], 'All Files': ['*'] },
						});
						if (!picked || picked.length === 0) { return; }
						const filePath = picked[0].fsPath;
						const sqlQuery = await vscode.window.showInputBox({
							title: uiT('ui.webviews.pqEditor.promptOptionalSqlTitle', { connector: 'SQLite (ODBC)' }),
							prompt: uiT('ui.webviews.pqEditor.promptOptionalSql'),
							placeHolder: 'e.g. SELECT * FROM items LIMIT 100',
						});
						if (sqlQuery === undefined) { return; }
						spec.filePath = filePath;
						if (sqlQuery.trim()) { spec.sqlQuery = sqlQuery.trim(); }
						suggestedName = path.basename(filePath, path.extname(filePath)) || dbChoice.defaultName;
					} else if (dbChoice.dbKind === 'access') {
						const picked = await vscode.window.showOpenDialog({
							title: uiT('ui.webviews.pqEditor.selectAccessTitle'),
							canSelectMany: false,
							filters: { 'Access Databases': ['accdb', 'mdb'], 'All Files': ['*'] },
						});
						if (!picked || picked.length === 0) { return; }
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
								? 'e.g. dsn=MyDsn or Driver={SQLite3 ODBC Driver};Database=C:\\data\\app.db;'
								: 'e.g. Provider=MSOLEDBSQL;Data Source=localhost;Initial Catalog=MyDB;',
						});
						if (connectionString === undefined || !connectionString.trim()) { return; }
						const sqlQuery = await vscode.window.showInputBox({
							title: uiT('ui.webviews.pqEditor.promptOptionalSqlTitle', { connector: dbChoice.label }),
							prompt: uiT('ui.webviews.pqEditor.promptOptionalSql'),
							placeHolder: 'e.g. SELECT * FROM MyTable',
						});
						if (sqlQuery === undefined) { return; }
						spec.connectionString = connectionString.trim();
						if (sqlQuery.trim()) { spec.sqlQuery = sqlQuery.trim(); }
					} else if (dbChoice.dbKind === 'oracle') {
						const server = await vscode.window.showInputBox({
							title: uiT('ui.webviews.pqEditor.promptServerTitle', { connector: 'Oracle' }),
							prompt: uiT('ui.webviews.pqEditor.promptOracleServer'),
							placeHolder: 'e.g. localhost:1521/ORCL',
						});
						if (server === undefined || !server.trim()) { return; }
						const sqlQuery = await vscode.window.showInputBox({
							title: uiT('ui.webviews.pqEditor.promptOptionalSqlTitle', { connector: 'Oracle' }),
							prompt: uiT('ui.webviews.pqEditor.promptOptionalNativeSql'),
							placeHolder: 'e.g. SELECT * FROM HR.EMPLOYEES FETCH FIRST 100 ROWS ONLY',
						});
						if (sqlQuery === undefined) { return; }
						spec.server = server.trim();
						if (sqlQuery.trim()) { spec.sqlQuery = sqlQuery.trim(); }
					}

					const name = await this._promptUniqueQueryName(
						uiT('ui.webviews.pqEditor.promptDbQueryName'),
						suggestedName,
						{ title: uiT('ui.webviews.pqEditor.newDbQueryTitle') },
					);
					if (!name) { return; }

					const formula = buildDatabaseQueryFormula(spec);
					await this._writeQuery(name, formula);
					this._selectedQueryName = name;
					this._lastPreview = undefined;
					await this.refreshState(uiT('ui.webviews.pqEditor.createdDbQueryStatus', { name }));
					return;
				}

				case 'duplicateQuery': {
					const queryName = String(msg.queryName ?? this._selectedQueryName ?? '');
					if (!queryName) { return; }
					const detail = await this._bridge.call<PowerQueryDetail>('readPowerQuery', {
						path: this._projectPath,
						query: queryName,
					});
					const copyName = await this._promptUniqueQueryName(
						uiT('ui.webviews.pqEditor.promptDuplicateAs', { queryName }),
						queryName,
					);
					if (!copyName) { return; }
					await this._writeQuery(copyName, detail.formula, {
						description: detail.description,
						groupId: detail.groupId,
						isPrivate: detail.isPrivate,
					});
					this._selectedQueryName = copyName;
					this._lastPreview = undefined;
					await this.refreshState(uiT('ui.webviews.pqEditor.duplicatedStatus', { queryName, copyName }));
					return;
				}

				case 'renameQuery': {
					const oldName = String(msg.queryName ?? this._selectedQueryName ?? '');
					if (!oldName) { return; }
					const newName = typeof msg.newName === 'string' && msg.newName.trim()
						? msg.newName.trim()
						: (await vscode.window.showInputBox({
							prompt: uiT('ui.webviews.pqEditor.promptRenameQueryTo', { oldName }),
							value: oldName,
						}))?.trim();
					if (!newName || newName === oldName) { return; }
					await runWriteWithHostCoordination(
						this._projectPath,
						() => this._bridge.call('renamePowerQuery', {
							path: this._projectPath,
							query: oldName,
							newName,
							updateReferences: true,
						}),
						this._log,
					);
					this._selectedQueryName = newName;
					this._lastPreview = undefined;
					this._selfWriting = true;
					try {
						this._pqFs.notifyQueryChanged(this._projectPath, oldName);
						this._pqFs.notifyQueryChanged(this._projectPath, newName);
					} finally {
						this._selfWriting = false;
					}
					this._explorer.refreshPowerQueries(this._projectPath);
					renamePendingAgentReview(this._projectPath, pqAgentReviewKey(oldName), pqAgentReviewKey(newName));
					await this.refreshState(uiT('ui.webviews.pqEditor.renamedQueryStatus', { oldName, newName }));
					return;
				}

				case 'deleteQuery': {
					const queryName = String(msg.queryName ?? this._selectedQueryName ?? '');
					if (!queryName) { return; }
					const deleteLabel = uiT('ui.webviews.pqEditor.delete');
					const confirm = await vscode.window.showWarningMessage(
						uiT('ui.webviews.pqEditor.confirmDeleteQuery', {
							queryName,
							fileName: path.basename(this._projectPath),
						}),
						{ modal: true },
						deleteLabel,
					);
					if (confirm !== deleteLabel) { return; }
					await runWriteWithHostCoordination(
						this._projectPath,
						() => this._bridge.call('deletePowerQuery', {
							path: this._projectPath,
							query: queryName,
						}),
						this._log,
					);
					this._selectedQueryName = undefined;
					this._lastPreview = undefined;
					this._selfWriting = true;
					try {
						this._pqFs.notifyQueryChanged(this._projectPath, queryName);
					} finally {
						this._selfWriting = false;
					}
					this._explorer.refreshPowerQueries(this._projectPath);
					discardPendingAgentReview(this._projectPath, pqAgentReviewKey(queryName));
					await this.refreshState(uiT('ui.webviews.pqEditor.deletedQueryStatus', { queryName }));
					return;
				}

				case 'newGroup': {
					const name = await vscode.window.showInputBox({ prompt: uiT('ui.webviews.pqEditor.promptNewGroupName') });
					if (!name?.trim()) { return; }
					await runWriteWithHostCoordination(
						this._projectPath,
						() => this._bridge.call('managePowerQueryGroup', {
							path: this._projectPath,
							action: 'upsert',
							name: name.trim(),
						}),
						this._log,
					);
					this._explorer.refreshPowerQueries(this._projectPath);
					await this.refreshState(uiT('ui.webviews.pqEditor.createdGroupStatus', { name: name.trim() }));
					return;
				}

				case 'renameGroup': {
					const groupId = String(msg.groupId ?? '').trim();
					const currentName = String(msg.currentName ?? '').trim();
					if (!groupId) { return; }
					const nextName = (await vscode.window.showInputBox({
						prompt: uiT('ui.webviews.pqEditor.promptRenameGroupTo', { groupName: currentName || groupId }),
						value: currentName,
					}))?.trim();
					if (!nextName || nextName === currentName) { return; }
					await runWriteWithHostCoordination(
						this._projectPath,
						() => this._bridge.call('managePowerQueryGroup', {
							path: this._projectPath,
							action: 'upsert',
							id: groupId,
							name: nextName,
						}),
						this._log,
					);
					this._explorer.refreshPowerQueries(this._projectPath);
					await this.refreshState(uiT('ui.webviews.pqEditor.renamedGroupStatus', { name: nextName }));
					return;
				}

				case 'deleteGroup': {
					const groupId = String(msg.groupId ?? '').trim();
					const groupName = String(msg.groupName ?? groupId).trim();
					if (!groupId) { return; }
					const deleteGroupLabel = uiT('ui.webviews.pqEditor.deleteGroupButton');
					const confirm = await vscode.window.showWarningMessage(
						uiT('ui.webviews.pqEditor.confirmDeleteGroup', { groupName }),
						{ modal: true },
						deleteGroupLabel,
					);
					if (confirm !== deleteGroupLabel) { return; }
					await runWriteWithHostCoordination(
						this._projectPath,
						() => this._bridge.call('managePowerQueryGroup', {
							path: this._projectPath,
							action: 'delete',
							id: groupId,
						}),
						this._log,
					);
					this._explorer.refreshPowerQueries(this._projectPath);
					await this.refreshState(uiT('ui.webviews.pqEditor.deletedGroupStatus', { groupName }));
					return;
				}

				case 'applyStepMutation': {
					const queryName = String(msg.queryName ?? this._selectedQueryName ?? '');
					const op = String(msg.op ?? '');
					if (!queryName) { return; }
					const detail = await this._bridge.call<PowerQueryDetail>('readPowerQuery', {
						path: this._projectPath,
						query: queryName,
					});
					const extractedSteps = extractAppliedSteps(detail.formula);
					let resultStepName = extractedSteps.find((s) => s.isResult)?.name;
					const steps = extractedSteps.map((s) => ({
						name: s.name,
						expression: s.expression,
					}));
					const idx = typeof msg.index === 'number' ? msg.index : steps.length - 1;
					let focusStepIndex = idx;

					if (op === 'updateExpression') {
						if (idx < 0 || idx >= steps.length) { return; }
						const nextExpr = String(msg.expression ?? steps[idx].expression);
						if (nextExpr === steps[idx].expression) { return; }
						steps[idx].expression = nextExpr;
					} else if (op === 'renameStep') {
						if (idx < 0 || idx >= steps.length) { return; }
						const oldStep = steps[idx].name;
						const newStep = (await vscode.window.showInputBox({
							prompt: uiT('ui.webviews.pqEditor.promptRenameStepTo', { oldStep }),
							value: oldStep,
						}))?.trim();
						if (!newStep || newStep === oldStep) { return; }
						if (steps.some((s, i) => i !== idx && s.name.toLowerCase() === newStep.toLowerCase())) {
							this._post({ type: 'error', message: uiT('ui.webviews.pqEditor.stepAlreadyExists', { stepName: newStep }) });
							return;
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
						if (idx < 0 || idx >= steps.length || steps.length <= 1) { return; }
						const removed = steps[idx].name;
						const fallback = idx > 0 ? steps[idx - 1].name : undefined;
						if (!fallback) {
							const refProbe = '__XLIDE_REF_PROBE__';
							const referencedBy = steps.find(
								(s, j) => j !== idx && renameIdentifierInMExpression(s.expression, removed, refProbe) !== s.expression,
							);
							if (referencedBy) {
								this._post({
									type: 'error',
									message: uiT('ui.webviews.pqEditor.cannotDeleteFirstStep', {
										stepName: removed,
										referencedBy: referencedBy.name,
									}),
								});
								return;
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
						if (idx <= 0 || idx >= steps.length) { return; }
						if (!swapAdjacentSteps(steps, idx - 1)) {
							this._post({
								type: 'error',
								message: uiT('ui.webviews.pqEditor.cannotMoveStepAbove', {
									stepName: steps[idx].name,
									otherStep: steps[idx - 1].name,
								}),
							});
							return;
						}
						focusStepIndex = idx - 1;
					} else if (op === 'moveDown') {
						if (idx < 0 || idx >= steps.length - 1) { return; }
						if (!swapAdjacentSteps(steps, idx)) {
							this._post({
								type: 'error',
								message: uiT('ui.webviews.pqEditor.cannotMoveStepBelow', {
									stepName: steps[idx].name,
									otherStep: steps[idx + 1].name,
								}),
							});
							return;
						}
						focusStepIndex = idx + 1;
					} else if (op === 'addQuickStep') {
						if (steps.length === 0) {
							steps.push({ name: 'Source', expression: detail.formula.trim() || '#table({}, {})' });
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
							steps.push({ name: 'Source', expression: detail.formula.trim() || '#table({}, {})' });
						}
						const afterIdx = typeof msg.afterStepIndex === 'number' && msg.afterStepIndex >= 0 && msg.afterStepIndex < steps.length
							? msg.afterStepIndex
							: steps.length - 1;
						const action = String(msg.action ?? '');
						const col = String(msg.column ?? '');
						if (!col) { return; }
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
							if (!nextName || nextName === col) { return; }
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
							return;
						}
						focusStepIndex = insertStepAfter(steps, afterIdx, newStep);
					} else {
						return;
					}

					const wasLivePreview = this._lastPreview?.source === 'excel-com';
					const shouldAutoRefresh = msg.autoRefreshPreview === true && wasLivePreview;
					const maxRows = typeof msg.maxRows === 'number' && msg.maxRows > 0 ? msg.maxRows : 100;
					const nextFormula = buildLetFormula(steps, resultStepName);
					await this._writeQuery(queryName, nextFormula);
					this._lastPreview = undefined;
					if (shouldAutoRefresh) {
						const focusStepName = focusStepIndex < steps.length - 1 ? steps[focusStepIndex]?.name : undefined;
						await this.refreshState(uiT('ui.webviews.pqEditor.updatedStepsStatus', { queryName }), { focusStepIndex });
						await this._runLivePreview(queryName, { stepName: focusStepName, maxRows });
					} else {
						await this.refreshState(uiT('ui.webviews.pqEditor.updatedStepsStatus', { queryName }), { focusStepIndex });
					}
					return;
				}
			}
		} catch (err) {
			if (type === 'saveQuery' && typeof msg.saveId === 'string') {
				this._post({ type: 'saveResult', saveId: msg.saveId, ok: false });
			}
			this._post({ type: 'error', message: errorMessage(err) });
		}
	}

	private _renderShellHtml(): string {
		return renderPowerQueryEditorShellHtmlForTest(this._projectPath);
	}

	dispose(): void {
		if (this._disposed) { return; }
		this._disposed = true;
		const key = projectIdentityKey(this._projectPath);
		if (openPanels.get(key) === this) {
			openPanels.delete(key);
		}
		if (openPanels.size === 0) {
			void disposeExcelPreviewSession();
		} else {
			cancelActivePowerQueryPreview();
		}
		for (const d of this._disposables.splice(0)) {
			d.dispose();
		}
		this._panel.dispose();
	}
}

export function renderPowerQueryEditorShellHtmlForTest(projectPath: string): string {
	const nonce = randomNonce();
	const csp = [
		"default-src 'none'",
		`style-src 'nonce-${nonce}'`,
		`script-src 'nonce-${nonce}'`,
	].join('; ');
	const lang = escapeAttr(getActiveUiLanguage());
	const dir = getActiveUiTextDirection();
	const title = escapeHtml(uiT('ui.webviews.pqEditor.htmlTitle', { fileName: path.basename(projectPath) }));
	const i18nJson = scriptJson(getUiMessageSlice('ui.webviews.pqEditor.'));
	let markupHtml = `<!DOCTYPE html>
<html lang="${lang}" dir="${dir}">
<head>
<meta charset="UTF-8" />
<meta http-equiv="Content-Security-Policy" content="${csp}" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>${title}</title>
<style nonce="${nonce}">
  :root {
    --bg: var(--vscode-editor-background);
    --fg: var(--vscode-editor-foreground);
    --muted: var(--vscode-descriptionForeground);
    --border: var(--vscode-panel-border, #333);
    --side: var(--vscode-sideBar-background);
    --input-bg: var(--vscode-input-background);
    --input-fg: var(--vscode-input-foreground);
    --btn-bg: var(--vscode-button-background);
    --btn-fg: var(--vscode-button-foreground);
    --btn-sec-bg: var(--vscode-button-secondaryBackground);
    --btn-sec-fg: var(--vscode-button-secondaryForeground);
    --hover: var(--vscode-list-hoverBackground);
    --active: var(--vscode-list-activeSelectionBackground);
    --active-fg: var(--vscode-list-activeSelectionForeground);
    --focus: var(--vscode-focusBorder, #007fd4);
    --err-bg: var(--vscode-inputValidation-errorBackground, #5a1d1d);
    --err-border: var(--vscode-inputValidation-errorBorder, #be1100);
    --err-fg: var(--vscode-errorForeground, #f48771);
    --warn-fg: var(--vscode-editorWarning-foreground, #cca700);
    --info-fg: var(--vscode-editorInfo-foreground, #3794ff);
    --accent: #217346;
  }
  * { box-sizing: border-box; }
  body { margin: 0; padding: 0; font-family: var(--vscode-font-family); font-size: 13px; line-height: 1.45; color: var(--fg); background: var(--bg); height: 100vh; display: flex; flex-direction: column; overflow: hidden; }
  :lang(vi), :lang(hi), :lang(mr), :lang(bn), :lang(te), :lang(ar), :lang(arz) { line-height: 1.6; }
  :lang(ur) { line-height: 1.78; }
  :focus-visible { outline: 2px solid var(--focus); outline-offset: 1px; }
  .ribbon { display: flex; flex-wrap: wrap; align-items: center; gap: 6px; padding: 8px 12px; background: var(--side); border-bottom: 1px solid var(--border); }
  .ribbon-group { display: flex; flex-wrap: wrap; align-items: center; gap: 4px; padding-inline-end: 8px; border-inline-end: 1px solid var(--border); }
  .ribbon-group:last-child { border-inline-end: none; }
  .ribbon button { white-space: nowrap; }
  button { background: var(--btn-sec-bg); color: var(--btn-sec-fg); border: 1px solid transparent; border-radius: 3px; padding: 4px 8px; cursor: pointer; font-size: 12px; }
  button:hover:not(:disabled) { filter: brightness(1.12); }
  button:disabled { opacity: 0.45; cursor: not-allowed; }
  button.primary { background: var(--btn-bg); color: var(--btn-fg); }
  button.pq-green { background: var(--accent); color: #fff; }
  button.dirty-pulse { box-shadow: 0 0 0 1px var(--focus); font-weight: 600; }
  .error-banner { display: none; align-items: center; justify-content: space-between; gap: 8px; padding: 6px 12px; background: var(--err-bg); border-bottom: 1px solid var(--err-border); color: var(--fg); font-size: 12px; }
  .error-banner.visible { display: flex; }
  .error-banner button { background: transparent; color: var(--fg); border: none; padding: 2px 6px; font-size: 14px; }
  .formula-bar { display: flex; flex-wrap: wrap; align-items: flex-start; gap: 8px; padding: 8px 12px; background: var(--side); flex-shrink: 0; min-width: 0; }
  .fx-badge { display: inline-flex; align-items: center; justify-content: center; font-style: italic; font-weight: 700; color: var(--fg); background: var(--bg); border: 1px solid var(--border); border-left: 3px solid var(--accent); border-radius: 3px; font-family: Georgia, serif; font-size: 13px; min-height: 32px; height: auto; padding: 4px 8px; flex-shrink: 0; }
  #fxStepLabel { display: inline-flex; align-items: center; min-height: 32px; height: auto; padding: 4px 8px; padding-block: 4px; max-width: 170px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; flex-shrink: 0; font-size: 11px; font-weight: 600; color: var(--fg); background: var(--bg); border: 1px solid var(--border); border-radius: 3px; }
  #fxStepLabel:empty { display: none; }
  .formula-input { flex: 1 1 180px; min-width: 0; font-family: var(--vscode-editor-font-family, Consolas, monospace); font-size: 13px; line-height: 1.45; background: var(--input-bg); color: var(--input-fg); border: 1px solid var(--vscode-input-border, var(--border)); border-radius: 3px; padding: 5px 10px; resize: none; overflow-y: hidden; height: var(--fx-h, 32px); min-height: 32px; max-height: 280px; }
  .formula-input:focus { border-color: var(--focus); box-shadow: 0 0 0 1px var(--focus); outline: none; }
  .formula-input.expanded { overflow-y: auto; }
  .formula-input:disabled { opacity: 0.55; }
  .formula-bar button { min-height: 32px; height: auto; padding-block: 4px; flex-shrink: 0; white-space: nowrap; }
  .sash { position: relative; flex-shrink: 0; background: var(--border); display: flex; align-items: center; justify-content: center; user-select: none; touch-action: none; transition: background 0.12s; z-index: 5; }
  .sash:hover, .sash.dragging, .sash:focus-visible { background: var(--vscode-sash-hoverBorder, var(--focus)); outline: none; }
  .sash-v { width: 6px; cursor: col-resize; background: transparent; }
  .sash-v::before { content: ''; position: absolute; top: 0; bottom: 0; left: 50%; width: 1px; background: var(--border); transform: translateX(-50%); transition: width 0.12s, background 0.12s; }
  .sash-v:hover::before, .sash-v.dragging::before, .sash-v:focus-visible::before { width: 3px; background: var(--vscode-sash-hoverBorder, var(--focus)); }
  .sash-h { height: 6px; width: 100%; cursor: row-resize; background: transparent; }
  .sash-h::before { content: ''; position: absolute; left: 0; right: 0; top: 50%; height: 1px; background: var(--border); transform: translateY(-50%); transition: height 0.12s, background 0.12s; }
  .sash-h:hover::before, .sash-h.dragging::before, .sash-h:focus-visible::before { height: 3px; background: var(--vscode-sash-hoverBorder, var(--focus)); }
  .sash-grip { position: relative; z-index: 1; display: flex; align-items: center; justify-content: center; color: var(--muted); opacity: 0.65; pointer-events: none; transition: opacity 0.12s, color 0.12s; }
  .sash:hover .sash-grip, .sash.dragging .sash-grip, .sash:focus-visible .sash-grip { opacity: 1; color: var(--fg); }
  body.resizing-col, body.resizing-col * { cursor: col-resize !important; user-select: none !important; }
  body.resizing-row, body.resizing-row * { cursor: row-resize !important; user-select: none !important; }
  .workspace { flex: 1; display: grid; direction: ltr; grid-template-columns: var(--left-w, 240px) 6px minmax(240px, 1fr) 6px var(--right-w, 320px); min-height: 0; min-width: 0; }
  [dir="rtl"] .pane { direction: rtl; }
  @media (max-width: 860px) {
    .workspace { grid-template-columns: minmax(140px, var(--left-w, 200px)) 6px minmax(200px, 1fr); grid-template-rows: 1fr 220px; }
    #sashRight { display: none; }
    .pane-settings { grid-column: 1 / -1; border-top: 1px solid var(--border); }
  }
  .pane { display: flex; flex-direction: column; min-height: 0; min-width: 0; overflow: hidden; }
  .pane-header { padding: 7px 10px; font-weight: 600; font-size: 11px; letter-spacing: 0.03em; color: var(--muted); background: var(--side); border-bottom: 1px solid var(--border); display: flex; justify-content: space-between; align-items: center; gap: 6px; flex-shrink: 0; min-width: 0; overflow-wrap: break-word; }
  .pane-body { flex: 1; overflow: auto; padding: 6px; min-height: 0; min-width: 0; }
  .pane-queries .pane-body, .pane-settings .pane-body { overflow-x: hidden; }
  .search-box { width: 100%; padding: 4px 7px; margin-bottom: 6px; background: var(--input-bg); color: var(--input-fg); border: 1px solid var(--border); border-radius: 3px; font-size: 12px; }
  .q-item, .step-item { display: flex; align-items: center; justify-content: space-between; gap: 6px; padding: 5px 8px; border-radius: 3px; cursor: pointer; margin-bottom: 2px; min-width: 0; }
  .q-item.in-group { padding-inline-start: 20px; position: relative; }
  .q-item.in-group::before { content: ''; position: absolute; inset-inline-start: 10px; top: 3px; bottom: 3px; width: 1px; background: var(--border); opacity: 0.7; }
  .q-name, .step-label { flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; line-height: 1.5; padding-block: 1px; unicode-bidi: isolate; }
  .q-item:hover, .step-item:hover { background: var(--hover); }
  .q-item.selected, .step-item.selected { background: var(--active); color: var(--active-fg); }
  .q-item.selected.in-group::before { background: var(--active-fg); opacity: 0.45; }
  .q-meta { font-size: 11px; opacity: 0.75; flex-shrink: 0; white-space: nowrap; font-variant-numeric: tabular-nums; }
  .group-hdr { display: flex; align-items: center; justify-content: space-between; gap: 6px; font-size: 11px; font-weight: 600; color: var(--muted); padding: 6px 6px 4px; margin-top: 4px; letter-spacing: 0.02em; user-select: none; min-width: 0; }
  .group-hdr:first-child { margin-top: 0; }
  .group-hdr.collapsible { cursor: pointer; border-radius: 3px; }
  .group-hdr.collapsible:hover { background: var(--hover); color: var(--fg); }
  .group-hdr-label { display: flex; align-items: center; gap: 5px; flex: 1; min-width: 0; overflow: hidden; }
  .group-chevron { width: 12px; text-align: center; flex-shrink: 0; font-size: 10px; }
  [dir="rtl"] .group-chevron { display: inline-block; transform: scaleX(-1); }
  .group-name { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; min-width: 0; line-height: 1.5; padding-block: 1px; }
  .group-count { flex-shrink: 0; font-weight: 400; opacity: 0.75; font-variant-numeric: tabular-nums; }
  .group-actions { display: flex; align-items: center; gap: 2px; flex-shrink: 0; opacity: 0; transition: opacity 0.12s; }
  .group-hdr:hover .group-actions, .group-hdr:focus-within .group-actions { opacity: 1; }
  .group-actions button { width: 18px; height: 18px; padding: 0; display: inline-flex; align-items: center; justify-content: center; font-size: 11px; line-height: 1; }
  td.cell-empty { color: var(--muted); font-style: italic; }
  .tabs { display: flex; gap: 2px; padding: 0 8px; background: var(--side); border-bottom: 1px solid var(--border); overflow-x: auto; flex-shrink: 0; }
  .tab { padding: 7px 12px; cursor: pointer; font-size: 12px; border: none; background: transparent; color: var(--fg); border-bottom: 2px solid transparent; border-radius: 0; opacity: 0.8; white-space: nowrap; flex-shrink: 0; }
  .tab.active { border-bottom-color: var(--accent); opacity: 1; font-weight: 600; }
  .center-content { flex: 1; overflow: auto; padding: 10px; display: flex; flex-direction: column; }
  .preview-bar { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 6px; margin-bottom: 6px; font-size: 11px; color: var(--muted); }
  .preview-tools { display: flex; flex-wrap: wrap; align-items: center; gap: 6px; margin-bottom: 6px; }
  .preview-tools input, .preview-tools select { background: var(--input-bg); color: var(--input-fg); border: 1px solid var(--border); border-radius: 3px; padding: 3px 6px; font-size: 11px; }
  .preview-tools input { min-width: 140px; flex: 1; max-width: 240px; }
  .preview-tools button { font-size: 11px; padding: 3px 6px; white-space: nowrap; }
  .badge { display: inline-block; line-height: 1.4; padding: 2px 6px; border-radius: 10px; font-size: 10px; font-weight: 600; background: var(--side); border: 1px solid var(--border); color: var(--fg); }
  .badge.excel { border-color: var(--accent); color: #3fb950; }
  .badge.warn { border-color: var(--warn-fg); color: var(--warn-fg); }
  .spinner { display: inline-block; width: 14px; height: 14px; border: 2px solid var(--border); border-top-color: var(--focus); border-radius: 50%; animation: spin 0.8s linear infinite; vertical-align: middle; margin-inline-end: 6px; }
  @keyframes spin { to { transform: rotate(360deg); } }
  table.grid { border-collapse: collapse; width: 100%; font-size: 12px; }
  table.grid th, table.grid td { border: 1px solid var(--border); line-height: 1.45; padding: 5px 8px; text-align: start; white-space: nowrap; max-width: 260px; overflow: hidden; text-overflow: ellipsis; }
  table.grid td { unicode-bidi: plaintext; }
  #btnClearPreviewFilter { margin-inline-start: 8px; }
  table.grid.wrap-cells td { white-space: pre-wrap; word-break: break-word; max-width: 420px; }
  .step-banner { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 8px; padding: 5px 10px; margin-bottom: 6px; border-radius: 3px; background: var(--side); border: 1px solid var(--focus); font-size: 11px; }
  #btnPreviewFinal, #btnRenameQ { flex-shrink: 0; white-space: nowrap; }
  .preview-tools label.chk { display: inline-flex; align-items: center; gap: 4px; font-size: 11px; color: var(--muted); cursor: pointer; white-space: nowrap; }
  table.grid th { background: var(--side); position: sticky; top: 0; font-weight: 600; cursor: pointer; user-select: none; z-index: 2; }
  table.grid th:hover { background: var(--hover); }
  table.grid th.rn, table.grid td.rn { color: var(--muted); width: 36px; text-align: right; background: var(--side); cursor: default; }
  .th-top { display: flex; align-items: center; justify-content: space-between; gap: 4px; }
  .type-pill { font-size: 9px; font-weight: 700; padding: 0 4px; border-radius: 2px; border: 1px solid var(--border); color: var(--muted); font-family: monospace; flex-shrink: 0; }
  .qual-bar { display: flex; height: 3px; width: 100%; margin-top: 3px; border-radius: 2px; overflow: hidden; background: var(--border); }
  .qual-ok { background: #3fb950; }
  .qual-empty { background: #8b949e; }
  .qual-err { background: var(--err-fg); }
  .qual-meta { font-size: 9px; font-weight: 400; color: var(--muted); margin-top: 2px; }
  .ctx-menu { position: fixed; z-index: 9999; min-width: 190px; max-width: calc(100vw - 12px); max-height: calc(100vh - 12px); overflow-y: auto; background: var(--vscode-menu-background, var(--side)); color: var(--vscode-menu-foreground, var(--fg)); border: 1px solid var(--vscode-menu-border, var(--border)); border-radius: 4px; box-shadow: 0 4px 14px rgba(0,0,0,0.35); padding: 4px 0; display: none; font-size: 12px; }
  .ctx-menu.visible { display: block; }
  .ctx-item { padding: 5px 12px; cursor: pointer; display: flex; justify-content: space-between; gap: 10px; }
  .ctx-item:hover { background: var(--active); color: var(--active-fg); }
  .ctx-sep { height: 1px; background: var(--border); margin: 4px 0; }
  .ctx-hdr { padding: 3px 12px; font-size: 10px; color: var(--muted); font-weight: 600; overflow-wrap: anywhere; }
  .cycle-warn { padding: 6px 10px; margin-bottom: 8px; border-radius: 3px; background: var(--err-bg); border: 1px solid var(--err-border); font-size: 11px; }
  .code-toolbar { display: flex; align-items: center; justify-content: space-between; gap: 6px; margin-bottom: 6px; flex-wrap: wrap; }
  .code-area { width: 100%; flex: 1; min-height: 120px; font-family: var(--vscode-editor-font-family, Consolas, monospace); font-size: 13px; background: var(--input-bg); color: var(--input-fg); border: 1px solid var(--border); border-radius: 3px; padding: 10px; resize: none; tab-size: 4; }
  .diag-sash { margin: 2px 0; }
  .diag-list { height: var(--diag-h, 120px); min-height: 60px; max-height: 320px; overflow: auto; border: 1px solid var(--border); border-radius: 3px; background: var(--side); font-size: 11px; flex-shrink: 0; }
  .diag-row { padding: 4px 8px; cursor: pointer; display: flex; gap: 8px; border-bottom: 1px solid var(--border); }
  .diag-row:last-child { border-bottom: none; }
  .diag-row:hover { background: var(--hover); }
  .diag-sev-error { color: var(--err-fg); font-weight: 600; }
  .diag-sev-warning { color: var(--warn-fg); font-weight: 600; }
  .diag-sev-info { color: var(--info-fg); }
  .prop-row { margin-bottom: 8px; }
  .prop-row label { display: block; font-size: 11px; color: var(--muted); margin-bottom: 3px; }
  .prop-row input, .prop-row select, .prop-row textarea { width: 100%; background: var(--input-bg); color: var(--input-fg); border: 1px solid var(--border); border-radius: 3px; padding: 4px 6px; font-size: 12px; font-family: inherit; }
  .prop-name-row { display: flex; gap: 4px; align-items: center; }
  .prop-name-row input { flex: 1; min-width: 0; }
  .prop-row-check { display: flex; gap: 6px; align-items: center; }
  .prop-row-check input[type="checkbox"] { width: auto; flex: 0 0 auto; margin: 0; }
  .prop-row-check label { display: inline; margin: 0; cursor: pointer; }
  .prop-actions { display: flex; flex-wrap: wrap; gap: 4px; margin-bottom: 12px; }
  .steps-hdr { margin: 0 -6px 6px; }
  .step-actions { display: flex; gap: 2px; flex-shrink: 0; opacity: 0.72; transition: opacity 0.12s; }
  .step-item:hover .step-actions, .step-item.selected .step-actions, .step-item:focus-within .step-actions { opacity: 1; }
  .step-actions button { padding: 1px 5px; font-size: 11px; }
  .status-bar { padding: 4px 12px; font-size: 11px; color: var(--muted); background: var(--side); border-top: 1px solid var(--border); display: flex; justify-content: space-between; align-items: center; gap: 12px; flex-shrink: 0; }
  .status-bar span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; min-width: 0; line-height: 1.5; padding-block: 1px; }
  #workbookLabel { flex-shrink: 0; max-width: 40%; }
  #propName { unicode-bidi: isolate; }
  .formula-bar, #fxStepLabel, #fxInput, #codeEditor, .dep-svg, .q-meta, #workbookLabel, .type-pill, .qual-meta, td.rn { direction: ltr; unicode-bidi: isolate; }
  #fxInput, #codeEditor { text-align: left; }
  .empty-state { padding: 24px; color: var(--muted); text-align: center; }
  .empty-actions { display: flex; flex-wrap: wrap; justify-content: center; gap: 8px; margin-top: 10px; }
  .dep-wrap { overflow: auto; flex: 1; }
  .dep-svg { display: block; }
  .dep-node { cursor: pointer; }
  .dep-summary { margin-bottom: 8px; font-size: 11px; color: var(--muted); }
  .code-toolbar-actions { display: flex; flex-wrap: wrap; gap: 6px; }
  .hidden { display: none; }
</style>
</head>
<body>
  <div class="ribbon" role="toolbar" aria-label="Power Query actions">
    <div class="ribbon-group">
      <button id="btnNewQuery" class="pq-green">+ Query</button>
      <button id="btnNewDbQuery">+ Database</button>
      <button id="btnNewParam">+ Parameter</button>
      <button id="btnNewGroup">+ Group</button>
    </div>
    <div class="ribbon-group" id="quickStepGroup">
      <button data-step="filter">Filter</button>
      <button data-step="addColumn">Add Column</button>
      <button data-step="selectCols">Choose Cols</button>
      <button data-step="removeCols">Remove Cols</button>
      <button data-step="sort">Sort</button>
      <button data-step="group">Group By</button>
      <button data-step="changeType">Change Type</button>
      <button data-step="custom">+ Custom Step</button>
    </div>
    <div class="ribbon-group">
      <button id="btnPreview" class="primary">Query Excel</button>
      <button id="btnOpenCode">Open M Code (IntelliSense)</button>
      <button id="btnSave" class="pq-green">Save</button>
      <button id="btnRefresh">Refresh</button>
    </div>
  </div>

  <div id="errorBanner" class="error-banner" role="alert">
    <span id="errorBannerText"></span>
    <button id="btnCloseError" aria-label="Dismiss error">×</button>
  </div>

  <div class="formula-bar" dir="ltr">
    <span class="fx-badge" aria-hidden="true">fx</span>
    <span id="fxStepLabel" class="q-meta"></span>
    <textarea id="fxInput" dir="ltr" rows="1" class="formula-input" aria-label="Step M expression" spellcheck="false" placeholder="Select an Applied Step to edit its M expression (Enter to apply, Shift+Enter for newline, Esc to revert)..."></textarea>
    <button id="btnExpandFx" title="Expand or collapse multi-line formula bar" aria-label="Toggle multi-line formula bar">▾</button>
    <button id="btnApplyFx">Apply Step</button>
  </div>
  <div id="sashFx" class="sash sash-h" role="separator" aria-orientation="horizontal" aria-label="Resize formula bar" tabindex="0" title="Drag to resize formula bar (double-click to reset)">
    <span class="sash-grip" aria-hidden="true"><svg width="20" height="6" viewBox="0 0 20 6" fill="currentColor"><circle cx="4" cy="3" r="1.1"/><circle cx="10" cy="3" r="1.1"/><circle cx="16" cy="3" r="1.1"/></svg></span>
  </div>

  <div class="workspace" id="workspaceGrid">
    <div class="pane pane-queries">
      <div class="pane-header"><span>Queries</span><span id="queryCount">0</span></div>
      <div class="pane-body">
        <input id="querySearch" class="search-box" aria-label="Filter queries" placeholder="Filter queries..." />
        <div id="queriesList" role="listbox" aria-label="Workbook Power Queries"></div>
      </div>
    </div>

    <div id="sashLeft" class="sash sash-v" role="separator" aria-orientation="vertical" aria-label="Resize Queries sidebar" tabindex="0" title="Drag to resize Queries sidebar (double-click to reset)">
      <span class="sash-grip" aria-hidden="true"><svg width="6" height="20" viewBox="0 0 6 20" fill="currentColor"><circle cx="3" cy="4" r="1.1"/><circle cx="3" cy="10" r="1.1"/><circle cx="3" cy="16" r="1.1"/></svg></span>
    </div>

    <div class="pane pane-center">
      <div class="tabs" role="tablist" aria-label="Query views">
        <button class="tab active" role="tab" aria-selected="true" data-tab="preview">Data Preview</button>
        <button class="tab" role="tab" aria-selected="false" data-tab="deps">Dependencies</button>
        <button class="tab" id="tabCode" role="tab" aria-selected="false" data-tab="code">M Formula</button>
      </div>
      <div id="centerContent" class="center-content"></div>
    </div>

    <div id="sashRight" class="sash sash-v" role="separator" aria-orientation="vertical" aria-label="Resize Query Settings panel" tabindex="0" title="Drag to resize Query Settings panel (double-click to reset)">
      <span class="sash-grip" aria-hidden="true"><svg width="6" height="20" viewBox="0 0 6 20" fill="currentColor"><circle cx="3" cy="4" r="1.1"/><circle cx="3" cy="10" r="1.1"/><circle cx="3" cy="16" r="1.1"/></svg></span>
    </div>

    <div class="pane pane-settings">
      <div class="pane-header"><span>Query Settings</span></div>
      <div class="pane-body" id="settingsPane"></div>
    </div>
  </div>

  <div id="ctxMenu" class="ctx-menu" role="menu"></div>

  <div class="status-bar">
    <span id="statusText">Loading Power Queries...</span>
    <span id="workbookLabel"></span>
  </div>
`;
	if (hasActiveUiMessages()) {
		const htmlReplacements: ReadonlyArray<readonly [string, string]> = [
			['aria-label="Power Query actions"', `aria-label="${escapeAttr(uiT('ui.webviews.pqEditor.ribbonAria'))}"`],
			['>+ Query</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.addQuery'))}</button>`],
			['>+ Database</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.addDatabase'))}</button>`],
			['>+ Parameter</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.addParameter'))}</button>`],
			['>+ Group</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.addGroup'))}</button>`],
			['>Filter</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.stepFilter'))}</button>`],
			['>Add Column</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.stepAddColumn'))}</button>`],
			['>Choose Cols</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.stepChooseCols'))}</button>`],
			['>Remove Cols</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.stepRemoveCols'))}</button>`],
			['>Sort</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.stepSort'))}</button>`],
			['>Group By</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.stepGroupBy'))}</button>`],
			['>Change Type</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.stepChangeType'))}</button>`],
			['>+ Custom Step</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.stepCustom'))}</button>`],
			['>Query Excel</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.queryExcel'))}</button>`],
			['>Open M Code (IntelliSense)</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.openMCode'))}</button>`],
			['>Save</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.save'))}</button>`],
			['>Refresh</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.refresh'))}</button>`],
			['aria-label="Dismiss error"', `aria-label="${escapeAttr(uiT('ui.webviews.pqEditor.dismissErrorAria'))}"`],
			['aria-label="Step M expression"', `aria-label="${escapeAttr(uiT('ui.webviews.pqEditor.fxInputAria'))}"`],
			[
				'placeholder="Select an Applied Step to edit its M expression (Enter to apply, Shift+Enter for newline, Esc to revert)..."',
				`placeholder="${escapeAttr(uiT('ui.webviews.pqEditor.fxPlaceholder'))}"`,
			],
			['title="Expand or collapse multi-line formula bar"', `title="${escapeAttr(uiT('ui.webviews.pqEditor.expandFxTitle'))}"`],
			['aria-label="Toggle multi-line formula bar"', `aria-label="${escapeAttr(uiT('ui.webviews.pqEditor.expandFxAria'))}"`],
			['>Apply Step</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.applyStep'))}</button>`],
			['<span>Queries</span>', `<span>${escapeHtml(uiT('ui.webviews.pqEditor.queriesHeading'))}</span>`],
			[
				'aria-label="Filter queries" placeholder="Filter queries..."',
				`aria-label="${escapeAttr(uiT('ui.webviews.pqEditor.filterQueriesAria'))}" placeholder="${escapeAttr(uiT('ui.webviews.pqEditor.filterQueriesPlaceholder'))}"`,
			],
			['aria-label="Workbook Power Queries"', `aria-label="${escapeAttr(uiT('ui.webviews.pqEditor.queriesListAria'))}"`],
			['>Data Preview</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.tabDataPreview'))}</button>`],
			['>Dependencies</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.tabDependencies'))}</button>`],
			['>M Formula</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.tabMFormula'))}</button>`],
			['<span>Query Settings</span>', `<span>${escapeHtml(uiT('ui.webviews.pqEditor.querySettingsHeading'))}</span>`],
			['>Loading Power Queries...</span>', `>${escapeHtml(uiT('ui.webviews.pqEditor.loadingStatus'))}</span>`],
		];
		for (const [target, replacement] of htmlReplacements) {
			markupHtml = markupHtml.replace(target, () => replacement);
		}
	}
	const scriptHtml = `<script nonce="${nonce}">
  const vscode = acquireVsCodeApi();
  let I18N = ${i18nJson};
  const i18n = (k, fb) => I18N[k] || fb;
  let state = null;
  let activeTab = 'preview';
  let selectedStepIndex = -1;
  let lastQueryName = null;
  let searchFilter = '';
  let draftFormula = '';
  let dirty = false;
  let fxDirty = false;
  let previewLoading = false;
  let previewLoadingStep = '';
  let previewMaxRows = 100;
  let previewRowFilter = '';
  let showColumnQuality = true;
  let wrapGridCells = false;
  let autoRefreshPreview = true;
  let sortColIdx = -1;
  let sortDir = 1;
  let fxExpanded = false;
  const collapsedGroups = new Set();
  let lastDiagnostics = [];
  let hasLiveDiagnostics = false;
  let diagTimer = null;
  let nextConfirmId = 1;
  const pendingConfirms = new Map();
  let nextSaveId = 1;
  const pendingSaves = new Map();

  const $ = (id) => document.getElementById(id);

  function setStatus(text) { $('statusText').textContent = text; }

  function showError(msg) {
    $('errorBannerText').textContent = msg;
    $('errorBanner').classList.add('visible');
    setStatus('Error: ' + msg);
  }

  function clearError() {
    $('errorBanner').classList.remove('visible');
    $('errorBannerText').textContent = '';
  }

  function updateDirtyIndicator() {
    const anyDirty = dirty || fxDirty;
    const btn = $('btnSave');
    if (btn) {
      btn.textContent = anyDirty ? i18n('saveDirty', 'Save *') : i18n('save', 'Save');
      btn.classList.toggle('dirty-pulse', anyDirty);
    }
    vscode.postMessage({ type: 'dirtyChanged', dirty: anyDirty });
  }

  function setDirty(flag) {
    if (!flag) { fxDirty = false; }
    if (dirty === flag) { updateDirtyIndicator(); return; }
    dirty = flag;
    updateDirtyIndicator();
  }

  function setFxDirty(flag) {
    if (fxDirty === flag) return;
    fxDirty = flag;
    updateDirtyIndicator();
  }

  function confirmDiscardIfDirty(onProceed, opts) {
    const isDirty = opts && opts.ignoreFx ? dirty : (dirty || fxDirty);
    if (!isDirty) { onProceed(); return; }
    const requestId = String(nextConfirmId++);
    pendingConfirms.set(requestId, (choice) => {
      if (choice === 'save') {
        saveCurrent(onProceed);
      } else if (choice === 'discard') {
        setDirty(false);
        onProceed();
      }
    });
    vscode.postMessage({
      type: 'confirmDiscard',
      requestId,
      queryName: state?.selectedQuery?.name || '',
    });
  }

  function setActiveTab(tab) {
    activeTab = tab;
    document.querySelectorAll('.tab').forEach(x => {
      const isAct = x.getAttribute('data-tab') === tab;
      x.classList.toggle('active', isAct);
      x.setAttribute('aria-selected', isAct ? 'true' : 'false');
    });
    renderCenter();
  }

  function updateRibbonState() {
    const hasQuery = !!(state && state.selectedQuery);
    $('btnPreview').disabled = !hasQuery || previewLoading;
    $('btnOpenCode').disabled = !hasQuery;
    $('btnSave').disabled = !hasQuery;
    $('fxInput').disabled = !hasQuery;
    $('btnApplyFx').disabled = !hasQuery;
    document.querySelectorAll('[data-step]').forEach(btn => { btn.disabled = !hasQuery; });
  }

  function scheduleDiagnostics(formula) {
    if (diagTimer) clearTimeout(diagTimer);
    diagTimer = setTimeout(() => {
      vscode.postMessage({ type: 'analyzeFormula', formula });
    }, 220);
  }

  function truncateSvgLabel(text, maxUnits) {
    let units = 0;
    const chars = Array.from(String(text));
    for (let i = 0; i < chars.length; i++) {
      const cp = chars[i].codePointAt(0) || 0;
      const w = cp > 0x2E7F ? 2 : 1;
      if (units + w > maxUnits) {
        let outChars = chars.slice(0, i);
        while (outChars.length > 0 && units + 1 > maxUnits) {
          const last = outChars.pop();
          units -= ((last && last.codePointAt(0)) || 0) > 0x2E7F ? 2 : 1;
        }
        return outChars.join('') + '…';
      }
      units += w;
    }
    return String(text);
  }

  function renderQueries() {
    const container = $('queriesList');
    if (!state) { container.innerHTML = ''; return; }
    const { queries, groups } = state.listing;
    $('queryCount').textContent = String(queries.length);
    const term = searchFilter.trim().toLowerCase();
    const filtered = queries.filter(q => !term || q.name.toLowerCase().includes(term) || (q.description || '').toLowerCase().includes(term));

    if (filtered.length === 0) {
      container.innerHTML = '<div class="empty-state">' + esc(i18n('noQueriesEmpty', 'No queries found. Click "+ Query" to create one.')) + '</div>';
      return;
    }

    const renderRow = (q, depth) => {
      const sel = state.selectedQuery && state.selectedQuery.name === q.name;
      const badge = q.isParameter ? 'param' : q.isFunction ? 'fn' : (q.stepCount === 1 ? i18n('oneStep', '1 step') : (q.stepCount + ' steps'));
      const tip = q.name + ' (' + badge + ')' + (q.description ? '\\n' + q.description : '');
      const padStyle = depth > 0 ? ' style="padding-inline-start:' + (8 + depth * 12) + 'px"' : '';
      return '<div class="q-item' + (depth > 0 ? ' in-group' : '') + (sel ? ' selected' : '') + '" role="option" tabindex="0" aria-selected="' + (sel ? 'true' : 'false') + '" data-q="' + esc(q.name) + '" title="' + esc(tip) + '"' + padStyle + '><span class="q-name">' + esc(q.name) + '</span><span class="q-meta">' + esc(badge) + '</span></div>';
    };

    let html = '';
    const groupIds = new Set(groups.map(g => g.id));
    const visitedGroups = new Set();
    const countSubtreeMembers = (gid, seen) => {
      if (seen.has(gid)) return 0;
      seen.add(gid);
      let total = filtered.filter(q => q.groupId === gid).length;
      for (const child of groups) {
        if (child.parentId === gid && child.id !== gid) {
          total += countSubtreeMembers(child.id, seen);
        }
      }
      return total;
    };
    const renderGroup = (g, depth) => {
      if (visitedGroups.has(g.id)) return;
      visitedGroups.add(g.id);
      const members = filtered.filter(q => q.groupId === g.id);
      const childGroups = groups.filter(c => c.parentId === g.id && c.id !== g.id);
      const subtreeCount = countSubtreeMembers(g.id, new Set());
      if (subtreeCount === 0 && term) return;
      const isCollapsed = !term && collapsedGroups.has(g.id);
      const chevron = isCollapsed ? '▸' : '▾';
      const padStyle = depth > 0 ? ' style="padding-inline-start:' + (6 + depth * 12) + 'px"' : '';
      html += '<div class="group-hdr collapsible" data-gid="' + esc(g.id) + '" data-gname="' + esc(g.name) + '" role="button" tabindex="0" aria-expanded="' + (isCollapsed ? 'false' : 'true') + '"' + padStyle + '>'
        + '<span class="group-hdr-label"><span class="group-chevron">' + chevron + '</span><span class="group-name" title="' + esc(g.name) + '">' + esc(g.name) + '</span><span class="group-count">(' + subtreeCount + ')</span></span>'
        + '<span class="group-actions">'
        + '<button data-gop="rename" data-gid="' + esc(g.id) + '" data-gname="' + esc(g.name) + '" title="Rename group" aria-label="Rename group">✎</button>'
        + '<button data-gop="delete" data-gid="' + esc(g.id) + '" data-gname="' + esc(g.name) + '" title="Delete group" aria-label="Delete group">×</button>'
        + '</span></div>';
      if (!isCollapsed) {
        for (const child of childGroups) {
          renderGroup(child, depth + 1);
        }
        html += members.map(q => renderRow(q, depth + 1)).join('');
      }
    };
    const topLevelGroups = groups.filter(g => !g.parentId || g.parentId === g.id || !groupIds.has(g.parentId));
    for (const g of topLevelGroups) {
      renderGroup(g, 0);
    }
    for (const g of groups) {
      if (!visitedGroups.has(g.id)) {
        renderGroup(g, 0);
      }
    }
    const ungrouped = filtered.filter(q => !q.groupId || !groupIds.has(q.groupId));
    if (groups.length > 0 && ungrouped.length > 0) {
      html += '<div class="group-hdr"><span class="group-hdr-label"><span class="group-name">' + esc(i18n('otherQueriesGroup', 'Other Queries')) + '</span><span class="group-count">(' + ungrouped.length + ')</span></span></div>';
    }
    html += ungrouped.map(q => renderRow(q, 0)).join('');
    container.innerHTML = html;

    container.querySelectorAll('.group-hdr.collapsible').forEach(hdr => {
      const gid = hdr.getAttribute('data-gid');
      const gname = hdr.getAttribute('data-gname') || '';
      const toggle = () => {
        if (!gid) return;
        if (collapsedGroups.has(gid)) collapsedGroups.delete(gid);
        else collapsedGroups.add(gid);
        renderQueries();
      };
      hdr.addEventListener('click', (ev) => {
        if (ev.target.tagName === 'BUTTON') return;
        toggle();
      });
      hdr.addEventListener('keydown', (ev) => {
        if (ev.target !== hdr) return;
        if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); toggle(); }
      });
      hdr.addEventListener('contextmenu', (ev) => {
        ev.preventDefault();
        showContextMenu(ev.clientX, ev.clientY, 'Group: ' + gname, [
          { label: 'Rename Group...', run: () => vscode.postMessage({ type: 'renameGroup', groupId: gid, currentName: gname }) },
          { label: i18n('deleteGroupButton', 'Delete Group'), run: () => vscode.postMessage({ type: 'deleteGroup', groupId: gid, groupName: gname }) },
        ]);
      });
    });
    container.querySelectorAll('.group-actions button').forEach(btn => {
      btn.addEventListener('click', (ev) => {
        ev.stopPropagation();
        const op = btn.getAttribute('data-gop');
        const gid = btn.getAttribute('data-gid');
        const gname = btn.getAttribute('data-gname') || '';
        if (op === 'rename') vscode.postMessage({ type: 'renameGroup', groupId: gid, currentName: gname });
        else if (op === 'delete') vscode.postMessage({ type: 'deleteGroup', groupId: gid, groupName: gname });
      });
    });

    const rows = Array.from(container.querySelectorAll('.q-item'));
    rows.forEach((el, i) => {
      const qName = el.getAttribute('data-q');
      el.addEventListener('click', () => {
        if (state?.selectedQuery?.name === qName) return;
        confirmDiscardIfDirty(() => vscode.postMessage({ type: 'selectQuery', queryName: qName }));
      });
      el.addEventListener('dblclick', () => {
        vscode.postMessage({ type: 'openCodeView', queryName: qName });
      });
      el.addEventListener('contextmenu', (ev) => {
        ev.preventDefault();
        showContextMenu(ev.clientX, ev.clientY, 'Query: ' + qName, [
          { label: i18n('openMCode', 'Open M Code (IntelliSense)'), run: () => confirmDiscardIfDirty(() => vscode.postMessage({ type: 'openCodeView', queryName: qName })) },
          { sep: true },
          { label: 'Rename Query...', run: () => confirmDiscardIfDirty(() => vscode.postMessage({ type: 'renameQuery', queryName: qName })) },
          { label: 'Duplicate Query...', run: () => confirmDiscardIfDirty(() => vscode.postMessage({ type: 'duplicateQuery', queryName: qName })) },
          { label: 'Delete Query', run: () => confirmDiscardIfDirty(() => vscode.postMessage({ type: 'deleteQuery', queryName: qName })) },
        ]);
      });
      el.addEventListener('keydown', (ev) => {
        if (ev.key === 'Enter' || ev.key === ' ') {
          ev.preventDefault();
          el.click();
        } else if (ev.key === 'ArrowDown' && rows[i + 1]) {
          ev.preventDefault();
          rows[i + 1].focus();
        } else if (ev.key === 'ArrowUp' && rows[i - 1]) {
          ev.preventDefault();
          rows[i - 1].focus();
        }
      });
    });
  }

  function renderDiagnosticsPanel() {
    const badge = $('diagBadge');
    const list = $('diagList');
    const sash = $('sashDiag');
    if (!badge || !list) return;
    const errs = lastDiagnostics.filter(d => d.severity === 'error').length;
    const warns = lastDiagnostics.filter(d => d.severity === 'warning').length;
    if (lastDiagnostics.length === 0) {
      badge.textContent = i18n('zeroIssues', '0 issues');
      list.classList.add('hidden');
      if (sash) sash.classList.add('hidden');
      list.innerHTML = '';
      return;
    }
    badge.textContent = errs + ' err, ' + warns + ' warn (' + lastDiagnostics.length + ' total)';
    list.classList.remove('hidden');
    if (sash) sash.classList.remove('hidden');
    list.innerHTML = lastDiagnostics.map((d, idx) =>
      '<div class="diag-row" data-didx="' + idx + '">'
      + '<span class="diag-sev-' + esc(d.severity) + '">' + esc(d.severity.toUpperCase()) + '</span>'
      + '<span class="q-meta">Ln ' + d.line + ':' + d.col + '</span>'
      + '<span>' + esc(d.message) + '</span>'
      + '</div>'
    ).join('');
    list.querySelectorAll('.diag-row').forEach(row => {
      row.addEventListener('click', () => {
        const d = lastDiagnostics[Number(row.getAttribute('data-didx'))];
        const ta = $('codeEditor');
        if (ta && d) {
          ta.focus();
          ta.setSelectionRange(d.start, Math.max(d.end, d.start + 1));
          const lineHeight = parseFloat(getComputedStyle(ta).lineHeight) || 18;
          ta.scrollTop = Math.max(0, (d.line - 3) * lineHeight);
        }
      });
    });
  }

  function renderCenter() {
    const el = $('centerContent');
    const prevScrollTop = el.scrollTop;
    const prevScrollLeft = el.scrollLeft;

    if (!state || !state.selectedQuery) {
      el.innerHTML = '<div class="empty-state">'
        + '<p>' + esc(i18n('noQuerySelectedCenter', 'No Power Query selected. Create a new query or parameter to get started.')) + '</p>'
        + '<div class="empty-actions">'
        + '<button id="emptyNewQ" class="pq-green">' + esc(i18n('newQueryButton', '+ New Query')) + '</button>'
        + '<button id="emptyNewP">' + esc(i18n('newParameterButton', '+ New Parameter')) + '</button>'
        + '</div></div>';
      const bq = $('emptyNewQ');
      const bp = $('emptyNewP');
      if (bq) bq.addEventListener('click', () => vscode.postMessage({ type: 'newQuery', kind: 'query' }));
      if (bp) bp.addEventListener('click', () => vscode.postMessage({ type: 'newQuery', kind: 'parameter' }));
      return;
    }

    const q = state.selectedQuery;
    if (activeTab === 'preview') {
      if (previewLoading) {
        const stepTag = previewLoadingStep ? (' @ step <strong>' + esc(previewLoadingStep) + '</strong>') : '';
        el.innerHTML = '<div class="empty-state">'
          + '<p><span class="spinner"></span>Evaluating <strong>' + esc(q.name) + '</strong>' + stepTag + ' in Excel...</p>'
          + '<button id="btnCancelPreview">' + esc(i18n('cancel', 'Cancel')) + '</button>'
          + '</div>';
        const cb = $('btnCancelPreview');
        if (cb) cb.addEventListener('click', () => vscode.postMessage({ type: 'cancelPreview' }));
        return;
      }
      const p = state.preview;
      if (!p || (p.columns.length === 0 && p.rows.length === 0)) {
        const msg = p && p.message ? esc(p.message) : esc(i18n('clickQueryExcelHint', 'Click "Query Excel" to evaluate this query and inspect live rows.'));
        el.innerHTML = '<div class="empty-state"><p>' + msg + '</p><button id="inlinePreviewBtn" class="primary">' + esc(i18n('queryExcel', 'Query Excel')) + '</button></div>';
        const b = $('inlinePreviewBtn');
        if (b) b.addEventListener('click', () => triggerPreview());
        return;
      }
      const sourceLabel = p.source === 'excel-com' ? 'Excel COM' : 'Offline literal';
      const badgeClass = p.source === 'excel-com' ? 'badge excel' : 'badge';
      const timingInfo = typeof p.elapsedMs === 'number' ? (' | ' + p.elapsedMs + 'ms' + (p.sessionReused ? ' warm' : '')) : '';
      const stepInfo = p.stepName ? (' | Step: ' + p.stepName) : '';

      const filterLower = previewRowFilter.trim().toLowerCase();
      const computeDisplayRows = () => {
        const term = previewRowFilter.trim().toLowerCase();
        let rows = p.rows.map((row, origIdx) => ({ row, origIdx }));
        if (term) {
          rows = rows.filter(({ row }) => row.some(cell => String(cell ?? '').toLowerCase().includes(term)));
        }
        if (sortColIdx >= 0 && sortColIdx < p.columns.length) {
          rows = [...rows].sort((a, b) => {
            const av = String(a.row[sortColIdx] ?? '');
            const bv = String(b.row[sortColIdx] ?? '');
            const aEmpty = av.trim() === '';
            const bEmpty = bv.trim() === '';
            if (aEmpty && bEmpty) return 0;
            if (aEmpty) return 1;
            if (bEmpty) return -1;
            const an = Number(av.replace(/[$,%\\s,]/g, ''));
            const bn = Number(bv.replace(/[$,%\\s,]/g, ''));
            if (!Number.isNaN(an) && !Number.isNaN(bn)) {
              return (an - bn) * sortDir;
            }
            return av.localeCompare(bv) * sortDir;
          });
        }
        return rows;
      };
      let displayRows = computeDisplayRows();

      const typeBadge = (t) => t === 'number' ? '123' : t === 'logical' ? 'T/F' : t === 'date' ? 'Date' : t === 'text' ? 'ABC' : t === 'mixed' ? 'Any' : 'Null';
      const profiles = p.profiles || [];

      const stepBannerHtml = p.stepName && q.steps.length > 1
        ? (() => {
            const sIdx = q.steps.findIndex(s => s.name.toLowerCase() === p.stepName.toLowerCase());
            const posText = sIdx >= 0 ? (' (' + (sIdx + 1) + ' of ' + q.steps.length + ')') : '';
            return '<div class="step-banner"><span>Previewing intermediate step <strong>' + esc(p.stepName) + '</strong>' + posText + '</span>'
              + '<button id="btnPreviewFinal" class="primary">' + esc(i18n('previewFinalOutput', 'Preview Final Output')) + '</button></div>';
          })()
        : '';

      const renderTbodyHtml = (rowsList) => rowsList.map(({ row, origIdx }, dispIdx) =>
        '<tr data-di="' + dispIdx + '"><td class="rn">' + (origIdx + 1) + '</td>' + p.columns.map((_, ci) => {
          const val = row[ci] ?? '';
          const isEmpty = String(val) === '';
          return '<td data-ci="' + ci + '"' + (isEmpty ? ' class="cell-empty"' : '') + ' title="' + esc(val) + ' (right-click for actions)">' + (isEmpty ? '(empty)' : esc(val)) + '</td>';
        }).join('') + '</tr>'
      ).join('');

      const countSummary = (rowsList) => {
        const term = previewRowFilter.trim();
        return p.columns.length + ' columns, ' + rowsList.length
          + (term ? (' / ' + p.rows.length + ' matched') : '')
          + ' of ' + (p.totalRowCount ?? p.rows.length) + ' rows'
          + (p.truncated ? ' (capped)' : '') + stepInfo + timingInfo
          + (p.message ? ' | ' + p.message : '');
      };

      const filterPlaceholder = esc(i18n('filterPreviewPlaceholder', 'Filter preview rows...'));
      let html = stepBannerHtml
        + '<div class="preview-tools">'
        + '<input id="previewFilterInput" placeholder="' + filterPlaceholder + '" value="' + esc(previewRowFilter) + '" aria-label="' + filterPlaceholder + '" />'
        + '<select id="previewMaxRowsSel" aria-label="Max preview rows">'
        + [50, 100, 200, 500, 1000].map(n => '<option value="' + n + '"' + (previewMaxRows === n ? ' selected' : '') + '>' + n + ' rows</option>').join('')
        + '</select>'
        + '<button id="btnToggleQuality" title="Toggle column type & quality profiling">' + esc(showColumnQuality ? i18n('hideQuality', 'Hide Quality') : i18n('columnQuality', 'Column Quality')) + '</button>'
        + '<button id="btnToggleWrap" title="Toggle wrapping long cell text">' + esc(wrapGridCells ? i18n('noWrap', 'No Wrap') : i18n('wrapText', 'Wrap Text')) + '</button>'
        + '<label class="chk" title="Automatically re-run Excel live preview after right-click grid transforms"><input id="chkAutoRefresh" type="checkbox"' + (autoRefreshPreview ? ' checked' : '') + ' />' + esc(i18n('autoPreview', 'Auto-preview')) + '</label>'
        + '<button id="btnCopyTsv" title="Copy visible grid as TSV">' + esc(i18n('copyTsv', 'Copy TSV')) + '</button>'
        + '<button id="btnCopyCsv" title="Copy visible grid as CSV">' + esc(i18n('copyCsv', 'Copy CSV')) + '</button>'
        + '<button id="btnCopyMd" title="Copy visible grid as Markdown table">' + esc(i18n('copyMd', 'Copy MD')) + '</button>'
        + '</div>'
        + '<div class="preview-bar">'
        + '<span id="previewCountText">' + esc(countSummary(displayRows)) + '</span>'
        + '<span class="' + badgeClass + '">' + esc(sourceLabel) + '</span>'
        + '</div><table class="grid' + (wrapGridCells ? ' wrap-cells' : '') + '"><thead><tr><th class="rn">#</th>'
        + p.columns.map((c, ci) => {
          const prof = profiles[ci];
          const arrow = sortColIdx === ci ? (sortDir === 1 ? ' ▲' : ' ▼') : '';
          let qualHtml = '';
          let tip = c + ' (click to sort, right-click for M step actions)';
          if (showColumnQuality && prof) {
            const total = Math.max(1, prof.nonNullCount + prof.emptyCount + prof.errorCount);
            const okPct = Math.round((prof.nonNullCount / total) * 100);
            const empPct = Math.round((prof.emptyCount / total) * 100);
            const errPct = Math.max(0, 100 - okPct - empPct);
            tip = c + ' | Type: ' + prof.inferredType + ' | Valid: ' + prof.nonNullCount + ', Empty: ' + prof.emptyCount + ', Errors: ' + prof.errorCount + ', Distinct: ' + prof.distinctCount + (prof.min !== undefined ? (' | Range: ' + prof.min + ' .. ' + prof.max) : '');
            qualHtml = '<div class="qual-bar"><div class="qual-ok" data-w="' + okPct + '"></div><div class="qual-empty" data-w="' + empPct + '"></div><div class="qual-err" data-w="' + errPct + '"></div></div>'
              + '<div class="qual-meta">' + prof.distinctCount + ' distinct' + (prof.emptyCount > 0 ? (', ' + prof.emptyCount + ' empty') : '') + (prof.errorCount > 0 ? (', ' + prof.errorCount + ' err') : '') + '</div>';
          }
          const pill = prof ? '<span class="type-pill">' + typeBadge(prof.inferredType) + '</span>' : '';
          return '<th data-ci="' + ci + '" title="' + esc(tip) + '"><div class="th-top"><span>' + esc(c) + arrow + '</span>' + pill + '</div>' + qualHtml + '</th>';
        }).join('')
        + '</tr></thead><tbody id="previewTbody">'
        + renderTbodyHtml(displayRows)
        + '</tbody></table>';
      el.innerHTML = html;
      el.querySelectorAll('.qual-bar [data-w]').forEach(seg => {
        seg.style.width = seg.getAttribute('data-w') + '%';
      });
      el.scrollTop = prevScrollTop;
      el.scrollLeft = prevScrollLeft;

      const previewTbody = $('previewTbody');
      if (previewTbody) {
        previewTbody.addEventListener('contextmenu', (ev) => {
          const td = ev.target && ev.target.closest ? ev.target.closest('td[data-ci]') : null;
          if (!td) return;
          const tr = td.parentElement;
          const dispIdx = tr ? Number(tr.getAttribute('data-di')) : -1;
          const ci = Number(td.getAttribute('data-ci'));
          if (dispIdx < 0 || dispIdx >= displayRows.length || Number.isNaN(ci)) return;
          ev.preventDefault();
          const colName = p.columns[ci];
          const inferredType = profiles[ci]?.inferredType;
          const val = String(displayRows[dispIdx].row[ci] ?? '');
          const shortVal = val.length > 24 ? (val.slice(0, 23) + '…') : val;
          showContextMenu(ev.clientX, ev.clientY, colName, [
            { label: 'Copy Value', run: () => vscode.postMessage({ type: 'copyPreviewText', label: 'cell value', text: val }) },
            { sep: true },
            { label: 'Filter Equals "' + shortVal + '"', run: () => runGridAction('filterEquals', colName, { value: val, inferredType }) },
            { label: 'Filter Does Not Equal "' + shortVal + '"', run: () => runGridAction('filterNotEquals', colName, { value: val, inferredType }) },
          ]);
        });
      }

      const btnFinal = $('btnPreviewFinal');
      if (btnFinal) {
        btnFinal.addEventListener('click', () => {
          selectedStepIndex = Math.max(0, q.steps.length - 1);
          syncFormulaBar();
          triggerPreview('');
        });
      }
      const fInput = $('previewFilterInput');
      if (fInput) {
        const applyFilter = () => {
          displayRows = computeDisplayRows();
          const tb = $('previewTbody');
          const ct = $('previewCountText');
          if (tb) {
            if (displayRows.length === 0 && previewRowFilter.trim()) {
              tb.innerHTML = '<tr><td colspan="' + (p.columns.length + 1) + '" class="q-meta" style="text-align:center;padding:12px;">No rows match &quot;' + esc(previewRowFilter.trim()) + '&quot; <button id="btnClearPreviewFilter" type="button" style="margin-inline-start:8px;">' + esc(i18n('clearFilter', 'Clear filter')) + '</button></td></tr>';
              const clr = $('btnClearPreviewFilter');
              if (clr) {
                clr.addEventListener('click', () => {
                  previewRowFilter = '';
                  fInput.value = '';
                  applyFilter();
                  fInput.focus();
                });
              }
            } else {
              tb.innerHTML = renderTbodyHtml(displayRows);
            }
          }
          if (ct) { ct.textContent = countSummary(displayRows); }
        };
        let filterRaf = 0;
        fInput.addEventListener('input', (ev) => {
          previewRowFilter = ev.target.value;
          if (filterRaf) { cancelAnimationFrame(filterRaf); }
          filterRaf = requestAnimationFrame(() => {
            filterRaf = 0;
            applyFilter();
          });
        });
        fInput.addEventListener('keydown', (ev) => {
          if (ev.key === 'Escape' && previewRowFilter) {
            ev.preventDefault();
            previewRowFilter = '';
            fInput.value = '';
            applyFilter();
          }
        });
      }
      const maxSel = $('previewMaxRowsSel');
      if (maxSel) {
        maxSel.addEventListener('change', (ev) => {
          previewMaxRows = Number(ev.target.value) || 100;
          triggerPreview(p.stepName);
        });
      }
      $('btnToggleQuality').addEventListener('click', () => { showColumnQuality = !showColumnQuality; renderCenter(); });
      $('btnToggleWrap').addEventListener('click', () => {
        wrapGridCells = !wrapGridCells;
        const tbl = el.querySelector('table.grid');
        if (tbl) { tbl.classList.toggle('wrap-cells', wrapGridCells); }
        const btn = $('btnToggleWrap');
        if (btn) { btn.textContent = wrapGridCells ? i18n('noWrap', 'No Wrap') : i18n('wrapText', 'Wrap Text'); }
      });
      const chkAuto = $('chkAutoRefresh');
      if (chkAuto) chkAuto.addEventListener('change', (ev) => { autoRefreshPreview = !!ev.target.checked; });
      const serializeGrid = (fmt) => {
        const rowsOnly = displayRows.map(d => d.row);
        if (fmt === 'tsv') {
          return [p.columns.join('\\t'), ...rowsOnly.map(r => p.columns.map((_, i) => String(r[i] ?? '').replace(/[\\t\\r\\n]+/g, ' ')).join('\\t'))].join('\\r\\n');
        }
        if (fmt === 'csv') {
          const csvCell = (v) => '"' + String(v ?? '').replace(/"/g, '""') + '"';
          return [p.columns.map(csvCell).join(','), ...rowsOnly.map(r => p.columns.map((_, i) => csvCell(r[i] ?? '')).join(','))].join('\\r\\n');
        }
        const mdCell = (v) => String(v ?? '').replace(/\\|/g, '\\\\|').replace(/[\\r\\n]+/g, ' ');
        return [
          '| ' + p.columns.map(mdCell).join(' | ') + ' |',
          '| ' + p.columns.map(() => '---').join(' | ') + ' |',
          ...rowsOnly.map(r => '| ' + p.columns.map((_, i) => mdCell(r[i] ?? '')).join(' | ') + ' |'),
        ].join('\\r\\n');
      };
      $('btnCopyTsv').addEventListener('click', () => vscode.postMessage({ type: 'copyPreviewText', label: 'TSV', text: serializeGrid('tsv') }));
      $('btnCopyCsv').addEventListener('click', () => vscode.postMessage({ type: 'copyPreviewText', label: 'CSV', text: serializeGrid('csv') }));
      $('btnCopyMd').addEventListener('click', () => vscode.postMessage({ type: 'copyPreviewText', label: 'Markdown table', text: serializeGrid('md') }));

      el.querySelectorAll('table.grid th[data-ci]').forEach(th => {
        const ci = Number(th.getAttribute('data-ci'));
        const colName = p.columns[ci];
        th.addEventListener('click', () => {
          if (sortColIdx === ci) {
            if (sortDir === 1) { sortDir = -1; }
            else { sortColIdx = -1; sortDir = 1; }
          } else {
            sortColIdx = ci;
            sortDir = 1;
          }
          renderCenter();
        });
        th.addEventListener('contextmenu', (ev) => {
          ev.preventDefault();
          showContextMenu(ev.clientX, ev.clientY, 'Column: ' + colName, [
            { label: 'Sort Ascending (M step)', run: () => runGridAction('sortAsc', colName) },
            { label: 'Sort Descending (M step)', run: () => runGridAction('sortDesc', colName) },
            { label: 'Filter Non-Empty (M step)', run: () => runGridAction('filterNonEmpty', colName) },
            { sep: true },
            { label: 'Change Type -> Text', run: () => runGridAction('changeType', colName, { mType: 'type text' }) },
            { label: 'Change Type -> Whole Number', run: () => runGridAction('changeType', colName, { mType: 'Int64.Type' }) },
            { label: 'Change Type -> Decimal Number', run: () => runGridAction('changeType', colName, { mType: 'type number' }) },
            { label: 'Change Type -> Date', run: () => runGridAction('changeType', colName, { mType: 'type date' }) },
            { label: 'Change Type -> Logical', run: () => runGridAction('changeType', colName, { mType: 'type logical' }) },
            { sep: true },
            { label: 'Rename Column...', run: () => runGridAction('renameColumn', colName) },
            { label: 'Remove Duplicates', run: () => runGridAction('removeDuplicates', colName) },
            { label: 'Remove Column', run: () => runGridAction('removeColumn', colName) },
          ]);
        });
      });
      return;
    }

    if (activeTab === 'deps') {
      const cycles = state.graphCycles || [];
      const cycleBanner = cycles.length > 0
        ? '<div class="cycle-warn"><strong>Static Analysis:</strong> ' + cycles.map(c => esc(c.message)).join(' | ') + '</div>'
        : '';
      const all = state.listing.queries;
      const qLower = q.name.toLowerCase();
      const upstream = [...new Set((q.dependencies || []).filter(n => n.toLowerCase() !== qLower))];
      const downstream = [...new Set(all.filter(other => other.name.toLowerCase() !== qLower && (other.dependencies || []).some(d => d.toLowerCase() === qLower)).map(o => o.name))];
      const nodes = [];
      upstream.forEach((name, i) => nodes.push({ name, x: 40, y: 40 + i * 56, role: 'upstream' }));
      const midY = Math.max(40, Math.floor((Math.max(upstream.length, downstream.length, 1) - 1) * 28) + 40);
      nodes.push({ name: q.name, x: 260, y: midY, role: 'current' });
      downstream.forEach((name, i) => nodes.push({ name, x: 480, y: 40 + i * 56, role: 'downstream' }));
      const height = Math.max(220, Math.max(upstream.length, downstream.length, 1) * 60 + 60);
      const cycleNodeNames = new Set(cycles.flatMap(c => (c.cycle || []).map(x => x.toLowerCase())));
      let svg = '<div class="dep-wrap"><svg class="dep-svg" width="680" height="' + height + '" viewBox="0 0 680 ' + height + '">'
        + '<defs><marker id="depArrow" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="6" markerHeight="6" orient="auto-start-reverse"><path d="M 0 1 L 10 5 L 0 9 z" fill="var(--muted)" /></marker></defs>';
      upstream.forEach((_, i) => {
        const y1 = 58 + i * 56;
        svg += '<line x1="200" y1="' + y1 + '" x2="258" y2="' + (midY + 18) + '" stroke="var(--muted)" stroke-width="1.5" marker-end="url(#depArrow)" />';
      });
      downstream.forEach((_, i) => {
        const y2 = 58 + i * 56;
        svg += '<line x1="420" y1="' + (midY + 18) + '" x2="478" y2="' + y2 + '" stroke="var(--muted)" stroke-width="1.5" marker-end="url(#depArrow)" />';
      });
      for (const n of nodes) {
        const inCycle = cycleNodeNames.has(n.name.toLowerCase());
        const fill = n.role === 'current' ? 'var(--accent)' : 'var(--side)';
        const stroke = inCycle ? 'var(--err-border)' : 'var(--border)';
        const textFill = n.role === 'current' ? '#ffffff' : 'var(--fg)';
        const label = truncateSvgLabel(n.name, 20);
        svg += '<g class="dep-node" tabindex="0" role="button" data-q="' + esc(n.name) + '">'
          + '<title>' + esc(n.name + (inCycle ? ' (cyclic dependency)' : '')) + '</title>'
          + '<rect x="' + n.x + '" y="' + n.y + '" width="160" height="36" rx="4" fill="' + fill + '" stroke="' + stroke + '" stroke-width="' + (inCycle ? '2.5' : '1.5') + '" />'
          + '<text x="' + (n.x + 80) + '" y="' + (n.y + 23) + '" fill="' + textFill + '" text-anchor="middle" font-size="12">' + esc(label) + '</text>'
          + '</g>';
      }
      svg += '</svg></div>';
      el.innerHTML = cycleBanner + '<div class="dep-summary">Upstream (' + upstream.length + ') -> <strong>' + esc(q.name) + '</strong> -> Downstream (' + downstream.length + '). Click any node to open it.</div>' + svg;
      el.querySelectorAll('.dep-node').forEach(g => {
        const go = () => {
          const targetQ = g.getAttribute('data-q');
          if (targetQ && targetQ !== q.name) {
            confirmDiscardIfDirty(() => vscode.postMessage({ type: 'selectQuery', queryName: targetQ }));
          }
        };
        g.addEventListener('click', go);
        g.addEventListener('keydown', (ev) => { if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); go(); } });
      });
      return;
    }

      // M Formula tab
    el.innerHTML = '<div class="code-toolbar">'
      + '<div class="code-toolbar-actions">'
      + '<button id="btnFormatM">' + esc(i18n('formatM', 'Format M')) + '</button>'
      + '<button id="btnJumpCode" class="primary">' + esc(i18n('openInVsCodeEditor', 'Open in VS Code Editor (Full IntelliSense)')) + '</button>'
      + '</div>'
      + '<span id="diagBadge" class="badge">' + esc(i18n('zeroIssues', '0 issues')) + '</span>'
      + '</div>'
      + '<textarea id="codeEditor" dir="ltr" class="code-area" aria-label="Power Query M formula" spellcheck="false">' + esc(draftFormula) + '</textarea>'
      + '<div id="sashDiag" class="sash sash-h diag-sash hidden" role="separator" aria-orientation="horizontal" aria-label="Resize diagnostics panel" tabindex="0" title="Drag to resize diagnostics panel (double-click to reset)"><span class="sash-grip" aria-hidden="true"><svg width="20" height="6" viewBox="0 0 20 6" fill="currentColor"><circle cx="4" cy="3" r="1.1"/><circle cx="10" cy="3" r="1.1"/><circle cx="16" cy="3" r="1.1"/></svg></span></div>'
      + '<div id="diagList" class="diag-list hidden"></div>';
    wireDiagSash();
    const ta = $('codeEditor');
    ta.addEventListener('input', () => {
      draftFormula = ta.value;
      setDirty(true);
      setStatus(i18n('unsavedChangesStatus', 'Unsaved changes (Ctrl+S to save).'));
      scheduleDiagnostics(draftFormula);
    });
    ta.addEventListener('keydown', (ev) => {
      if (ev.key === 'Tab') {
        ev.preventDefault();
        const start = ta.selectionStart;
        const end = ta.selectionEnd;
        const val = ta.value;
        if (ev.shiftKey) {
          const lineStart = val.lastIndexOf('\\n', start - 1) + 1;
          if (val.slice(lineStart, lineStart + 4) === '    ') {
            ta.value = val.slice(0, lineStart) + val.slice(lineStart + 4);
            ta.setSelectionRange(Math.max(lineStart, start - 4), Math.max(lineStart, end - 4));
          }
        } else {
          ta.value = val.slice(0, start) + '    ' + val.slice(end);
          ta.setSelectionRange(start + 4, start + 4);
        }
        draftFormula = ta.value;
        setDirty(true);
        scheduleDiagnostics(draftFormula);
      }
    });
    $('btnFormatM').addEventListener('click', () => vscode.postMessage({ type: 'formatFormula', formula: ta.value }));
    $('btnJumpCode').addEventListener('click', () => {
      confirmDiscardIfDirty(() => vscode.postMessage({ type: 'openCodeView', queryName: q.name }));
    });
    renderDiagnosticsPanel();
    scheduleDiagnostics(draftFormula);
  }

  function renderSettings() {
    const el = $('settingsPane');
    if (!state || !state.selectedQuery) {
      el.innerHTML = '<div class="empty-state">' + esc(i18n('noQuerySelectedRight', 'No query selected.')) + '</div>';
      return;
    }
    const q = state.selectedQuery;
    const groups = state.listing.groups || [];
    const groupById = new Map(groups.map(g => [g.id, g]));
    const groupPathLabel = (g) => {
      const parts = [g.name];
      const seen = new Set([g.id]);
      let cur = g;
      while (cur.parentId && !seen.has(cur.parentId) && groupById.has(cur.parentId)) {
        seen.add(cur.parentId);
        cur = groupById.get(cur.parentId);
        parts.unshift(cur.name);
      }
      return parts.join(' / ');
    };
    const groupOpts = '<option value="">' + esc(i18n('groupNone', '(None)')) + '</option>' + groups.map(g =>
      '<option value="' + esc(g.id) + '"' + (q.groupId === g.id ? ' selected' : '') + '>' + esc(groupPathLabel(g)) + '</option>'
    ).join('');

    let html = ''
      + '<div class="prop-row"><label for="propName">' + esc(i18n('propName', 'Name')) + '</label><div class="prop-name-row"><input id="propName" value="' + esc(q.name) + '" readonly /><button id="btnRenameQ">' + esc(i18n('rename', 'Rename')) + '</button></div></div>'
      + '<div class="prop-row"><label for="propDesc">' + esc(i18n('propDescription', 'Description')) + '</label><textarea id="propDesc" rows="2">' + esc(q.description || '') + '</textarea></div>'
      + '<div class="prop-row"><label for="propGroup">' + esc(i18n('propGroup', 'Group')) + '</label><select id="propGroup">' + groupOpts + '</select></div>'
      + '<div class="prop-row prop-row-check"><input id="propPrivate" type="checkbox"' + (q.isPrivate ? ' checked' : '') + ' /><label for="propPrivate">' + esc(i18n('propPrivate', 'Private query')) + '</label></div>'
      + '<div class="prop-actions"><button id="btnDupQ">' + esc(i18n('duplicate', 'Duplicate')) + '</button><button id="btnDelQ">' + esc(i18n('delete', 'Delete')) + '</button></div>'
      + '<div class="pane-header steps-hdr"><span>' + esc(i18n('appliedSteps', 'Applied Steps')) + ' (' + q.steps.length + ')</span></div>';

    if (q.steps.length === 0) {
      html += '<div class="q-meta">' + esc(i18n('notLetInHint', 'Not a let...in expression. Click a quick step above to wrap it, or edit in the M Formula tab.')) + '</div>';
    } else {
      html += '<div role="listbox" aria-label="Applied Steps">';
      q.steps.forEach((step, idx) => {
        const sel = idx === selectedStepIndex;
        const canUp = idx > 0;
        const canDown = idx < q.steps.length - 1;
        const canDel = q.steps.length > 1;
        const badges = (step.isResult ? '<span class="type-pill" title="Query output step">result</span>' : '')
          + (state.preview && state.preview.stepName === step.name ? '<span class="type-pill" title="Currently previewed step">preview</span>' : '');
        html += '<div class="step-item ' + (sel ? 'selected' : '') + '" role="option" tabindex="0" aria-selected="' + (sel ? 'true' : 'false') + '" data-idx="' + idx + '" title="Double-click or F2 to rename; Delete to remove; Alt+Up/Down to reorder">'
          + '<span class="step-label" title="' + esc(step.name) + ' (' + esc(step.category) + ')">' + esc(step.name) + ' <span class="q-meta">(' + esc(step.category) + ')</span></span>'
          + badges
          + '<span class="step-actions">'
          + '<button data-op="previewStep" data-idx="' + idx + '" aria-label="Preview data at this step" title="Preview data at this step in Excel">▶</button>'
          + '<button data-op="moveUp" data-idx="' + idx + '" aria-label="Move step up" title="Move Up"' + (canUp ? '' : ' disabled') + '>↑</button>'
          + '<button data-op="moveDown" data-idx="' + idx + '" aria-label="Move step down" title="Move Down"' + (canDown ? '' : ' disabled') + '>↓</button>'
          + '<button data-op="renameStep" data-idx="' + idx + '" aria-label="Rename step" title="Rename">✎</button>'
          + '<button data-op="deleteStep" data-idx="' + idx + '" aria-label="Delete step" title="Delete"' + (canDel ? '' : ' disabled') + '>×</button>'
          + '</span></div>';
      });
      html += '</div>';
    }
    el.innerHTML = html;

    $('btnRenameQ').addEventListener('click', () => confirmDiscardIfDirty(() => vscode.postMessage({ type: 'renameQuery', queryName: q.name })));
    $('btnDupQ').addEventListener('click', () => confirmDiscardIfDirty(() => vscode.postMessage({ type: 'duplicateQuery', queryName: q.name })));
    $('btnDelQ').addEventListener('click', () => confirmDiscardIfDirty(() => vscode.postMessage({ type: 'deleteQuery', queryName: q.name })));
    $('propDesc').addEventListener('input', () => setDirty(true));
    $('propDesc').addEventListener('change', () => saveCurrent());
    $('propGroup').addEventListener('change', () => saveCurrent());
    $('propPrivate').addEventListener('change', () => saveCurrent());

    const stepRows = Array.from(el.querySelectorAll('.step-item'));
    stepRows.forEach((row, i) => {
      row.addEventListener('click', (ev) => {
        if (ev.target.tagName === 'BUTTON') return;
        const nextIdx = Number(row.getAttribute('data-idx'));
        const changedStep = nextIdx !== selectedStepIndex;
        selectedStepIndex = nextIdx;
        stepRows.forEach((r, ri) => {
          const isSel = ri === selectedStepIndex;
          r.classList.toggle('selected', isSel);
          r.setAttribute('aria-selected', isSel ? 'true' : 'false');
        });
        setFxDirty(false);
        syncFormulaBar();
        if (changedStep && activeTab === 'preview' && autoRefreshPreview && q.steps[nextIdx]) {
          const targetStep = q.steps[nextIdx];
          triggerPreview(targetStep.isResult ? '' : targetStep.name);
        }
      });
      row.addEventListener('dblclick', (ev) => {
        if (ev.target.tagName === 'BUTTON') return;
        const idx = Number(row.getAttribute('data-idx'));
        confirmDiscardIfDirty(() => vscode.postMessage({ type: 'applyStepMutation', queryName: q.name, op: 'renameStep', index: idx }));
      });
      row.addEventListener('keydown', (ev) => {
        if (ev.target !== row) return;
        const idx = Number(row.getAttribute('data-idx'));
        if (ev.altKey && ev.key === 'ArrowUp' && idx > 0) {
          ev.preventDefault();
          confirmDiscardIfDirty(() => vscode.postMessage({ type: 'applyStepMutation', queryName: q.name, op: 'moveUp', index: idx }));
        } else if (ev.altKey && ev.key === 'ArrowDown' && idx < q.steps.length - 1) {
          ev.preventDefault();
          confirmDiscardIfDirty(() => vscode.postMessage({ type: 'applyStepMutation', queryName: q.name, op: 'moveDown', index: idx }));
        } else if (ev.key === 'F2') {
          ev.preventDefault();
          confirmDiscardIfDirty(() => vscode.postMessage({ type: 'applyStepMutation', queryName: q.name, op: 'renameStep', index: idx }));
        } else if (ev.key === 'Delete' && q.steps.length > 1) {
          ev.preventDefault();
          confirmDiscardIfDirty(() => vscode.postMessage({ type: 'applyStepMutation', queryName: q.name, op: 'deleteStep', index: idx }));
        } else if (ev.key === 'ArrowDown' && stepRows[i + 1]) {
          ev.preventDefault();
          stepRows[i + 1].focus();
        } else if (ev.key === 'ArrowUp' && stepRows[i - 1]) {
          ev.preventDefault();
          stepRows[i - 1].focus();
        } else if (ev.key === 'Enter' || ev.key === ' ') {
          ev.preventDefault();
          row.click();
        }
      });
    });
    el.querySelectorAll('.step-actions button').forEach(btn => {
      btn.addEventListener('click', (ev) => {
        ev.stopPropagation();
        if (btn.disabled) return;
        const op = btn.getAttribute('data-op');
        const idx = Number(btn.getAttribute('data-idx'));
        if (op === 'previewStep') {
          selectedStepIndex = idx;
          syncFormulaBar();
          renderSettings();
          triggerPreview(q.steps[idx]?.name);
          return;
        }
        confirmDiscardIfDirty(() => vscode.postMessage({
          type: 'applyStepMutation',
          queryName: q.name,
          op,
          index: idx,
        }));
      });
    });
  }

  function syncFormulaBar() {
    if (!state || !state.selectedQuery) {
      $('fxStepLabel').textContent = '';
      $('fxInput').value = '';
      return;
    }
    const steps = state.selectedQuery.steps;
    if (selectedStepIndex < 0 || selectedStepIndex >= steps.length) {
      selectedStepIndex = steps.length - 1;
    }
    if (selectedStepIndex >= 0) {
      $('fxStepLabel').textContent = steps[selectedStepIndex].name + ' =';
      $('fxInput').value = steps[selectedStepIndex].expression;
    } else {
      $('fxStepLabel').textContent = '=';
      $('fxInput').value = draftFormula;
    }
  }

  function applyFormulaBar() {
    if (!state?.selectedQuery) return;
    if (selectedStepIndex >= 0 && selectedStepIndex < state.selectedQuery.steps.length) {
      confirmDiscardIfDirty(() => {
        setFxDirty(false);
        vscode.postMessage({
          type: 'applyStepMutation',
          queryName: state.selectedQuery.name,
          op: 'updateExpression',
          index: selectedStepIndex,
          expression: $('fxInput').value,
        });
      }, { ignoreFx: true });
    } else {
      draftFormula = $('fxInput').value;
      saveCurrent();
    }
  }

  function saveCurrent(onSaved) {
    if (!state || !state.selectedQuery) return;
    const saveId = onSaved ? String(nextSaveId++) : undefined;
    if (saveId && onSaved) {
      pendingSaves.set(saveId, onSaved);
    }
    vscode.postMessage({
      type: 'saveQuery',
      ...(saveId ? { saveId } : {}),
      queryName: state.selectedQuery.name,
      formula: draftFormula,
      description: $('propDesc') ? $('propDesc').value : state.selectedQuery.description,
      groupId: $('propGroup') ? ($('propGroup').value || null) : state.selectedQuery.groupId,
      isPrivate: $('propPrivate') ? $('propPrivate').checked : state.selectedQuery.isPrivate,
    });
  }

  function hideContextMenu() {
    const m = $('ctxMenu');
    if (m) { m.classList.remove('visible'); m.innerHTML = ''; }
  }

  function showContextMenu(x, y, header, items) {
    const m = $('ctxMenu');
    if (!m) return;
    let html = '<div class="ctx-hdr">' + esc(header) + '</div>';
    items.forEach((it, idx) => {
      if (it.sep) { html += '<div class="ctx-sep"></div>'; }
      else { html += '<div class="ctx-item" role="menuitem" tabindex="-1" data-midx="' + idx + '">' + esc(it.label) + '</div>'; }
    });
    m.innerHTML = html;
    m.style.left = '0px';
    m.style.top = '0px';
    m.classList.add('visible');
    const vw = window.innerWidth;
    const vh = window.innerHeight;
    const rect = m.getBoundingClientRect();
    m.style.left = Math.max(4, Math.min(x, vw - rect.width - 6)) + 'px';
    m.style.top = Math.max(4, Math.min(y, vh - rect.height - 6)) + 'px';
    const menuItems = Array.from(m.querySelectorAll('.ctx-item'));
    menuItems.forEach((el, mi) => {
      el.addEventListener('click', () => {
        const it = items[Number(el.getAttribute('data-midx'))];
        hideContextMenu();
        if (it && it.run) it.run();
      });
      el.addEventListener('keydown', (ev) => {
        if (ev.key === 'ArrowDown') { ev.preventDefault(); menuItems[(mi + 1) % menuItems.length]?.focus(); }
        else if (ev.key === 'ArrowUp') { ev.preventDefault(); menuItems[(mi - 1 + menuItems.length) % menuItems.length]?.focus(); }
        else if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); el.click(); }
      });
    });
    if (menuItems[0]) menuItems[0].focus();
  }

  function runGridAction(action, column, extra) {
    if (!state?.selectedQuery) return;
    const steps = state.selectedQuery.steps || [];
    let afterStepIndex = steps.length - 1;
    if (state.preview?.stepName) {
      const sIdx = steps.findIndex(s => s.name.toLowerCase() === state.preview.stepName.toLowerCase());
      if (sIdx >= 0) afterStepIndex = sIdx;
    } else if (selectedStepIndex >= 0 && selectedStepIndex < steps.length) {
      afterStepIndex = selectedStepIndex;
    }
    confirmDiscardIfDirty(() => vscode.postMessage({
      type: 'applyStepMutation',
      queryName: state.selectedQuery.name,
      op: 'gridAction',
      action,
      column,
      afterStepIndex,
      autoRefreshPreview,
      maxRows: previewMaxRows,
      ...(extra || {}),
    }));
  }

  document.addEventListener('click', hideContextMenu);
  document.addEventListener('scroll', hideContextMenu, true);
  window.addEventListener('resize', hideContextMenu);
  window.addEventListener('blur', hideContextMenu);
  document.addEventListener('keydown', (ev) => { if (ev.key === 'Escape') hideContextMenu(); });

  function triggerPreview(explicitStepName) {
    if (!state?.selectedQuery || previewLoading) return;
    clearError();
    const steps = state.selectedQuery.steps || [];
    const stepName = explicitStepName !== undefined
      ? (explicitStepName || undefined)
      : (selectedStepIndex >= 0 && selectedStepIndex < steps.length - 1 ? steps[selectedStepIndex].name : undefined);
    vscode.postMessage({
      type: 'previewInExcel',
      queryName: state.selectedQuery.name,
      maxRows: previewMaxRows,
      ...(stepName ? { stepName } : {}),
      ...(dirty ? { draftFormula } : {}),
    });
  }

  function esc(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  document.querySelectorAll('.tab').forEach(t => {
    t.addEventListener('click', () => setActiveTab(t.getAttribute('data-tab')));
  });

  $('btnCloseError').addEventListener('click', clearError);
  $('btnNewQuery').addEventListener('click', () => confirmDiscardIfDirty(() => vscode.postMessage({ type: 'newQuery', kind: 'query' })));
  $('btnNewDbQuery').addEventListener('click', () => confirmDiscardIfDirty(() => vscode.postMessage({ type: 'newDatabaseQuery' })));
  $('btnNewParam').addEventListener('click', () => confirmDiscardIfDirty(() => vscode.postMessage({ type: 'newQuery', kind: 'parameter' })));
  $('btnNewGroup').addEventListener('click', () => vscode.postMessage({ type: 'newGroup' }));
  $('btnPreview').addEventListener('click', () => triggerPreview());
  $('btnOpenCode').addEventListener('click', () => {
    if (!state?.selectedQuery) return;
    confirmDiscardIfDirty(() => vscode.postMessage({ type: 'openCodeView', queryName: state.selectedQuery.name }));
  });
  $('btnSave').addEventListener('click', () => saveCurrent());
  $('btnRefresh').addEventListener('click', () => confirmDiscardIfDirty(() => vscode.postMessage({ type: 'refresh' })));
  $('querySearch').addEventListener('input', (e) => { searchFilter = e.target.value; renderQueries(); });
  const LAYOUT_DEFAULTS = { leftW: 240, rightW: 320, fxH: 32, diagH: 120 };
  const savedLayout = (() => {
    try { return Object.assign({}, LAYOUT_DEFAULTS, vscode.getState() || {}); } catch { return { ...LAYOUT_DEFAULTS }; }
  })();
  function persistLayout() {
    try { vscode.setState(savedLayout); } catch {}
  }
  function clampPaneWidths() {
    const vw = window.innerWidth || 1024;
    if (vw <= 860) {
      const maxLeft = Math.max(140, Math.min(480, vw - 220));
      return { leftW: Math.max(140, Math.min(maxLeft, savedLayout.leftW)), rightW: savedLayout.rightW };
    }
    const avail = Math.max(380, vw - 252);
    let leftW = Math.max(160, Math.min(480, savedLayout.leftW));
    let rightW = Math.max(220, Math.min(540, savedLayout.rightW));
    if (leftW + rightW > avail) {
      const ratio = avail / (leftW + rightW);
      leftW = Math.max(140, Math.floor(leftW * ratio));
      rightW = Math.max(180, avail - leftW);
    }
    return { leftW, rightW };
  }
  function applyLayoutVars() {
    const root = document.documentElement.style;
    const clamped = clampPaneWidths();
    root.setProperty('--left-w', clamped.leftW + 'px');
    root.setProperty('--right-w', clamped.rightW + 'px');
    root.setProperty('--fx-h', savedLayout.fxH + 'px');
    root.setProperty('--diag-h', savedLayout.diagH + 'px');
    const expanded = savedLayout.fxH > 40;
    fxExpanded = expanded;
    const fx = $('fxInput');
    const btn = $('btnExpandFx');
    if (fx) fx.classList.toggle('expanded', expanded);
    if (btn) btn.textContent = expanded ? '▴' : '▾';
  }
  window.addEventListener('resize', applyLayoutVars);
  function bindSash(sashEl, axis, onDelta, onReset) {
    if (!sashEl) return;
    let startPos = 0;
    let dragging = false;
    sashEl.addEventListener('pointerdown', (ev) => {
      if (ev.button !== 0) return;
      ev.preventDefault();
      dragging = true;
      startPos = axis === 'x' ? ev.clientX : ev.clientY;
      sashEl.classList.add('dragging');
      document.body.classList.add(axis === 'x' ? 'resizing-col' : 'resizing-row');
      if (sashEl.setPointerCapture) sashEl.setPointerCapture(ev.pointerId);
    });
    sashEl.addEventListener('pointermove', (ev) => {
      if (!dragging) return;
      const cur = axis === 'x' ? ev.clientX : ev.clientY;
      const delta = cur - startPos;
      if (delta === 0) return;
      startPos = cur;
      onDelta(delta);
    });
    const endDrag = (ev) => {
      if (!dragging) return;
      dragging = false;
      sashEl.classList.remove('dragging');
      document.body.classList.remove('resizing-col', 'resizing-row');
      if (ev && sashEl.releasePointerCapture) {
        try { sashEl.releasePointerCapture(ev.pointerId); } catch {}
      }
      persistLayout();
    };
    sashEl.addEventListener('pointerup', endDrag);
    sashEl.addEventListener('pointercancel', endDrag);
    sashEl.addEventListener('dblclick', () => { onReset(); persistLayout(); });
    sashEl.addEventListener('keydown', (ev) => {
      const step = ev.shiftKey ? 32 : 16;
      if (axis === 'x' && (ev.key === 'ArrowLeft' || ev.key === 'ArrowRight')) {
        ev.preventDefault();
        onDelta(ev.key === 'ArrowRight' ? step : -step);
        persistLayout();
      } else if (axis === 'y' && (ev.key === 'ArrowUp' || ev.key === 'ArrowDown')) {
        ev.preventDefault();
        onDelta(ev.key === 'ArrowDown' ? step : -step);
        persistLayout();
      } else if (ev.key === 'Home') {
        ev.preventDefault();
        onReset();
        persistLayout();
      }
    });
  }
  function wireDiagSash() {
    bindSash($('sashDiag'), 'y', (dy) => {
      savedLayout.diagH = Math.max(60, Math.min(320, savedLayout.diagH - dy));
      applyLayoutVars();
    }, () => {
      savedLayout.diagH = LAYOUT_DEFAULTS.diagH;
      applyLayoutVars();
    });
  }
  bindSash($('sashLeft'), 'x', (dx) => {
    const maxLeft = Math.max(160, Math.min(480, window.innerWidth - savedLayout.rightW - 260));
    savedLayout.leftW = Math.max(160, Math.min(maxLeft, savedLayout.leftW + dx));
    applyLayoutVars();
  }, () => {
    savedLayout.leftW = LAYOUT_DEFAULTS.leftW;
    applyLayoutVars();
  });
  bindSash($('sashRight'), 'x', (dx) => {
    const maxRight = Math.max(220, Math.min(540, window.innerWidth - savedLayout.leftW - 260));
    savedLayout.rightW = Math.max(220, Math.min(maxRight, savedLayout.rightW - dx));
    applyLayoutVars();
  }, () => {
    savedLayout.rightW = LAYOUT_DEFAULTS.rightW;
    applyLayoutVars();
  });
  bindSash($('sashFx'), 'y', (dy) => {
    savedLayout.fxH = Math.max(32, Math.min(280, savedLayout.fxH + dy));
    applyLayoutVars();
  }, () => {
    savedLayout.fxH = LAYOUT_DEFAULTS.fxH;
    applyLayoutVars();
  });
  applyLayoutVars();

  function setFxExpanded(expanded) {
    savedLayout.fxH = expanded ? Math.max(96, savedLayout.fxH > 40 ? savedLayout.fxH : 96) : LAYOUT_DEFAULTS.fxH;
    applyLayoutVars();
    persistLayout();
  }
  $('btnExpandFx').addEventListener('click', () => setFxExpanded(!fxExpanded));
  $('btnApplyFx').addEventListener('click', () => applyFormulaBar());
  $('fxInput').addEventListener('input', () => setFxDirty(true));
  $('fxInput').addEventListener('keydown', (e) => {
    if (e.key === 'Enter' && (e.ctrlKey || e.metaKey || (!fxExpanded && !e.shiftKey))) {
      e.preventDefault();
      applyFormulaBar();
    } else if (e.key === 'Enter' && !fxExpanded && e.shiftKey) {
      setFxExpanded(true);
    } else if (e.key === 'Escape') {
      e.preventDefault();
      setFxDirty(false);
      syncFormulaBar();
      $('fxInput').blur();
    }
  });
  document.querySelectorAll('[data-step]').forEach(btn => {
    btn.addEventListener('click', () => {
      if (!state?.selectedQuery) return;
      const steps = state.selectedQuery.steps || [];
      const afterStepIndex = selectedStepIndex >= 0 && selectedStepIndex < steps.length ? selectedStepIndex : steps.length - 1;
      confirmDiscardIfDirty(() => vscode.postMessage({
        type: 'applyStepMutation',
        queryName: state.selectedQuery.name,
        op: 'addQuickStep',
        template: btn.getAttribute('data-step'),
        afterStepIndex,
        autoRefreshPreview,
        maxRows: previewMaxRows,
      }));
    });
  });
  window.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
      e.preventDefault();
      if (document.activeElement === $('fxInput') && state?.selectedQuery?.steps?.[selectedStepIndex] && $('fxInput').value !== state.selectedQuery.steps[selectedStepIndex].expression) {
        applyFormulaBar();
      } else {
        saveCurrent();
      }
    }
  });

  window.addEventListener('message', (event) => {
    const msg = event.data;
    if (msg.type === 'previewResult') {
      previewLoading = false;
      clearError();
      if (state) {
        state.preview = msg.preview;
        state.statusMessage = msg.statusMessage;
      }
      if (msg.activateTab === 'preview' && activeTab !== 'preview') {
        activeTab = 'preview';
        document.querySelectorAll('.tab').forEach(t => {
          const isAct = t.getAttribute('data-tab') === activeTab;
          t.classList.toggle('active', isAct);
          t.setAttribute('aria-selected', isAct ? 'true' : 'false');
        });
      }
      updateRibbonState();
      renderCenter();
      renderSettings();
      setStatus(msg.statusMessage || '');
    } else if (msg.type === 'state') {
      const prevName = lastQueryName;
      state = msg.payload;
      previewLoading = false;
      clearError();
      const currName = state.selectedQuery ? state.selectedQuery.name : null;
      if (currName !== prevName) {
        previewRowFilter = '';
        sortColIdx = -1;
        sortDir = 1;
        lastDiagnostics = [];
      }
      lastQueryName = currName;
      hasLiveDiagnostics = false;
      const tabCode = $('tabCode');
      if (tabCode) {
        const dc = state.diagnosticCount || 0;
        const mFormulaTab = i18n('tabMFormula', 'M Formula');
        tabCode.textContent = dc > 0 ? (mFormulaTab + ' (' + dc + ')') : mFormulaTab;
      }
      draftFormula = state.selectedQuery ? state.selectedQuery.formula : '';
      setDirty(false);
      if (typeof state.focusStepIndex === 'number') {
        selectedStepIndex = state.focusStepIndex;
      } else if (currName !== prevName) {
        selectedStepIndex = state.selectedQuery ? state.selectedQuery.steps.length - 1 : -1;
      } else if (state.selectedQuery && selectedStepIndex >= state.selectedQuery.steps.length) {
        selectedStepIndex = state.selectedQuery.steps.length - 1;
      }
      if (state.activateTab) {
        activeTab = state.activateTab;
        document.querySelectorAll('.tab').forEach(x => {
          const isAct = x.getAttribute('data-tab') === activeTab;
          x.classList.toggle('active', isAct);
          x.setAttribute('aria-selected', isAct ? 'true' : 'false');
        });
      }
      $('workbookLabel').textContent = state.fileName;
      if (state.statusMessage) setStatus(state.statusMessage);
      else setStatus(state.selectedQuery ? ('Editing "' + state.selectedQuery.name + '"') : i18n('readyStatus', 'Ready'));
      updateRibbonState();
      renderQueries();
      syncFormulaBar();
      renderCenter();
      renderSettings();
    } else if (msg.type === 'previewLoading') {
      previewLoading = true;
      previewLoadingStep = msg.stepName || '';
      updateRibbonState();
      setStatus('Evaluating "' + msg.queryName + '"' + (previewLoadingStep ? (' @ step "' + previewLoadingStep + '"') : '') + ' in Excel...');
      if (activeTab === 'preview') renderCenter();
    } else if (msg.type === 'previewDone') {
      previewLoading = false;
      previewLoadingStep = '';
      updateRibbonState();
      if (msg.statusMessage) setStatus(msg.statusMessage);
      if (activeTab === 'preview') renderCenter();
    } else if (msg.type === 'status') {
      if (msg.message) setStatus(msg.message);
    } else if (msg.type === 'diagnostics') {
      hasLiveDiagnostics = true;
      lastDiagnostics = msg.diagnostics || [];
      const tabCode = $('tabCode');
      if (tabCode) {
        const mFormulaTab = i18n('tabMFormula', 'M Formula');
        tabCode.textContent = lastDiagnostics.length > 0 ? (mFormulaTab + ' (' + lastDiagnostics.length + ')') : mFormulaTab;
      }
      renderDiagnosticsPanel();
    } else if (msg.type === 'confirmDiscardResult') {
      const cb = pendingConfirms.get(msg.requestId);
      pendingConfirms.delete(msg.requestId);
      if (cb) cb(msg.choice);
    } else if (msg.type === 'saveResult') {
      const cb = pendingSaves.get(msg.saveId);
      pendingSaves.delete(msg.saveId);
      if (cb && msg.ok) cb();
    } else if (msg.type === 'formatted') {
      const changed = msg.formula !== draftFormula;
      draftFormula = msg.formula;
      const ta = $('codeEditor');
      if (ta) ta.value = msg.formula;
      if (changed) {
        setDirty(true);
        setStatus(i18n('formattedStatus', 'Formatted M code (Ctrl+S to save).'));
      } else {
        setStatus(i18n('alreadyFormattedStatus', 'M code is already formatted.'));
      }
      scheduleDiagnostics(draftFormula);
    } else if (msg.type === 'i18n') {
      applyI18n(msg);
    } else if (msg.type === 'error') {
      previewLoading = false;
      updateRibbonState();
      showError(msg.message);
    }
  });

  function applyI18n(msg) {
    const prevI18n = I18N;
    if (msg.lang) document.documentElement.lang = msg.lang;
    if (msg.dir) document.documentElement.dir = msg.dir;
    if (msg.htmlTitle) document.title = msg.htmlTitle;
    I18N = msg.i18n || I18N;

    const ribbon = document.querySelector('.ribbon');
    if (ribbon) ribbon.setAttribute('aria-label', i18n('ribbonAria', 'Power Query actions'));
    if ($('btnNewQuery')) $('btnNewQuery').textContent = i18n('addQuery', '+ Query');
    if ($('btnNewDbQuery')) $('btnNewDbQuery').textContent = i18n('addDatabase', '+ Database');
    if ($('btnNewParam')) $('btnNewParam').textContent = i18n('addParameter', '+ Parameter');
    if ($('btnNewGroup')) $('btnNewGroup').textContent = i18n('addGroup', '+ Group');

    const stepLabels = {
      filter: ['stepFilter', 'Filter'],
      addColumn: ['stepAddColumn', 'Add Column'],
      selectCols: ['stepChooseCols', 'Choose Cols'],
      removeCols: ['stepRemoveCols', 'Remove Cols'],
      sort: ['stepSort', 'Sort'],
      group: ['stepGroupBy', 'Group By'],
      changeType: ['stepChangeType', 'Change Type'],
      custom: ['stepCustom', '+ Custom Step'],
    };
    document.querySelectorAll('[data-step]').forEach(btn => {
      const entry = stepLabels[btn.getAttribute('data-step')];
      if (entry) btn.textContent = i18n(entry[0], entry[1]);
    });

    if ($('btnPreview')) $('btnPreview').textContent = i18n('queryExcel', 'Query Excel');
    if ($('btnOpenCode')) $('btnOpenCode').textContent = i18n('openMCode', 'Open M Code (IntelliSense)');
    updateDirtyIndicator();
    if ($('btnRefresh')) $('btnRefresh').textContent = i18n('refresh', 'Refresh');
    if ($('btnCloseError')) $('btnCloseError').setAttribute('aria-label', i18n('dismissErrorAria', 'Dismiss error'));

    const fxIn = $('fxInput');
    if (fxIn) {
      fxIn.setAttribute('aria-label', i18n('fxInputAria', 'Step M expression'));
      fxIn.setAttribute('placeholder', i18n('fxPlaceholder', 'Select an Applied Step to edit its M expression (Enter to apply, Shift+Enter for newline, Esc to revert)...'));
    }
    const btnExpFx = $('btnExpandFx');
    if (btnExpFx) {
      btnExpFx.setAttribute('title', i18n('expandFxTitle', 'Expand or collapse multi-line formula bar'));
      btnExpFx.setAttribute('aria-label', i18n('expandFxAria', 'Toggle multi-line formula bar'));
    }
    if ($('btnApplyFx')) $('btnApplyFx').textContent = i18n('applyStep', 'Apply Step');

    const qHdr = document.querySelector('.pane-queries .pane-header span:first-child');
    if (qHdr) qHdr.textContent = i18n('queriesHeading', 'Queries');
    const qSearch = $('querySearch');
    if (qSearch) {
      qSearch.setAttribute('aria-label', i18n('filterQueriesAria', 'Filter queries'));
      qSearch.setAttribute('placeholder', i18n('filterQueriesPlaceholder', 'Filter queries...'));
    }
    if ($('queriesList')) $('queriesList').setAttribute('aria-label', i18n('queriesListAria', 'Workbook Power Queries'));

    const tabsBar = document.querySelector('.tabs');
    if (tabsBar) tabsBar.setAttribute('aria-label', i18n('tabsAria', 'Query views'));
    const tabPreview = document.querySelector('[data-tab="preview"]');
    if (tabPreview) tabPreview.textContent = i18n('tabDataPreview', 'Data Preview');
    const tabDeps = document.querySelector('[data-tab="deps"]');
    if (tabDeps) tabDeps.textContent = i18n('tabDependencies', 'Dependencies');
    const tabCode = $('tabCode');
    if (tabCode) {
      const dc = hasLiveDiagnostics ? lastDiagnostics.length : (state ? (state.diagnosticCount || 0) : 0);
      const mFormulaTab = i18n('tabMFormula', 'M Formula');
      tabCode.textContent = dc > 0 ? (mFormulaTab + ' (' + dc + ')') : mFormulaTab;
    }

    const sHdr = document.querySelector('.pane-settings > .pane-header span');
    if (sHdr) sHdr.textContent = i18n('querySettingsHeading', 'Query Settings');

    if ($('sashFx')) {
      $('sashFx').setAttribute('aria-label', i18n('sashFxAria', 'Resize formula bar'));
      $('sashFx').setAttribute('title', i18n('sashFxTitle', 'Drag to resize formula bar (double-click to reset)'));
    }
    if ($('sashLeft')) {
      $('sashLeft').setAttribute('aria-label', i18n('sashLeftAria', 'Resize Queries sidebar'));
      $('sashLeft').setAttribute('title', i18n('sashLeftTitle', 'Drag to resize Queries sidebar (double-click to reset)'));
    }
    if ($('sashRight')) {
      $('sashRight').setAttribute('aria-label', i18n('sashRightAria', 'Resize Query Settings panel'));
      $('sashRight').setAttribute('title', i18n('sashRightTitle', 'Drag to resize Query Settings panel (double-click to reset)'));
    }
    if ($('sashDiag')) {
      $('sashDiag').setAttribute('aria-label', i18n('sashDiagAria', 'Resize diagnostics panel'));
      $('sashDiag').setAttribute('title', i18n('sashDiagTitle', 'Drag to resize diagnostics panel (double-click to reset)'));
    }

    const statusEl = $('statusText');
    if (statusEl) {
      const curStatus = statusEl.textContent || '';
      const knownStatusKeys = [
        ['loadingStatus', 'Loading Power Queries...'],
        ['readyStatus', 'Ready'],
        ['refreshedFromWorkbook', 'Refreshed from workbook.'],
        ['unsavedChangesStatus', 'Unsaved changes (Ctrl+S to save).'],
        ['formattedStatus', 'Formatted M code (Ctrl+S to save).'],
        ['alreadyFormattedStatus', 'M code is already formatted.'],
        ['previewComplete', 'Preview complete.'],
        ['previewCancelled', 'Preview cancelled.'],
      ];
      if (!state) {
        setStatus(i18n('loadingStatus', 'Loading Power Queries...'));
      } else {
        for (const [sk, fb] of knownStatusKeys) {
          if (curStatus === (prevI18n[sk] || fb) || curStatus === fb) {
            setStatus(i18n(sk, fb));
            break;
          }
        }
      }
    }

    const qList = $('queriesList');
    const prevQScroll = qList ? qList.scrollTop : 0;
    renderQueries();
    if (qList) qList.scrollTop = prevQScroll;

    if (activeTab === 'code' && $('codeEditor')) {
      if ($('btnFormatM')) $('btnFormatM').textContent = i18n('formatM', 'Format M');
      if ($('btnJumpCode')) $('btnJumpCode').textContent = i18n('openInVsCodeEditor', 'Open in VS Code Editor (Full IntelliSense)');
      renderDiagnosticsPanel();
    } else {
      const prevFilterEl = $('previewFilterInput');
      const filterFocused = prevFilterEl && document.activeElement === prevFilterEl;
      const filterStart = filterFocused ? prevFilterEl.selectionStart : null;
      const filterEnd = filterFocused ? prevFilterEl.selectionEnd : null;
      renderCenter();
      const nextFilterEl = $('previewFilterInput');
      if (filterFocused && nextFilterEl) {
        nextFilterEl.focus();
        if (typeof filterStart === 'number' && typeof filterEnd === 'number') {
          try { nextFilterEl.setSelectionRange(filterStart, filterEnd); } catch {}
        }
      }
    }

    const prevDescEl = $('propDesc');
    const hadDesc = !!prevDescEl;
    const savedDescVal = prevDescEl ? prevDescEl.value : null;
    const descFocused = prevDescEl && document.activeElement === prevDescEl;
    const descSelStart = descFocused ? prevDescEl.selectionStart : null;
    const descSelEnd = descFocused ? prevDescEl.selectionEnd : null;
    const descScrollTop = prevDescEl ? prevDescEl.scrollTop : 0;
    const prevNameEl = $('propName');
    const nameFocused = prevNameEl && document.activeElement === prevNameEl;
    const savedNameVal = nameFocused ? prevNameEl.value : null;
    const nameSelStart = nameFocused ? prevNameEl.selectionStart : null;
    const nameSelEnd = nameFocused ? prevNameEl.selectionEnd : null;
    const prevGroupEl = $('propGroup');
    const savedGroupVal = prevGroupEl ? prevGroupEl.value : null;
    const prevPrivEl = $('propPrivate');
    const savedPrivChecked = prevPrivEl ? prevPrivEl.checked : null;
    const settingsPaneEl = $('settingsPane');
    const prevSettingsScroll = settingsPaneEl ? settingsPaneEl.scrollTop : 0;

    renderSettings();

    const nextDescEl = $('propDesc');
    if (hadDesc && nextDescEl && savedDescVal !== null) {
      nextDescEl.value = savedDescVal;
      nextDescEl.scrollTop = descScrollTop;
      if (descFocused) {
        nextDescEl.focus();
        if (typeof descSelStart === 'number' && typeof descSelEnd === 'number') {
          try { nextDescEl.setSelectionRange(descSelStart, descSelEnd); } catch {}
        }
      }
    }
    const nextNameEl = $('propName');
    if (nameFocused && nextNameEl) {
      if (savedNameVal !== null) nextNameEl.value = savedNameVal;
      nextNameEl.focus();
      if (typeof nameSelStart === 'number' && typeof nameSelEnd === 'number') {
        try { nextNameEl.setSelectionRange(nameSelStart, nameSelEnd); } catch {}
      }
    }
    if (savedGroupVal !== null && $('propGroup')) {
      $('propGroup').value = savedGroupVal;
    }
    if (savedPrivChecked !== null && $('propPrivate')) {
      $('propPrivate').checked = savedPrivChecked;
    }
    if (settingsPaneEl) {
      settingsPaneEl.scrollTop = prevSettingsScroll;
    }
  }

  vscode.postMessage({ type: 'ready' });
</script>
</body>
</html>`;
	return markupHtml + scriptHtml;
}

export function openPowerQueryEditor(
	projectPath: string,
	bridge: ProjectEngine,
	explorer: ProjectExplorer,
	pqFs: XlidePowerQueryFileSystemProvider,
	log: (line: string) => void,
	queryName?: string,
	autoPreview = false,
): void {
	const key = projectIdentityKey(projectPath);
	const existing = openPanels.get(key);
	if (existing) {
		existing.reveal(queryName, autoPreview);
		return;
	}
	const panel = new PowerQueryEditorPanel(projectPath, bridge, explorer, pqFs, log, queryName, autoPreview);
	openPanels.set(key, panel);
}

function resolveTargetFromArg(arg?: XlideNode | { filePath?: string; queryName?: string }): {
	projectPath?: string;
	queryName?: string;
} {
	if (arg && typeof arg === 'object') {
		if ('filePath' in arg && typeof arg.filePath === 'string') {
			const queryName = 'pqQueryName' in arg && typeof arg.pqQueryName === 'string'
				? arg.pqQueryName
				: 'queryName' in arg && typeof arg.queryName === 'string'
					? arg.queryName
					: undefined;
			return { projectPath: arg.filePath, queryName };
		}
	}
	const active = vscode.window.activeTextEditor;
	if (active) {
		const decoded = decodePowerQueryUri(active.document.uri);
		if (decoded) {
			return decoded;
		}
	}
	return {};
}

export function registerPowerQueryCommands(
	bridge: ProjectEngine,
	explorer: ProjectExplorer,
	pqFs: XlidePowerQueryFileSystemProvider,
	log: (line: string) => void,
): vscode.Disposable[] {
	return [
		registerXlideCommand('xlide.pq.openEditor', async (arg?: XlideNode) => {
			const target = resolveTargetFromArg(arg);
			if (!target.projectPath || !isPowerQueryExcelPath(target.projectPath)) {
				void vscode.window.showInformationMessage(uiT('ui.webviews.pqEditor.selectWorkbookInfo'));
				return;
			}
			openPowerQueryEditor(target.projectPath, bridge, explorer, pqFs, log, target.queryName);
		}),

		registerXlideCommand('xlide.pq.openCode', async (arg?: XlideNode) => {
			const target = resolveTargetFromArg(arg);
			if (!target.projectPath || !target.queryName) { return; }
			const uri = encodePowerQueryUri(target.projectPath, target.queryName);
			const doc = await vscode.workspace.openTextDocument(uri);
			await vscode.languages.setTextDocumentLanguage(doc, 'powerquery');
			await vscode.window.showTextDocument(doc, { preview: false });
		}),

		registerXlideCommand('xlide.pq.newQuery', async (arg?: XlideNode) => {
			const target = resolveTargetFromArg(arg);
			if (!target.projectPath || !isPowerQueryExcelPath(target.projectPath)) { return; }
			const name = await vscode.window.showInputBox({
				prompt: uiT('ui.webviews.pqEditor.promptNewQueryName'),
				value: 'Query1',
			});
			if (!name?.trim()) { return; }
			const formula = 'let\r\n    Source = #table({"Column1", "Column2"}, {{"A", 1}, {"B", 2}})\r\nin\r\n    Source';
			await runWriteWithHostCoordination(
				target.projectPath,
				() => bridge.call('writePowerQuery', { path: target.projectPath, query: name.trim(), formula }),
				log,
			);
			pqFs.notifyQueryChanged(target.projectPath, name.trim());
			explorer.refresh();
			const uri = encodePowerQueryUri(target.projectPath, name.trim());
			const doc = await vscode.workspace.openTextDocument(uri);
			await vscode.languages.setTextDocumentLanguage(doc, 'powerquery');
			await vscode.window.showTextDocument(doc, { preview: false });
		}),

		registerXlideCommand('xlide.pq.renameQuery', async (arg?: XlideNode) => {
			const target = resolveTargetFromArg(arg);
			if (!target.projectPath || !target.queryName) { return; }
			const newName = await vscode.window.showInputBox({
				prompt: uiT('ui.webviews.pqEditor.cmdPromptRenameQueryTo', { queryName: target.queryName }),
				value: target.queryName,
			});
			if (!newName?.trim() || newName.trim() === target.queryName) { return; }
			await runWriteWithHostCoordination(
				target.projectPath,
				() => bridge.call('renamePowerQuery', {
					path: target.projectPath,
					query: target.queryName,
					newName: newName.trim(),
					updateReferences: true,
				}),
				log,
			);
			pqFs.notifyQueryChanged(target.projectPath, target.queryName);
			pqFs.notifyQueryChanged(target.projectPath, newName.trim());
			renamePendingAgentReview(target.projectPath, pqAgentReviewKey(target.queryName), pqAgentReviewKey(newName.trim()));
			explorer.refresh();
		}),

		registerXlideCommand('xlide.pq.duplicateQuery', async (arg?: XlideNode) => {
			const target = resolveTargetFromArg(arg);
			if (!target.projectPath || !target.queryName) { return; }
			const detail = await bridge.call<PowerQueryDetail>('readPowerQuery', {
				path: target.projectPath,
				query: target.queryName,
			});
			const copyName = await vscode.window.showInputBox({
				prompt: uiT('ui.webviews.pqEditor.cmdPromptDuplicateAs', { queryName: target.queryName }),
				value: `${target.queryName} (2)`,
			});
			if (!copyName?.trim()) { return; }
			await runWriteWithHostCoordination(
				target.projectPath,
				() => bridge.call('writePowerQuery', {
					path: target.projectPath,
					query: copyName.trim(),
					formula: detail.formula,
					description: detail.description,
					groupId: detail.groupId,
					isPrivate: detail.isPrivate,
				}),
				log,
			);
			pqFs.notifyQueryChanged(target.projectPath, copyName.trim());
			explorer.refresh();
		}),

		registerXlideCommand('xlide.pq.deleteQuery', async (arg?: XlideNode) => {
			const target = resolveTargetFromArg(arg);
			if (!target.projectPath || !target.queryName) { return; }
			const deleteLabel = uiT('ui.webviews.pqEditor.delete');
			const choice = await vscode.window.showWarningMessage(
				uiT('ui.webviews.pqEditor.confirmDeleteQuery', {
					queryName: target.queryName,
					fileName: path.basename(target.projectPath),
				}),
				{ modal: true },
				deleteLabel,
			);
			if (choice !== deleteLabel) { return; }
			await runWriteWithHostCoordination(
				target.projectPath,
				() => bridge.call('deletePowerQuery', {
					path: target.projectPath,
					query: target.queryName,
				}),
				log,
			);
			pqFs.notifyQueryChanged(target.projectPath, target.queryName);
			discardPendingAgentReview(target.projectPath, pqAgentReviewKey(target.queryName));
			explorer.refresh();
		}),

		registerXlideCommand('xlide.pq.previewQuery', async (arg?: XlideNode) => {
			const target = resolveTargetFromArg(arg);
			if (!target.projectPath || !target.queryName) { return; }
			openPowerQueryEditor(target.projectPath, bridge, explorer, pqFs, log, target.queryName, true);
		}),

		new vscode.Disposable(() => {
			for (const panel of [...openPanels.values()]) {
				panel.dispose();
			}
			openPanels.clear();
		}),
	];
}
