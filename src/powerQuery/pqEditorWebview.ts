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
import { ProjectExplorer } from '../projectExplorer';
import { runWriteWithHostCoordination } from '../officeWriteCoordinator';
import { recordXlideWriteAuditEvent } from '../xlideWriteAudit';
import {
	discardPendingAgentReview,
	pqAgentReviewKey,
	renamePendingAgentReview,
	trackModuleWriteForAgentReview,
} from '../xlideAgentDiff';
import { errorMessage } from '../util/errors';
import { projectIdentityKey } from '../projectIdentity';
import { bridgeWebviewMessages, createXlideWebviewPanel } from '../webview/panelRegistry';
import { getActiveUiLanguage, getActiveUiTextDirection, getUiMessageSlice, onDidChangeUiLanguage, uiT } from '../uiI18n';
import '../uiI18nWebviewsCatalog';
import '../uiI18nPolishBatch3Catalog';
import {
	buildLetFormula,
	extractAppliedSteps,
} from '../vba/powerQuery/sectionParser';
import {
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
	encodePowerQueryUri,
	XlidePowerQueryFileSystemProvider,
} from './pqFileSystem';
import {
	buildDatabaseQueryFormula,
	escapeMStringLiteral,
	formatMFieldRef,
	formatMFilterValue,
	insertStepAfter,
	swapAdjacentSteps,
} from './pqEditorFormulas';
import { renderPowerQueryEditorShellHtmlForTest } from './pqEditorHtml';
import { applyStepMutationOp, promptDatabaseQuerySpec } from './pqEditorMutations';
import { registerPowerQueryCommandsWithPanel } from './pqEditorCommands';

export {
	buildDatabaseQueryFormula,
	escapeMStringLiteral,
	formatMFieldRef,
	formatMFilterValue,
	insertStepAfter,
	renderPowerQueryEditorShellHtmlForTest,
	swapAdjacentSteps,
};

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

class PowerQueryEditorPanel implements vscode.Disposable {
	private readonly _panel: vscode.WebviewPanel;
	private _selectedQueryName: string | undefined;
	private _lastPreview: PowerQueryPreviewResult | undefined;
	private _pendingAutoPreview = false;
	private _isDirty = false;
	private _selfWriting = false;
	private _stateSeq = 0;
	private _previewSeq = 0;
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
		this._panel = createXlideWebviewPanel(
			'xlide.powerQueryEditor',
			uiT('ui.webviews.pqEditor.panelTitle', { fileName: path.basename(_projectPath) }),
			{ retainContextWhenHidden: true },
		);
		this._panel.webview.html = this._renderShellHtml();
		this._panel.onDidDispose(() => this.dispose(), null, this._disposables);
		this._disposables.push(
			bridgeWebviewMessages<Record<string, unknown>>(
				this._panel.webview,
				(record) => this._handleMessage(record),
				{
					serialized: true,
					// Allow cancelPreview, dirtyChanged, and analyzeFormula immediately without waiting on queued mutations
					bypassQueue: (record) => {
						const t = String(record.type ?? '');
						return t === 'cancelPreview' || t === 'dirtyChanged' || t === 'analyzeFormula';
					},
					postError: false,
				},
			),
		);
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
			const rows = result.totalRowCount ?? result.rows.length;
			let statusMessage: string;
			if (result.source === 'excel-com') {
				if (opts.stepName) {
					if (result.elapsedMs !== undefined) {
						statusMessage = result.sessionReused
							? uiT('ui.webviews.pqEditor.previewedStepRowsTimedWarm', {
								queryName,
								stepName: opts.stepName,
								rows,
								ms: result.elapsedMs,
							})
							: uiT('ui.webviews.pqEditor.previewedStepRowsTimed', {
								queryName,
								stepName: opts.stepName,
								rows,
								ms: result.elapsedMs,
							});
					} else {
						statusMessage = uiT('ui.webviews.pqEditor.previewedStepRows', {
							queryName,
							stepName: opts.stepName,
							rows,
						});
					}
				} else if (result.elapsedMs !== undefined) {
					statusMessage = result.sessionReused
						? uiT('ui.webviews.pqEditor.previewedRowsTimedWarm', {
							queryName,
							rows,
							ms: result.elapsedMs,
						})
						: uiT('ui.webviews.pqEditor.previewedRowsTimed', {
							queryName,
							rows,
							ms: result.elapsedMs,
						});
				} else {
					statusMessage = uiT('ui.webviews.pqEditor.previewedRows', { queryName, rows });
				}
			} else {
				statusMessage = result.message ?? uiT('ui.webviews.pqEditor.previewComplete');
			}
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
			summary: uiT('ui.webviews.pqEditor.fs.savedQuery', { queryName }),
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
					const queryName = String(msg.queryName ?? this._selectedQueryName ?? uiT('ui.webviews.pqEditor.currentQueryFallback'));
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
					const label = String(msg.label ?? uiT('ui.webviews.pqEditor.copyDataFallback'));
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
					const prompted = await promptDatabaseQuerySpec();
					if (!prompted) { return; }
					const name = await this._promptUniqueQueryName(
						uiT('ui.webviews.pqEditor.promptDbQueryName'),
						prompted.suggestedName,
						{ title: uiT('ui.webviews.pqEditor.newDbQueryTitle') },
					);
					if (!name) { return; }
					const formula = buildDatabaseQueryFormula(prompted.spec);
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
					if (!queryName) { return; }
					const detail = await this._bridge.call<PowerQueryDetail>('readPowerQuery', {
						path: this._projectPath,
						query: queryName,
					});
					const extractedSteps = extractAppliedSteps(detail.formula);
					const initialResultStepName = extractedSteps.find((s) => s.isResult)?.name;
					const steps = extractedSteps.map((s) => ({
						name: s.name,
						expression: s.expression,
					}));

					const outcome = await applyStepMutationOp(msg, detail.formula, steps, initialResultStepName);
					if (outcome.status === 'noop') { return; }
					if (outcome.status === 'error') {
						this._post({ type: 'error', message: outcome.message });
						return;
					}
					const { focusStepIndex, resultStepName } = outcome;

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

export function registerPowerQueryCommands(
	bridge: ProjectEngine,
	explorer: ProjectExplorer,
	pqFs: XlidePowerQueryFileSystemProvider,
	log: (line: string) => void,
): vscode.Disposable[] {
	return registerPowerQueryCommandsWithPanel(bridge, explorer, pqFs, log, {
		openEditor: openPowerQueryEditor,
		disposeAll: () => {
			for (const panel of [...openPanels.values()]) {
				panel.dispose();
			}
			openPanels.clear();
		},
	});
}
