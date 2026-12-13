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
import { errorMessage } from '../util/errors';
import { escapeHtml, randomNonce } from '../webview/html';
import { projectIdentityKey } from '../projectIdentity';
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
import { formatMFormula, tryExtractLiteralTablePreview } from './mLanguage';
import { previewPowerQuery, type PowerQueryPreviewResult } from './pqLivePreview';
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
	statusMessage?: string;
}

class PowerQueryEditorPanel implements vscode.Disposable {
	private readonly _panel: vscode.WebviewPanel;
	private _selectedQueryName: string | undefined;
	private _lastPreview: PowerQueryPreviewResult | undefined;
	private _disposed = false;
	private readonly _disposables: vscode.Disposable[] = [];

	constructor(
		private readonly _projectPath: string,
		private readonly _bridge: ProjectEngine,
		private readonly _explorer: ProjectExplorer,
		private readonly _pqFs: XlidePowerQueryFileSystemProvider,
		private readonly _log: (line: string) => void,
		initialQuery?: string,
	) {
		this._selectedQueryName = initialQuery;
		this._panel = vscode.window.createWebviewPanel(
			'xlide.powerQueryEditor',
			`Power Query: ${path.basename(_projectPath)}`,
			vscode.ViewColumn.Active,
			{ enableScripts: true, retainContextWhenHidden: true },
		);
		this._panel.webview.html = this._renderShellHtml();
		this._panel.onDidDispose(() => this.dispose(), null, this._disposables);
		this._panel.webview.onDidReceiveMessage((msg) => {
			void this._handleMessage(msg as Record<string, unknown>);
		}, null, this._disposables);
		this._pqFs.onDidSaveQuery((ev) => {
			if (projectIdentityKey(ev.projectPath) === projectIdentityKey(this._projectPath)) {
				void this.refreshState(`Synced changes from M Code Editor (${ev.queryName}).`);
			}
		}, null, this._disposables);
		void this.refreshState();
	}

	reveal(queryName?: string): void {
		if (queryName) {
			this._selectedQueryName = queryName;
			this._lastPreview = undefined;
		}
		this._panel.reveal(vscode.ViewColumn.Active);
		void this.refreshState();
	}

	async refreshState(statusMessage?: string): Promise<void> {
		if (this._disposed) { return; }
		try {
			const listing = await this._bridge.call<PowerQueryProjectListing>('listPowerQueries', {
				path: this._projectPath,
			});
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
			let preview = this._lastPreview;
			if (!preview && selectedQuery) {
				const lit = tryExtractLiteralTablePreview(selectedQuery.formula);
				if (lit) {
					preview = {
						source: 'offline-literal',
						columns: lit.columns,
						rows: lit.rows,
						totalRowCount: lit.rows.length,
					};
				}
			}
			const payload: WebviewStatePayload = {
				filePath: this._projectPath,
				fileName: path.basename(this._projectPath),
				listing,
				selectedQuery,
				preview,
				statusMessage,
			};
			void this._panel.webview.postMessage({ type: 'state', payload });
		} catch (err) {
			void this._panel.webview.postMessage({
				type: 'error',
				message: errorMessage(err),
			});
		}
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
		this._pqFs.notifyQueryChanged(this._projectPath, queryName);
		this._explorer.refresh();
	}

	private async _handleMessage(msg: Record<string, unknown>): Promise<void> {
		const type = String(msg.type ?? '');
		try {
			switch (type) {
				case 'ready':
				case 'refresh':
					this._lastPreview = undefined;
					await this.refreshState('Refreshed from workbook.');
					return;

				case 'selectQuery':
					this._selectedQueryName = String(msg.queryName ?? '');
					this._lastPreview = undefined;
					await this.refreshState();
					return;

				case 'saveQuery': {
					const queryName = String(msg.queryName ?? this._selectedQueryName ?? '').trim();
					const formula = String(msg.formula ?? '');
					const description = typeof msg.description === 'string' ? msg.description : undefined;
					const groupId = msg.groupId === null ? null : typeof msg.groupId === 'string' ? msg.groupId : undefined;
					const isPrivate = typeof msg.isPrivate === 'boolean' ? msg.isPrivate : undefined;
					if (!queryName) { return; }
					await this._writeQuery(queryName, formula, { description, groupId, isPrivate });
					this._selectedQueryName = queryName;
					this._lastPreview = undefined;
					await this.refreshState(`Saved "${queryName}".`);
					return;
				}

				case 'formatFormula': {
					const formula = String(msg.formula ?? '');
					void this._panel.webview.postMessage({ type: 'formatted', formula: formatMFormula(formula) });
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
					void this._panel.webview.postMessage({ type: 'previewLoading', queryName });
					const detail = await this._bridge.call<PowerQueryDetail>('readPowerQuery', {
						path: this._projectPath,
						query: queryName,
					});
					this._lastPreview = await previewPowerQuery(this._projectPath, queryName, detail.formula);
					await this.refreshState(
						this._lastPreview.source === 'excel-com'
							? `Previewed "${queryName}" in Excel (${this._lastPreview.totalRowCount ?? this._lastPreview.rows.length} rows).`
							: this._lastPreview.message ?? 'Preview complete.',
					);
					return;
				}

				case 'newQuery': {
					const kind = msg.kind === 'parameter' ? 'parameter' : 'query';
					const name = await vscode.window.showInputBox({
						prompt: kind === 'parameter' ? 'New Power Query parameter name' : 'New Power Query name',
						value: kind === 'parameter' ? 'Param1' : 'Query1',
					});
					if (!name?.trim()) { return; }
					const formula = kind === 'parameter'
						? '"Value" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]'
						: 'let\r\n    Source = #table({"Column1", "Column2"}, {{"A", 1}, {"B", 2}})\r\nin\r\n    Source';
					await this._writeQuery(name.trim(), formula);
					this._selectedQueryName = name.trim();
					this._lastPreview = undefined;
					await this.refreshState(`Created "${name.trim()}".`);
					return;
				}

				case 'duplicateQuery': {
					const queryName = String(msg.queryName ?? this._selectedQueryName ?? '');
					if (!queryName) { return; }
					const detail = await this._bridge.call<PowerQueryDetail>('readPowerQuery', {
						path: this._projectPath,
						query: queryName,
					});
					const copyName = await vscode.window.showInputBox({
						prompt: `Duplicate "${queryName}" as`,
						value: `${queryName} (2)`,
					});
					if (!copyName?.trim()) { return; }
					await this._writeQuery(copyName.trim(), detail.formula, {
						description: detail.description,
						groupId: detail.groupId,
						isPrivate: detail.isPrivate,
					});
					this._selectedQueryName = copyName.trim();
					this._lastPreview = undefined;
					await this.refreshState(`Duplicated "${queryName}" as "${copyName.trim()}".`);
					return;
				}

				case 'renameQuery': {
					const oldName = String(msg.queryName ?? this._selectedQueryName ?? '');
					if (!oldName) { return; }
					const newName = typeof msg.newName === 'string' && msg.newName.trim()
						? msg.newName.trim()
						: (await vscode.window.showInputBox({ prompt: `Rename query "${oldName}" to`, value: oldName }))?.trim();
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
					this._explorer.refresh();
					await this.refreshState(`Renamed "${oldName}" to "${newName}".`);
					return;
				}

				case 'deleteQuery': {
					const queryName = String(msg.queryName ?? this._selectedQueryName ?? '');
					if (!queryName) { return; }
					const confirm = await vscode.window.showWarningMessage(
						`Delete Power Query "${queryName}" from ${path.basename(this._projectPath)}?`,
						{ modal: true },
						'Delete',
					);
					if (confirm !== 'Delete') { return; }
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
					this._explorer.refresh();
					await this.refreshState(`Deleted "${queryName}".`);
					return;
				}

				case 'newGroup': {
					const name = await vscode.window.showInputBox({ prompt: 'New Power Query group name' });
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
					this._explorer.refresh();
					await this.refreshState(`Created group "${name.trim()}".`);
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
					const steps = extractAppliedSteps(detail.formula).map((s) => ({
						name: s.name,
						expression: s.expression,
					}));
					const idx = typeof msg.index === 'number' ? msg.index : steps.length - 1;

					if (op === 'updateExpression' && idx >= 0 && idx < steps.length) {
						steps[idx].expression = String(msg.expression ?? steps[idx].expression);
					} else if (op === 'renameStep' && idx >= 0 && idx < steps.length) {
						const oldStep = steps[idx].name;
						const newStep = (await vscode.window.showInputBox({
							prompt: `Rename step "${oldStep}" to`,
							value: oldStep,
						}))?.trim();
						if (!newStep || newStep === oldStep) { return; }
						steps[idx].name = newStep;
						for (let j = idx + 1; j < steps.length; j++) {
							steps[j].expression = renameIdentifierInMExpression(steps[j].expression, oldStep, newStep);
						}
					} else if (op === 'deleteStep' && idx >= 0 && idx < steps.length && steps.length > 1) {
						const removed = steps[idx].name;
						const fallback = idx > 0 ? steps[idx - 1].name : steps[1]?.name;
						steps.splice(idx, 1);
						if (fallback) {
							for (let j = idx; j < steps.length; j++) {
								steps[j].expression = renameIdentifierInMExpression(steps[j].expression, removed, fallback);
							}
						}
					} else if (op === 'moveUp' && idx > 0 && idx < steps.length) {
						const tmp = steps[idx - 1];
						steps[idx - 1] = steps[idx];
						steps[idx] = tmp;
					} else if (op === 'moveDown' && idx >= 0 && idx < steps.length - 1) {
						const tmp = steps[idx + 1];
						steps[idx + 1] = steps[idx];
						steps[idx] = tmp;
					} else if (op === 'addQuickStep') {
						const template = String(msg.template ?? 'custom');
						const prevIdent = steps.length > 0 ? formatMIdentifier(steps[steps.length - 1].name) : 'Source';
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
						steps.push({ name: chosen.name, expression: chosen.expr });
					}

					const nextFormula = buildLetFormula(steps);
					await this._writeQuery(queryName, nextFormula);
					this._lastPreview = undefined;
					await this.refreshState(`Updated steps in "${queryName}".`);
					return;
				}
			}
		} catch (err) {
			void this._panel.webview.postMessage({ type: 'error', message: errorMessage(err) });
		}
	}

	private _renderShellHtml(): string {
		const nonce = randomNonce();
		const csp = [
			"default-src 'none'",
			`style-src 'nonce-${nonce}'`,
			`script-src 'nonce-${nonce}'`,
		].join('; ');
		const title = escapeHtml(`Power Query Editor — ${path.basename(this._projectPath)}`);
		return `<!DOCTYPE html>
<html lang="en">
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
    --accent: #217346;
  }
  * { box-sizing: border-box; }
  body { margin: 0; padding: 0; font-family: var(--vscode-font-family); font-size: 13px; color: var(--fg); background: var(--bg); height: 100vh; display: flex; flex-direction: column; overflow: hidden; }
  .ribbon { display: flex; flex-wrap: wrap; align-items: center; gap: 6px; padding: 8px 12px; background: var(--side); border-bottom: 1px solid var(--border); }
  .ribbon-group { display: flex; align-items: center; gap: 4px; padding-right: 8px; border-right: 1px solid var(--border); }
  .ribbon-group:last-child { border-right: none; }
  button { background: var(--btn-sec-bg); color: var(--btn-sec-fg); border: 1px solid transparent; border-radius: 3px; padding: 4px 8px; cursor: pointer; font-size: 12px; }
  button:hover { filter: brightness(1.12); }
  button.primary { background: var(--btn-bg); color: var(--btn-fg); }
  button.pq-green { background: var(--accent); color: #fff; }
  .formula-bar { display: flex; align-items: center; gap: 8px; padding: 6px 12px; border-bottom: 1px solid var(--border); background: var(--bg); }
  .fx-badge { font-style: italic; font-weight: 700; color: var(--muted); font-family: Georgia, serif; font-size: 14px; }
  .formula-input { flex: 1; font-family: var(--vscode-editor-font-family, Consolas, monospace); font-size: 12px; background: var(--input-bg); color: var(--input-fg); border: 1px solid var(--border); border-radius: 3px; padding: 4px 8px; }
  .workspace { flex: 1; display: grid; grid-template-columns: 230px 1fr 290px; min-height: 0; }
  .pane { display: flex; flex-direction: column; min-height: 0; border-right: 1px solid var(--border); }
  .pane:last-child { border-right: none; }
  .pane-header { padding: 7px 10px; font-weight: 600; font-size: 11px; text-transform: uppercase; letter-spacing: 0.05em; color: var(--muted); background: var(--side); border-bottom: 1px solid var(--border); display: flex; justify-content: space-between; align-items: center; }
  .pane-body { flex: 1; overflow: auto; padding: 6px; }
  .search-box { width: 100%; padding: 4px 7px; margin-bottom: 6px; background: var(--input-bg); color: var(--input-fg); border: 1px solid var(--border); border-radius: 3px; font-size: 12px; }
  .q-item, .step-item { display: flex; align-items: center; justify-content: space-between; gap: 6px; padding: 5px 8px; border-radius: 3px; cursor: pointer; margin-bottom: 2px; }
  .q-item:hover, .step-item:hover { background: var(--hover); }
  .q-item.selected, .step-item.selected { background: var(--active); color: var(--active-fg); }
  .q-meta { font-size: 11px; opacity: 0.75; }
  .group-hdr { font-size: 11px; font-weight: 600; color: var(--muted); padding: 6px 6px 2px; text-transform: uppercase; }
  .tabs { display: flex; gap: 2px; padding: 0 8px; background: var(--side); border-bottom: 1px solid var(--border); }
  .tab { padding: 7px 12px; cursor: pointer; font-size: 12px; border-bottom: 2px solid transparent; opacity: 0.8; }
  .tab.active { border-bottom-color: var(--accent); opacity: 1; font-weight: 600; }
  .center-content { flex: 1; overflow: auto; padding: 10px; }
  table.grid { border-collapse: collapse; width: 100%; font-size: 12px; }
  table.grid th, table.grid td { border: 1px solid var(--border); padding: 4px 8px; text-align: left; white-space: nowrap; max-width: 260px; overflow: hidden; text-overflow: ellipsis; }
  table.grid th { background: var(--side); position: sticky; top: 0; font-weight: 600; }
  table.grid td.rn { color: var(--muted); width: 36px; text-align: right; background: var(--side); }
  .code-area { width: 100%; height: calc(100% - 36px); min-height: 260px; font-family: var(--vscode-editor-font-family, Consolas, monospace); font-size: 13px; background: var(--input-bg); color: var(--input-fg); border: 1px solid var(--border); border-radius: 3px; padding: 10px; resize: none; }
  .prop-row { margin-bottom: 8px; }
  .prop-row label { display: block; font-size: 11px; color: var(--muted); margin-bottom: 3px; }
  .prop-row input, .prop-row select, .prop-row textarea { width: 100%; background: var(--input-bg); color: var(--input-fg); border: 1px solid var(--border); border-radius: 3px; padding: 4px 6px; font-size: 12px; font-family: inherit; }
  .step-actions { display: flex; gap: 2px; }
  .step-actions button { padding: 1px 5px; font-size: 11px; }
  .status-bar { padding: 4px 12px; font-size: 11px; color: var(--muted); background: var(--side); border-top: 1px solid var(--border); display: flex; justify-content: space-between; }
  .empty-state { padding: 24px; color: var(--muted); text-align: center; }
  .dep-svg { width: 100%; min-height: 300px; }
</style>
</head>
<body>
  <div class="ribbon">
    <div class="ribbon-group">
      <button id="btnNewQuery" class="pq-green">+ Query</button>
      <button id="btnNewParam">+ Parameter</button>
      <button id="btnNewGroup">+ Group</button>
    </div>
    <div class="ribbon-group">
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
      <button id="btnPreview" class="primary">Preview in Excel</button>
      <button id="btnOpenCode">Open M Code (IntelliSense)</button>
      <button id="btnSave" class="pq-green">Save</button>
      <button id="btnRefresh">Refresh</button>
    </div>
  </div>

  <div class="formula-bar">
    <span class="fx-badge">fx</span>
    <span id="fxStepLabel" class="q-meta"></span>
    <input id="fxInput" class="formula-input" placeholder="Select an Applied Step to edit its M expression..." />
    <button id="btnApplyFx">Apply Step</button>
  </div>

  <div class="workspace">
    <div class="pane">
      <div class="pane-header"><span>Queries</span><span id="queryCount">0</span></div>
      <div class="pane-body">
        <input id="querySearch" class="search-box" placeholder="Filter queries..." />
        <div id="queriesList"></div>
      </div>
    </div>

    <div class="pane">
      <div class="tabs">
        <div class="tab active" data-tab="preview">Data Preview</div>
        <div class="tab" data-tab="deps">Dependencies</div>
        <div class="tab" data-tab="code">M Formula</div>
      </div>
      <div id="centerContent" class="center-content"></div>
    </div>

    <div class="pane">
      <div class="pane-header"><span>Query Settings</span></div>
      <div class="pane-body" id="settingsPane"></div>
    </div>
  </div>

  <div class="status-bar">
    <span id="statusText">Loading Power Queries...</span>
    <span id="workbookLabel"></span>
  </div>

<script nonce="${nonce}">
  const vscode = acquireVsCodeApi();
  let state = null;
  let activeTab = 'preview';
  let selectedStepIndex = -1;
  let searchFilter = '';
  let draftFormula = '';
  let dirty = false;

  const $ = (id) => document.getElementById(id);

  function setStatus(text) { $('statusText').textContent = text; }

  function renderQueries() {
    const container = $('queriesList');
    if (!state) { container.innerHTML = ''; return; }
    const { queries, groups } = state.listing;
    $('queryCount').textContent = String(queries.length);
    const term = searchFilter.trim().toLowerCase();
    const filtered = queries.filter(q => !term || q.name.toLowerCase().includes(term) || (q.description || '').toLowerCase().includes(term));

    if (filtered.length === 0) {
      container.innerHTML = '<div class="empty-state">No queries found. Click "+ Query" to create one.</div>';
      return;
    }

    const renderRow = (q) => {
      const sel = state.selectedQuery && state.selectedQuery.name === q.name ? 'selected' : '';
      const badge = q.isParameter ? 'param' : q.isFunction ? 'fn' : (q.stepCount + ' steps');
      return '<div class="q-item ' + sel + '" data-q="' + esc(q.name) + '"><span>' + esc(q.name) + '</span><span class="q-meta">' + esc(badge) + '</span></div>';
    };

    let html = '';
    const groupIds = new Set(groups.map(g => g.id));
    for (const g of groups) {
      const members = filtered.filter(q => q.groupId === g.id);
      if (members.length === 0 && term) continue;
      html += '<div class="group-hdr">' + esc(g.name) + ' (' + members.length + ')</div>';
      html += members.map(renderRow).join('');
    }
    const ungrouped = filtered.filter(q => !q.groupId || !groupIds.has(q.groupId));
    if (groups.length > 0 && ungrouped.length > 0) {
      html += '<div class="group-hdr">Other Queries</div>';
    }
    html += ungrouped.map(renderRow).join('');
    container.innerHTML = html;

    container.querySelectorAll('.q-item').forEach(el => {
      el.addEventListener('click', () => {
        vscode.postMessage({ type: 'selectQuery', queryName: el.getAttribute('data-q') });
      });
    });
  }

  function renderCenter() {
    const el = $('centerContent');
    if (!state || !state.selectedQuery) {
      el.innerHTML = '<div class="empty-state">Select a query from the left pane or click "+ Query" to begin.</div>';
      return;
    }
    const q = state.selectedQuery;
    if (activeTab === 'preview') {
      const p = state.preview;
      if (!p || (p.columns.length === 0 && p.rows.length === 0)) {
        const msg = p && p.message ? esc(p.message) : 'Click "Preview in Excel" to evaluate this query and inspect live rows.';
        el.innerHTML = '<div class="empty-state"><p>' + msg + '</p><button id="inlinePreviewBtn" class="primary">Preview in Excel</button></div>';
        const b = $('inlinePreviewBtn');
        if (b) b.addEventListener('click', () => vscode.postMessage({ type: 'previewInExcel', queryName: q.name }));
        return;
      }
      let html = '<div style="margin-bottom:6px;font-size:11px;color:var(--muted);">'
        + esc(p.columns.length + ' columns, ' + (p.totalRowCount ?? p.rows.length) + ' rows' + (p.truncated ? ' (showing top ' + p.rows.length + ')' : ''))
        + (p.message ? ' — ' + esc(p.message) : '')
        + '</div><table class="grid"><thead><tr><th class="rn">#</th>'
        + p.columns.map(c => '<th>' + esc(c) + '</th>').join('')
        + '</tr></thead><tbody>';
      p.rows.forEach((row, idx) => {
        html += '<tr><td class="rn">' + (idx + 1) + '</td>' + p.columns.map((_, ci) => '<td>' + esc(row[ci] ?? '') + '</td>').join('') + '</tr>';
      });
      html += '</tbody></table>';
      el.innerHTML = html;
      return;
    }

    if (activeTab === 'deps') {
      const all = state.listing.queries;
      const upstream = q.dependencies || [];
      const downstream = all.filter(other => (other.dependencies || []).includes(q.name)).map(o => o.name);
      const nodes = [];
      upstream.forEach((name, i) => nodes.push({ name, x: 40, y: 40 + i * 56, role: 'upstream' }));
      const midY = Math.max(40, Math.floor((Math.max(upstream.length, downstream.length, 1) - 1) * 28) + 40);
      nodes.push({ name: q.name, x: 260, y: midY, role: 'current' });
      downstream.forEach((name, i) => nodes.push({ name, x: 480, y: 40 + i * 56, role: 'downstream' }));
      const height = Math.max(220, Math.max(upstream.length, downstream.length, 1) * 60 + 60);
      let svg = '<svg class="dep-svg" viewBox="0 0 680 ' + height + '">';
      upstream.forEach((name, i) => {
        const y1 = 56 + i * 56;
        svg += '<line x1="200" y1="' + y1 + '" x2="260" y2="' + (midY + 16) + '" stroke="#888" stroke-width="1.5" />';
      });
      downstream.forEach((name, i) => {
        const y2 = 56 + i * 56;
        svg += '<line x1="420" y1="' + (midY + 16) + '" x2="480" y2="' + y2 + '" stroke="#888" stroke-width="1.5" />';
      });
      for (const n of nodes) {
        const fill = n.role === 'current' ? '#217346' : '#2d2d30';
        svg += '<g class="dep-node" data-q="' + esc(n.name) + '" style="cursor:pointer">'
          + '<rect x="' + n.x + '" y="' + n.y + '" width="160" height="32" rx="4" fill="' + fill + '" stroke="#666" />'
          + '<text x="' + (n.x + 80) + '" y="' + (n.y + 20) + '" fill="#fff" text-anchor="middle" font-size="12">' + esc(n.name.slice(0, 22)) + '</text>'
          + '</g>';
      }
      svg += '</svg>';
      el.innerHTML = '<div style="margin-bottom:8px;font-size:11px;color:var(--muted);">Upstream (' + upstream.length + ') -> <strong>' + esc(q.name) + '</strong> -> Downstream (' + downstream.length + '). Click any node to open it.</div>' + svg;
      el.querySelectorAll('.dep-node').forEach(g => {
        g.addEventListener('click', () => vscode.postMessage({ type: 'selectQuery', queryName: g.getAttribute('data-q') }));
      });
      return;
    }

    // M Formula tab
    el.innerHTML = '<div style="display:flex;gap:6px;margin-bottom:6px;">'
      + '<button id="btnFormatM">Format M</button>'
      + '<button id="btnJumpCode" class="primary">Open in VS Code Editor (Full IntelliSense)</button>'
      + '</div><textarea id="codeEditor" class="code-area" spellcheck="false">' + esc(draftFormula) + '</textarea>';
    const ta = $('codeEditor');
    ta.addEventListener('input', () => { draftFormula = ta.value; dirty = true; setStatus('Unsaved changes (Ctrl+S to save).'); });
    $('btnFormatM').addEventListener('click', () => vscode.postMessage({ type: 'formatFormula', formula: ta.value }));
    $('btnJumpCode').addEventListener('click', () => vscode.postMessage({ type: 'openCodeView', queryName: q.name }));
  }

  function renderSettings() {
    const el = $('settingsPane');
    if (!state || !state.selectedQuery) {
      el.innerHTML = '<div class="empty-state">No query selected.</div>';
      return;
    }
    const q = state.selectedQuery;
    const groups = state.listing.groups || [];
    const groupOpts = '<option value="">(None)</option>' + groups.map(g =>
      '<option value="' + esc(g.id) + '"' + (q.groupId === g.id ? ' selected' : '') + '>' + esc(g.name) + '</option>'
    ).join('');

    let html = ''
      + '<div class="prop-row"><label>Name</label><div style="display:flex;gap:4px;"><input id="propName" value="' + esc(q.name) + '" readonly /><button id="btnRenameQ">Rename</button></div></div>'
      + '<div class="prop-row"><label>Description</label><textarea id="propDesc" rows="2">' + esc(q.description || '') + '</textarea></div>'
      + '<div class="prop-row"><label>Group</label><select id="propGroup">' + groupOpts + '</select></div>'
      + '<div class="prop-row" style="display:flex;gap:6px;align-items:center;"><input id="propPrivate" type="checkbox" style="width:auto"' + (q.isPrivate ? ' checked' : '') + ' /><label for="propPrivate" style="margin:0;">Private query</label></div>'
      + '<div style="display:flex;gap:4px;margin-bottom:12px;"><button id="btnDupQ">Duplicate</button><button id="btnDelQ">Delete</button></div>'
      + '<div class="pane-header" style="margin:0 -6px 6px;"><span>Applied Steps (' + q.steps.length + ')</span></div>';

    if (q.steps.length === 0) {
      html += '<div class="q-meta">Not a let...in expression. Edit in the M Formula tab or VS Code editor.</div>';
    } else {
      q.steps.forEach((step, idx) => {
        const sel = idx === selectedStepIndex ? 'selected' : '';
        html += '<div class="step-item ' + sel + '" data-idx="' + idx + '">'
          + '<span>' + esc(step.name) + ' <span class="q-meta">(' + esc(step.category) + ')</span></span>'
          + '<span class="step-actions">'
          + '<button data-op="moveUp" data-idx="' + idx + '" title="Move Up">↑</button>'
          + '<button data-op="moveDown" data-idx="' + idx + '" title="Move Down">↓</button>'
          + '<button data-op="renameStep" data-idx="' + idx + '" title="Rename">✎</button>'
          + '<button data-op="deleteStep" data-idx="' + idx + '" title="Delete">×</button>'
          + '</span></div>';
      });
    }
    el.innerHTML = html;

    $('btnRenameQ').addEventListener('click', () => vscode.postMessage({ type: 'renameQuery', queryName: q.name }));
    $('btnDupQ').addEventListener('click', () => vscode.postMessage({ type: 'duplicateQuery', queryName: q.name }));
    $('btnDelQ').addEventListener('click', () => vscode.postMessage({ type: 'deleteQuery', queryName: q.name }));
    $('propDesc').addEventListener('change', () => saveCurrent());
    $('propGroup').addEventListener('change', () => saveCurrent());
    $('propPrivate').addEventListener('change', () => saveCurrent());

    el.querySelectorAll('.step-item').forEach(row => {
      row.addEventListener('click', (ev) => {
        if (ev.target.tagName === 'BUTTON') return;
        selectedStepIndex = Number(row.getAttribute('data-idx'));
        syncFormulaBar();
        renderSettings();
      });
    });
    el.querySelectorAll('.step-actions button').forEach(btn => {
      btn.addEventListener('click', (ev) => {
        ev.stopPropagation();
        vscode.postMessage({
          type: 'applyStepMutation',
          queryName: q.name,
          op: btn.getAttribute('data-op'),
          index: Number(btn.getAttribute('data-idx')),
        });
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

  function saveCurrent() {
    if (!state || !state.selectedQuery) return;
    vscode.postMessage({
      type: 'saveQuery',
      queryName: state.selectedQuery.name,
      formula: draftFormula,
      description: $('propDesc') ? $('propDesc').value : state.selectedQuery.description,
      groupId: $('propGroup') ? ($('propGroup').value || null) : state.selectedQuery.groupId,
      isPrivate: $('propPrivate') ? $('propPrivate').checked : state.selectedQuery.isPrivate,
    });
    dirty = false;
  }

  function esc(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }

  document.querySelectorAll('.tab').forEach(t => {
    t.addEventListener('click', () => {
      document.querySelectorAll('.tab').forEach(x => x.classList.remove('active'));
      t.classList.add('active');
      activeTab = t.getAttribute('data-tab');
      renderCenter();
    });
  });

  $('btnNewQuery').addEventListener('click', () => vscode.postMessage({ type: 'newQuery', kind: 'query' }));
  $('btnNewParam').addEventListener('click', () => vscode.postMessage({ type: 'newQuery', kind: 'parameter' }));
  $('btnNewGroup').addEventListener('click', () => vscode.postMessage({ type: 'newGroup' }));
  $('btnPreview').addEventListener('click', () => { if (state?.selectedQuery) vscode.postMessage({ type: 'previewInExcel', queryName: state.selectedQuery.name }); });
  $('btnOpenCode').addEventListener('click', () => { if (state?.selectedQuery) vscode.postMessage({ type: 'openCodeView', queryName: state.selectedQuery.name }); });
  $('btnSave').addEventListener('click', () => saveCurrent());
  $('btnRefresh').addEventListener('click', () => vscode.postMessage({ type: 'refresh' }));
  $('querySearch').addEventListener('input', (e) => { searchFilter = e.target.value; renderQueries(); });
  $('btnApplyFx').addEventListener('click', () => {
    if (!state?.selectedQuery) return;
    if (selectedStepIndex >= 0 && selectedStepIndex < state.selectedQuery.steps.length) {
      vscode.postMessage({
        type: 'applyStepMutation',
        queryName: state.selectedQuery.name,
        op: 'updateExpression',
        index: selectedStepIndex,
        expression: $('fxInput').value,
      });
    } else {
      draftFormula = $('fxInput').value;
      saveCurrent();
    }
  });
  document.querySelectorAll('[data-step]').forEach(btn => {
    btn.addEventListener('click', () => {
      if (!state?.selectedQuery) return;
      vscode.postMessage({
        type: 'applyStepMutation',
        queryName: state.selectedQuery.name,
        op: 'addQuickStep',
        template: btn.getAttribute('data-step'),
      });
    });
  });
  window.addEventListener('keydown', (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
      e.preventDefault();
      saveCurrent();
    }
  });

  window.addEventListener('message', (event) => {
    const msg = event.data;
    if (msg.type === 'state') {
      state = msg.payload;
      draftFormula = state.selectedQuery ? state.selectedQuery.formula : '';
      dirty = false;
      selectedStepIndex = state.selectedQuery ? state.selectedQuery.steps.length - 1 : -1;
      $('workbookLabel').textContent = state.fileName;
      if (state.statusMessage) setStatus(state.statusMessage);
      else setStatus(state.selectedQuery ? ('Editing "' + state.selectedQuery.name + '"') : 'Ready');
      renderQueries();
      syncFormulaBar();
      renderCenter();
      renderSettings();
    } else if (msg.type === 'previewLoading') {
      setStatus('Evaluating "' + msg.queryName + '" in Excel...');
    } else if (msg.type === 'formatted') {
      draftFormula = msg.formula;
      const ta = $('codeEditor');
      if (ta) ta.value = msg.formula;
      dirty = true;
      setStatus('Formatted M code (Ctrl+S to save).');
    } else if (msg.type === 'error') {
      setStatus('Error: ' + msg.message);
    }
  });

  vscode.postMessage({ type: 'ready' });
</script>
</body>
</html>`;
	}

	dispose(): void {
		if (this._disposed) { return; }
		this._disposed = true;
		const key = projectIdentityKey(this._projectPath);
		if (openPanels.get(key) === this) {
			openPanels.delete(key);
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
): void {
	const key = projectIdentityKey(projectPath);
	const existing = openPanels.get(key);
	if (existing) {
		existing.reveal(queryName);
		return;
	}
	const panel = new PowerQueryEditorPanel(projectPath, bridge, explorer, pqFs, log, queryName);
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
				void vscode.window.showInformationMessage('Select an Excel workbook (.xlsx, .xlsm, .xlsb, .xlam, .xltm) to open the Power Query Editor.');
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
			const name = await vscode.window.showInputBox({ prompt: 'New Power Query name', value: 'Query1' });
			if (!name?.trim()) { return; }
			const formula = 'let\r\n    Source = #table({"Column1", "Column2"}, {{"A", 1}, {"B", 2}})\r\nin\r\n    Source';
			await runWriteWithHostCoordination(
				target.projectPath,
				() => bridge.call('writePowerQuery', { path: target.projectPath, query: name.trim(), formula }),
				log,
			);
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
				prompt: `Rename Power Query "${target.queryName}" to`,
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
				prompt: `Duplicate Power Query "${target.queryName}" as`,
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
			explorer.refresh();
		}),

		registerXlideCommand('xlide.pq.deleteQuery', async (arg?: XlideNode) => {
			const target = resolveTargetFromArg(arg);
			if (!target.projectPath || !target.queryName) { return; }
			const choice = await vscode.window.showWarningMessage(
				`Delete Power Query "${target.queryName}" from ${path.basename(target.projectPath)}?`,
				{ modal: true },
				'Delete',
			);
			if (choice !== 'Delete') { return; }
			await runWriteWithHostCoordination(
				target.projectPath,
				() => bridge.call('deletePowerQuery', {
					path: target.projectPath,
					query: target.queryName,
				}),
				log,
			);
			explorer.refresh();
		}),

		registerXlideCommand('xlide.pq.previewQuery', async (arg?: XlideNode) => {
			const target = resolveTargetFromArg(arg);
			if (!target.projectPath || !target.queryName) { return; }
			openPowerQueryEditor(target.projectPath, bridge, explorer, pqFs, log, target.queryName);
		}),
	];
}
