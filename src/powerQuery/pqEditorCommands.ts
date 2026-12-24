// VS Code command registrations for Power Query (Open Editor, Open M Code,
// New/Rename/Duplicate/Delete/Preview).

import * as path from 'path';
import * as vscode from 'vscode';
import { ProjectEngine } from '../projectEngine';
import { ProjectExplorer, type XlideNode } from '../projectExplorer';
import { registerXlideCommand } from '../xlideCommandRegistration';
import { runWriteWithHostCoordination } from '../officeWriteCoordinator';
import {
	discardPendingAgentReview,
	pqAgentReviewKey,
	renamePendingAgentReview,
} from '../xlideAgentDiff';
import { uiT } from '../uiI18n';
import {
	isPowerQueryExcelPath,
	type PowerQueryDetail,
} from '../vba/powerQuery/workbookPowerQuery';
import {
	decodePowerQueryUri,
	encodePowerQueryUri,
	XlidePowerQueryFileSystemProvider,
} from './pqFileSystem';

export interface PowerQueryPanelController {
	openEditor(
		projectPath: string,
		bridge: ProjectEngine,
		explorer: ProjectExplorer,
		pqFs: XlidePowerQueryFileSystemProvider,
		log: (line: string) => void,
		queryName?: string,
		autoPreview?: boolean,
	): void;
	disposeAll(): void;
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

export function registerPowerQueryCommandsWithPanel(
	bridge: ProjectEngine,
	explorer: ProjectExplorer,
	pqFs: XlidePowerQueryFileSystemProvider,
	log: (line: string) => void,
	panels: PowerQueryPanelController,
): vscode.Disposable[] {
	return [
		registerXlideCommand('xlide.pq.openEditor', async (arg?: XlideNode) => {
			const target = resolveTargetFromArg(arg);
			if (!target.projectPath || !isPowerQueryExcelPath(target.projectPath)) {
				void vscode.window.showInformationMessage(uiT('ui.webviews.pqEditor.selectWorkbookInfo'));
				return;
			}
			panels.openEditor(target.projectPath, bridge, explorer, pqFs, log, target.queryName);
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
			panels.openEditor(target.projectPath, bridge, explorer, pqFs, log, target.queryName, true);
		}),

		new vscode.Disposable(() => {
			panels.disposeAll();
		}),
	];
}
