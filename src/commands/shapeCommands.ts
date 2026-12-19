import * as vscode from 'vscode';
import * as path from 'path';
import type { XlideNode } from '../projectExplorer';
import { registerXlideCommand } from '../xlideCommandRegistration';
import { openShapeEditor, writeShapeEdit, type ShapeEditorDeps } from '../shapeEditor';
import type { ShapeMacro } from '../vba/projectService';
import { takesNewShapes } from '../shapeRows';
import { errorMessage } from '../util/errors';
import { isProjectLockedError, reportProjectLocked } from '../xlideFileSystem';
import type { CommandDeps } from './shared';
import { uiT } from '../uiI18n';
import '../uiI18nCommandsCatalog';

/**
 * The shape rows' commands: open a shape in the editor or add one, delete
 * one, and link, unlink or go to the Sub a click on it runs.
 */
export function registerShapeCommands(deps: CommandDeps): vscode.Disposable[] {
	const { bridge, explorer, context, out } = deps;
	const editor: ShapeEditorDeps = {
		bridge,
		explorer,
		out,
		goToMacro: (filePath, macro) => goToMacro(deps, filePath, macro),
	};
	/** A dialog must not turn a retired tree snapshot into a write target. */
	const stillCurrent = (node: XlideNode, row: NonNullable<ReturnType<typeof explorer.shapeContextOf>>): boolean => {
		if (explorer.shapeContextOf(node) === row) { return true; }
		void vscode.window.showWarningMessage(uiT('ui.commands.shape.rowChangedWarning'));
		return false;
	};

	/** Run a shape command, saying why it failed the way module writes do. */
	const guarded = (failureKey: string, run: (node: XlideNode) => Promise<void>) => async (node: XlideNode): Promise<void> => {
		if (!node) { return; }
		try {
			await run(node);
		} catch (err) {
			if (isProjectLockedError(errorMessage(err))) {
				reportProjectLocked(node.filePath, 'write', err);
			} else {
				void vscode.window.showErrorMessage(uiT(failureKey, { error: errorMessage(err) }));
			}
		}
	};

	return [
		registerXlideCommand('xlide.editShape', guarded('ui.commands.shape.openFailed', async (node) => {
			const row = explorer.shapeContextOf(node);
			if (!row?.shape) { return; }
			await openShapeEditor(editor, context, node.filePath, {
				host: row.host,
				surface: row.surface,
				shape: row.shape,
				inGroup: row.inGroup === true,
				...(node.shapePath ? { shapePath: node.shapePath } : {}),
			});
		})),

		registerXlideCommand('xlide.addShape', guarded('ui.commands.shape.addFailed', async (node) => {
			const where = await explorer.shapeSurfaceOf(node);
			if (!where) {
				void vscode.window.showWarningMessage(
					uiT('ui.commands.shape.noWorksheetForModule', {
						name: path.basename(node.filePath),
						moduleName: node.moduleName ?? uiT('ui.commands.shape.thisModuleFallback'),
					}),
				);
				return;
			}
			// Word's Shapes folder adds to any story that takes a shape, the
			// body first; a story's own row adds to that story.
			let surfaces: string[] | undefined;
			if (where.host === 'word' && node.kind === 'shapes') {
				const listing = await bridge.call<{ surfaces: Array<{ surface: string }> }>('listShapes', { path: node.filePath });
				surfaces = listing.surfaces.map((s) => s.surface).filter((surface) => takesNewShapes('word', surface));
			}
			await openShapeEditor(editor, context, node.filePath, {
				host: where.host,
				surface: where.surface,
				...(surfaces ? { surfaces } : {}),
			});
		})),

		registerXlideCommand('xlide.deleteShape', guarded('ui.commands.shape.deleteFailed', async (node) => {
			const row = explorer.shapeContextOf(node);
			if (!row?.shape) { return; }
			const deleteBtn = uiT('ui.commands.crud.deleteButton');
			const choice = await vscode.window.showWarningMessage(
				uiT('ui.commands.shape.deleteConfirm', {
					shapeName: row.shape.name,
					surface: row.surface,
					projectName: path.basename(node.filePath),
				}),
				{ modal: true },
				deleteBtn,
			);
			if (choice !== deleteBtn || !stillCurrent(node, row)) { return; }
			await writeShapeEdit(editor, node.filePath, row.surface, { action: 'delete', name: row.shape.name }, 'xlide.deleteShape');
			vscode.window.setStatusBarMessage(
				uiT('ui.commands.shape.deletedStatus', { shapeName: row.shape.name, surface: row.surface }),
				6000,
			);
		})),

		registerXlideCommand('xlide.linkShapeMacro', guarded('ui.commands.shape.linkFailed', async (node) => {
			const row = explorer.shapeContextOf(node);
			if (!row?.shape) { return; }
			const { macros } = await bridge.call<{ macros: ShapeMacro[] }>('shapeMacros', { path: node.filePath });
			if (!stillCurrent(node, row)) { return; }
			if (macros.length === 0) {
				void vscode.window.showInformationMessage(uiT('ui.commands.shape.noPublicSubToRun'));
				return;
			}
			const current = row.shape.macro?.toLowerCase();
			const pick = await vscode.window.showQuickPick(
				macros.map((m) => ({
					label: m.macro,
					description: m.macro === m.proc ? m.module : undefined,
					detail: m.macro.toLowerCase() === current ? uiT('ui.commands.shape.runsNowDetail') : undefined,
					macro: m.macro,
				})),
				{
					title: uiT('ui.commands.shape.linkPickerTitle', { shapeName: row.shape.name }),
					placeHolder: uiT('ui.commands.shape.linkPickerPlaceholder'),
				},
			);
			if (!pick || !stillCurrent(node, row)) { return; }
			await writeShapeEdit(editor, node.filePath, row.surface, { action: 'update', name: row.shape.name, macro: pick.macro }, 'xlide.linkShapeMacro');
			vscode.window.setStatusBarMessage(
				uiT('ui.commands.shape.linkedStatus', { shapeName: row.shape.name, macro: pick.macro }),
				6000,
			);
		})),

		registerXlideCommand('xlide.unlinkShapeMacro', guarded('ui.commands.shape.unlinkFailed', async (node) => {
			const row = explorer.shapeContextOf(node);
			if (!row?.shape?.macro) { return; }
			await writeShapeEdit(editor, node.filePath, row.surface, { action: 'update', name: row.shape.name, macro: '' }, 'xlide.unlinkShapeMacro');
			vscode.window.setStatusBarMessage(
				uiT('ui.commands.shape.unlinkedStatus', { shapeName: row.shape.name }),
				6000,
			);
		})),

		registerXlideCommand('xlide.goToShapeMacro', guarded('ui.commands.shape.openSubFailed', async (node) => {
			const macro = explorer.shapeContextOf(node)?.shape?.macro;
			if (macro) { await goToMacro(deps, node.filePath, macro); }
		})),
	];
}

/**
 * Open the Sub a shape runs at its declaration. A macro named alone lives
 * in a standard module, found the way the host finds it; one named
 * Module.Proc says where it is. A workbook prefix Excel may keep on it
 * ([0]!, 'Book.xlsm'!) names this file.
 */
async function goToMacro(deps: CommandDeps, filePath: string, macro: string): Promise<void> {
	const bare = macro.trim().replace(/^(?:\[0\]!|'[^']*'!|[^'!\s]+!)/, '');
	const dot = bare.lastIndexOf('.');
	const proc = dot >= 0 ? bare.slice(dot + 1) : bare;
	const qualifier = dot >= 0 ? bare.slice(0, dot) : undefined;
	const modules = await deps.bridge.call<Array<{ name: string }>>('listModules', { path: filePath });
	let moduleName = qualifier ? modules.find((m) => m.name.toLowerCase() === qualifier.toLowerCase())?.name : undefined;
	if (!qualifier) {
		const { macros } = await deps.bridge.call<{ macros: ShapeMacro[] }>('shapeMacros', { path: filePath });
		moduleName = macros.find((m) => m.proc.toLowerCase() === proc.toLowerCase())?.module;
	}
	if (!moduleName) {
		void vscode.window.showWarningMessage(
			uiT('ui.commands.shape.notPublicSubWarning', { macro, name: path.basename(filePath) }),
		);
		return;
	}
	const subs = await deps.bridge.call<Array<{ name: string; kind: string; line: number }>>('listSubs', { path: filePath, module: moduleName });
	const sub = subs.find((s) => s.name.toLowerCase() === proc.toLowerCase());
	await vscode.commands.executeCommand('xlide.openModule', {
		kind: 'sub',
		label: `${sub?.kind ?? 'Sub'} ${sub?.name ?? proc}`,
		filePath,
		moduleName,
		...(sub ? { line: sub.line } : {}),
	} satisfies XlideNode);
}
