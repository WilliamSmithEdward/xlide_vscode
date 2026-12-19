// The shape editor: one shape's every property in a form, in an editor tab.
//
// The tab opens on what the file holds now, not on the tree's listing,
// which can be older than a save from outside. A Save sends only what
// changed (shapeEditorModel.ts) as one edit through the Office write
// coordination every container write goes through, then refreshes the
// tree's shape rows and closes the tab; Cancel closes it; Delete asks first.
// A failed save keeps the tab open with the reason, so nothing typed is lost.

import * as vscode from 'vscode';
import * as path from 'path';
import type { ProjectEngine } from './projectEngine';
import type { ProjectExplorer } from './projectExplorer';
import {
	shapeEditFromForm,
	shapeEditorModel,
	type ShapeEditorModel,
	type ShapeEditorTarget,
	type ShapeFormValues,
} from './shapeEditorModel';
import type { ShapeMacro } from './vba/projectService';
import { shapeKindLabel } from './shapeRows';
import { runWriteWithHostCoordination } from './officeWriteCoordinator';
import { escapeAttr, escapeHtml, randomNonce, scriptJson } from './webview/html';
import { webviewHeadHtml } from './webview/page';
import { renderWebviewTemplate } from './webview/templates';
import { WEBVIEW_BODY_CSS, WEBVIEW_PRIMARY_BUTTON_CSS, xlideAccentPaletteCss } from './webview/styles';
import { errorMessage } from './util/errors';
import { isProjectLockedError, projectIdentityKey, reportProjectLocked } from './xlideFileSystem';
import { formatChangeSummary, withWriteAudit } from './xlideWriteAudit';
import type { ShapeEdit, ShapeInfo } from './vba/shapes';
import { canRunMacro } from './vba/shapeCapabilities';
import { getActiveUiLanguage, getActiveUiTextDirection, hasActiveUiMessages, onDidChangeUiLanguage, uiT } from './uiI18n';
import './uiI18nWebviewsCatalog';

export interface ShapeEditorDeps {
	bridge: ProjectEngine;
	explorer: ProjectExplorer;
	out: vscode.OutputChannel;
	/** Opens the Sub a shape runs, as the tree's Go to Macro does. */
	goToMacro: (filePath: string, macro: string) => Promise<void>;
}

/** Open editor tabs, so asking for one already open brings it forward. */
const openEditors = new Map<string, vscode.WebviewPanel>();
/** Repeated clicks share the reads that happen before a tab is registered. */
const openingEditors = new Map<string, Promise<void>>();

function editorKey(filePath: string, surface: string, shapePath: readonly string[] | undefined): string {
	return JSON.stringify([projectIdentityKey(filePath), surface.toLowerCase(), shapePath?.map(name => name.toLowerCase()) ?? null]);
}

/** The Subs a shape in this file can run; none when they cannot be read. */
async function shapeMacros(deps: ShapeEditorDeps, filePath: string): Promise<ShapeMacro[]> {
	try {
		return (await deps.bridge.call<{ macros: ShapeMacro[] }>('shapeMacros', { path: filePath })).macros;
	} catch (err) {
		deps.out.appendLine(`[shapeEditor] The Subs of "${path.basename(filePath)}" could not be listed: ${errorMessage(err)}`);
		return [];
	}
}

/** Make one shape edit, coordinated with the Office application holding the file, and audit it. */
export async function writeShapeEdit(
	deps: Pick<ShapeEditorDeps, 'bridge' | 'explorer'>,
	filePath: string,
	surface: string,
	edit: ShapeEdit,
	command: string,
): Promise<string> {
	const title = edit.action === 'add' ? 'Add shape' : edit.action === 'delete' ? 'Delete shape' : 'Change shape';
	try {
		const { result } = await withWriteAudit({
			command,
			operation: 'edit-shape',
			projectPath: filePath,
			failedSummary: `${title}: 0 changed, 1 failed`,
		}, async () => {
			const result = await runWriteWithHostCoordination(filePath, () => deps.bridge.call<{ ok: true; name: string }>(
				'editShape',
				{ path: filePath, surface, ...edit },
			));
			const shape = `${surface}!${result.name}`;
			return {
				result,
				summary: formatChangeSummary({
					operation: title,
					...(edit.action === 'delete' ? { removed: [shape] } : { changed: [shape] }),
				}),
			};
		});
		return result.name;
	} finally {
		// Whatever happened, the rows show the file as it is now.
		deps.explorer.refreshShapes(filePath, { shapesChanged: true });
	}
}

/**
 * Open the editor on a shape, or on a new one when `target.shape` is
 * missing. The shape is read again from the file first, so the tab shows
 * what is there now.
 */
export async function openShapeEditor(
	deps: ShapeEditorDeps,
	context: vscode.ExtensionContext,
	filePath: string,
	target: Omit<ShapeEditorTarget, 'fileName'> & { shapePath?: string[] },
): Promise<void> {
	const key = editorKey(filePath, target.surface, target.shape ? target.shapePath ?? [target.shape.name] : undefined);
	const open = openEditors.get(key);
	if (open) {
		open.reveal();
		return;
	}
	const pending = openingEditors.get(key);
	if (pending) {
		await pending;
		openEditors.get(key)?.reveal();
		return;
	}
	const started = createShapeEditor(deps, context, filePath, target, key);
	openingEditors.set(key, started);
	try {
		await started;
	} finally {
		if (openingEditors.get(key) === started) { openingEditors.delete(key); }
	}
}

type ShapeEditorWebviewModel = ShapeEditorModel & {
	filePath?: string;
	shapePath?: string;
};

async function createShapeEditor(
	deps: ShapeEditorDeps,
	context: vscode.ExtensionContext,
	filePath: string,
	target: Omit<ShapeEditorTarget, 'fileName'> & { shapePath?: string[] },
	key: string,
): Promise<void> {
	let fresh: ShapeEditorTarget = { ...target, fileName: path.basename(filePath) };
	if (target.shape) {
		const listing = await deps.bridge.call<{ surfaces: Array<{ surface: string; shapes: ShapeInfo[] }> }>(
			'listShapes', { path: filePath, surface: target.surface },
		);
		const shapes = listing.surfaces[0]?.shapes ?? [];
		const found = findByPath(shapes, target.shapePath ?? [target.shape.name]);
		if (!found) {
			void vscode.window.showWarningMessage(uiT('ui.webviews.shapeEditor.shapeMissingWarning', {
				shapeName: target.shape.name,
				surface: target.surface,
				fileName: path.basename(filePath),
			}));
			deps.explorer.refreshShapes(filePath);
			return;
		}
		fresh = { ...fresh, shape: found, stackCount: shapes.filter((s) => s.zOrder !== undefined).length };
	}
	const needsMacros = fresh.host !== 'word' && (!fresh.shape || canRunMacro(fresh.host, fresh.shape.kind));
	const macros = needsMacros ? await shapeMacros(deps, filePath) : [];
	const resolvedShapePath = fresh.shape
		? JSON.stringify(target.shapePath ?? [fresh.shape.name])
		: '';
	const buildModel = (): ShapeEditorWebviewModel => ({
		...shapeEditorModel(fresh, macros, fresh.shape ? shapeKindLabel(fresh.shape.kind) : undefined),
		filePath,
		shapePath: resolvedShapePath,
	});
	openShapeEditorPanel(deps, context, filePath, buildModel, key);
}

function openShapeEditorPanel(
	deps: ShapeEditorDeps,
	context: vscode.ExtensionContext,
	filePath: string,
	buildModel: () => ShapeEditorWebviewModel,
	key: string,
): void {
	let model = buildModel();
	const panelTitleFor = (current: ShapeEditorModel): string =>
		current.mode === 'add'
			? uiT('ui.webviews.shapeEditor.panelTitleAdd', { surface: current.surface })
			: uiT('ui.webviews.shapeEditor.panelTitleEdit', { shapeName: current.shape!.name });
	const panel = vscode.window.createWebviewPanel(
		'xlide.shapeEditor',
		panelTitleFor(model),
		vscode.ViewColumn.Active,
		{
			enableScripts: true,
			// The form holds what the user typed; hidden, it must not reset.
			retainContextWhenHidden: true,
			localResourceRoots: [context.extensionUri],
		},
	);
	openEditors.set(key, panel);
	panel.webview.html = renderShapeEditorHtml(model);
	let writePending = false, disposed = false, pendingLanguageRefresh = false;
	const refreshLanguage = (): void => {
		if (disposed) { return; }
		model = buildModel();
		panel.title = panelTitleFor(model);
		panel.webview.html = renderShapeEditorHtml(model);
	};
	const langSub = onDidChangeUiLanguage(() => {
		if (disposed) { return; }
		if (writePending) {
			pendingLanguageRefresh = true;
			return;
		}
		refreshLanguage();
	});
	const messages = panel.webview.onDidReceiveMessage(async (message: { type?: string; values?: ShapeFormValues; macro?: string; dirty?: boolean }) => {
		if (disposed) { return; }
		const writing = message.type === 'save' || message.type === 'delete';
		if (writing && writePending) { return; }
		if (writing) { writePending = true; }
		try {
			switch (message.type) {
				case 'cancel':
					if (message.dirty) {
						// Confirm before closing: Discard unsaved shape edits?
						const discardButton = uiT('ui.webviews.shapeEditor.discardButton');
						const choice = await vscode.window.showWarningMessage(
							uiT('ui.webviews.shapeEditor.confirmDiscardMessage'),
							{ modal: true },
							discardButton,
						);
						if (disposed || choice !== discardButton) { return; }
					}
					panel.dispose();
					return;
				case 'goToMacro':
					if (message.macro) { await deps.goToMacro(filePath, message.macro); }
					return;
				case 'delete':
					await deleteFromEditor(deps, panel, filePath, model, () => !disposed);
					return;
				case 'save':
					if (message.values) { await saveFromEditor(deps, panel, filePath, model, message.values); }
					return;
				default:
			}
		} catch (err) {
			if (isProjectLockedError(errorMessage(err))) {
				reportProjectLocked(filePath, 'write', err);
			}
			if (!disposed) {
				await safePostShapeMessage(panel, { type: 'error', error: errorMessage(err) });
			}
		} finally {
			if (writing) {
				writePending = false;
				if (pendingLanguageRefresh && !disposed) {
					pendingLanguageRefresh = false;
					refreshLanguage();
				}
			}
		}
	});
	panel.onDidDispose(() => {
		disposed = true;
		langSub.dispose();
		messages.dispose();
		if (openEditors.get(key) === panel) { openEditors.delete(key); }
	});
}

async function safePostShapeMessage(panel: vscode.WebviewPanel, message: unknown): Promise<void> {
	try {
		await panel.webview.postMessage(message);
	} catch {
		// Webview disposed during an async round-trip.
	}
}

async function saveFromEditor(
	deps: ShapeEditorDeps,
	panel: vscode.WebviewPanel,
	filePath: string,
	model: ShapeEditorModel,
	values: ShapeFormValues,
): Promise<void> {
	const { edit, surface, errors } = shapeEditFromForm(model, values);
	if (Object.keys(errors).length > 0) {
		await safePostShapeMessage(panel, { type: 'invalid', errors });
		return;
	}
	if (!edit) {
		// Nothing changed: Save is as good as Cancel.
		panel.dispose();
		return;
	}
	const name = await writeShapeEdit(deps, filePath, surface, edit, 'xlide.editShape');
	panel.dispose();
	vscode.window.setStatusBarMessage(
		uiT(
			edit.action === 'add'
				? 'ui.webviews.shapeEditor.addedStatus'
				: 'ui.webviews.shapeEditor.savedStatus',
			{ name, surface },
		),
		6000,
	);
}

async function deleteFromEditor(deps: ShapeEditorDeps, panel: vscode.WebviewPanel, filePath: string, model: ShapeEditorModel, isOpen: () => boolean): Promise<void> {
	const name = model.shape?.name;
	if (!name) {
		await safePostShapeMessage(panel, { type: 'idle' });
		return;
	}
	const deleteButton = uiT('ui.webviews.shapeEditor.deleteButton');
	const choice = await vscode.window.showWarningMessage(
		uiT('ui.webviews.shapeEditor.confirmDeleteMessage', {
			name,
			surface: model.surface,
			fileName: path.basename(filePath),
		}),
		{ modal: true },
		deleteButton,
	);
	if (!isOpen()) { return; }
	if (choice !== deleteButton) {
		await safePostShapeMessage(panel, { type: 'idle' });
		return;
	}
	await writeShapeEdit(deps, filePath, model.surface, { action: 'delete', name }, 'xlide.deleteShape');
	panel.dispose();
	vscode.window.setStatusBarMessage(
		uiT('ui.webviews.shapeEditor.deletedStatus', { name, surface: model.surface }),
		6000,
	);
}

/** A shape found by its name after the names of the groups it is in. */
function findByPath(shapes: readonly ShapeInfo[], names: readonly string[]): ShapeInfo | undefined {
	let level: readonly ShapeInfo[] = shapes;
	let found: ShapeInfo | undefined;
	for (const name of names) {
		found = level.find((s) => s.name.toLowerCase() === name.toLowerCase());
		if (!found) { return undefined; }
		level = found.shapes ?? [];
	}
	return found;
}

/** The editor's page for a model. */
export function renderShapeEditorHtml(model: ShapeEditorWebviewModel): string {
	const nonce = randomNonce();
	const headTitle = model.mode === 'add'
		? uiT('ui.webviews.shapeEditor.headTitleAdd')
		: uiT('ui.webviews.shapeEditor.panelTitleEdit', { shapeName: model.shape!.name });
	const modelJson = scriptJson(model);
	let js: string;
	if (!hasActiveUiMessages()) {
		js = renderWebviewTemplate('assets/webview/shapeEditor.js', { modelJson });
	} else {
		const modelPlaceholder = '__XLIDE_SHAPE_EDITOR_MODEL_JSON__';
		js = renderWebviewTemplate('assets/webview/shapeEditor.js', { modelJson: modelPlaceholder });
		const jsLiteral = (key: string): string => scriptJson(uiT(key));
		const jsReplacements: ReadonlyArray<readonly [string, string]> = [
			["? 'Caption' : 'Text'", `? ${jsLiteral('ui.webviews.shapeEditor.ui.caption')} : ${jsLiteral('ui.webviews.shapeEditor.ui.text')}`],
			["option(select, '', '(none)')", `option(select, '', ${jsLiteral('ui.webviews.shapeEditor.ui.noneOption')})`],
			[
				"'The project has no Public Sub without required parameters to run yet.'",
				jsLiteral('ui.webviews.shapeEditor.ui.noPublicSubHint'),
			],
			["$('title').textContent = 'New shape'", `$('title').textContent = ${jsLiteral('ui.webviews.shapeEditor.ui.newShapeTitle')}`],
			["$('save').textContent = 'Add Shape'", `$('save').textContent = ${jsLiteral('ui.webviews.shapeEditor.ui.addShape')}`],
			["general || 'Fix these to save:'", `general || ${jsLiteral('ui.webviews.shapeEditor.ui.fixToSave')}`],
			["model.mode === 'add' ? 'Adding...' : 'Saving...'", `model.mode === 'add' ? ${jsLiteral('ui.webviews.shapeEditor.ui.adding')} : ${jsLiteral('ui.webviews.shapeEditor.ui.saving')}`],
			["busy('Deleting...')", `busy(${jsLiteral('ui.webviews.shapeEditor.ui.deleting')})`],
		];
		for (const [target, replacement] of jsReplacements) {
			js = js.replace(target, () => replacement);
		}
		js = js.replace(modelPlaceholder, () => modelJson);
	}

	const slots: Readonly<Record<string, string>> = {
		HEAD: webviewHeadHtml(nonce, headTitle),
		CSS: renderWebviewTemplate('assets/webview/shapeEditor.css', {
			accentCss: xlideAccentPaletteCss(),
			bodyCss: WEBVIEW_BODY_CSS,
			buttonCss: WEBVIEW_PRIMARY_BUTTON_CSS,
		}),
		JS: js,
	};
	let html = renderWebviewTemplate('assets/webview/shapeEditor.html', {
		head: '__XLIDE_SLOT_HEAD__',
		nonce,
		css: '__XLIDE_SLOT_CSS__',
		js: '__XLIDE_SLOT_JS__',
	}).replace('<html lang="en">', () => `<html lang="${escapeAttr(getActiveUiLanguage())}" dir="${getActiveUiTextDirection()}">`);
	if (hasActiveUiMessages()) {
		const htmlReplacements: ReadonlyArray<readonly [string, string]> = [
			['<h2 id="generalHeading">Shape</h2>', `<h2 id="generalHeading">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.shapeHeading'))}</h2>`],
			['<label for="type">Type</label>', `<label for="type">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.type'))}</label>`],
			['<label for="surface">Where</label>', `<label for="surface">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.where'))}</label>`],
			['<label for="name">Name</label>', `<label for="name">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.name'))}</label>`],
			['<label for="altText">Alt text</label>', `<label for="altText">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.altText'))}</label>`],
			['<label for="hidden">Hidden</label>', `<label for="hidden">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.hidden'))}</label>`],
			['<h2 id="positionHeading">Position and size</h2>', `<h2 id="positionHeading">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.positionHeading'))}</h2>`],
			['<label for="range">Cells it covers</label>', `<label for="range">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.cellsCovered'))}</label>`],
			['<label for="left">Left (pt)</label>', `<label for="left">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.leftPt'))}</label>`],
			['<label for="top">Top (pt)</label>', `<label for="top">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.topPt'))}</label>`],
			['<label for="width">Width (pt)</label>', `<label for="width">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.widthPt'))}</label>`],
			['<label for="height">Height (pt)</label>', `<label for="height">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.heightPt'))}</label>`],
			['<label for="rotation">Rotation (degrees clockwise)</label>', `<label for="rotation">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.rotation'))}</label>`],
			['<h2 id="textHeading">Text</h2>', `<h2 id="textHeading">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.text'))}</h2>`],
			['<label for="text" id="textLabel">Text</label>', `<label for="text" id="textLabel">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.text'))}</label>`],
			['<h2 id="fontHeading">Font</h2>', `<h2 id="fontHeading">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.font'))}</h2>`],
			['<label for="fontName">Font</label>', `<label for="fontName">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.font'))}</label>`],
			['<label for="fontSize">Size (pt)</label>', `<label for="fontSize">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.sizePt'))}</label>`],
			['<label for="fontBold">Bold</label>', `<label for="fontBold">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.bold'))}</label>`],
			['<label for="fontItalic">Italic</label>', `<label for="fontItalic">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.italic'))}</label>`],
			['<label for="fontUnderline">Underline</label>', `<label for="fontUnderline">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.underline'))}</label>`],
			['<label for="fontColor">Color</label>', `<label for="fontColor">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.color'))}</label>`],
			["<label for=\"fontColorFromStyle\">Use the color the shape's style gives</label>", `<label for="fontColorFromStyle">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.colorFromStyle'))}</label>`],
			['<h2 id="fillHeading">Fill</h2>', `<h2 id="fillHeading">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.fill'))}</h2>`],
			['<legend class="visuallyHidden">Fill</legend>', `<legend class="visuallyHidden">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.fill'))}</legend>`],
			['<label for="fillColor">Color</label>', `<label for="fillColor">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.color'))}</label>`],
			['<label for="fillTransparency">Transparency (%)</label>', `<label for="fillTransparency">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.transparencyPct'))}</label>`],
			['<h2 id="lineHeading">Outline</h2>', `<h2 id="lineHeading">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.outline'))}</h2>`],
			['<legend class="visuallyHidden">Outline</legend>', `<legend class="visuallyHidden">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.outline'))}</legend>`],
			['<label for="lineColor">Color</label>', `<label for="lineColor">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.color'))}</label>`],
			['<label for="lineWeight">Weight (pt)</label>', `<label for="lineWeight">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.weightPt'))}</label>`],
			['<label for="lineDash">Dash</label>', `<label for="lineDash">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.dash'))}</label>`],
			['<h2 id="arrangeHeading">Arrange</h2>', `<h2 id="arrangeHeading">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.arrange'))}</h2>`],
			['<label for="zOrder">Stacking</label>', `<label for="zOrder">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.stacking'))}</label>`],
			['<option value="">Leave where it is</option>', `<option value="">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.leaveWhereItIs'))}</option>`],
			['<option value="front">Bring to front</option>', `<option value="front">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.bringToFront'))}</option>`],
			['<option value="forward">Bring forward</option>', `<option value="forward">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.bringForward'))}</option>`],
			['<option value="backward">Send backward</option>', `<option value="backward">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.sendBackward'))}</option>`],
			['<option value="back">Send to back</option>', `<option value="back">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.sendToBack'))}</option>`],
			['<h2 id="macroHeading">Macro</h2>', `<h2 id="macroHeading">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.macro'))}</h2>`],
			['<label for="macro">Runs on a click</label>', `<label for="macro">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.runsOnClick'))}</label>`],
			['>Go to Sub</button>', `>${escapeHtml(uiT('ui.webviews.shapeEditor.ui.goToSub'))}</button>`],
			['<h2 id="controlHeading">Form control</h2>', `<h2 id="controlHeading">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.formControl'))}</h2>`],
			['<label for="linkedCell">Cell link</label>', `<label for="linkedCell">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.cellLink'))}</label>`],
			['<label for="inputRange">Input range</label>', `<label for="inputRange">${escapeHtml(uiT('ui.webviews.shapeEditor.ui.inputRange'))}</label>`],
			['>Delete Shape</button>', `>${escapeHtml(uiT('ui.webviews.shapeEditor.ui.deleteShape'))}</button>`],
			['>Cancel</button>', `>${escapeHtml(uiT('ui.webviews.shapeEditor.ui.cancel'))}</button>`],
			['>Save</button>', `>${escapeHtml(uiT('ui.webviews.shapeEditor.ui.save'))}</button>`],
		];
		for (const [target, replacement] of htmlReplacements) {
			html = html.replace(target, () => replacement);
		}
	}
	return html.replace(/__XLIDE_SLOT_([A-Z_]+)__/g, (whole, key: string) => (
		Object.prototype.hasOwnProperty.call(slots, key) ? slots[key] : whole
	));
}
