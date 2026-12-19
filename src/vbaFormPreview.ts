// The form designer: ONE custom editor over the .form document - the canvas,
// the properties pane, and the markup text live in a single tab, the way the
// vbide draws them. The document is the truth the user edits; a SCRATCH COPY
// of the project holds that truth applied, so the canvas renders real bytes
// without ever writing the user's file. A gesture mutates the scratch through
// the engine's designer ops, prints back to markup, and lands in the document
// as an ordinary text edit - so the tab carries the dirty dot, Ctrl+Z is text
// undo, and SAVE is the only project write (the .form provider's apply).

import * as vscode from 'vscode';
import * as path from 'path';
import * as fs from 'fs';
import * as crypto from 'crypto';
import type { ProjectEngine } from './projectEngine';
import { decodeModuleUri, encodeFormMarkupUri, encodeModuleUri, XLIDE_SCHEME } from './xlideFileSystem';
import {
	closeFileInHost,
	markFileOpenedByXlide,
	resolveHostCoordinationSettings,
	runWriteWithHostCoordination,
	shouldAttemptClose,
	withFileReopenSuppressed,
} from './officeWriteCoordinator';
import { HostMacroError, runHostMacro, showAccessDesign } from './officeHostLauncher';
import { officeHostForPath } from './officeHostApps';
import { revokeVbaProjectAuthorization } from './vba/projectProtection';
import { containerAppNameForPath } from './macroContainerUi';
import { renderWebviewErrorPageHtml } from './webview/page';
import { accessDesignOfModuleName } from './vba/access/accessVbaWriter';
import {
	composeLauncherSource,
	launcherSubExists,
	launcherSubName,
	LAUNCHER_MODULE,
} from './vbaFormLauncher';
import { xlideOfficeAttachToRunningFromConfig } from './globalSettings';
import { errorMessage } from './util/errors';
import { isVb6ProjectPath } from './vba/vb6/vb6Project';
import { VB6_FORM_DESIGNER_VIEW_TYPE } from './vb6FormDesigner';
import { vb6ProjectAssociation } from './vb6ProjectAssociation';
import type { DesignerMessage, GestureMessage as GestureMessageAny } from './vba/oforms/designerMessages';
import { openOrCreateEventHandler } from './vbaEventHandlerNavigation';
import { activeFormLaunchTarget, lastFormLaunchTarget, setActiveFormDesigner } from './vbaFormLaunchTarget';
import { moduleLocationOfDocument } from './vbaDocumentLocation';
import { getActiveUiLanguage, getActiveUiTextDirection, getUiMessageSlice, onDidChangeUiLanguage } from './uiI18n';
import './uiI18nWebviewsCatalog';

export const FORM_DESIGNER_VIEW_TYPE = 'xlideFormDesigner';

// The project and form behind the most recently focused designer live in
// vbaFormLaunchTarget.ts, which the VB6 designer writes to as well.
/** A launch (its consent modal included) is running; a second F5 waits. */
let launchInFlight = false;

/**
 * Persists what F5 is about to run: the form's own document (the designer
 * writes its gestures there) and the focused XLIDE document, when either is
 * dirty. False means a save was refused - the caller must NOT run on, because
 * the project still holds the previous version of the form.
 */
async function savePendingLaunchEdits(
	filePath: string,
	formModule: string | undefined,
): Promise<boolean> {
	const pending: vscode.TextDocument[] = [];
	const active = vscode.window.activeTextEditor?.document;
	if (active && active.uri.scheme === XLIDE_SCHEME && active.isDirty) {
		pending.push(active);
	}
	if (isVb6ProjectPath(filePath)) {
		// A VB6 module IS its file, so what F5 must persist is every dirty
		// file the project claims: the form the designer edited (whose save
		// also writes any pending `.frx` records) and any code beside it.
		const wanted = filePath.toLowerCase();
		for (const doc of vscode.workspace.textDocuments) {
			if (doc.uri.scheme !== 'file' || !doc.isDirty || pending.includes(doc)) { continue; }
			if (moduleLocationOfDocument(doc)?.projectPath.toLowerCase() === wanted) { pending.push(doc); }
		}
	}
	if (formModule && !isVb6ProjectPath(filePath)) {
		// The designer's document, whether or not it is the focused editor -
		// F5 from the canvas has no active text editor at all.
		const formUri = encodeFormMarkupUri(filePath, formModule).toString();
		for (const doc of vscode.workspace.textDocuments) {
			if (doc.uri.toString() === formUri && doc.isDirty && !pending.includes(doc)) {
				pending.push(doc);
			}
		}
	}
	for (const doc of pending) {
		try {
			if (!(await doc.save())) { return false; }
		} catch {
			return false;
		}
	}
	return true;
}

/** The gestures this designer answers through the engine's site ops; paste and multi-delete go through the markup instead. */
type GestureMessage = Exclude<GestureMessageAny, { type: 'paste' } | { type: 'removeMany' }>;

export function registerFormPreview(
	context: vscode.ExtensionContext,
	bridge: Pick<ProjectEngine, 'call'>,
): void {
	const scratchDir = path.join(context.globalStorageUri.fsPath, 'designer-scratch');
	try {
		fs.mkdirSync(scratchDir, { recursive: true });
		// Scratches from editors that never got to clean up (a crash, a kill).
		const weekAgo = Date.now() - 7 * 24 * 60 * 60 * 1000;
		for (const name of fs.readdirSync(scratchDir)) {
			const file = path.join(scratchDir, name);
			try {
				if (fs.statSync(file).mtimeMs < weekAgo) { fs.unlinkSync(file); }
			} catch { /* someone else's scratch; leave it */ }
		}
	} catch { /* the first render will surface a real failure */ }

	// The VBE's double-click: the control's default event handler in the
	// code face - navigate to it, or append the stub the VBE would write and
	// land the cursor inside it. Not a project write: the stub is a document
	// edit the user saves like any typed code.
	const openEventHandler = async (
		projectPath: string,
		moduleName: string,
		controlName: string,
		eventName: string,
	): Promise<void> => {
		try {
			const doc = await vscode.workspace.openTextDocument(encodeModuleUri(projectPath, moduleName));
			await openOrCreateEventHandler(doc, `${controlName === '' ? 'UserForm' : controlName}_${eventName}`);
		} catch (err) {
			void vscode.window.showErrorMessage(`XLIDE: ${errorMessage(err)}`);
		}
	};

	class FormDesignerProvider implements vscode.CustomTextEditorProvider {
		async resolveCustomTextEditor(
			document: vscode.TextDocument,
			panel: vscode.WebviewPanel,
		): Promise<void> {
			const { projectPath, moduleName } = decodeModuleUri(document.uri);
			panel.webview.options = { enableScripts: true };
			// This panel's identity, so its own focus claim is the only one it clears.
			const panelOwner = {};
			setActiveFormDesigner(panelOwner, panel.active ? () => ({ projectPath, moduleName }) : undefined);

			// The pid keeps two windows on the same form from sharing a scratch;
			// a crash's orphan falls to the age sweep above.
			const scratchPath = path.join(
				scratchDir,
				crypto.createHash('sha1')
					.update(`${projectPath.toLowerCase()}::${moduleName.toLowerCase()}`)
					.digest('hex').slice(0, 20) + `-${process.pid}${path.extname(projectPath)}`,
			);
			/** Real project mtime the scratch was last copied from. */
			let baselineMtime = -1;
			/** Document text currently applied to the scratch; null = bare copy. */
			let appliedText: string | null = null;
			/** Text this provider just placed in the document (a gesture echo). */
			let suppressEcho: string | null = null;
			/** All work runs through one lane: edits never interleave. */
			let queue: Promise<void> = Promise.resolve();
			let disposed = false;

			const enqueue = (work: () => Promise<void>): void => {
				queue = queue.then(async () => {
					if (disposed) { return; }
					await work();
				}).catch((err) => {
					if (!disposed) {
						void vscode.window.showErrorMessage(`XLIDE: ${errorMessage(err)}`);
					}
				});
			};

			/** A fresh copy of the project, which a protected project's unlock covers. */
			const copyScratch = async (): Promise<void> => {
				if (disposed) { return; }
				await fs.promises.copyFile(projectPath, scratchPath);
				appliedText = null;
				if (disposed) { return; }
				await bridge.call('shareProjectAccess', { path: projectPath, copy: scratchPath });
			};

			/** Copies the real project under the scratch when it moved. */
			const ensureScratch = async (): Promise<void> => {
				if (disposed) { return; }
				const mtime = Math.floor((await fs.promises.stat(projectPath)).mtimeMs);
				let scratchExists = true;
				try {
					await fs.promises.access(scratchPath);
				} catch {
					scratchExists = false;
				}
				if (mtime !== baselineMtime || !scratchExists) {
					await copyScratch();
					baselineMtime = mtime;
				}
			};

			/**
			 * Makes the scratch say exactly what the document says: a fresh
			 * baseline copy plus one whole-document apply. Rebuilding from the
			 * baseline is what makes text UNDO honest - an attribute line that
			 * disappears returns to the saved value, not to the edit before.
			 */
			const syncScratchToText = async (text: string): Promise<void> => {
				await ensureScratch();
				if (appliedText === text) { return; }
				if (appliedText !== null) {
					await copyScratch();
				}
				await bridge.call('applyFormMarkup', { path: scratchPath, module: moduleName, markup: text });
				appliedText = text;
			};

			/** The document text the webview last rendered, to skip repeats. */
			let lastRenderedText: string | null = null;
			let showingErrorPage = false;
			const render = async (selected?: string): Promise<void> => {
				if (disposed) { return; }
				try {
					const markup = document.getText();
					const { html } = await bridge.call<{ html: string }>('readFormPreview', {
						path: scratchPath,
						module: moduleName,
						selected,
						markup,
						identityPath: projectPath,
					});
					if (disposed) { return; }
					panel.webview.html = html;
					showingErrorPage = false;
					lastRenderedText = markup;
				} catch (err) {
					lastRenderedText = null;
					if (disposed) { return; }
					if (panel.webview.html && !showingErrorPage) {
						// Keep the live designer canvas intact and surface the error on the status strip.
						void panel.webview.postMessage({ type: 'markupError', message: errorMessage(err) }).then(undefined, () => undefined);
						return;
					}
					showingErrorPage = true;
					panel.webview.html = renderWebviewErrorPageHtml({
						title: 'XLIDE Form Designer Error',
						heading: 'XLIDE Could Not Render This Form',
						subtitle: moduleName,
						error: errorMessage(err),
					});
				}
			};

			/** A text change lands on the canvas, or its error on the strip. */
			const syncAndRender = async (): Promise<void> => {
				if (disposed) { return; }
				try {
					await syncScratchToText(document.getText());
				} catch (err) {
					if (!disposed) {
						void panel.webview.postMessage({ type: 'markupError', message: errorMessage(err) }).then(undefined, () => undefined);
					}
					return;
				}
				if (disposed) { return; }
				void panel.webview.postMessage({ type: 'markupOk' }).then(undefined, () => undefined);
				// A pending typing debounce can fire right after a gesture
				// already rendered this very text; repeating the render only
				// flickers.
				if (document.getText() === lastRenderedText) { return; }
				await render();
			};

			/**
			 * Replaces the whole document with `text` as one undo step. A
			 * gesture SUPPRESSES its own echo (its scratch is already applied
			 * and rendered); a markup-pane edit must NOT - the change listener
			 * is exactly what applies it and repaints the canvas.
			 */
			const setDocumentText = async (text: string, suppress: boolean): Promise<void> => {
				if (document.getText() === text) { return; }
				suppressEcho = suppress ? text : null;
				const edit = new vscode.WorkspaceEdit();
				edit.replace(
					document.uri,
					new vscode.Range(new vscode.Position(0, 0), document.positionAt(document.getText().length)),
					text,
				);
				const applied = await vscode.workspace.applyEdit(edit);
				if (!applied) { suppressEcho = null; }
			};

			/**
			 * The selection gestures the engine answers by rewriting the whole
			 * MARKUP rather than by moving sites: paste and multi-delete. Both
			 * land as ONE document edit, so a three-control delete is a single
			 * Ctrl+Z, and both name their result so the canvas can select it.
			 */
			const applyMarkupTransform = async <T>(
				verb: string,
				method: string,
				names: string[],
				selectAfter: (result: T) => string | undefined,
			): Promise<void> => {
				try {
					await syncScratchToText(document.getText());
					const result = await bridge.call<T>(
						method, { path: scratchPath, module: moduleName, names },
					);
					const { markup } = await bridge.call<{ markup: string }>(
						'readFormMarkup',
						{ path: scratchPath, module: moduleName },
					);
					if (disposed) { return; }
					appliedText = markup;
					await setDocumentText(markup, true);
					await render(selectAfter(result));
				} catch (err) {
					void vscode.window.showErrorMessage(`XLIDE: could not ${verb}: ${errorMessage(err)}`);
					await render();
				}
			};

			/** Paste duplicates by NAME, and lands selected on the first copy. */
			const applyPaste = (names: string[]): Promise<void> =>
				applyMarkupTransform<{ newNames: string[] }>(
					'paste', 'duplicateFormControls', names, (r) => r.newNames[0]);

			/** Deleting a multi-selection: every name goes in one edit. */
			const applyRemoveMany = (names: string[]): Promise<void> =>
				applyMarkupTransform<{ removed: string[] }>(
					'delete', 'removeFormControls', names, () => undefined);

			const applyGesture = async (message: GestureMessage): Promise<void> => {
				const op = message.type === 'geometry'
					? { kind: 'geometry' as const, name: message.name, left: message.left, top: message.top, width: message.width, height: message.height }
					: message.type === 'geometryBatch'
						? { kind: 'geometryBatch' as const, items: message.items }
						: message.type === 'add'
							? { kind: 'add' as const, container: message.container, controlKind: message.controlKind, left: message.left, top: message.top }
							: message.type === 'reparent'
								? { kind: 'reparent' as const, name: message.name, container: message.container, left: message.left, top: message.top }
								: message.type === 'setProp'
									? { kind: 'setProp' as const, name: message.name, prop: message.prop, value: message.value }
									: message.type === 'formResize'
										? { kind: 'formSize' as const, width: message.width, height: message.height }
										: message.type === 'zOrder'
											? { kind: 'zOrder' as const, name: message.name, toFront: message.toFront }
											: message.type === 'tabOrder'
												? { kind: 'tabOrder' as const, container: message.container, names: message.names }
												: { kind: 'remove' as const, name: message.name };
				try {
					await syncScratchToText(document.getText());
					const result = await bridge.call<{ ok: boolean; newName?: string }>(
						'formDesignerOp',
						{ path: scratchPath, module: moduleName, op },
					);
					const { markup } = await bridge.call<{ markup: string }>(
						'readFormMarkup',
						{ path: scratchPath, module: moduleName },
					);
					if (disposed) { return; }
					appliedText = markup;
					await setDocumentText(markup, true);
					const keepSelected = message.type === 'remove'
						? undefined
						: message.type === 'geometryBatch'
							? message.anchor
							: message.type === 'formResize'
								? ''
								: message.type === 'tabOrder'
									? undefined
									: message.type === 'setProp'
										? (result.newName ?? message.name)
										: message.type === 'add' ? result.newName : message.name;
					await render(keepSelected);
				} catch (err) {
					void vscode.window.showErrorMessage(`XLIDE: ${errorMessage(err)}`);
					await render();
				}
			};

			// Text changes from ANY face - the markup pane, undo/redo, a
			// reopened text editor - re-apply to the scratch after a breath.
			// A gesture's own echo is already applied and already rendered.
			let changeTimer: ReturnType<typeof setTimeout> | undefined;
			const changeListener = vscode.workspace.onDidChangeTextDocument((e) => {
				if (e.document !== document || e.contentChanges.length === 0) { return; }
				if (suppressEcho !== null && document.getText() === suppressEcho) {
					suppressEcho = null;
					return;
				}
				suppressEcho = null;
				if (changeTimer) { clearTimeout(changeTimer); }
				changeTimer = setTimeout(() => enqueue(syncAndRender), 250);
			});

			// A save writes the real project through the .form provider; the
			// scratch already says the same, so only the baseline stamp moves.
			const saveListener = vscode.workspace.onDidSaveTextDocument((doc) => {
				if (doc !== document) { return; }
				try {
					baselineMtime = Math.floor(fs.statSync(projectPath).mtimeMs);
				} catch { /* the next gesture recopies */ }
			});

			const viewStateListener = panel.onDidChangeViewState((e) => {
				setActiveFormDesigner(panelOwner, e.webviewPanel.active ? () => ({ projectPath, moduleName }) : undefined);
			});

			const messageListener = panel.webview.onDidReceiveMessage((message: DesignerMessage) => {
				switch (message.type) {
					case 'openHandler':
						void openEventHandler(projectPath, moduleName, message.name, message.event);
						break;
					case 'paste':
						enqueue(() => applyPaste(message.names));
						break;
					case 'removeMany':
						enqueue(() => applyRemoveMany(message.names));
						break;
					case 'markupEdit':
						enqueue(() => setDocumentText(message.text, false));
						break;
					case 'docUndo':
						enqueue(async () => { await vscode.commands.executeCommand('undo'); });
						break;
					case 'docRedo':
						enqueue(async () => { await vscode.commands.executeCommand('redo'); });
						break;
					case 'docSave':
						enqueue(async () => { await vscode.workspace.save(document.uri); });
						break;
					default:
						enqueue(() => applyGesture(message));
						break;
				}
			});

			const languageListener = onDidChangeUiLanguage(() => {
				if (disposed) { return; }
				if (showingErrorPage) {
					void render();
					return;
				}
				void panel.webview.postMessage({
					type: 'i18n',
					lang: getActiveUiLanguage(),
					dir: getActiveUiTextDirection(),
					ui: getUiMessageSlice('ui.webviews.formDesigner.'),
				}).then(undefined, () => undefined);
			});

			panel.onDidDispose(() => {
				disposed = true;
				if (changeTimer) { clearTimeout(changeTimer); }
				changeListener.dispose();
				saveListener.dispose();
				viewStateListener.dispose();
				messageListener.dispose();
				languageListener.dispose();
				setActiveFormDesigner(panelOwner, undefined);
				revokeVbaProjectAuthorization(scratchPath);
				try { fs.unlinkSync(scratchPath); } catch { /* already gone */ }
				void queue.finally(() => fs.promises.unlink(scratchPath).catch(() => undefined));
			});

			// First light: the document may already be dirty (a restored
			// backup), so the scratch takes the document's word from the
			// start. A CLEAN document just came from the project itself, so
			// its text IS the baseline's print - trusting that skips a whole
			// parse-and-diff on every designer open.
			if (!document.isDirty) {
				const baseline = document.getText();
				enqueue(async () => {
					try {
						await ensureScratch();
						appliedText = baseline;
					} catch { /* the first sync will surface the real failure */ }
				});
			}
			enqueue(syncAndRender);
		}
	}

	context.subscriptions.push(
		vscode.window.registerCustomEditorProvider(
			FORM_DESIGNER_VIEW_TYPE,
			new FormDesignerProvider(),
			{
				webviewOptions: { retainContextWhenHidden: true },
				supportsMultipleEditorsPerDocument: false,
			},
		),

		vscode.commands.registerCommand('xlide.previewForm', async (node?: { kind?: string; filePath?: string; moduleName?: string; moduleType?: string }) => {
			let projectPath = node?.filePath;
			let moduleName = node?.moduleName;
			if ((!projectPath || !moduleName) && vscode.window.activeTextEditor) {
				// Invoked from the palette with a form's document focused.
				const uri = vscode.window.activeTextEditor.document.uri;
				if (uri.scheme === XLIDE_SCHEME) {
					const decoded = decodeModuleUri(uri);
					projectPath = decoded.projectPath;
					moduleName = decoded.moduleName;
				} else if (uri.scheme === 'file' && /\.(frm|ctl|pag)$/i.test(uri.fsPath)) {
					// A VB6 designer's own file: the designer opens over it.
					await vscode.commands.executeCommand('vscode.openWith', uri, VB6_FORM_DESIGNER_VIEW_TYPE);
					return;
				}
			}
			if (!projectPath || !moduleName) {
				void vscode.window.showInformationMessage(
					'XLIDE: Preview Form needs a UserForm - pick one in the explorer or focus its document.',
				);
				return;
			}
			if (isVb6ProjectPath(projectPath)) {
				// A VB6 form's designer opens over the form's own file.
				const modules = await bridge.call<Array<{ name: string; filePath?: string }>>('listModules', { path: projectPath });
				const wanted = moduleName.toLowerCase();
				const found = modules.find((m) => m.name.toLowerCase() === wanted);
				if (!found?.filePath) {
					void vscode.window.showErrorMessage(`XLIDE: ${moduleName} is not a module of ${path.basename(projectPath)}.`);
					return;
				}
				await vscode.commands.executeCommand('vscode.openWith', vscode.Uri.file(found.filePath), VB6_FORM_DESIGNER_VIEW_TYPE);
				return;
			}
			await vscode.commands.executeCommand(
				'vscode.openWith',
				encodeFormMarkupUri(projectPath, moduleName),
				FORM_DESIGNER_VIEW_TYPE,
			);
		}),

		// F5 from the designer or a markup text editor launches the
		// project's host application - the closest thing to the VBE's Run
		// while the engine stays COMless. The active markup editor names the
		// project; a focused designer remembered its own.
		//
		// ONE launch at a time: the consent modal and the Excel run are both
		// long, and a second F5 arriving meanwhile must not stack a second
		// dialog on top of the first (measured when the canvas posted the
		// launch as well as the keybinding firing it).
		vscode.commands.registerCommand('xlide.launchFormHost', async () => {
			if (launchInFlight) { return; }
			launchInFlight = true;
			try {
				await launchFormHost();
			} finally {
				launchInFlight = false;
			}
		}),
	);

	async function launchFormHost(): Promise<void> {
		{
			const active = vscode.window.activeTextEditor;
			let filePath: string | undefined;
			let formModule: string | undefined;
			// A designer on screen owns F5. `activeTextEditor` keeps naming the
			// last text editor the user touched even while a canvas has focus,
			// so without this an Excel module open in another tab would take
			// the launch away from the VB6 form actually being looked at.
			const onScreen = activeFormLaunchTarget();
			if (onScreen) {
				filePath = onScreen.projectPath;
				formModule = onScreen.moduleName;
			} else if (active && active.document.uri.scheme === XLIDE_SCHEME) {
				const decoded = decodeModuleUri(active.document.uri);
				filePath = decoded.projectPath;
				if (decoded.face === 'form') { formModule = decoded.moduleName; }
			} else if (active && active.document.uri.scheme === 'file') {
				// A VB6 module's own file: its project is the thing to launch.
				const location = moduleLocationOfDocument(active.document);
				if (location && isVb6ProjectPath(location.projectPath)) {
					filePath = location.projectPath;
					formModule = location.moduleName;
				}
			}
			if (!filePath) {
				const remembered = lastFormLaunchTarget();
				filePath = remembered?.projectPath;
				formModule = remembered?.moduleName;
			}
			if (!filePath) {
				void vscode.window.showInformationMessage('XLIDE: F5 found no form project - focus a designer or a module document.');
				return;
			}
			const wbPath = filePath;
			const host = officeHostForPath(wbPath);
			const appName = containerAppNameForPath(wbPath);
			// Excel, Word and PowerPoint host UserForms, which only a macro can
			// show. COM is what runs one, so the path is Windows' alone.
			const showsUserForms = process.platform === 'win32'
				&& (host === 'excel' || host === 'word' || host === 'powerpoint');

			// F5 runs WHAT YOU SEE. The designer holds its gestures and markup
			// edits as pending document changes, so without this the application
			// would faithfully show the LAST SAVED form and the change would look
			// like it had failed. (The Run-Macro command persists a dirty code
			// module for the same reason.) Suppressed, because the save's own
			// reopen would otherwise race the macro host's.
			const saved = await withFileReopenSuppressed(wbPath, () => savePendingLaunchEdits(wbPath, formModule));
			if (!saved) {
				// The provider already surfaced WHY (a markup parse error names
				// its line); running on regardless would show a stale form.
				void vscode.window.showErrorMessage(
					'XLIDE: F5 did not launch - the pending changes could not be saved.',
				);
				return;
			}

			// An Access form or report is a database object, and Access opens one
			// by name: nothing goes into the database, so nothing needs consent.
			const accessDesign = process.platform === 'win32' && host === 'access' && formModule
				? accessDesignOfModuleName(formModule)
				: undefined;
			if (accessDesign) {
				const attachToRunning = xlideOfficeAttachToRunningFromConfig(
					vscode.workspace.getConfiguration('xlide'),
				).value;
				const quiet = (): void => { /* the launcher logs on its own channel */ };
				vscode.window.setStatusBarMessage(`XLIDE: showing ${accessDesign.name} in ${appName}...`, 8000);
				try {
					await withFileReopenSuppressed(wbPath, async () => {
						await showAccessDesign(wbPath, accessDesign, { attachToRunning }, quiet);
						// The database is open in Access now; record it so a later
						// closeTracked save can free the lock automatically.
						markFileOpenedByXlide(wbPath);
					});
				} catch (err) {
					void vscode.window.showErrorMessage(`XLIDE: could not show the ${accessDesign.kind}: ${errorMessage(err)}`);
				}
				return;
			}

			// The VBE's F5 SHOWS the form. From outside, an Office application
			// can only be asked to run a macro, so with consent XLIDE injects a
			// launcher and runs it; the choice persists in
			// xlide.formRun.injectShowMacro.
			//
			// ONE SUB PER FORM, all in module XlideRun: F5 on a second form
			// ADDS its sub beside the first rather than rewriting it, so the
			// launchers accumulate and each form keeps its own entry point.
			if (showsUserForms && formModule) {
				const config = vscode.workspace.getConfiguration('xlide');
				const subName = launcherSubName(formModule);
				const macro = { moduleName: LAUNCHER_MODULE, procedureName: subName };
				// What the project already carries decides whether anything
				// is being injected at all.
				let launcherSource: string | undefined;
				try {
					launcherSource = (await bridge.call<{ source: string }>(
						'readModule', { path: wbPath, module: LAUNCHER_MODULE },
					)).source;
				} catch {
					launcherSource = undefined; // no launcher module yet
				}
				const subExists = launcherSubExists(launcherSource, subName);

				let mode = config.get<string>('formRun.injectShowMacro') ?? 'ask';
				// THIS form's launcher is already installed: nothing goes into
				// the project, so there is nothing to consent to - just run
				// it. An explicit Never still means never.
				if (mode === 'ask' && subExists) { mode = 'once'; }
				if (mode === 'ask') {
					const pick = await vscode.window.showInformationMessage(
						`Show ${formModule} on launch?`,
						{
							modal: true,
							detail: `XLIDE can add a small launcher macro (${subName}, in module XlideRun) to ${path.basename(wbPath)} and run it, so F5 behaves like the VBE's. `
								+ 'Each form gets its own sub; they stay in the project and are safe to delete. '
								+ '"Always" remembers this in the xlide.formRun.injectShowMacro setting.',
						},
						'Yes', 'Always', 'No',
					);
					if (pick === 'Always') {
						await config.update('formRun.injectShowMacro', 'always', vscode.ConfigurationTarget.Global);
						mode = 'always';
					} else if (pick === 'Yes') {
						mode = 'once';
					} else {
						mode = 'never-once';
					}
				}
				if (mode === 'always' || mode === 'once') {
					const attachToRunning = xlideOfficeAttachToRunningFromConfig(config).value;
					const quiet = (): void => { /* the launcher logs on its own channel */ };
					const source = composeLauncherSource(launcherSource, formModule);
					try {
						// Suppression spans the write AND the run, as the Run-Macro
						// command does: the write's own background read-only refresh
						// would otherwise open the file in one instance while the
						// macro host spawns another - two instances for one F5.
						await withFileReopenSuppressed(wbPath, async () => {
							// An installed launcher is run as it stands: no write, so
							// a repeat F5 never touches the file at all (and any
							// hand edit to the sub is honored rather than clobbered).
							if (!subExists) {
								await runWriteWithHostCoordination(wbPath, () =>
									bridge.call('writeModule', { path: wbPath, module: LAUNCHER_MODULE, source }));
							}
							vscode.window.setStatusBarMessage(`XLIDE: showing ${formModule} in ${appName}...`, 8000);
							try {
								await runHostMacro(wbPath, macro, { attachToRunning }, quiet);
							} catch (err) {
								// Open for editing in its application: honor the
								// coordination policy - close and retry - rather than
								// asking the user to close it by hand. block mode still
								// rethrows.
								const settings = resolveHostCoordinationSettings();
								if (err instanceof HostMacroError && err.code === 'REOPEN_BLOCKED'
									&& settings.mode !== 'block' && shouldAttemptClose(settings, wbPath)) {
									await closeFileInHost(wbPath, { force: settings.mode === 'closeForce' }, quiet);
									markFileOpenedByXlide(wbPath);
									await runHostMacro(wbPath, macro, { attachToRunning }, quiet);
								} else {
									// RUN_FAILED means the host already reopened the
									// project before the macro raised; keep it tracked
									// so a later closeTracked save frees the lock.
									if (err instanceof HostMacroError && err.code === 'RUN_FAILED') {
										markFileOpenedByXlide(wbPath);
									}
									throw err;
								}
							}
							markFileOpenedByXlide(wbPath);
						});
					} catch (err) {
						void vscode.window.showErrorMessage(`XLIDE: could not show the form: ${errorMessage(err)}`);
					}
					return;
				}
			}

			// A VB6 project's host application is Visual Basic 6 itself, which
			// the shell opens from the `.vbp` association. XLIDE does not build
			// or run the project (docs/roadmap_vb6_support.md, Slice 6); it
			// hands the saved project to whatever is registered for it. When
			// nothing is, the shell's own failure dialog says only "Application
			// not found", so say what actually happened instead.
			if (isVb6ProjectPath(wbPath)) {
				const association = vb6ProjectAssociation();
				if (!association.opensDirectly && !association.unknown) {
					const offered = association.candidates.length > 0
						? ` Windows offers ${association.candidates.join(', ')} under Open With.`
						: '';
					void vscode.window.showInformationMessage(
						`XLIDE: your changes are saved, but no application is registered to open ${path.basename(wbPath)}, `
						+ `so there is nothing for F5 to launch.${offered} XLIDE does not build or run VB6 projects.`,
					);
					return;
				}
			}
			vscode.window.setStatusBarMessage(
				isVb6ProjectPath(wbPath)
					? `XLIDE: opening ${path.basename(wbPath)} in Visual Basic...`
					: `XLIDE: opening ${path.basename(wbPath)} in its host application...`,
				5000,
			);
			await vscode.commands.executeCommand(
				'xlide.openInOfficeApp',
				{ kind: 'project', label: path.basename(wbPath), filePath: wbPath },
			);
		}
	}
}
