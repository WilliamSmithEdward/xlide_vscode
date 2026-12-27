// The VB6 form designer: the MSForms designer's canvas over a form's own
// file. The document IS the .frm (or .ctl, .pag), so there is no scratch
// copy and no apply. The canvas renders from the document's text; a gesture
// asks the engine for the header rewritten and lands as one edit over the
// header alone - the span the parser bounds - so the code below is never
// inside an edit, and text undo is the undo. A save is the file's own save,
// and the sidecar records a gesture placed (a multi-line Text) go into the
// .frx right before it, so the file and its sidecar move together. The pane
// below the canvas shows the header as written, and an edit there replaces
// the header and leaves the code alone.

import * as vscode from 'vscode';
import type { ProjectEngine } from './projectEngine';
import { moduleLocationOfDocument } from './vbaDocumentLocation';
import { ensureVb6ProjectsLoaded } from './vb6ProjectLocator';
import { frmDesignerOpOfGesture, vb6FormHandlerPrefix, vb6HeaderEndOf, vb6PendingRecordsToWrite } from './vba/vb6/frmDesignerOps';
import type { GestureMessage } from './vba/oforms/designerMessages';
import { openOrCreateEventHandler } from './vbaEventHandlerNavigation';
import { errorMessage } from './util/errors';
import { createFormDesignerHost, FORM_DESIGNER_EDITOR_OPTIONS } from './webview/formDesignerHost';
import { uiT } from './uiI18n';
import './uiI18nWebviewsExtraCatalog';

export const VB6_FORM_DESIGNER_VIEW_TYPE = 'xlideVb6FormDesigner';

interface SidecarRecord {
	file: string;
	base: number;
	offset: number;
	record: string;
}

interface OpResult {
	text: string;
	headerEnd: number;
	oldHeaderEnd: number;
	newName?: string;
	newNames?: string[];
	sidecar?: SidecarRecord;
}

/**
 * Sidecar records a document's designer placed that the file has not taken
 * yet, keyed by document URI: appended to the sidecar right before the
 * document saves, dropped when the document closes unsaved. Kept outside
 * the panel because the document can outlive it.
 */
interface PendingSidecar {
	file: string;
	base: number;
	records: string[];
	/** Each record's offset, as the header spells it in its reference. */
	offsets: number[];
	bytes: number;
}

const pendingSidecars = new Map<string, PendingSidecar>();

export function registerVb6FormDesigner(
	context: vscode.ExtensionContext,
	bridge: Pick<ProjectEngine, 'call'>,
): void {
	context.subscriptions.push(
		vscode.workspace.onWillSaveTextDocument((e) => {
			const key = e.document.uri.toString();
			const pending = pendingSidecars.get(key);
			if (!pending || pending.records.length === 0) { return; }
			const records = vb6PendingRecordsToWrite(pending.file, pending.records, pending.offsets, e.document.getText());
			if (records.length === 0) {
				pendingSidecars.delete(key);
				return;
			}
			e.waitUntil((async (): Promise<vscode.TextEdit[]> => {
				try {
					await bridge.call('vb6AppendSidecar', {
						path: e.document.uri.fsPath,
						file: pending.file,
						base: pending.base,
						records,
					});
					pendingSidecars.delete(key);
				} catch (err) {
					// The document still saves; the values stay pending for the
					// next save, and the message says what to do about them.
					void vscode.window.showErrorMessage(`XLIDE: ${errorMessage(err)}`);
				}
				return [];
			})());
		}),
		vscode.workspace.onDidCloseTextDocument((doc) => {
			pendingSidecars.delete(doc.uri.toString());
		}),
	);

	class Vb6FormDesignerProvider implements vscode.CustomTextEditorProvider {
		async resolveCustomTextEditor(
			document: vscode.TextDocument,
			panel: vscode.WebviewPanel,
		): Promise<void> {
			const modulePath = document.uri.fsPath;
			const key = document.uri.toString();
			// Asked again on every use: which project claims this file is only
			// known once the locator has scanned the workspace, and a designer
			// restored with the window opens before that scan finishes.
			const locate = (): ReturnType<typeof moduleLocationOfDocument> => moduleLocationOfDocument(document);
			void ensureVb6ProjectsLoaded();
			const resolveTarget = (): { projectPath: string; moduleName: string } | undefined => {
				const found = locate();
				return found ? { projectPath: found.projectPath, moduleName: found.moduleName } : undefined;
			};

			/** The form header slice last rendered, so code edits below the header skip reloading. */
			let lastRenderedHeader: string | null = null;
			/** The header text the pane placed last, which need not parse while it is being typed. */
			let paneHeader: string | null = null;

			const currentHeaderOf = (text: string): string | null => {
				const end = vb6HeaderEndOf(text, paneHeader ?? undefined);
				return end !== undefined ? text.slice(0, end) : null;
			};

			const pendingOf = (): PendingSidecar | undefined => pendingSidecars.get(key);

			/**
			 * Replaces the document's header - the span [0, end) - with
			 * `header` as one edit. The code below the header is never in
			 * the edit, so a text editor open on the same file keeps what it
			 * typed there meanwhile.
			 */
			const replaceHeader = async (end: number, header: string, suppress: boolean): Promise<boolean> => {
				const current = document.getText();
				if (current.slice(0, end) === header) { return false; }
				await host.applyDocumentEdit(
					new vscode.Range(document.positionAt(0), document.positionAt(end)),
					header,
					suppress ? header + current.slice(end) : null,
				);
				return true;
			};

			/** A record a gesture placed joins the document's pending sidecar. */
			const takePending = (sidecar: SidecarRecord): void => {
				const bytes = Buffer.from(sidecar.record, 'base64').length;
				const pending = pendingOf();
				if (!pending) {
					pendingSidecars.set(key, { file: sidecar.file, base: sidecar.base, records: [sidecar.record], offsets: [sidecar.offset], bytes });
					return;
				}
				pending.records.push(sidecar.record);
				pending.offsets.push(sidecar.offset);
				pending.bytes += bytes;
			};

			const applyGesture = async (message: GestureMessage): Promise<void> => {
				const { op, selectAfter } = frmDesignerOpOfGesture(message);
				try {
					const text = document.getText();
					const result = await bridge.call<OpResult>('vb6FormDesignerOp', {
						path: modulePath,
						text,
						op,
						pendingBytes: pendingOf()?.bytes ?? 0,
					});
					if (host.disposed) { return; }
					// The gesture rewrote the header of the text it was given. The
					// document may have moved on below that header meanwhile; only
					// the header span is replaced, and only while it is still the
					// header the gesture saw.
					if (!document.getText().startsWith(text.slice(0, result.oldHeaderEnd))) {
						await host.render();
						return;
					}
					if (result.sidecar) { takePending(result.sidecar); }
					await replaceHeader(result.oldHeaderEnd, result.text.slice(0, result.headerEnd), true);
					paneHeader = null;
					await host.render(selectAfter(result));
				} catch (err) {
					void vscode.window.showErrorMessage(`XLIDE: ${errorMessage(err)}`);
					await host.render();
				}
			};

			/**
			 * The pane's text is the header; the code below it stays. The
			 * text arrives with the browser's line endings and takes the
			 * document's, so a CRLF form never gets an LF header.
			 */
			const applyMarkupEdit = async (headerText: string): Promise<void> => {
				const text = document.getText();
				const eol = document.eol === vscode.EndOfLine.CRLF ? '\r\n' : '\n';
				let header = headerText.replace(/\r?\n/g, eol);
				if (!header.endsWith(eol)) { header += eol; }
				const end = vb6HeaderEndOf(text, paneHeader ?? undefined);
				if (end === undefined) {
					host.postMessage({
						type: 'markupError',
						message: uiT('ui.commands.vb6Designer.headerMissingForReplace'),
					});
					return;
				}
				paneHeader = header;
				const changed = await replaceHeader(end, header, false);
				if (!changed) {
					// Reverting to the canonical header already in the document leaves
					// replaceHeader a no-op; clear any stale error banner if this header
					// matches the last clean render, or re-render to keep errors honest.
					if (lastRenderedHeader !== null && header === lastRenderedHeader) {
						host.postMessage({ type: 'markupOk' });
					} else {
						await host.render();
						if (lastRenderedHeader !== null) {
							host.postMessage({ type: 'markupOk' });
						}
					}
				}
			};

			/**
			 * The VBE's double-click: the control's default event handler in
			 * the code below the header - navigate to it, or append the stub
			 * the VBE would write and land the cursor inside it. A control
			 * array's handler takes the element's Index. Runs on the queue,
			 * so its edit never crosses a gesture's.
			 */
			const openHandler = async (controlName: string, eventName: string): Promise<void> => {
				if (!eventName) {
					void vscode.window.showInformationMessage(
						controlName
							? uiT('ui.commands.vb6Designer.controlHasNoEvents', { control: controlName })
							: uiT('ui.commands.vb6Designer.unnamedControlHasNoEvents'),
					);
					return;
				}
				try {
					const owner = controlName === '' ? vb6FormHandlerPrefix(document.getText()) : controlName.replace(/\(\d+\)$/, '');
					const isArray = /\(\d+\)$/.test(controlName);
					await openOrCreateEventHandler(document, `${owner}_${eventName}`, isArray ? 'Index As Integer' : '');
				} catch (err) {
					void vscode.window.showErrorMessage(`XLIDE: ${errorMessage(err)}`);
				}
			};

			const host = createFormDesignerHost({
				document,
				panel,
				resolveLaunchTarget: resolveTarget,
				errorSubtitle: document.fileName,
				renderHtml: async (text, selected) => {
					const pending = pendingOf();
					const { html } = await bridge.call<{ html: string }>('readVb6FormPreview', {
						path: modulePath,
						text,
						selected,
						vbpPath: locate()?.projectPath,
						pending: pending ? { file: pending.file, base: pending.base, records: pending.records } : undefined,
					});
					return html;
				},
				onRendered: (text) => { lastRenderedHeader = currentHeaderOf(text); },
				onRenderError: () => { lastRenderedHeader = null; },
				onDocumentChange: async () => {
					const text = document.getText();
					if (text === host.lastRenderedText) {
						host.postMessage({ type: 'markupOk' });
						return;
					}
					const header = currentHeaderOf(text);
					if (header !== null && header === lastRenderedHeader) {
						host.postMessage({ type: 'markupOk' });
						return;
					}
					await host.render();
				},
				onMarkupEdit: applyMarkupEdit,
				onOpenHandler: openHandler,
				queueOpenHandler: true,
				onGesture: applyGesture,
			});

			host.enqueue(() => host.render());
		}
	}

	context.subscriptions.push(
		vscode.window.registerCustomEditorProvider(
			VB6_FORM_DESIGNER_VIEW_TYPE,
			new Vb6FormDesignerProvider(),
			FORM_DESIGNER_EDITOR_OPTIONS,
		),
	);
}
