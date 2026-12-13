// Where a VBA document lives, for every surface that needs the container
// and module behind an editor: a project module carries both in its
// `xlide-vba:` URI, and a VB6 module is a file on disk whose project the
// locator knows. One answer for both, so no provider has to ask twice.

import * as vscode from 'vscode';
import { XLIDE_SCHEME, decodeModuleUri, encodeModuleUri } from './xlideFileSystem';
import { linkedExportModuleOwnerOf } from './linkedExportFolderLocator';
import { vb6ModuleOwnerOf } from './vb6ProjectLocator';
import { blankDesignerHeader } from './vba/moduleSource';
import { moduleIdentityKey, projectIdentityKey } from './projectIdentity';

export interface ModuleLocation {
	/** The container: a project path, or a VB6 project's `.vbp`. */
	projectPath: string;
	moduleName: string;
	/** The module's kind, when the locator knows it (VB6 modules only). */
	moduleType?: string;
	/** True when the document IS the module's file rather than a virtual view of it. */
	native: boolean;
	/** True when the file is an exported module inside an Office project's configured exportFolder. */
	linkedExport?: boolean;
}

/**
 * The container and module a document belongs to, or undefined for a loose
 * file no project claims (which is analyzed as a module on its own).
 */
export function moduleLocationOfDocument(document: vscode.TextDocument): ModuleLocation | undefined {
	return moduleLocationOfUri(document.uri);
}

/** The same answer from a URI alone, for caches keyed by URI string. */
export function moduleLocationOfUri(uri: vscode.Uri): ModuleLocation | undefined {
	if (uri.scheme === XLIDE_SCHEME) {
		try {
			const decoded = decodeModuleUri(uri);
			return { projectPath: decoded.projectPath, moduleName: decoded.moduleName, native: false };
		} catch {
			return undefined;
		}
	}
	if (uri.scheme !== 'file') {
		return undefined;
	}
	const owner = vb6ModuleOwnerOf(uri.fsPath);
	if (owner) {
		return { projectPath: owner.vbpPath, moduleName: owner.moduleName, moduleType: owner.moduleType, native: true };
	}
	const linked = linkedExportModuleOwnerOf(uri.fsPath);
	if (!linked) {
		return undefined;
	}
	return {
		projectPath: linked.projectPath,
		moduleName: linked.moduleName,
		native: true,
		linkedExport: true,
	};
}

/**
 * The text the analyzer should see for a document. A project module's
 * virtual document is already the code; a file on disk may open with a
 * designer block (`VERSION 5.00` / `Begin VB.Form` ... `End`, or a class
 * preamble) that is not VBA, so it is blanked to whitespace - every offset
 * and line number stays the file's own, and nothing the block says reaches
 * the parser.
 */
export function analysisSourceForDocument(document: vscode.TextDocument): string {
	const text = document.getText();
	if (!document.uri || document.uri.scheme === XLIDE_SCHEME) {
		return text;
	}
	return blankDesignerHeader(text);
}

/**
 * The URI an editor opens for a module the project index knows: the file
 * itself when the module is one (a VB6 project), else the project module's
 * virtual document.
 */
export function moduleDocumentUri(
	projectPath: string,
	module: { moduleName: string; filePath?: string },
): vscode.Uri {
	return module.filePath ? vscode.Uri.file(module.filePath) : encodeModuleUri(projectPath, module.moduleName);
}

/**
 * The document addresses a tab shows: its own for a text or custom editor,
 * and both sides for a diff, since a module is just as open in the left half
 * of a comparison as in an editor of its own.
 */
export function tabUris(tab: vscode.Tab): vscode.Uri[] {
	const input = tab.input;
	if (input instanceof vscode.TabInputText || input instanceof vscode.TabInputCustom) {
		return [input.uri];
	}
	if (input instanceof vscode.TabInputTextDiff) {
		return [input.original, input.modified];
	}
	return [];
}

/**
 * The modules the closing tabs were the last view of, each once.
 *
 * `open` is every tab left after the change, so a module still shown in
 * another tab group - or in one side of a diff - is not in the answer: it is
 * still being edited, whatever just closed. A tab that shows no module at all
 * is skipped, which is most of them. A lazy open-tab provider is only read
 * when at least one closing tab belongs to a module.
 */
export function modulesWithNoTabLeft(
	closed: readonly vscode.Tab[],
	open: readonly vscode.Tab[] | (() => readonly vscode.Tab[]),
): ModuleLocation[] {
	const keyOf = (location: ModuleLocation): string =>
		`${projectIdentityKey(location.projectPath)}::${moduleIdentityKey(location.moduleName)}`;
	const candidates = new Map<string, ModuleLocation>();
	for (const uri of closed.flatMap(tabUris)) {
		const location = moduleLocationOfUri(uri);
		if (!location) { continue; }
		const key = keyOf(location);
		if (!candidates.has(key)) { candidates.set(key, location); }
	}
	// Code, markup and a designer have different URIs but keep the same
	// module open. Only scan remaining tabs if a module actually closed.
	if (candidates.size === 0) { return []; }
	const openTabs = typeof open === 'function' ? open() : open;
	for (const tab of openTabs) {
		for (const uri of tabUris(tab)) {
			const location = moduleLocationOfUri(uri);
			if (location) { candidates.delete(keyOf(location)); }
		}
		if (candidates.size === 0) { return []; }
	}
	return [...candidates.values()];
}
