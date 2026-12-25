import './uiI18nViewsCatalog';
import { disposeAll } from './util/disposables';
import { uiT } from './uiI18n';
import * as vscode from 'vscode';
import * as path from 'path';
import type { VbaCaretPosition, VbaCaretProcedureTracker } from './vbaCaretProcedure';
import { decodePowerQueryUri } from './powerQuery/pqFileSystem';

/**
 * One status bar item: shows "XLIDE: <project> | <module> | <procedure>" when
 * the focused editor is a xlide-vba:// document, or "<workbook> | <query>" when
 * editing an xlide-pq:// Power Query document. Click to refresh the XLIDE explorer.
 */
export class XlideStatusBar implements vscode.Disposable {
    private readonly _activeItem: vscode.StatusBarItem;
    private readonly _disposables: vscode.Disposable[] = [];

    constructor(private readonly _caret: VbaCaretProcedureTracker) {
        this._activeItem = vscode.window.createStatusBarItem(
            'xlide.activeSymbol',
            vscode.StatusBarAlignment.Left,
            100,
        );
        this._activeItem.name = uiT('ui.views.statusBar.name');
        this._activeItem.command = 'xlide.refreshExplorer';
        this._activeItem.tooltip = uiT('ui.views.statusBar.refreshSidebarTooltip');

        this._disposables.push(
            this._activeItem,
            _caret.onDidChange((position) => this._render(position)),
            vscode.window.onDidChangeActiveTextEditor(() => this._render(this._caret.current)),
        );

        this._render(_caret.current);
    }

    refresh(): void {
        this._render(this._caret.current);
    }

    private _render(position: VbaCaretPosition | undefined): void {
        this._activeItem.name = uiT('ui.views.statusBar.name');
        const activeUri = vscode.window.activeTextEditor?.document.uri;
        const pq = activeUri ? decodePowerQueryUri(activeUri) : undefined;
        if (pq) {
            this._activeItem.text = `$(database) ${path.basename(pq.projectPath)} | ${pq.queryName}`;
            this._activeItem.tooltip = uiT('ui.views.statusBar.clickToRefreshExplorerTooltip', { projectPath: pq.projectPath });
            this._activeItem.show();
            return;
        }
        // A VB6 module is a file the editor already names in its own tab; the
        // item speaks for the modules that have no file of their own.
        if (!position || position.native) {
            this._activeItem.hide();
            return;
        }
        this._activeItem.text = '$(file-code) '
            + `${path.basename(position.projectPath)} | ${position.moduleName} | ${position.label}`;
        this._activeItem.tooltip = uiT('ui.views.statusBar.clickToRefreshExplorerTooltip', { projectPath: position.projectPath });
        this._activeItem.show();
    }

    dispose(): void {
        disposeAll(this._disposables);
    }
}
