import * as vscode from 'vscode';
import { disposeAll } from './util/disposables';
import { moduleLocationOfDocument } from './vbaDocumentLocation';
import {
    vbaProcedureLabel,
    vbaProcedureRanges,
    vbaProcedureLineStructure,
    type VbaProcedureRange,
} from './vbaProcedureAtLine';

/** Where the caret is, in the terms the tree and the status bar both use. */
export interface VbaCaretPosition {
    projectPath: string;
    moduleName: string;
    /** The module IS a file (a VB6 project), rather than a virtual document. */
    native: boolean;
    /** Undefined in the declarations section, above the first procedure. */
    procedure: VbaProcedureRange | undefined;
    /** `Sub Post`, or `(Declarations)` - what both surfaces show. */
    label: string;
}

/**
 * Follows the caret from one VBA procedure to the next, so the status bar and
 * the explorer agree on where you are without each keeping its own answer.
 *
 * Fires only when the module or the procedure actually changes: the caret
 * moves on every keystroke and arrow key, and most of those moves stay inside
 * the procedure they started in.
 */
export class VbaCaretProcedureTracker implements vscode.Disposable {
    private readonly _emitter = new vscode.EventEmitter<VbaCaretPosition | undefined>();
    readonly onDidChange = this._emitter.event;
    private readonly _disposables: vscode.Disposable[] = [];
    private _current: VbaCaretPosition | undefined;
    /**
     * Procedure ranges for each document's current version. Tab switches reuse
     * them; an edit rescans only that document. Weak keys do not keep closed
     * documents alive, and a reopened document starts with a fresh entry.
     */
    private readonly _ranges = new WeakMap<vscode.TextDocument, { version: number; ranges: VbaProcedureRange[]; lineStructures: string[]; headerLines: number[] }>();

    constructor() {
        this._disposables.push(
            this._emitter,
            vscode.workspace.onDidChangeTextDocument((event) => {
                const ownershipChanged = this._acceptNonStructuralEdit(event);
                // Edits applied by a command need not move the caret. Update
                // structural changes now; ordinary typing keeps its cached ranges.
                if (event.contentChanges.length > 0 && event.document === vscode.window.activeTextEditor?.document
                    && (ownershipChanged || this._ranges.get(event.document)?.version !== event.document.version)) {
                    this._update();
                }
            }),
            vscode.window.onDidChangeActiveTextEditor(() => this._update()),
            vscode.window.onDidChangeTextEditorSelection((e) => {
                if (e.textEditor === vscode.window.activeTextEditor) {
                    this._update();
                }
            }),
        );
        this._update();
    }

    /** Where the caret is now, for a surface that has just been created. */
    get current(): VbaCaretPosition | undefined {
        return this._current;
    }

    private _update(): void {
        const next = this._read();
        const changed = !samePosition(this._current, next);
        this._current = next;
        if (!changed) { return; }
        this._emitter.fire(next);
    }

    private _read(): VbaCaretPosition | undefined {
        const editor = vscode.window.activeTextEditor;
        if (!editor) {
            return undefined;
        }
        const location = moduleLocationOfDocument(editor.document);
        if (!location) {
            return undefined;
        }
        const document = editor.document;
        let cached = this._ranges.get(document);
        if (cached?.version !== document.version) {
            const source = document.getText();
            const lineStructures = source.split(/\r\n|\r|\n/).map(vbaProcedureLineStructure);
            cached = {
                version: document.version,
                ranges: vbaProcedureRanges(source),
                lineStructures,
                headerLines: lineStructures.flatMap((structure, line) => structure.startsWith('[') ? [line] : []),
            };
            this._ranges.set(document, cached);
        }
        const procedure = orderedProcedureAtLine(cached.ranges, editor.selection.active.line);
        return {
            projectPath: location.projectPath,
            moduleName: location.moduleName,
            native: location.native,
            procedure,
            label: vbaProcedureLabel(procedure),
        };
    }

    /** Reuse ranges when an edit cannot change headers or their leading lines. */
    private _acceptNonStructuralEdit(event: vscode.TextDocumentChangeEvent): boolean {
        if (event.contentChanges.length === 0) { return false; }
        const document = event.document;
        const cached = this._ranges.get(document);
        if (!cached || cached.version !== document.version - 1) { return false; }

        // Fast path for a single plain newline insertion (Enter key) inside a
        // procedure body: avoids re-copying and re-scanning the entire module.
        if (event.contentChanges.length === 1 && cached.lineStructures.length + 1 === document.lineCount) {
            const change = event.contentChanges[0];
            const line = change.range.start.line;
            if (line === change.range.end.line && /^\r?\n[ \t]*$/.test(change.text)) {
                const previous = cached.lineStructures[line];
                const top = vbaProcedureLineStructure(document.lineAt(line).text);
                const bottom = vbaProcedureLineStructure(document.lineAt(line + 1).text);
                if (!previous?.startsWith('[') && !top.startsWith('[') && !bottom.startsWith('[')) {
                    cached.lineStructures[line] = top;
                    cached.lineStructures.splice(line + 1, 0, bottom);
                    for (let i = 0; i < cached.headerLines.length; i++) {
                        if (cached.headerLines[i] > line) {
                            cached.headerLines[i] += 1;
                        }
                    }
                    for (let i = 0; i < cached.ranges.length; i++) {
                        const r = cached.ranges[i];
                        if (r.firstLine > line) {
                            cached.ranges[i] = { ...r, firstLine: r.firstLine + 1, lastLine: r.lastLine + 1 };
                        } else if (r.lastLine >= line) {
                            cached.ranges[i] = { ...r, lastLine: r.lastLine + 1 };
                        }
                    }
                    let ownershipChanged = false;
                    const nextHeaderIdx = cached.headerLines.findIndex(header => header > line);
                    if (nextHeaderIdx >= 0) {
                        const floor = nextHeaderIdx === 0 ? 0 : cached.headerLines[nextHeaderIdx - 1] + 1;
                        let first = cached.headerLines[nextHeaderIdx];
                        while (first > floor && cached.lineStructures[first - 1] === 'leadIn') { first--; }
                        if (cached.ranges[nextHeaderIdx].firstLine !== first) {
                            cached.ranges[nextHeaderIdx] = { ...cached.ranges[nextHeaderIdx], firstLine: first };
                            if (nextHeaderIdx > 0) {
                                cached.ranges[nextHeaderIdx - 1] = { ...cached.ranges[nextHeaderIdx - 1], lastLine: first - 1 };
                            }
                            ownershipChanged = true;
                        }
                    }
                    cached.version = document.version;
                    return ownershipChanged;
                }
            }
        }

        if (cached.lineStructures.length !== document.lineCount) { return false; }
        const changes = new Map<number, string>();
        for (const change of event.contentChanges) {
            const line = change.range.start.line;
            if (line !== change.range.end.line || /[\r\n]/.test(change.text)) { return false; }
            const next = vbaProcedureLineStructure(document.lineAt(line).text);
            const previous = cached.lineStructures[line];
            // Header creation/removal/renaming still uses the full scanner.
            if (previous !== next && (previous?.startsWith('[') || next.startsWith('['))) { return false; }
            changes.set(line, next);
        }
        const affected = new Set<number>();
        for (const [line, next] of changes) {
            if (cached.lineStructures[line] !== next) {
                const index = cached.headerLines.findIndex(header => header > line);
                if (index >= 0) { affected.add(index); }
                cached.lineStructures[line] = next;
            }
        }
        let ownershipChanged = false;
        for (const index of affected) {
            const floor = index === 0 ? 0 : cached.headerLines[index - 1] + 1;
            let first = cached.headerLines[index];
            while (first > floor && cached.lineStructures[first - 1] === 'leadIn') { first--; }
            if (cached.ranges[index].firstLine !== first) {
                cached.ranges[index] = { ...cached.ranges[index], firstLine: first };
                if (index > 0) { cached.ranges[index - 1] = { ...cached.ranges[index - 1], lastLine: first - 1 }; }
                ownershipChanged = true;
            }
        }
        cached.version = document.version;
        return ownershipChanged;
    }

    dispose(): void {
        disposeAll(this._disposables);
    }
}

function samePosition(left: VbaCaretPosition | undefined, right: VbaCaretPosition | undefined): boolean {
    if (!left || !right) {
        return left === right;
    }
    return left.projectPath === right.projectPath
        && left.moduleName === right.moduleName
        && left.label === right.label;
}

/** Tracker-owned scanner ranges are ordered and disjoint; callers supplying
 * arbitrary ranges to vbaProcedureAtLine retain its existing first-match semantics.
 */
function orderedProcedureAtLine(ranges: readonly VbaProcedureRange[], line: number): VbaProcedureRange | undefined {
    const initial = ranges[0];
    if (!initial || line <= initial.lastLine) {
        return initial && line >= initial.firstLine ? initial : undefined;
    }
    let first = 1, end = ranges.length;
    while (first < end) {
        const middle = first + Math.floor((end - first) / 2);
        if (ranges[middle].firstLine <= line) {
            first = middle + 1;
        } else {
            end = middle;
        }
    }
    const range = ranges[first - 1];
    return range && line <= range.lastLine ? range : undefined;
}
