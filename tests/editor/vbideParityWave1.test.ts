import * as fs from 'node:fs';
import * as os from 'node:os';
import * as path from 'node:path';
import * as vm from 'node:vm';
import { afterEach, describe, expect, it, vi } from 'vitest';
import * as vscode from 'vscode';

const {
    changeDocEmitter,
    saveDocEmitter,
    willSaveDocEmitter,
    closeDocEmitter,
    registeredProviders,
    applyEditImpl,
} = vi.hoisted(() => {
    type Listener<T> = (e: T) => void;
    const makeEmitter = <T>() => {
        const listeners = new Set<Listener<T>>();
        return {
            event: (fn: Listener<T>) => {
                listeners.add(fn);
                return { dispose: () => listeners.delete(fn) };
            },
            fire: (value: T) => {
                for (const fn of [...listeners]) {
                    fn(value);
                }
            },
            clear: () => listeners.clear(),
        };
    };
    return {
        changeDocEmitter: makeEmitter<{ document: unknown; contentChanges: unknown[] }>(),
        saveDocEmitter: makeEmitter<unknown>(),
        willSaveDocEmitter: makeEmitter<unknown>(),
        closeDocEmitter: makeEmitter<unknown>(),
        registeredProviders: new Map<string, vscode.CustomTextEditorProvider>(),
        applyEditImpl: {
            fn: async (_edit: unknown): Promise<boolean> => true,
        },
    };
});

vi.mock('vscode', async () => {
    const base = (await import('../helpers/vscodeMock')).vscodeMock();
    class WorkspaceEdit {
        readonly replacements: Array<{ uri: unknown; range: vscode.Range; text: string }> = [];
        replace(uri: unknown, range: vscode.Range, text: string): void {
            this.replacements.push({ uri, range, text });
        }
    }
    return {
        ...base,
        EndOfLine: { LF: 1, CRLF: 2 },
        WorkspaceEdit,
        window: {
            ...(base.window as Record<string, unknown>),
            registerCustomEditorProvider: vi.fn((viewType: string, provider: vscode.CustomTextEditorProvider) => {
                registeredProviders.set(viewType, provider);
                return { dispose: () => registeredProviders.delete(viewType) };
            }),
        },
        workspace: {
            ...(base.workspace as Record<string, unknown>),
            onDidChangeTextDocument: changeDocEmitter.event,
            onDidSaveTextDocument: saveDocEmitter.event,
            onWillSaveTextDocument: willSaveDocEmitter.event,
            onDidCloseTextDocument: closeDocEmitter.event,
            applyEdit: vi.fn((edit: unknown) => applyEditImpl.fn(edit)),
            save: vi.fn(async () => undefined),
        },
    };
});

import {
    detectSmartBlockOpener,
    isSmartBlockClosedAhead,
    openSmartBlockClosersBefore,
    smartBlockInsertion,
} from '../../src/vbaSmartEnter';
import { registerFormPreview } from '../../src/vbaFormPreview';
import { registerVb6FormDesigner, VB6_FORM_DESIGNER_VIEW_TYPE } from '../../src/vb6FormDesigner';
import { encodeFormMarkupUri } from '../../src/xlideFileSystem';
import { buildProjectReferenceMap, formatProjectReferenceMap } from '../../src/projectReferenceMap';
import type { ProjectEngine } from '../../src/projectEngine';

const REPO_ROOT = path.resolve(__dirname, '../..');
const tempDirs: string[] = [];

function makeTempDir(prefix: string): string {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), prefix));
    tempDirs.push(dir);
    return dir;
}

afterEach(() => {
    vi.restoreAllMocks();
    vi.useRealTimers();
    registeredProviders.clear();
    changeDocEmitter.clear();
    saveDocEmitter.clear();
    willSaveDocEmitter.clear();
    closeDocEmitter.clear();
    applyEditImpl.fn = async () => true;
    for (const dir of tempDirs.splice(0, tempDirs.length)) {
        fs.rmSync(dir, { recursive: true, force: true });
    }
});

// ---------------------------------------------------------------------------
// 1. Smart Enter #EndIf closer parity
// ---------------------------------------------------------------------------

describe('Smart Enter #EndIf closer parity', () => {
    it('treats #EndIf and # EndIf as closing #If blocks in isSmartBlockClosedAhead', () => {
        const opener = detectSmartBlockOpener('#If Win64 Then');
        expect(opener).toEqual({ endKeyword: '#End If' });

        for (const closer of ['#End If', '#EndIf', '# End If', '# EndIf', '#endif', '#  End  If']) {
            expect(
                isSmartBlockClosedAhead(['#If Win64 Then', '    x = 1', closer], 0, opener!),
                `closer: ${closer}`,
            ).toBe(true);
        }

        expect(isSmartBlockClosedAhead(['#If Win64 Then', '    x = 1', 'End If'], 0, opener!)).toBe(false);
        expect(isSmartBlockClosedAhead(['#If Win64 Then', '    x = 1', '#EndIfExtra'], 0, opener!)).toBe(false);
    });

    it('balances nested #If blocks with #EndIf closers', () => {
        const opener = { endKeyword: '#End If' };
        expect(
            isSmartBlockClosedAhead(['#If A Then', '#If B Then', '    x = 1', '#EndIf'], 0, opener),
        ).toBe(false);
        expect(
            isSmartBlockClosedAhead(['#If A Then', '#If B Then', '    x = 1', '#EndIf', '#End If'], 0, opener),
        ).toBe(true);
    });

    it('closes #If in openSmartBlockClosersBefore when #EndIf is present', () => {
        const closed = 'Sub T()\n    #If Win64 Then\n        x = 1\n    #EndIf\n    \n';
        expect(openSmartBlockClosersBefore(closed, closed.length)).toEqual(['End Sub']);

        const open = 'Sub T()\n    #If Win64 Then\n        x = 1\n    \n';
        expect(openSmartBlockClosersBefore(open, open.length)).toEqual(['End Sub', '#End If']);
    });

    it('keeps comfy smartBlockInsertion layout intact for #If blocks', () => {
        const opener = detectSmartBlockOpener('    #If VBA7 Then')!;
        expect(smartBlockInsertion('    #If VBA7 Then', '    ', opener, { eol: '\n' })).toEqual({
            bodyText: '    \t',
            bodyLineOffset: 1,
            replacementText: '\n    \t\n\n    #End If',
        });
    });
});

// ---------------------------------------------------------------------------
// 2. Form Designer sync fixes (#543)
// ---------------------------------------------------------------------------

interface FakeTextDocument {
    uri: vscode.Uri;
    fileName: string;
    isDirty: boolean;
    eol: number;
    text: string;
    getText: () => string;
    positionAt: (offset: number) => vscode.Position;
    offsetAt: (pos: vscode.Position) => number;
}

function createFakeDocument(uri: vscode.Uri, initialText: string, eol: number = 1): FakeTextDocument {
    const doc: FakeTextDocument = {
        uri,
        fileName: uri.fsPath ?? uri.path,
        isDirty: false,
        eol,
        text: initialText,
        getText: () => doc.text,
        positionAt: (offset: number) => {
            const clamped = Math.max(0, Math.min(offset, doc.text.length));
            const lines = doc.text.slice(0, clamped).split('\n');
            return new vscode.Position(lines.length - 1, lines[lines.length - 1].length);
        },
        offsetAt: (pos: vscode.Position) => {
            const lines = doc.text.split('\n');
            let off = 0;
            for (let i = 0; i < Math.min(pos.line, lines.length); i++) {
                off += lines[i].length + 1;
            }
            return Math.min(doc.text.length, off + pos.character);
        },
    };
    return doc;
}

function createFakePanel() {
    const receiveListeners: Array<(msg: unknown) => void> = [];
    const disposeListeners: Array<() => void> = [];
    const posted: unknown[] = [];
    const panel = {
        active: true,
        webview: {
            options: {} as Record<string, unknown>,
            html: '',
            postMessage: vi.fn(async (msg: unknown) => {
                posted.push(msg);
                return true;
            }),
            onDidReceiveMessage: (fn: (msg: unknown) => void) => {
                receiveListeners.push(fn);
                return { dispose: () => undefined };
            },
        },
        onDidChangeViewState: () => ({ dispose: () => undefined }),
        onDidDispose: (fn: () => void) => {
            disposeListeners.push(fn);
            return { dispose: () => undefined };
        },
        emitMessage: (msg: unknown) => {
            for (const fn of [...receiveListeners]) {
                fn(msg);
            }
        },
        dispose: () => {
            for (const fn of [...disposeListeners]) {
                fn();
            }
        },
        posted,
    };
    return panel;
}

async function flushMicrotasks(turns = 12): Promise<void> {
    for (let i = 0; i < turns; i++) {
        await Promise.resolve();
    }
}

const realSetTimeout = globalThis.setTimeout.bind(globalThis);

async function waitForCondition(predicate: () => boolean, maxTicks = 200): Promise<void> {
    for (let i = 0; i < maxTicks; i++) {
        if (predicate()) {
            return;
        }
        await new Promise<void>((resolve) => realSetTimeout(resolve, 5));
    }
}

describe('Form Designer markup revert sync fixes (#543)', () => {
    it('MSForms designer clears markupError and re-applies scratch when reverting dirty or equal markup', async () => {
        vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout'] });
        const root = makeTempDir('xlide-msforms-revert-');
        const projectPath = path.join(root, 'Book.xlsm');
        const storageDir = path.join(root, 'storage');
        fs.writeFileSync(projectPath, 'baseline-bytes');

        const canonicalMarkup = '<Form Name="UserForm1" Width="240" Height="180">\r\n    <CommandButton Name="cmdOk" />\r\n</Form>\r\n';
        const brokenMarkup = '<Form Name="UserForm1">\r\n    <CommandButton Name="cmdOk"\r\n';

        const applyCalls: string[] = [];
        const renderCalls: string[] = [];
        const bridge = {
            call: vi.fn(async (method: string, params: Record<string, unknown>) => {
                if (method === 'shareProjectAccess') {
                    return { ok: true };
                }
                if (method === 'applyFormMarkup') {
                    const markup = String(params.markup ?? '');
                    applyCalls.push(markup);
                    if (markup === brokenMarkup) {
                        throw new Error('Malformed XML markup');
                    }
                    return { ok: true, applied: [] };
                }
                if (method === 'readFormPreview') {
                    renderCalls.push(String(params.markup ?? ''));
                    return { html: '<html><body>rendered</body></html>' };
                }
                return {};
            }),
        } as unknown as ProjectEngine;

        const context = {
            globalStorageUri: vscode.Uri.file(storageDir),
            subscriptions: [] as vscode.Disposable[],
        } as unknown as vscode.ExtensionContext;

        registerFormPreview(context, bridge);
        const provider = registeredProviders.get('xlideFormDesigner');
        expect(provider).toBeDefined();

        const formUri = encodeFormMarkupUri(projectPath, 'UserForm1');
        const doc = createFakeDocument(formUri, canonicalMarkup, 2);
        const panel = createFakePanel();

        applyEditImpl.fn = async (edit: unknown) => {
            const we = edit as { replacements: Array<{ range: vscode.Range; text: string }> };
            for (const rep of we.replacements) {
                const start = doc.offsetAt(rep.range.start);
                const end = doc.offsetAt(rep.range.end);
                doc.text = doc.text.slice(0, start) + rep.text + doc.text.slice(end);
                doc.isDirty = true;
            }
            changeDocEmitter.fire({ document: doc, contentChanges: [{}] });
            return true;
        };

        await provider!.resolveCustomTextEditor(
            doc as unknown as vscode.TextDocument,
            panel as unknown as vscode.WebviewPanel,
            {} as vscode.CancellationToken,
        );
        await waitForCondition(() => renderCalls.length === 1);
        expect(renderCalls).toHaveLength(1);
        expect(panel.posted).toContainEqual({ type: 'markupOk' });
        panel.posted.length = 0;

        // 1. Send broken markup: document changes, applyFormMarkup fails, markupError posted.
        panel.emitMessage({ type: 'markupEdit', text: brokenMarkup });
        await waitForCondition(() => doc.text === brokenMarkup);
        await vi.advanceTimersByTimeAsync(300);
        await waitForCondition(() => panel.posted.length > 0);

        expect(doc.text).toBe(brokenMarkup);
        expect(panel.posted).toContainEqual({ type: 'markupError', message: 'Malformed XML markup' });
        panel.posted.length = 0;

        // 2. Revert back to canonicalMarkup: appliedText was null after copyScratch + failure,
        // so syncScratchToText re-applies canonicalMarkup cleanly and posts markupOk without flicker.
        panel.emitMessage({ type: 'markupEdit', text: canonicalMarkup });
        await waitForCondition(() => doc.text === canonicalMarkup);
        await vi.advanceTimersByTimeAsync(300);
        await waitForCondition(() => panel.posted.length > 0);

        expect(doc.text).toBe(canonicalMarkup);
        expect(applyCalls[applyCalls.length - 1]).toBe(canonicalMarkup);
        expect(panel.posted).toContainEqual({ type: 'markupOk' });
        expect(renderCalls).toHaveLength(1);
        panel.posted.length = 0;

        // 3. Re-sending markup equal to document.getText() (no-op document edit) still invokes
        // syncAndRender and posts markupOk so any stale banner clears cleanly.
        panel.emitMessage({ type: 'markupEdit', text: canonicalMarkup });
        await waitForCondition(() => panel.posted.length > 0);
        expect(panel.posted).toContainEqual({ type: 'markupOk' });

        panel.dispose();
    });

    it('VB6 designer clears markupError when reverting header back to canonical header', async () => {
        vi.useFakeTimers();
        const root = makeTempDir('xlide-vb6-revert-');
        const frmPath = path.join(root, 'Form1.frm');

        const canonicalHeader = [
            'VERSION 5.00',
            'Begin VB.Form Form1 ',
            '   Caption         =   "Form1"',
            '   ClientHeight    =   3195',
            '   ClientWidth     =   4680',
            '   Begin VB.CommandButton cmdOk ',
            '      Caption         =   "OK"',
            '      Height          =   495',
            '      Left            =   120',
            '      Top             =   240',
            '      Width           =   1215',
            '   End',
            'End',
            '',
        ].join('\r\n');
        const codeBody = 'Attribute VB_Name = "Form1"\r\nOption Explicit\r\n';
        const brokenHeader = [
            'VERSION 5.00',
            'Begin VB.Form Form1 ',
            '   BadLineWithoutEquals',
            'End',
            '',
        ].join('\r\n');

        let renderCount = 0;
        const bridge = {
            call: vi.fn(async (method: string, params: Record<string, unknown>) => {
                if (method === 'readVb6FormPreview') {
                    const text = String(params.text ?? '');
                    if (text.includes('BadLineWithoutEquals')) {
                        throw new Error('Line 3: not a designer header line');
                    }
                    renderCount += 1;
                    return { html: `<html><body>vb6-render-${renderCount}</body></html>` };
                }
                return {};
            }),
        } as unknown as ProjectEngine;

        const context = {
            subscriptions: [] as vscode.Disposable[],
        } as unknown as vscode.ExtensionContext;

        registerVb6FormDesigner(context, bridge);
        const provider = registeredProviders.get(VB6_FORM_DESIGNER_VIEW_TYPE);
        expect(provider).toBeDefined();

        const doc = createFakeDocument(vscode.Uri.file(frmPath), canonicalHeader + codeBody, 2);
        const panel = createFakePanel();

        applyEditImpl.fn = async (edit: unknown) => {
            const we = edit as { replacements: Array<{ range: vscode.Range; text: string }> };
            for (const rep of we.replacements) {
                const start = doc.offsetAt(rep.range.start);
                const end = doc.offsetAt(rep.range.end);
                doc.text = doc.text.slice(0, start) + rep.text + doc.text.slice(end);
                doc.isDirty = true;
            }
            changeDocEmitter.fire({ document: doc, contentChanges: [{}] });
            return true;
        };

        await provider!.resolveCustomTextEditor(
            doc as unknown as vscode.TextDocument,
            panel as unknown as vscode.WebviewPanel,
            {} as vscode.CancellationToken,
        );
        await flushMicrotasks(20);
        expect(renderCount).toBe(1);
        panel.posted.length = 0;

        // 1. No-op revert matching canonical header already in document posts markupOk without re-rendering.
        panel.emitMessage({ type: 'markupEdit', text: canonicalHeader.replace(/\r\n/g, '\n') });
        await flushMicrotasks(20);
        expect(panel.posted).toContainEqual({ type: 'markupOk' });
        expect(renderCount).toBe(1);
        panel.posted.length = 0;

        // 2. Broken header posts markupError, then reverting back to canonicalHeader re-renders cleanly.
        panel.emitMessage({ type: 'markupEdit', text: brokenHeader });
        await flushMicrotasks(20);
        await vi.advanceTimersByTimeAsync(300);
        await flushMicrotasks(20);
        expect(panel.posted).toContainEqual({
            type: 'markupError',
            message: 'Line 3: not a designer header line',
        });
        panel.posted.length = 0;

        panel.emitMessage({ type: 'markupEdit', text: canonicalHeader });
        await flushMicrotasks(20);
        await vi.advanceTimersByTimeAsync(300);
        await flushMicrotasks(20);
        expect(doc.text).toBe(canonicalHeader + codeBody);
        expect(renderCount).toBe(2);
        expect(panel.webview.html).toContain('vb6-render-2');

        panel.dispose();
    });
});

// ---------------------------------------------------------------------------
// 2b. Webview formDesigner.js caret-to-canvas selection sync (#543)
// ---------------------------------------------------------------------------

interface FakeClassList {
    add: (...names: string[]) => void;
    remove: (...names: string[]) => void;
    toggle: (name: string, force?: boolean) => boolean;
    contains: (name: string) => boolean;
}

class FakeElement {
    id = '';
    tagName: string;
    classes = new Set<string>();
    dataset: Record<string, string> = {};
    style: Record<string, string> & { setProperty: (k: string, v: string) => void } = Object.assign(
        {} as Record<string, string>,
        {
            setProperty(this: Record<string, string>, k: string, v: string): void {
                this[k] = v;
            },
        },
    );
    children: FakeElement[] = [];
    parentElement: FakeElement | null = null;
    textContent = '';
    innerHTML = '';
    value = '';
    checked = false;
    disabled = false;
    hidden = false;
    title = '';
    type = '';
    step = '';
    min = '';
    selectionStart = 0;
    selectionEnd = 0;
    scrollLeft = 0;
    scrollTop = 0;
    offsetHeight = 24;
    options: Array<{ value: string; textContent: string }> = [];
    private listeners = new Map<string, Set<(e: unknown) => void>>();
    private ownerDoc: FakeDocument;

    constructor(tagName: string, ownerDoc: FakeDocument) {
        this.tagName = tagName.toUpperCase();
        this.ownerDoc = ownerDoc;
    }

    get className(): string {
        return [...this.classes].join(' ');
    }

    set className(val: string) {
        this.classes = new Set(val.split(/\s+/).filter(Boolean));
    }

    get classList(): FakeClassList {
        return {
            add: (...names: string[]) => names.forEach((n) => this.classes.add(n)),
            remove: (...names: string[]) => names.forEach((n) => this.classes.delete(n)),
            toggle: (name: string, force?: boolean) => {
                const next = force !== undefined ? force : !this.classes.has(name);
                if (next) {
                    this.classes.add(name);
                } else {
                    this.classes.delete(name);
                }
                return next;
            },
            contains: (name: string) => this.classes.has(name),
        };
    }

    appendChild(child: FakeElement): FakeElement {
        if (child.parentElement) {
            child.remove();
        }
        child.parentElement = this;
        this.children.push(child);
        return child;
    }

    append(...nodes: Array<FakeElement | { nodeType: number; text: string }>): void {
        for (const node of nodes) {
            if (node instanceof FakeElement) {
                this.appendChild(node);
            }
        }
    }

    remove(): void {
        if (!this.parentElement) {
            return;
        }
        const idx = this.parentElement.children.indexOf(this);
        if (idx >= 0) {
            this.parentElement.children.splice(idx, 1);
        }
        this.parentElement = null;
    }

    getAttribute(attr: string): string | null {
        if (attr === 'data-name') {
            return this.dataset.name ?? null;
        }
        if (attr === 'data-surface') {
            return this.dataset.surface ?? null;
        }
        if (attr === 'style') {
            return '';
        }
        return null;
    }

    hasAttribute(attr: string): boolean {
        return this.getAttribute(attr) !== null;
    }

    getBoundingClientRect() {
        return { left: 0, top: 0, right: 100, bottom: 24, width: 100, height: 24 };
    }

    focus(): void {
        this.ownerDoc.activeElement = this;
    }

    blur(): void {
        if (this.ownerDoc.activeElement === this) {
            this.ownerDoc.activeElement = this.ownerDoc.body;
        }
    }

    setSelectionRange(start: number, end: number): void {
        this.selectionStart = start;
        this.selectionEnd = end;
    }

    addEventListener(type: string, fn: (e: unknown) => void): void {
        if (!this.listeners.has(type)) {
            this.listeners.set(type, new Set());
        }
        this.listeners.get(type)!.add(fn);
    }

    removeEventListener(type: string, fn: (e: unknown) => void): void {
        this.listeners.get(type)?.delete(fn);
    }

    dispatchEvent(ev: { type: string; [key: string]: unknown }): void {
        const event = { target: this, preventDefault: () => undefined, ...ev };
        for (const fn of [...(this.listeners.get(ev.type) ?? [])]) {
            fn(event);
        }
    }

    matches(selector: string): boolean {
        const trimmed = selector.trim();
        if (trimmed === '.page[hidden]') {
            return this.classes.has('page') && this.hidden;
        }
        if (trimmed === '.ctl[data-name]') {
            return this.classes.has('ctl') && this.dataset.name !== undefined;
        }
        if (trimmed === '.ctl.selected') {
            return this.classes.has('ctl') && this.classes.has('selected');
        }
        if (trimmed === '.ctl') {
            return this.classes.has('ctl');
        }
        if (trimmed === '.multipage') {
            return this.classes.has('multipage');
        }
        if (trimmed === '[data-surface]') {
            return this.dataset.surface !== undefined;
        }
        if (trimmed === '[hidden]') {
            return this.hidden;
        }
        if (trimmed.startsWith('.')) {
            return trimmed
                .slice(1)
                .split('.')
                .every((c) => this.classes.has(c));
        }
        return false;
    }

    closest(selector: string): FakeElement | null {
        if (this.matches(selector)) {
            return this;
        }
        let cur = this.parentElement;
        while (cur) {
            if (cur.matches(selector)) {
                return cur;
            }
            cur = cur.parentElement;
        }
        return null;
    }

    querySelectorAll(selector: string): FakeElement[] {
        const trimmed = selector.trim();
        if (trimmed === ':scope > .tabs > .tab') {
            const tabs = this.children.find((c) => c.classes.has('tabs'));
            return tabs ? tabs.children.filter((c) => c.classes.has('tab')) : [];
        }
        if (trimmed === ':scope > .pagearea > .page') {
            const area = this.children.find((c) => c.classes.has('pagearea'));
            return area ? area.children.filter((c) => c.classes.has('page')) : [];
        }
        if (trimmed.startsWith(':scope > ')) {
            const childSel = trimmed.slice(':scope > '.length);
            return this.children.filter((c) => c.matches(childSel));
        }
        const results: FakeElement[] = [];
        const walk = (node: FakeElement): void => {
            for (const child of node.children) {
                if (selector.split(',').some((part) => child.matches(part))) {
                    results.push(child);
                }
                walk(child);
            }
        };
        walk(this);
        return results;
    }

    querySelector(selector: string): FakeElement | null {
        return this.querySelectorAll(selector)[0] ?? null;
    }
}

class FakeDocument {
    body: FakeElement;
    documentElement: FakeElement;
    activeElement: FakeElement | null = null;
    private byId = new Map<string, FakeElement>();
    private listeners = new Map<string, Set<(e: unknown) => void>>();
    fonts = { check: () => true };

    constructor() {
        this.documentElement = new FakeElement('html', this);
        this.body = new FakeElement('body', this);
        this.documentElement.appendChild(this.body);
        this.activeElement = this.body;
    }

    registerId(id: string, el: FakeElement): FakeElement {
        el.id = id;
        this.byId.set(id, el);
        return el;
    }

    createElement(tag: string): FakeElement {
        return new FakeElement(tag, this);
    }

    createTextNode(text: string) {
        return { nodeType: 3, text };
    }

    getElementById(id: string): FakeElement | null {
        return this.byId.get(id) ?? null;
    }

    querySelectorAll(selector: string): FakeElement[] {
        return this.body.querySelectorAll(selector);
    }

    querySelector(selector: string): FakeElement | null {
        return this.body.querySelector(selector);
    }

    addEventListener(type: string, fn: (e: unknown) => void): void {
        if (!this.listeners.has(type)) {
            this.listeners.set(type, new Set());
        }
        this.listeners.get(type)!.add(fn);
    }

    removeEventListener(type: string, fn: (e: unknown) => void): void {
        this.listeners.get(type)?.delete(fn);
    }

    dispatchEvent(ev: { type: string; [key: string]: unknown }): void {
        for (const fn of [...(this.listeners.get(ev.type) ?? [])]) {
            fn(ev);
        }
    }
}

interface DesignerHarness {
    doc: FakeDocument;
    markupText: FakeElement;
    markupError: FakeElement;
    dialog: FakeElement;
    controls: Map<string, FakeElement>;
    pages: Map<string, { tab: FakeElement; page: FakeElement }>;
    sendHostMessage: (data: unknown) => void;
    posted: unknown[];
}

function mountFormDesignerScript(opts: {
    markup: string;
    controlNames: string[];
    multiPage?: { name: string; pages: Array<{ id: string; surface: string; hidden: boolean; controls: string[] }> };
    initialState?: Record<string, unknown>;
    selectedControl?: string;
}): DesignerHarness {
    const doc = new FakeDocument();
    const bootstrapEl = doc.registerId('xlide-designer-bootstrap', doc.createElement('script'));
    const props: Record<string, { kind: string; rows: Array<{ prop: string; value: string }> }> = {
        '': { kind: 'Form', rows: [{ prop: 'Name', value: 'EntryForm' }] },
    };
    for (const name of opts.controlNames) {
        props[name] = { kind: 'CommandButton', rows: [{ prop: 'Name', value: name }] };
    }
    if (opts.multiPage) {
        props[opts.multiPage.name] = { kind: 'MultiPage', rows: [{ prop: 'Name', value: opts.multiPage.name }] };
        for (const p of opts.multiPage.pages) {
            for (const c of p.controls) {
                props[c] = { kind: 'CheckBox', rows: [{ prop: 'Name', value: c }] };
            }
        }
    }
    bootstrapEl.textContent = JSON.stringify({
        designerI18n: {},
        identity: { wb: 'Book.xlsm', mod: 'EntryForm' },
        props,
        formName: 'EntryForm',
        bools: [],
        enums: {},
        editors: {},
        systemColors: { ButtonFace: '#f0f0f0' },
        defaultEvents: {},
        formZoom: 100,
    });

    const work = doc.createElement('div');
    work.className = 'work';
    doc.body.appendChild(work);

    const toolbar = doc.registerId('toolbar', doc.createElement('div'));
    toolbar.className = 'toolbar';
    work.appendChild(toolbar);

    const snapGrid = doc.registerId('snapGrid', doc.createElement('input'));
    snapGrid.checked = true;
    doc.registerId('snapNeighbors', doc.createElement('input'));
    const zoomPick = doc.registerId('zoomPick', doc.createElement('select'));
    zoomPick.value = '1';
    zoomPick.options = [{ value: '1', textContent: '100%' }];
    doc.registerId('zoomShow', doc.createElement('span'));
    doc.registerId('props', doc.createElement('aside'));
    doc.registerId('propsBody', doc.createElement('div'));

    const dialog = doc.createElement('div');
    dialog.className = 'dialog';
    const client = doc.createElement('div');
    client.className = 'client';
    client.dataset.surface = '';
    dialog.appendChild(client);
    work.appendChild(dialog);

    const controls = new Map<string, FakeElement>();
    const makeCtl = (name: string): FakeElement => {
        const el = doc.createElement('div');
        el.className = 'ctl';
        if (opts.selectedControl && opts.selectedControl.toLowerCase() === name.toLowerCase()) {
            el.classList.add('selected');
        }
        el.dataset.name = name;
        el.style.left = '12pt';
        el.style.top = '12pt';
        el.style.width = '72pt';
        el.style.height = '24pt';
        controls.set(name, el);
        return el;
    };

    for (const name of opts.controlNames) {
        client.appendChild(makeCtl(name));
    }

    const pages = new Map<string, { tab: FakeElement; page: FakeElement }>();
    if (opts.multiPage) {
        const mp = makeCtl(opts.multiPage.name);
        mp.classList.add('multipage');
        const tabsEl = doc.createElement('div');
        tabsEl.className = 'tabs';
        const pageArea = doc.createElement('div');
        pageArea.className = 'pagearea';
        for (const p of opts.multiPage.pages) {
            const tab = doc.createElement('span');
            tab.className = p.hidden ? 'tab' : 'tab active';
            tab.dataset.page = p.id;
            tabsEl.appendChild(tab);

            const pageEl = doc.registerId(p.id, doc.createElement('div'));
            pageEl.className = 'page';
            pageEl.dataset.surface = p.surface;
            pageEl.hidden = p.hidden;
            for (const c of p.controls) {
                pageEl.appendChild(makeCtl(c));
            }
            pageArea.appendChild(pageEl);
            pages.set(p.surface, { tab, page: pageEl });
        }
        mp.appendChild(tabsEl);
        mp.appendChild(pageArea);
        client.appendChild(mp);
    }

    const markupPane = doc.registerId('markupPane', doc.createElement('div'));
    markupPane.className = 'markup-pane';
    const markupError = doc.registerId('markupError', doc.createElement('div'));
    markupError.className = 'markup-error';
    markupError.style.display = 'none';
    const markupColor = doc.registerId('markupColor', doc.createElement('pre'));
    const markupText = doc.registerId('markupText', doc.createElement('textarea'));
    markupText.value = opts.markup;
    markupPane.appendChild(markupError);
    markupPane.appendChild(markupColor);
    markupPane.appendChild(markupText);
    doc.body.appendChild(markupPane);

    const winListeners = new Map<string, Set<(e: unknown) => void>>();
    const posted: unknown[] = [];
    let state: Record<string, unknown> = { ...(opts.initialState ?? {}) };
    const fakeWindow = {
        innerWidth: 1024,
        innerHeight: 768,
        addEventListener: (type: string, fn: (e: unknown) => void) => {
            if (!winListeners.has(type)) {
                winListeners.set(type, new Set());
            }
            winListeners.get(type)!.add(fn);
        },
        removeEventListener: (type: string, fn: (e: unknown) => void) => {
            winListeners.get(type)?.delete(fn);
        },
        xlideWebview: undefined as unknown,
    };

    const sandbox: Record<string, unknown> = {
        window: fakeWindow,
        document: doc,
        console,
        setTimeout: () => 1,
        clearTimeout: () => undefined,
        HTMLInputElement: class {},
        Event: class {
            constructor(public type: string) {}
        },
        getComputedStyle: () => ({ position: 'absolute' }),
        acquireVsCodeApi: () => ({
            postMessage: (msg: unknown) => posted.push(msg),
            getState: () => state,
            setState: (next: Record<string, unknown>) => {
                state = next;
            },
        }),
    };

    const commonSrc = fs.readFileSync(path.join(REPO_ROOT, 'assets', 'webview', 'common.js'), 'utf8');
    const designerSrc = fs.readFileSync(path.join(REPO_ROOT, 'assets', 'webview', 'formDesigner.js'), 'utf8');
    vm.runInNewContext(commonSrc, sandbox);
    sandbox.xlideWebview = fakeWindow.xlideWebview;
    vm.runInNewContext(designerSrc, sandbox);

    return {
        doc,
        markupText,
        markupError,
        dialog,
        controls,
        pages,
        posted,
        sendHostMessage: (data: unknown) => {
            for (const fn of [...(winListeners.get('message') ?? [])]) {
                fn({ data });
            }
        },
    };
}

describe('formDesigner.js markup-caret-to-canvas selection sync (#543)', () => {
    const xmlMarkup = [
        '<Form Name="EntryForm" Caption="Entry" Width="300" Height="200">',
        '    <CommandButton Name="cmdOk" Left="12" Top="12" Width="72" Height="24" />',
        '    <Frame Name="Options" Left="12" Top="40" Width="120" Height="80">',
        '        <OptionButton Name="PickGround" Left="6" Top="12" Width="90" Height="15" />',
        '    </Frame>',
        '    <TabStrip Name="Tabs1" Left="12" Top="130" Width="120" Height="50">',
        '        <Tab Caption="Tab1" />',
        '    </TabStrip>',
        '    <MultiPage Name="Wizard" Left="140" Top="12" Width="140" Height="100">',
        '        <Page Name="Page1" Caption="Step 1" />',
        '        <Page Name="Page2" Caption="Step 2">',
        '            <CheckBox Name="Agree" Left="8" Top="8" Width="80" Height="15" />',
        '        </Page>',
        '    </MultiPage>',
        '    <Label Name="lblA" /><Label Name="lblB" />',
        '    <TextBox',
        '        Name="txtMulti"',
        '        Left="140" Top="120" />',
        '</Form>',
    ].join('\n');

    it('syncs MSForms XML controls, containers, hidden MultiPage pages, and form without stealing focus', () => {
        const harness = mountFormDesignerScript({
            markup: xmlMarkup,
            controlNames: ['cmdOk', 'Options', 'PickGround', 'Tabs1', 'lblA', 'lblB', 'txtMulti'],
            multiPage: {
                name: 'Wizard',
                pages: [
                    { id: 'c-1-p0', surface: 'Page1', hidden: false, controls: [] },
                    { id: 'c-1-p1', surface: 'Page2', hidden: true, controls: ['Agree'] },
                ],
            },
        });

        harness.markupText.focus();
        const moveCaretTo = (needle: string, eventType: 'click' | 'keyup' | 'select' = 'click') => {
            const idx = harness.markupText.value.indexOf(needle);
            expect(idx, `needle: ${needle}`).toBeGreaterThanOrEqual(0);
            harness.markupText.setSelectionRange(idx, idx);
            harness.markupText.dispatchEvent({ type: eventType });
        };

        moveCaretTo('Name="cmdOk"', 'click');
        expect(harness.controls.get('cmdOk')!.classList.contains('selected')).toBe(true);
        expect(harness.doc.activeElement).toBe(harness.markupText);

        moveCaretTo('Name="PickGround"', 'keyup');
        expect(harness.controls.get('PickGround')!.classList.contains('selected')).toBe(true);
        expect(harness.controls.get('cmdOk')!.classList.contains('selected')).toBe(false);
        expect(harness.doc.activeElement).toBe(harness.markupText);

        moveCaretTo('</Frame>', 'click');
        expect(harness.controls.get('Options')!.classList.contains('selected')).toBe(true);

        // <Tab> has no Name -> walks up to enclosing TabStrip.
        moveCaretTo('<Tab Caption="Tab1" />', 'keyup');
        expect(harness.controls.get('Tabs1')!.classList.contains('selected')).toBe(true);

        // Control inside hidden MultiPage page reveals that page and selects the control.
        expect(harness.pages.get('Page2')!.page.hidden).toBe(true);
        moveCaretTo('Name="Agree"', 'click');
        expect(harness.pages.get('Page2')!.page.hidden).toBe(false);
        expect(harness.pages.get('Page2')!.tab.classList.contains('active')).toBe(true);
        expect(harness.controls.get('Agree')!.classList.contains('selected')).toBe(true);

        // Two tags on the same line select by caret column.
        moveCaretTo('Name="lblA"', 'click');
        expect(harness.controls.get('lblA')!.classList.contains('selected')).toBe(true);
        moveCaretTo('Name="lblB"', 'keyup');
        expect(harness.controls.get('lblB')!.classList.contains('selected')).toBe(true);

        // Multi-line tag selects control from any attribute line.
        moveCaretTo('Left="140" Top="120"', 'click');
        expect(harness.controls.get('txtMulti')!.classList.contains('selected')).toBe(true);

        // Root <Form> selects the form itself.
        moveCaretTo('<Form Name="EntryForm"', 'select');
        expect(harness.dialog.classList.contains('form-selected')).toBe(true);
        expect(harness.doc.activeElement).toBe(harness.markupText);
    });

    it('invalidates the caret sync cache on input and re-render after renaming a control in markup', () => {
        const initialMarkup = [
            '<Form Name="EntryForm" Width="240" Height="160">',
            '    <CommandButton Name="cmdOk" Left="12" Top="12" Width="72" Height="24" />',
            '</Form>',
        ].join('\n');

        const harness = mountFormDesignerScript({
            markup: initialMarkup,
            controlNames: ['cmdOk'],
        });

        harness.markupText.focus();
        const line2Pos = initialMarkup.indexOf('Name="cmdOk"');
        harness.markupText.setSelectionRange(line2Pos, line2Pos);
        harness.markupText.dispatchEvent({ type: 'click' });
        expect(harness.controls.get('cmdOk')!.classList.contains('selected')).toBe(true);

        // User renames cmdOk -> cmdApply in markup; input resets cached caret line/control.
        harness.markupText.value = initialMarkup.replace('Name="cmdOk"', 'Name="cmdApply"');
        harness.markupText.dispatchEvent({ type: 'input' });

        // Simulate canvas control now bearing the renamed data-name; moving caret on the SAME line refreshes selection.
        const btnEl = harness.controls.get('cmdOk')!;
        btnEl.classList.remove('selected');
        btnEl.dataset.name = 'cmdApply';
        harness.markupText.setSelectionRange(line2Pos, line2Pos);
        harness.markupText.dispatchEvent({ type: 'keyup' });
        expect(btnEl.classList.contains('selected')).toBe(true);
        expect(harness.doc.activeElement).toBe(harness.markupText);

        // Also verify full re-render with restored markupFocus + caret immediately selects the renamed control.
        const rerendered = mountFormDesignerScript({
            markup: initialMarkup.replace('Name="cmdOk"', 'Name="cmdApply"'),
            controlNames: ['cmdApply'],
            initialState: { markupFocus: true, markupCaret: line2Pos },
        });
        expect(rerendered.controls.get('cmdApply')!.classList.contains('selected')).toBe(true);
        expect(rerendered.doc.activeElement).toBe(rerendered.markupText);

        // Verify markupError / markupOk messages show and hide the error banner.
        rerendered.sendHostMessage({ type: 'markupError', message: 'Parse error' });
        expect(rerendered.markupError.style.display).toBe('block');
        expect(rerendered.markupError.textContent).toBe('Parse error');
        rerendered.sendHostMessage({ type: 'markupOk' });
        expect(rerendered.markupError.style.display).toBe('none');
    });

    it('syncs VB6 header blocks including control arrays and ignores nested BeginProperty Index', () => {
        const vb6Markup = [
            'VERSION 5.00',
            'Begin VB.Form Form1 ',
            '   Caption         =   "Form1"',
            '   Begin VB.Frame Frame1 ',
            '      Caption         =   "Frame1"',
            '      Begin VB.CommandButton cmdOk ',
            '         Caption         =   "OK"',
            '         Index           =   0',
            '         BeginProperty Font ',
            '            Name            =   "Tahoma"',
            '         EndProperty',
            '      End',
            '   End',
            '   Begin MSComctlLib.ImageList ImageList1 ',
            '      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628}',
            '         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628}',
            '            Index           =   1',
            '         EndProperty',
            '      EndProperty',
            '   End',
            '   Begin VB.Menu mnuFile ',
            '      Caption         =   "&File"',
            '   End',
            'End',
        ].join('\n');

        const harness = mountFormDesignerScript({
            markup: vb6Markup,
            controlNames: ['Frame1', 'cmdOk(0)', 'ImageList1'],
        });
        harness.markupText.focus();

        const moveTo = (needle: string) => {
            const idx = vb6Markup.indexOf(needle);
            expect(idx, `needle: ${needle}`).toBeGreaterThanOrEqual(0);
            harness.markupText.setSelectionRange(idx, idx);
            harness.markupText.dispatchEvent({ type: 'click' });
        };

        moveTo('Begin VB.CommandButton cmdOk');
        expect(harness.controls.get('cmdOk(0)')!.classList.contains('selected')).toBe(true);
        expect(harness.doc.activeElement).toBe(harness.markupText);

        moveTo('Name            =   "Tahoma"');
        expect(harness.controls.get('cmdOk(0)')!.classList.contains('selected')).toBe(true);

        moveTo('Caption         =   "Frame1"');
        expect(harness.controls.get('Frame1')!.classList.contains('selected')).toBe(true);

        // Nested BeginProperty Index = 1 must NOT turn ImageList1 into ImageList1(1).
        moveTo('Begin MSComctlLib.ImageList ImageList1');
        expect(harness.controls.get('ImageList1')!.classList.contains('selected')).toBe(true);

        // Non-canvas VB.Menu leaves selection safe without throwing.
        moveTo('Caption         =   "&File"');
        expect(harness.controls.get('ImageList1')!.classList.contains('selected')).toBe(true);

        // Root VB.Form selects the form itself.
        moveTo('Caption         =   "Form1"');
        expect(harness.dialog.classList.contains('form-selected')).toBe(true);
    });
});

// ---------------------------------------------------------------------------
// 3. Unicode / Non-ASCII Identifier Audit in projectReferenceMap.ts (#542)
// ---------------------------------------------------------------------------

describe('projectReferenceMap.ts Unicode / non-ASCII identifier audit (#542)', () => {
    it('extracts cross-module edges for Japanese, Cyrillic, Arabic, German, and Thai identifiers', () => {
        const modules = [
            {
                moduleName: 'メイン',
                type: 'standard',
                source: [
                    'Option Explicit',
                    'Public Sub 実行開始()',
                    '    Dim svc As データクラス',
                    '    Set svc = New データクラス',
                    '    集計A.集計実行 1',
                    '    集計B . 集計実行 2',
                    '    共通計算 42',
                    '    Отчеты.Печать',
                    '    حسابات.جمع',
                    '    Prüfung_Größe.Test_Ü',
                    '    ก้า_Mod.Run',
                    'End Sub',
                ].join('\r\n'),
            },
            {
                moduleName: '集計A',
                type: 'standard',
                source: [
                    'Option Explicit',
                    'Public Sub 集計実行(ByVal n As Long)',
                    'End Sub',
                    'Public Function 共通計算(ByVal x As Long) As Long',
                    '    共通計算 = x * 2',
                    'End Function',
                ].join('\r\n'),
            },
            {
                moduleName: '集計B',
                type: 'standard',
                source: [
                    'Option Explicit',
                    'Public Sub 集計実行(ByVal n As Long)',
                    'End Sub',
                ].join('\r\n'),
            },
            {
                moduleName: 'データクラス',
                type: 'class',
                source: [
                    'Option Explicit',
                    'Public Sub 処理()',
                    '    集計A.集計実行 9',
                    'End Sub',
                ].join('\r\n'),
            },
            {
                moduleName: 'Отчеты',
                type: 'standard',
                source: [
                    'Option Explicit',
                    'Public Sub Печать()',
                    'End Sub',
                ].join('\r\n'),
            },
            {
                moduleName: 'حسابات',
                type: 'standard',
                source: [
                    'Option Explicit',
                    'Public Sub جمع()',
                    'End Sub',
                ].join('\r\n'),
            },
            {
                moduleName: 'Prüfung_Größe',
                type: 'standard',
                source: [
                    'Option Explicit',
                    'Public Sub Test_Ü()',
                    'End Sub',
                ].join('\r\n'),
            },
            {
                moduleName: 'ก้า_Mod',
                type: 'standard',
                source: [
                    'Option Explicit',
                    'Public Sub Run()',
                    'End Sub',
                ].join('\r\n'),
            },
        ];

        const map = buildProjectReferenceMap('IntlProject.xlsm', modules);
        const edgeFor = (from: string, to: string) =>
            map.edges.find((e) => e.from === from && e.to === to);

        expect(edgeFor('メイン', 'データクラス')).toEqual({
            from: 'メイン',
            to: 'データクラス',
            symbols: ['データクラス'],
        });
        expect(edgeFor('メイン', '集計A')).toEqual({
            from: 'メイン',
            to: '集計A',
            symbols: ['共通計算', '集計A', '集計実行'].sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }) || a.localeCompare(b)),
        });
        expect(edgeFor('メイン', '集計B')).toEqual({
            from: 'メイン',
            to: '集計B',
            symbols: ['集計B', '集計実行'].sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }) || a.localeCompare(b)),
        });
        expect(edgeFor('データクラス', '集計A')).toEqual({
            from: 'データクラス',
            to: '集計A',
            symbols: ['集計A', '集計実行'].sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }) || a.localeCompare(b)),
        });
        expect(edgeFor('メイン', 'Отчеты')).toEqual({
            from: 'メイン',
            to: 'Отчеты',
            symbols: ['Отчеты', 'Печать'].sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }) || a.localeCompare(b)),
        });
        expect(edgeFor('メイン', 'حسابات')).toEqual({
            from: 'メイン',
            to: 'حسابات',
            symbols: ['جمع', 'حسابات'].sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }) || a.localeCompare(b)),
        });
        // Verify trailing non-ASCII letter `Ü` is preserved (not truncated by ASCII \b).
        expect(edgeFor('メイン', 'Prüfung_Größe')).toEqual({
            from: 'メイン',
            to: 'Prüfung_Größe',
            symbols: ['Prüfung_Größe', 'Test_Ü'],
        });
        expect(edgeFor('メイン', 'ก้า_Mod')).toEqual({
            from: 'メイン',
            to: 'ก้า_Mod',
            symbols: ['Run', 'ก้า_Mod'].sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }) || a.localeCompare(b)),
        });
    });

    it('emits collision-free Mermaid node IDs for purely non-ASCII module names', () => {
        const modules = [
            {
                moduleName: '集計',
                type: 'standard',
                source: 'Option Explicit\r\nPublic Sub 実行()\r\n    処理.計算\r\nEnd Sub\r\n',
            },
            {
                moduleName: '処理',
                type: 'standard',
                source: 'Option Explicit\r\nPublic Sub 計算()\r\nEnd Sub\r\n',
            },
        ];

        const map = buildProjectReferenceMap('日本語.xlsm', modules);
        expect(map.edges).toEqual([
            {
                from: '集計',
                to: '処理',
                symbols: ['処理', '計算'].sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }) || a.localeCompare(b)),
            },
        ]);

        const mmd = formatProjectReferenceMap(map, 'mermaid');
        const nodeLines = mmd.split('\n').filter((line) => /^\s+M\d+\["/.test(line));
        expect(nodeLines).toHaveLength(2);
        const ids = nodeLines.map((line) => /^\s+(M\d+)\[/.exec(line)![1]);
        expect(new Set(ids).size).toBe(2);
        expect(mmd).toContain('["集計"]');
        expect(mmd).toContain('["処理"]');
        expect(mmd).toMatch(/M\d+ -->\|"[^"]*計算[^"]*"\| M\d+/);

        const md = formatProjectReferenceMap(map, 'markdown');
        expect(md).toContain('| 集計 | 処理 |');
        const csv = formatProjectReferenceMap(map, 'csv');
        expect(csv).toContain('集計,処理,');
    });
});
