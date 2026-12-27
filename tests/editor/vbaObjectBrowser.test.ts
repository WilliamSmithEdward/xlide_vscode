import * as fs from 'node:fs';
import * as path from 'node:path';
import * as vm from 'node:vm';
import * as vscode from 'vscode';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

vi.mock('vscode', async () => (await import('../helpers/vscodeMock')).vscodeMock());

import {
    buildObjectBrowserModel,
    defaultObjectBrowserLibraryId,
    type ObjectBrowserModel,
    type ObjectBrowserProjectModuleInput,
} from '../../src/vbaObjectBrowserCore';
import {
    OBJECT_BROWSER_CANONICAL_MESSAGES,
    openObjectBrowserWebview,
    refreshOpenObjectBrowserWebview,
    renderObjectBrowserHtml,
} from '../../src/vbaObjectBrowserWebview';
import { notifyUiLanguageChanged, resetUiMessages, setUiMessages } from '../../src/uiI18n';

function sampleProjectModules(): ObjectBrowserProjectModuleInput[] {
    return [
        {
            name: 'ModBilling',
            kind: 'standard',
            source: [
                "''' <summary>Billing helpers and data types.</summary>",
                'Option Explicit',
                '',
                'Public Enum InvoiceStatus',
                '    StatusDraft = 0',
                '    StatusSent = 1',
                '    StatusPaid = 2',
                'End Enum',
                '',
                'Public Type InvoiceRow',
                '    Id As Long',
                '    Tags(1 To 3) As String',
                '    Code As String * 8',
                'End Type',
                '',
                'Public Const MAX_INVOICES As Long = 500',
                'Private mLastRun As Date',
                'Private Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long',
                '',
                "''' <summary>Computes the grand total for an invoice.</summary>",
                'Public Function ComputeTotal(ByVal qty As Long, Optional ByVal rate As Double = 1.5) As Double',
                '    ComputeTotal = qty * rate',
                'End Function',
                '',
                'Public Sub ResetTotals()',
                '    mLastRun = Now',
                'End Sub',
            ].join('\n'),
        },
        {
            name: 'ClsCustomer',
            kind: 'class',
            source: [
                "''' <summary>Represents a customer record.</summary>",
                'Option Explicit',
                'Public Event NameChanged(ByVal newName As String)',
                'Private mName As String',
                '',
                'Public Property Get DisplayName() As String',
                '    DisplayName = mName',
                'End Property',
                '',
                'Public Property Let DisplayName(ByVal value As String)',
                '    mName = value',
                '    RaiseEvent NameChanged(value)',
                'End Property',
            ].join('\n'),
        },
        {
            name: 'ThisWorkbook',
            kind: 'document',
            source: ['Option Explicit', 'Private Sub Workbook_Open()', 'End Sub'].join('\n'),
        },
        {
            name: 'FrmSettings',
            kind: 'userform',
            source: ['Option Explicit', 'Public Sub ShowSettings()', 'End Sub'].join('\n'),
        },
        {
            name: 'Модуль_売上',
            kind: 'standard',
            source: [
                'Option Explicit',
                'Public Enum 状態コード',
                '    正常 = 1',
                'End Enum',
                'Public Function 合計計算(ByVal 金額 As Double) As Double',
                '    合計計算 = 金額',
                'End Function',
            ].join('\n'),
        },
    ];
}

function fakeWebviewPanel(): vscode.WebviewPanel & {
    visible: boolean;
    disposePanel: () => void;
    emitMessage: (message: unknown) => Promise<void>;
} {
    let disposeHandler: (() => void) | undefined;
    let messageHandler: ((message: unknown) => unknown) | undefined;
    return {
        title: '',
        visible: true,
        viewColumn: vscode.ViewColumn.Active,
        webview: {
            cspSource: 'test-csp',
            html: '',
            postMessage: vi.fn(async () => true),
            onDidReceiveMessage: vi.fn((handler: (message: unknown) => unknown) => {
                messageHandler = handler;
                return { dispose: vi.fn() };
            }),
        },
        reveal: vi.fn(),
        onDidChangeViewState: vi.fn(() => ({ dispose: vi.fn() })),
        onDidDispose: vi.fn((handler: () => void) => {
            disposeHandler = handler;
            return { dispose: vi.fn() };
        }),
        disposePanel: () => disposeHandler?.(),
        emitMessage: async (message: unknown) => {
            await messageHandler?.(message);
        },
    } as unknown as vscode.WebviewPanel & {
        visible: boolean;
        disposePanel: () => void;
        emitMessage: (message: unknown) => Promise<void>;
    };
}

function extractScriptBlocks(html: string): Array<{ isJson: boolean; id: string | null; body: string }> {
    const scripts: Array<{ isJson: boolean; id: string | null; body: string }> = [];
    const re = /<script\b([^>]*)>([\s\S]*?)<\/script>/gi;
    let match: RegExpExecArray | null;
    while ((match = re.exec(html)) !== null) {
        const attrs = match[1];
        const isJson = /\btype\s*=\s*["']application\/json["']/i.test(attrs);
        const idMatch = /\bid\s*=\s*["']([^"']+)["']/i.exec(attrs);
        scripts.push({ isJson, id: idMatch ? idMatch[1] : null, body: match[2] });
    }
    return scripts;
}

describe('VBA Object Browser core model', () => {
    it('builds project modules, classes, documents, userforms, enums, UDTs, members, and Unicode symbols', () => {
        const model = buildObjectBrowserModel({
            projectLabel: 'Finance.xlsm',
            projectHost: 'excel',
            modules: sampleProjectModules(),
        });

        expect(model.projectLabel).toBe('Finance.xlsm');
        expect(model.projectHost).toBe('excel');
        expect(model.defaultLibraryId).toBe('project');

        const projectLib = model.libraries.find((lib) => lib.id === 'project');
        expect(projectLib).toBeDefined();
        expect(projectLib?.isProject).toBe(true);
        expect(projectLib?.name).toBe('Finance.xlsm');

        // Verify standard module + members + 0-based lines + XML docs
        const modBilling = projectLib!.types.find((t) => t.name === 'ModBilling');
        expect(modBilling).toMatchObject({
            kind: 'module',
            moduleName: 'ModBilling',
            line: 0,
            description: 'Billing helpers and data types.',
        });

        const computeTotal = modBilling!.members.find((m) => m.name === 'ComputeTotal');
        expect(computeTotal).toMatchObject({
            kind: 'function',
            returnType: 'Double',
            visibility: 'Public',
            moduleName: 'ModBilling',
            line: 20,
            description: 'Computes the grand total for an invoice.',
        });
        expect(computeTotal?.signature).toBe(
            'Public Function ComputeTotal(ByVal qty As Long, [ByVal rate As Double = 1.5]) As Double',
        );

        const resetTotals = modBilling!.members.find((m) => m.name === 'ResetTotals');
        expect(resetTotals).toMatchObject({
            kind: 'sub',
            visibility: 'Public',
            moduleName: 'ModBilling',
            line: 24,
            signature: 'Public Sub ResetTotals()',
        });

        const maxInvoices = modBilling!.members.find((m) => m.name === 'MAX_INVOICES');
        expect(maxInvoices).toMatchObject({
            kind: 'constant',
            value: '500',
            returnType: 'Long',
            moduleName: 'ModBilling',
            line: 15,
            signature: 'Public Const MAX_INVOICES As Long = 500',
        });

        const lastRun = modBilling!.members.find((m) => m.name === 'mLastRun');
        expect(lastRun).toMatchObject({
            kind: 'variable',
            visibility: 'Private',
            returnType: 'Date',
            moduleName: 'ModBilling',
            line: 16,
            signature: 'Private mLastRun As Date',
        });

        const tickDecl = modBilling!.members.find((m) => m.name === 'GetTickCount');
        expect(tickDecl).toMatchObject({
            kind: 'declare',
            returnType: 'Long',
            moduleName: 'ModBilling',
            line: 17,
        });
        expect(tickDecl?.signature).toContain('Declare PtrSafe Function GetTickCount Lib "kernel32"');

        // Verify Enum + members + 0-based lines
        const statusEnum = projectLib!.types.find((t) => t.name === 'InvoiceStatus');
        expect(statusEnum).toMatchObject({
            kind: 'enum',
            qualifiedName: 'ModBilling.InvoiceStatus',
            moduleName: 'ModBilling',
            line: 3,
        });
        expect(statusEnum!.members.map((m) => m.name)).toEqual(['StatusDraft', 'StatusPaid', 'StatusSent']);
        expect(statusEnum!.members.find((m) => m.name === 'StatusSent')).toMatchObject({
            kind: 'constant',
            value: '1',
            moduleName: 'ModBilling',
            line: 5,
        });

        // Verify UDT + fields + array/fixed-length formatting
        const invoiceRow = projectLib!.types.find((t) => t.name === 'InvoiceRow');
        expect(invoiceRow).toMatchObject({
            kind: 'type',
            qualifiedName: 'ModBilling.InvoiceRow',
            moduleName: 'ModBilling',
            line: 9,
        });
        expect(invoiceRow!.members.find((m) => m.name === 'Id')).toMatchObject({
            kind: 'field',
            signature: 'Id As Long',
            moduleName: 'ModBilling',
            line: 10,
        });
        expect(invoiceRow!.members.find((m) => m.name === 'Tags')?.signature).toBe('Tags(1 To 3) As String');
        expect(invoiceRow!.members.find((m) => m.name === 'Code')?.signature).toBe('Code As String * 8');

        // Verify class module properties and events
        const clsCustomer = projectLib!.types.find((t) => t.name === 'ClsCustomer');
        expect(clsCustomer).toMatchObject({ kind: 'class', moduleName: 'ClsCustomer' });
        const nameChanged = clsCustomer!.members.find((m) => m.name === 'NameChanged');
        expect(nameChanged).toMatchObject({
            kind: 'event',
            signature: 'Public Event NameChanged(ByVal newName As String)',
            moduleName: 'ClsCustomer',
            line: 2,
        });
        const propAccessors = clsCustomer!.members.filter((m) => m.name === 'DisplayName');
        expect(propAccessors).toHaveLength(2);
        expect(propAccessors.some((p) => p.signature.startsWith('Public Property Get DisplayName'))).toBe(true);
        expect(propAccessors.some((p) => p.signature.startsWith('Public Property Let DisplayName'))).toBe(true);

        // Verify document & userform module kinds
        expect(projectLib!.types.find((t) => t.name === 'ThisWorkbook')?.kind).toBe('document');
        expect(projectLib!.types.find((t) => t.name === 'FrmSettings')?.kind).toBe('userform');

        // Verify Unicode module, enum, and function names
        const unicodeMod = projectLib!.types.find((t) => t.name === 'Модуль_売上');
        expect(unicodeMod).toBeDefined();
        expect(unicodeMod!.members.find((m) => m.name === '合計計算')).toMatchObject({
            kind: 'function',
            returnType: 'Double',
            moduleName: 'Модуль_売上',
            line: 4,
        });
        const unicodeEnum = projectLib!.types.find((t) => t.name === '状態コード');
        expect(unicodeEnum).toMatchObject({ kind: 'enum', moduleName: 'Модуль_売上', line: 1 });
        expect(unicodeEnum!.members.find((m) => m.name === '正常')).toMatchObject({
            kind: 'constant',
            value: '1',
            moduleName: 'Модуль_売上',
            line: 2,
        });

        // Deterministic alphabetical sorting of types
        const typeNames = projectLib!.types.map((t) => t.name);
        const sortedTypeNames = [...typeNames].sort(
            (a, b) => a.localeCompare(b, 'en', { sensitivity: 'base' }) || a.localeCompare(b, 'en'),
        );
        expect(typeNames).toEqual(sortedTypeNames);
    });

    it('includes VBA runtime and all bundled Office and reference libraries with deterministic sorting', () => {
        const model = buildObjectBrowserModel();

        expect(model.libraries.some((lib) => lib.id === 'project')).toBe(false);
        expect(model.libraries.map((lib) => lib.id)).toEqual([
            'vba',
            'excel',
            'word',
            'powerpoint',
            'access',
            'vb6',
            'scripting',
            'regexp',
            'outlook',
        ]);

        // VBA runtime library
        const vba = model.libraries.find((l) => l.id === 'vba')!;
        const vbaGlobals = vba.types.find((t) => t.name === 'Globals')!;
        expect(vbaGlobals.kind).toBe('module');
        const leftFn = vbaGlobals.members.find((m) => m.name === 'Left');
        expect(leftFn).toMatchObject({ kind: 'function', returnType: 'String' });
        expect(leftFn?.description).toContain('left side of a string');
        expect(vbaGlobals.members.some((m) => m.name === 'Beep' && m.kind === 'sub')).toBe(true);
        const vbaConstants = vba.types.find((t) => t.name === 'Constants')!;
        expect(vbaConstants.members.some((m) => m.name === 'vbCrLf')).toBe(true);
        const vbMsgBoxResult = vba.types.find((t) => t.name === 'VbMsgBoxResult')!;
        expect(vbMsgBoxResult.kind).toBe('enum');
        expect(vbMsgBoxResult.members.find((m) => m.name === 'vbYes')?.value).toBe('6');
        const errClass = vba.types.find((t) => t.name === 'Err')!;
        expect(errClass.kind).toBe('class');
        expect(errClass.members.some((m) => m.name === 'Raise')).toBe(true);

        // Excel library
        const excel = model.libraries.find((l) => l.id === 'excel')!;
        const excelGlobals = excel.types.find((t) => t.name === 'Globals')!;
        expect(excelGlobals.members.some((m) => m.name === 'ThisWorkbook')).toBe(true);
        const activeSheet = excelGlobals.members.find((m) => m.name === 'ActiveSheet')!;
        expect(activeSheet.returnType).not.toContain('union:');
        expect(activeSheet.returnType).toBe('Worksheet | Chart');
        const excelRange = excel.types.find((t) => t.name === 'Range')!;
        expect(excelRange.kind).toBe('class');
        expect(excelRange.members.some((m) => m.name === 'Offset')).toBe(true);
        const xlDirection = excel.types.find((t) => t.name === 'XlDirection')!;
        expect(xlDirection.kind).toBe('enum');
        expect(xlDirection.members.some((m) => m.name === 'xlUp')).toBe(true);
        // Shared Office.* types should not be duplicated into Excel
        expect(excel.types.some((t) => t.qualifiedName?.startsWith('Office.'))).toBe(false);

        // Word library
        const word = model.libraries.find((l) => l.id === 'word')!;
        expect(word.types.some((t) => t.name === 'Document' && t.kind === 'class')).toBe(true);
        expect(word.types.some((t) => t.name === 'Globals' && t.members.some((m) => m.name === 'ActiveDocument'))).toBe(
            true,
        );
        expect(word.types.some((t) => t.kind === 'enum')).toBe(true);

        // PowerPoint library
        const ppt = model.libraries.find((l) => l.id === 'powerpoint')!;
        expect(ppt.types.some((t) => t.name === 'Presentation' && t.kind === 'class')).toBe(true);
        expect(ppt.types.some((t) => t.name === 'Slide' && t.kind === 'class')).toBe(true);
        expect(ppt.types.some((t) => t.kind === 'enum')).toBe(true);

        // Access library
        const access = model.libraries.find((l) => l.id === 'access')!;
        expect(access.types.some((t) => t.name === 'Application' && t.kind === 'class')).toBe(true);
        expect(access.types.some((t) => t.name === 'DoCmd' && t.kind === 'class')).toBe(true);
        expect(access.types.some((t) => t.name === 'Globals' && t.members.some((m) => m.name === 'DoCmd'))).toBe(true);
        expect(access.types.some((t) => t.kind === 'enum')).toBe(true);

        // VB6 library
        const vb6 = model.libraries.find((l) => l.id === 'vb6')!;
        expect(vb6.types.some((t) => t.name === 'App' && t.kind === 'class')).toBe(true);
        expect(vb6.types.some((t) => t.name === 'CheckBox' && t.kind === 'class')).toBe(true);
        expect(vb6.types.some((t) => t.kind === 'enum')).toBe(true);

        // Scripting library
        const scripting = model.libraries.find((l) => l.id === 'scripting')!;
        const dict = scripting.types.find((t) => t.name === 'Dictionary')!;
        expect(dict.members.some((m) => m.name === 'Exists')).toBe(true);
        expect(scripting.types.some((t) => t.name === 'FileSystemObject')).toBe(true);

        // VBScript_RegExp library
        const regexp = model.libraries.find((l) => l.id === 'regexp')!;
        expect(regexp.name).toBe('VBScript_RegExp');
        const reClass = regexp.types.find((t) => t.name === 'RegExp')!;
        expect(reClass.members.some((m) => m.name === 'Test')).toBe(true);
        expect(reClass.members.some((m) => m.name === 'Execute')).toBe(true);

        // Outlook library
        const outlook = model.libraries.find((l) => l.id === 'outlook')!;
        expect(outlook.types.some((t) => t.name === 'Application')).toBe(true);
        expect(outlook.types.some((t) => t.name === 'MailItem')).toBe(true);
        expect(outlook.types.some((t) => t.kind === 'enum')).toBe(true);
    });

    it('selects defaultObjectBrowserLibraryId prioritizing active project, then matching host, else excel', () => {
        const withProject = buildObjectBrowserModel({
            projectLabel: 'Report.docm',
            projectHost: 'word',
            modules: [{ name: 'Mod1', kind: 'standard', source: 'Sub Run()\nEnd Sub' }],
        });
        expect(defaultObjectBrowserLibraryId(withProject, 'word')).toBe('project');

        const noProject = buildObjectBrowserModel();
        expect(defaultObjectBrowserLibraryId(noProject, 'word')).toBe('word');
        expect(defaultObjectBrowserLibraryId(noProject, 'PowerPoint')).toBe('powerpoint');
        expect(defaultObjectBrowserLibraryId(noProject, 'access')).toBe('access');
        expect(defaultObjectBrowserLibraryId(noProject, 'vb6')).toBe('vb6');
        expect(defaultObjectBrowserLibraryId(noProject, 'VB')).toBe('vb6');
        expect(defaultObjectBrowserLibraryId(noProject, 'scripting')).toBe('scripting');
        expect(defaultObjectBrowserLibraryId(noProject, 'VBScript_RegExp')).toBe('regexp');
        expect(defaultObjectBrowserLibraryId(noProject, 'outlook')).toBe('outlook');
        expect(defaultObjectBrowserLibraryId(noProject, 'unknown-host')).toBe('excel');
        expect(defaultObjectBrowserLibraryId(noProject)).toBe('excel');
    });
});

describe('VBA Object Browser webview renderer and panel controller', () => {
    beforeEach(() => {
        vi.clearAllMocks();
        resetUiMessages();
    });

    afterEach(() => {
        resetUiMessages();
    });

    it('renders StarfallCSS HTML with CSP nonce, embedded JSON data, valid scripts, and safe escaping', () => {
        const model = buildObjectBrowserModel({
            projectLabel: '</script><img src=x onerror=alert(1)>',
            projectHost: 'excel',
            modules: [
                {
                    name: 'ModSafe',
                    kind: 'standard',
                    source: [
                        "''' <summary>Danger </script> & <b>tag</b></summary>",
                        'Public Sub RunSafe()',
                        'End Sub',
                    ].join('\n'),
                },
            ],
        });

        const html = renderObjectBrowserHtml(model, { canRefresh: true });

        expect(html).toContain('<html lang="en" dir="ltr">');
        expect(html).toContain('<body data-sf="xlide-object-browser-page">');
        expect(html).toContain("default-src 'none'; style-src 'nonce-");
        expect(html).toContain("script-src 'nonce-");
        expect(html).toContain('id="toast" data-sf="xlide-toast"');
        expect(html).toContain('window.xlideWebview');

        // Dropdown contains All Libraries, Project, VBA, and all 8 host/reference libraries
        expect(html).toContain('<option value="all">All Libraries</option>');
        expect(html).toContain('<option value="project" selected>');
        expect(html).toContain('<option value="vba">VBA</option>');
        expect(html).toContain('<option value="excel">Excel</option>');
        expect(html).toContain('<option value="word">Word</option>');
        expect(html).toContain('<option value="powerpoint">PowerPoint</option>');
        expect(html).toContain('<option value="access">Access</option>');
        expect(html).toContain('<option value="vb6">VB6</option>');
        expect(html).toContain('<option value="scripting">Scripting</option>');
        expect(html).toContain('<option value="regexp">VBScript_RegExp</option>');
        expect(html).toContain('<option value="outlook">Outlook</option>');

        // Type kind filter pills
        expect(html).toContain('data-kind-filter="all" aria-pressed="true"');
        expect(html).toContain('data-kind-filter="classes" aria-pressed="false"');
        expect(html).toContain('data-kind-filter="enums" aria-pressed="false"');
        expect(html).toContain('data-kind-filter="types" aria-pressed="false"');

        // Zero unescaped </script> or injected HTML tags
        expect(html).not.toContain('<img src=x onerror=alert(1)>');
        expect(html).toContain('\\u003c/script>');

        const markup = html
            .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, '')
            .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, '');
        expect(markup).not.toMatch(/<[a-z][^>]*\son[a-z]+\s*=/i);
        expect(markup).not.toMatch(/<[a-z][^>]*\sstyle\s*=/i);
        expect(markup).not.toContain('</script>');

        // Validate JSON payloads and JS script syntax
        const scripts = extractScriptBlocks(html);
        const dataScript = scripts.find((s) => s.id === 'xlide-data');
        const i18nScript = scripts.find((s) => s.id === 'xlide-i18n');
        expect(dataScript?.isJson).toBe(true);
        expect(i18nScript?.isJson).toBe(true);

        const parsedData = JSON.parse(dataScript!.body) as ObjectBrowserModel;
        expect(parsedData.defaultLibraryId).toBe('project');
        expect(parsedData.libraries.length).toBe(10);
        expect(() => JSON.parse(i18nScript!.body)).not.toThrow();

        const jsScripts = scripts.filter((s) => !s.isJson);
        expect(jsScripts.length).toBeGreaterThanOrEqual(3);
        for (const script of jsScripts) {
            expect(() => new vm.Script(script.body)).not.toThrow();
        }
    });

    it('renders RTL dir and lang attributes with localized strings when an RTL language is active', () => {
        setUiMessages(
            {
                'ui.webviews.objectBrowser.title': 'متصفح كائنات VBA',
                'ui.webviews.objectBrowser.refresh': 'تحديث',
                'ui.webviews.objectBrowser.allLibraries': 'كل المكتبات',
            },
            'ar',
        );

        const html = renderObjectBrowserHtml(buildObjectBrowserModel());

        expect(html).toContain('<html lang="ar" dir="rtl">');
        expect(html).toContain('متصفح كائنات VBA');
        expect(html).toContain('>تحديث</button>');
        expect(html).toContain('<option value="all">كل المكتبات</option>');
    });

    it('manages a singleton panel and handles goToSymbol, copySignature, refresh, and language changes', async () => {
        const panel = fakeWebviewPanel();
        vi.mocked(vscode.window.createWebviewPanel).mockReturnValue(panel);
        const context = { subscriptions: [] } as unknown as vscode.ExtensionContext;

        const initialModel = buildObjectBrowserModel({
            projectLabel: 'Ledger.xlsm',
            projectHost: 'excel',
            modules: sampleProjectModules(),
        });
        const refreshedModel = buildObjectBrowserModel({
            projectLabel: 'LedgerV2.xlsm',
            projectHost: 'excel',
            modules: [{ name: 'ModOnly', kind: 'standard', source: 'Public Sub Ping()\nEnd Sub' }],
        });

        const onGoToSymbol = vi.fn(async () => undefined);
        const onRefresh = vi.fn(async () => refreshedModel);

        const first = openObjectBrowserWebview({
            context,
            model: initialModel,
            onGoToSymbol,
            onRefresh,
        });
        const second = openObjectBrowserWebview({
            context,
            model: initialModel,
            onGoToSymbol,
            onRefresh,
        });

        expect(first).toBe(second);
        expect(vscode.window.createWebviewPanel).toHaveBeenCalledTimes(1);
        expect(vscode.window.createWebviewPanel).toHaveBeenCalledWith(
            'xlideObjectBrowser',
            'XLIDE Object Browser: Ledger.xlsm',
            vscode.ViewColumn.Active,
            expect.objectContaining({
                enableScripts: true,
                localResourceRoots: [],
                retainContextWhenHidden: true,
            }),
        );
        expect(panel.reveal).toHaveBeenCalledWith(vscode.ViewColumn.Active);

        // goToSymbol preserves 0-based line numbers and clamps negatives to 0
        await panel.emitMessage({ type: 'goToSymbol', moduleName: 'ModBilling', line: 20 });
        await panel.emitMessage({ type: 'goToSymbol', moduleName: 'ModBilling', line: 0 });
        await panel.emitMessage({ type: 'goToSymbol', moduleName: 'ModBilling', line: -4 });
        expect(onGoToSymbol).toHaveBeenNthCalledWith(1, 'ModBilling', 20);
        expect(onGoToSymbol).toHaveBeenNthCalledWith(2, 'ModBilling', 0);
        expect(onGoToSymbol).toHaveBeenNthCalledWith(3, 'ModBilling', 0);

        // copySignature writes to clipboard and notifies toast
        await panel.emitMessage({
            type: 'copySignature',
            text: 'Public Sub ResetTotals()',
        });
        expect(vscode.env.clipboard.writeText).toHaveBeenLastCalledWith('Public Sub ResetTotals()');
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'toast',
            message: 'Copied VBA signature to clipboard.',
        });

        // refresh invokes callback, updates title & model, and toggles busy state
        await panel.emitMessage({ type: 'refresh' });
        expect(onRefresh).toHaveBeenCalledTimes(1);
        expect(panel.title).toBe('XLIDE Object Browser: LedgerV2.xlsm');
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'busy',
            action: 'refresh',
            running: true,
        });
        expect(panel.webview.postMessage).toHaveBeenCalledWith({
            type: 'model',
            model: expect.objectContaining({ projectLabel: 'LedgerV2.xlsm' }),
        });
        expect(panel.webview.postMessage).toHaveBeenLastCalledWith({
            type: 'busy',
            action: 'refresh',
            running: false,
        });

        // External project switch push via refreshOpenObjectBrowserWebview
        expect(await refreshOpenObjectBrowserWebview(initialModel)).toBe(true);
        expect(panel.title).toBe('XLIDE Object Browser: Ledger.xlsm');

        // UI language change re-renders RTL HTML and updates title
        setUiMessages(
            { 'ui.webviews.objectBrowser.panelTitleWithProject': 'متصفح XLIDE: {projectName}' },
            'ar',
        );
        notifyUiLanguageChanged();
        expect(panel.title).toBe('متصفح XLIDE: Ledger.xlsm');
        expect(panel.webview.html).toContain('<html lang="ar" dir="rtl">');

        panel.disposePanel();
        expect(context.subscriptions).toHaveLength(0);
        expect(await refreshOpenObjectBrowserWebview(initialModel)).toBe(false);
    });

    it('declares every literal uiT key used in vbaObjectBrowserWebview.ts with no positional placeholders or em dashes', () => {
        const source = fs.readFileSync(
            path.resolve(__dirname, '../../src/vbaObjectBrowserWebview.ts'),
            'utf8',
        );
        const usedKeys = new Set<string>();
        for (const match of source.matchAll(/\buiT\(\s*(['"])([^'"]+)\1/g)) {
            usedKeys.add(match[2]);
        }
        for (const match of source.matchAll(/i18nKey:\s*(['"])(ui\.webviews\.objectBrowser\.[^'"]+)\1/g)) {
            usedKeys.add(match[2]);
        }

        const declaredKeys = new Set(Object.keys(OBJECT_BROWSER_CANONICAL_MESSAGES));
        expect([...usedKeys].filter((k) => !declaredKeys.has(k))).toEqual([]);
        expect([...declaredKeys].filter((k) => !usedKeys.has(k))).toEqual([]);

        for (const [key, value] of Object.entries(OBJECT_BROWSER_CANONICAL_MESSAGES)) {
            expect(value.trim().length, `empty value for ${key}`).toBeGreaterThan(0);
            expect(/\{\d+\}/.test(value), `positional placeholder in ${key}`).toBe(false);
            expect(value.includes('\u2014'), `em dash in ${key}`).toBe(false);
        }
    });
});
