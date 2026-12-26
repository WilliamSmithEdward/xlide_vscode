// Curated VBA Module Scaffolding Templates (pure TypeScript).
//
// Zero vscode or Node imports. Provides idiomatic, Option Explicit-compliant
// starter archetypes for Standard Modules, Class Modules, Interfaces, Unit Test
// Modules (XlideAssert), and host-aware Event Modules across Excel, Word,
// PowerPoint, Access, and VB6, plus user-defined custom templates.

import type { OfficeHostApp } from './officeHostApps';
import { VBA_MODULE_NAME_MAX_LENGTH, validateVbaModuleName } from './vbaSourceScan';

export interface ModuleTemplateDef {
    id: string;
    /** VBE component kind: 1 = Standard Module (.bas), 2 = Class Module (.cls). */
    componentKind: 1 | 2;
    title: string;
    description: string;
    defaultName: string;
    body: string;
}

export interface CustomModuleTemplate {
    id: string;
    title: string;
    description?: string;
    componentKind: 1 | 2;
    defaultName: string;
    body: string;
}

export interface RenderedModuleTemplate {
    name: string;
    source: string;
    componentKind: 1 | 2;
}

const BASE_TEMPLATES: readonly ModuleTemplateDef[] = [
    {
        id: 'utility',
        componentKind: 1,
        title: 'Utility Module',
        description: 'Standard module with Option Explicit and structured error handling',
        defaultName: 'ModUtility',
        body: [
            'Option Explicit',
            '',
            "''' <summary>{{NAME}} utility module.</summary>",
            'Public Sub RunTask()',
            '    On Error GoTo ErrHandler',
            '',
            "    ' TODO: implement task logic",
            '',
            'CleanExit:',
            '    Exit Sub',
            '',
            'ErrHandler:',
            '    MsgBox "Error " & Err.Number & " in {{NAME}}.RunTask: " & Err.Description, vbExclamation',
            '    Resume CleanExit',
            'End Sub',
        ].join('\r\n'),
    },
    {
        id: 'class',
        componentKind: 2,
        title: 'Class Module',
        description: 'Class module with Initialize/Terminate lifecycle hooks and encapsulated properties',
        defaultName: 'ClsRecord',
        body: [
            'Option Explicit',
            '',
            'Private mId As Long',
            'Private mName As String',
            '',
            'Private Sub Class_Initialize()',
            '    mId = 0',
            '    mName = vbNullString',
            'End Sub',
            '',
            'Private Sub Class_Terminate()',
            "    ' Release owned object references here",
            'End Sub',
            '',
            'Public Property Get Id() As Long',
            '    Id = mId',
            'End Property',
            '',
            'Public Property Let Id(ByVal value As Long)',
            '    mId = value',
            'End Property',
            '',
            'Public Property Get Name() As String',
            '    Name = mName',
            'End Property',
            '',
            'Public Property Let Name(ByVal value As String)',
            '    mName = value',
            'End Property',
        ].join('\r\n'),
    },
    {
        id: 'interface',
        componentKind: 2,
        title: 'Interface Class',
        description: 'Abstract interface contract to implement via Implements {{NAME}}',
        defaultName: 'IService',
        body: [
            'Option Explicit',
            '',
            "''' <summary>Interface contract {{NAME}}. Implement with: Implements {{NAME}}.</summary>",
            '',
            'Public Property Get ServiceName() As String',
            'End Property',
            '',
            'Public Function Execute(ByVal inputValue As Variant) As Boolean',
            'End Function',
        ].join('\r\n'),
    },
    {
        id: 'tests',
        componentKind: 1,
        title: 'Unit Test Module',
        description: 'XLIDE unit test module using @xlide-test and XlideAssert',
        defaultName: 'ModTests',
        body: [
            'Option Explicit',
            '',
            "'@xlide-test",
            'Public Sub TestExamplePasses()',
            '    Dim actual As Long',
            '    actual = 2 + 2',
            '    XlideAssert.AreEqual 4, actual, "2 + 2 should equal 4"',
            'End Sub',
        ].join('\r\n'),
    },
];

function buildEventsTemplate(host?: OfficeHostApp): ModuleTemplateDef {
    switch (host) {
        case 'excel':
            return {
                id: 'events',
                componentKind: 1,
                title: 'Worksheet Event Handler',
                description: 'Excel Worksheet_Change scaffold with Application.EnableEvents guard',
                defaultName: 'ModSheetEvents',
                body: [
                    'Option Explicit',
                    '',
                    "' Paste into a Worksheet code module to guard Worksheet_Change safely",
                    'Private Sub Worksheet_Change(ByVal Target As Range)',
                    '    On Error GoTo CleanExit',
                    '    Application.EnableEvents = False',
                    '',
                    '    If Not Intersect(Target, Me.Range("A1:A100")) Is Nothing Then',
                    "        ' Handle edited cells here",
                    '    End If',
                    '',
                    'CleanExit:',
                    '    Application.EnableEvents = True',
                    'End Sub',
                ].join('\r\n'),
            };
        case 'word':
            return {
                id: 'events',
                componentKind: 1,
                title: 'Document Event Handler',
                description: 'Word Document_Open and Document_Close lifecycle handlers',
                defaultName: 'ModDocEvents',
                body: [
                    'Option Explicit',
                    '',
                    "' Paste into ThisDocument to handle Word document lifecycle events",
                    'Private Sub Document_Open()',
                    '    On Error GoTo ErrHandler',
                    '',
                    "    ' Initialize document state on open",
                    '',
                    'CleanExit:',
                    '    Exit Sub',
                    '',
                    'ErrHandler:',
                    '    MsgBox "Error " & Err.Number & " in {{NAME}}.Document_Open: " & Err.Description, vbExclamation',
                    '    Resume CleanExit',
                    'End Sub',
                    '',
                    'Private Sub Document_Close()',
                    "    ' Clean up document resources before closing",
                    'End Sub',
                ].join('\r\n'),
            };
        case 'powerpoint':
            return {
                id: 'events',
                componentKind: 2,
                title: 'Application Event Class',
                description: 'PowerPoint WithEvents Application class with App_SlideShowBegin',
                defaultName: 'ClsAppEvents',
                body: [
                    'Option Explicit',
                    '',
                    "' Instantiate and assign `Set evt.App = Application` from a standard module",
                    'Public WithEvents App As PowerPoint.Application',
                    '',
                    'Private Sub App_SlideShowBegin(ByVal Wn As SlideShowWindow)',
                    '    On Error GoTo ErrHandler',
                    '',
                    "    ' Handle slide show start",
                    '',
                    'CleanExit:',
                    '    Exit Sub',
                    '',
                    'ErrHandler:',
                    '    MsgBox "Error " & Err.Number & " in {{NAME}}.App_SlideShowBegin: " & Err.Description, vbExclamation',
                    '    Resume CleanExit',
                    'End Sub',
                ].join('\r\n'),
            };
        case 'access':
            return {
                id: 'events',
                componentKind: 1,
                title: 'Form Event Handler',
                description: 'Access Form_Load and Form_Current event handlers',
                defaultName: 'ModFormEvents',
                body: [
                    'Option Explicit',
                    '',
                    "' Paste into an Access Form module to handle form lifecycle and record navigation",
                    'Private Sub Form_Load()',
                    '    On Error GoTo ErrHandler',
                    '',
                    "    ' Initialize form controls on load",
                    '',
                    'CleanExit:',
                    '    Exit Sub',
                    '',
                    'ErrHandler:',
                    '    MsgBox "Error " & Err.Number & " in {{NAME}}.Form_Load: " & Err.Description, vbExclamation',
                    '    Resume CleanExit',
                    'End Sub',
                    '',
                    'Private Sub Form_Current()',
                    "    ' Update UI state when moving to a record",
                    'End Sub',
                ].join('\r\n'),
            };
        default:
            return {
                id: 'events',
                componentKind: 1,
                title: 'Form Event Handler',
                description: 'Generic Form_Load and Form_Unload lifecycle event handlers',
                defaultName: 'ModFormEvents',
                body: [
                    'Option Explicit',
                    '',
                    "' Form lifecycle event handlers",
                    'Private Sub Form_Load()',
                    '    On Error GoTo ErrHandler',
                    '',
                    "    ' Initialize form state",
                    '',
                    'CleanExit:',
                    '    Exit Sub',
                    '',
                    'ErrHandler:',
                    '    MsgBox "Error " & Err.Number & " in {{NAME}}.Form_Load: " & Err.Description, vbExclamation',
                    '    Resume CleanExit',
                    'End Sub',
                    '',
                    'Private Sub Form_Unload(Cancel As Integer)',
                    "    ' Release resources or set Cancel = 1 to abort unload",
                    'End Sub',
                ].join('\r\n'),
            };
    }
}

/**
 * Returns the 5 curated built-in VBA module templates (`utility`, `class`,
 * `interface`, `tests`, `events`), with the `events` template tailored to the
 * active Office host (or VB6 fallback when `host` is undefined).
 */
export function getModuleTemplates(host?: OfficeHostApp): readonly ModuleTemplateDef[] {
    return [...BASE_TEMPLATES, buildEventsTemplate(host)];
}

/**
 * Sanitizes a proposed VBA module name into a valid Unicode-aware identifier
 * within VBA's 31-character limit and not colliding with VBA reserved words.
 */
export function sanitizeModuleName(raw: string, fallback: string): string {
    const cleaned = raw.trim().replace(/[^\p{L}\p{M}\p{N}_]/gu, '');
    if (!cleaned) {
        return fallback;
    }
    const truncated = cleaned.slice(0, VBA_MODULE_NAME_MAX_LENGTH);
    if (validateVbaModuleName(truncated) !== undefined) {
        return fallback;
    }
    return truncated;
}

/** Renders a built-in module template with sanitized `{{NAME}}` substitution. */
export function renderModuleTemplate(
    templateId: string,
    moduleName?: string,
    host?: OfficeHostApp,
): { template: ModuleTemplateDef; name: string; source: string; componentKind: 1 | 2 } | null {
    const template = getModuleTemplates(host).find((t) => t.id === templateId);
    if (!template) return null;
    const name = sanitizeModuleName(moduleName ?? '', template.defaultName);
    const source = template.body.replace(/\{\{NAME\}\}/g, name);
    return {
        template,
        name,
        source,
        componentKind: template.componentKind,
    };
}

/** Parses persisted custom module templates safely (JSON string, array, or `{ templates: [...] }`). */
export function parseCustomModuleTemplates(raw: unknown): CustomModuleTemplate[] {
    if (raw === null || raw === undefined) {
        return [];
    }
    let parsed: unknown = raw;
    if (typeof raw === 'string') {
        if (!raw.trim()) {
            return [];
        }
        try {
            parsed = JSON.parse(raw);
        } catch {
            return [];
        }
    }
    const list = Array.isArray(parsed)
        ? parsed
        : parsed && typeof parsed === 'object' && Array.isArray((parsed as { templates?: unknown }).templates)
          ? (parsed as { templates: unknown[] }).templates
          : null;
    if (!list) {
        return [];
    }

    const out: CustomModuleTemplate[] = [];
    const seen = new Set<string>();
    for (const item of list) {
        if (!item || typeof item !== 'object') continue;
        const rec = item as Record<string, unknown>;
        const id = typeof rec.id === 'string' ? rec.id.trim() : '';
        const title = typeof rec.title === 'string' ? rec.title.trim() : '';
        const body = typeof rec.body === 'string' ? rec.body : '';
        const kind: 1 | 2 = rec.componentKind === 2 ? 2 : 1;
        const defaultName =
            typeof rec.defaultName === 'string' && rec.defaultName.trim()
                ? rec.defaultName.trim()
                : title || 'ModCustom';
        const description =
            typeof rec.description === 'string' && rec.description.trim()
                ? rec.description.trim()
                : undefined;
        if (!id || !title || !body || seen.has(id.toLowerCase())) {
            continue;
        }
        seen.add(id.toLowerCase());
        out.push({
            id,
            title,
            ...(description ? { description } : {}),
            componentKind: kind,
            defaultName,
            body,
        });
    }
    return out;
}

/** Renders a custom module template with sanitized `{{NAME}}` substitution. */
export function renderCustomModuleTemplate(
    tpl: CustomModuleTemplate,
    moduleName?: string,
): RenderedModuleTemplate {
    const name = sanitizeModuleName(moduleName ?? '', tpl.defaultName);
    return {
        name,
        source: tpl.body.replace(/\{\{NAME\}\}/g, name),
        componentKind: tpl.componentKind,
    };
}
