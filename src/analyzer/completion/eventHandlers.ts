// Module-scoped host event-handler completions.
//
// Host events are not callable object members in VBA; `ThisWorkbook.Open()`
// and `ActiveSheet.Change()` are invalid member calls. The editor still needs
// a first-class authoring path for the procedure declarations that VBE wires up
// by exact module/object prefix and signature.

import { parseModule } from '../parser/parseModule';
import type { EnumNode, ModuleMember, ProcedureNode, TypeNode } from '../parser/nodes';
import { isAccessDesignerClass, type ModuleSymbolKind } from '../symbols/symbolModel';
import type { HostMember, HostObjectModel } from '../host/excelObjectModel';
import { getHostEvents, getHostType } from '../host/hostModel';
import { lineStartAtAnyBreak } from '../../vbaSourceScan';
import { t } from '../i18n';
import { completionLineCursorContext } from './cursorContext';

export type EventHandlerDocumentType = 'workbook' | 'worksheet' | 'chart' | 'document' | 'userform';

export interface EventHandlerCompletionContext {
	moduleName?: string;
	moduleKind?: ModuleSymbolKind;
	documentType?: EventHandlerDocumentType;
	/**
	 * The host token, model, `Me` type and designer controls of the module.
	 * A VB6 form ('vb6') derives its stubs from these - Form_Load from the
	 * form's class, Command1_Click from each control's class, `Index As
	 * Integer` first for a control array - where an Office module reads a
	 * fixed table. An Access form or report derives its stubs the same way;
	 * `eventClass` names the class a member's events come from where that is
	 * not its `type` (a report's sections).
	 */
	host?: string;
	model?: HostObjectModel;
	meType?: string;
	implicitMembers?: readonly { name: string; type: string; array?: boolean; eventClass?: string }[];
}

export interface EventHandlerCompletion {
	name: string;
	signature: string;
	detail: string;
	documentation: string;
	insertText: string;
}

interface EventHandlerDefinition {
	name: string;
	params: string;
	/** The table owners are a fixed set; a VB6 form's and an Access design's are its own class and its controls' classes. */
	owner: 'Workbook' | 'Worksheet' | 'Chart' | 'Document' | 'UserForm' | string;
	description: string | (() => string);
}

function resolveEventDescription(description: EventHandlerDefinition['description']): string {
	return typeof description === 'function' ? description() : description;
}

export interface EventHandlerProcedureMatch {
	name: string;
	signature: string;
	owner: EventHandlerDefinition['owner'];
	documentType: EventHandlerDocumentType;
	description: string;
}

interface LineCompletionContext {
	currentWord: string;
	insertMode: 'fullProcedure' | 'declarationTail';
}

const WORKBOOK_EVENTS: readonly EventHandlerDefinition[] = [
	{
		name: 'Workbook_Open',
		params: '',
		owner: 'Workbook',
		description: () => t('vba.completion.event.workbookOpen'),
	},
	{
		name: 'Workbook_BeforeClose',
		params: 'Cancel As Boolean',
		owner: 'Workbook',
		description: () => t('vba.completion.event.workbookBeforeClose'),
	},
	{
		name: 'Workbook_BeforeSave',
		params: 'ByVal SaveAsUI As Boolean, Cancel As Boolean',
		owner: 'Workbook',
		description: () => t('vba.completion.event.workbookBeforeSave'),
	},
	{
		name: 'Workbook_BeforePrint',
		params: 'Cancel As Boolean',
		owner: 'Workbook',
		description: () => t('vba.completion.event.workbookBeforePrint'),
	},
	{
		name: 'Workbook_Activate',
		params: '',
		owner: 'Workbook',
		description: () => t('vba.completion.event.workbookActivate'),
	},
	{
		name: 'Workbook_Deactivate',
		params: '',
		owner: 'Workbook',
		description: () => t('vba.completion.event.workbookDeactivate'),
	},
	{
		name: 'Workbook_NewSheet',
		params: 'ByVal Sh As Object',
		owner: 'Workbook',
		description: () => t('vba.completion.event.workbookNewSheet'),
	},
	{
		name: 'Workbook_SheetChange',
		params: 'ByVal Sh As Object, ByVal Target As Range',
		owner: 'Workbook',
		description: () => t('vba.completion.event.workbookSheetChange'),
	},
	{
		name: 'Workbook_SheetCalculate',
		params: 'ByVal Sh As Object',
		owner: 'Workbook',
		description: () => t('vba.completion.event.workbookSheetCalculate'),
	},
	{
		name: 'Workbook_SheetSelectionChange',
		params: 'ByVal Sh As Object, ByVal Target As Range',
		owner: 'Workbook',
		description: () => t('vba.completion.event.workbookSheetSelectionChange'),
	},
];

const WORKSHEET_EVENTS: readonly EventHandlerDefinition[] = [
	{
		name: 'Worksheet_Change',
		params: 'ByVal Target As Range',
		owner: 'Worksheet',
		description: () => t('vba.completion.event.worksheetChange'),
	},
	{
		name: 'Worksheet_SelectionChange',
		params: 'ByVal Target As Range',
		owner: 'Worksheet',
		description: () => t('vba.completion.event.worksheetSelectionChange'),
	},
	{
		name: 'Worksheet_Calculate',
		params: '',
		owner: 'Worksheet',
		description: () => t('vba.completion.event.worksheetCalculate'),
	},
	{
		name: 'Worksheet_Activate',
		params: '',
		owner: 'Worksheet',
		description: () => t('vba.completion.event.worksheetActivate'),
	},
	{
		name: 'Worksheet_Deactivate',
		params: '',
		owner: 'Worksheet',
		description: () => t('vba.completion.event.worksheetDeactivate'),
	},
	{
		name: 'Worksheet_BeforeDoubleClick',
		params: 'ByVal Target As Range, Cancel As Boolean',
		owner: 'Worksheet',
		description: () => t('vba.completion.event.worksheetBeforeDoubleClick'),
	},
	{
		name: 'Worksheet_BeforeRightClick',
		params: 'ByVal Target As Range, Cancel As Boolean',
		owner: 'Worksheet',
		description: () => t('vba.completion.event.worksheetBeforeRightClick'),
	},
	{
		name: 'Worksheet_FollowHyperlink',
		params: 'ByVal Target As Hyperlink',
		owner: 'Worksheet',
		description: () => t('vba.completion.event.worksheetFollowHyperlink'),
	},
];

const CHART_EVENTS: readonly EventHandlerDefinition[] = [
	{
		name: 'Chart_Activate',
		params: '',
		owner: 'Chart',
		description: () => t('vba.completion.event.chartActivate'),
	},
	{
		name: 'Chart_Deactivate',
		params: '',
		owner: 'Chart',
		description: () => t('vba.completion.event.chartDeactivate'),
	},
	{
		name: 'Chart_Calculate',
		params: '',
		owner: 'Chart',
		description: () => t('vba.completion.event.chartCalculate'),
	},
	{
		name: 'Chart_Resize',
		params: '',
		owner: 'Chart',
		description: () => t('vba.completion.event.chartResize'),
	},
	{
		name: 'Chart_Select',
		params: 'ByVal ElementID As Long, ByVal Arg1 As Long, ByVal Arg2 As Long',
		owner: 'Chart',
		description: () => t('vba.completion.event.chartSelect'),
	},
	{
		name: 'Chart_SeriesChange',
		params: 'ByVal SeriesIndex As Long, ByVal PointIndex As Long',
		owner: 'Chart',
		description: () => t('vba.completion.event.chartSeriesChange'),
	},
	{
		name: 'Chart_BeforeDoubleClick',
		params: 'ByVal ElementID As Long, ByVal Arg1 As Long, ByVal Arg2 As Long, Cancel As Boolean',
		owner: 'Chart',
		description: () => t('vba.completion.event.chartBeforeDoubleClick'),
	},
	{
		name: 'Chart_BeforeRightClick',
		params: 'Cancel As Boolean',
		owner: 'Chart',
		description: () => t('vba.completion.event.chartBeforeRightClick'),
	},
	{
		name: 'Chart_MouseDown',
		params: 'ByVal Button As Long, ByVal Shift As Long, ByVal X As Long, ByVal Y As Long',
		owner: 'Chart',
		description: () => t('vba.completion.event.chartMouseDown'),
	},
	{
		name: 'Chart_MouseMove',
		params: 'ByVal Button As Long, ByVal Shift As Long, ByVal X As Long, ByVal Y As Long',
		owner: 'Chart',
		description: () => t('vba.completion.event.chartMouseMove'),
	},
	{
		name: 'Chart_MouseUp',
		params: 'ByVal Button As Long, ByVal Shift As Long, ByVal X As Long, ByVal Y As Long',
		owner: 'Chart',
		description: () => t('vba.completion.event.chartMouseUp'),
	},
];

/**
 * The events a UserForm's code-behind can handle, as the language reference's
 * Events page lists them (issue #41). Form code-behind previously offered no
 * event stubs at all, while a worksheet module offered its full set.
 */
const USERFORM_EVENTS: readonly EventHandlerDefinition[] = [
	{
		name: 'UserForm_Initialize',
		params: '',
		owner: 'UserForm',
		description: () => t('vba.completion.event.userFormInitialize'),
	},
	{
		name: 'UserForm_Activate',
		params: '',
		owner: 'UserForm',
		description: () => t('vba.completion.event.userFormActivate'),
	},
	{
		name: 'UserForm_Deactivate',
		params: '',
		owner: 'UserForm',
		description: () => t('vba.completion.event.userFormDeactivate'),
	},
	{
		name: 'UserForm_QueryClose',
		params: 'Cancel As Integer, CloseMode As Integer',
		owner: 'UserForm',
		description: () => t('vba.completion.event.userFormQueryClose'),
	},
	{
		name: 'UserForm_Resize',
		params: '',
		owner: 'UserForm',
		description: () => t('vba.completion.event.userFormResize'),
	},
	{
		name: 'UserForm_Terminate',
		params: '',
		owner: 'UserForm',
		description: () => t('vba.completion.event.userFormTerminate'),
	},
];

const DOCUMENT_EVENTS: readonly EventHandlerDefinition[] = [
	{
		name: 'Document_New',
		params: '',
		owner: 'Document',
		description: () => t('vba.completion.event.documentNew'),
	},
	{
		name: 'Document_Open',
		params: '',
		owner: 'Document',
		description: () => t('vba.completion.event.documentOpen'),
	},
	{
		name: 'Document_Close',
		params: '',
		owner: 'Document',
		description: () => t('vba.completion.event.documentClose'),
	},
	{
		name: 'Document_ContentControlAfterAdd',
		params: 'ByVal NewContentControl As ContentControl, ByVal InUndoRedo As Boolean',
		owner: 'Document',
		description: () => t('vba.completion.event.documentContentControlAfterAdd'),
	},
	{
		name: 'Document_ContentControlBeforeDelete',
		params: 'ByVal OldContentControl As ContentControl, ByVal InUndoRedo As Boolean',
		owner: 'Document',
		description: () => t('vba.completion.event.documentContentControlBeforeDelete'),
	},
	{
		name: 'Document_ContentControlOnEnter',
		params: 'ByVal ContentControl As ContentControl',
		owner: 'Document',
		description: () => t('vba.completion.event.documentContentControlOnEnter'),
	},
	{
		name: 'Document_ContentControlOnExit',
		params: 'ByVal ContentControl As ContentControl, Cancel As Boolean',
		owner: 'Document',
		description: () => t('vba.completion.event.documentContentControlOnExit'),
	},
	{
		name: 'Document_ContentControlBeforeStoreUpdate',
		params: 'ByVal ContentControl As ContentControl, Content As String',
		owner: 'Document',
		description: () => t('vba.completion.event.documentContentControlBeforeStoreUpdate'),
	},
	{
		name: 'Document_ContentControlBeforeContentUpdate',
		params: 'ByVal ContentControl As ContentControl, Content As String',
		owner: 'Document',
		description: () => t('vba.completion.event.documentContentControlBeforeContentUpdate'),
	},
	{
		name: 'Document_BuildingBlockInsert',
		params: 'ByVal Range As Range, ByVal Name As String, ByVal Category As String, ByVal Blocktype As String, ByVal Template As String',
		owner: 'Document',
		description: () => t('vba.completion.event.documentBuildingBlockInsert'),
	},
	{
		name: 'Document_Sync',
		params: 'ByVal SyncEventType As Office.MsoSyncEventType',
		owner: 'Document',
		description: () => t('vba.completion.event.documentSync'),
	},
];

/**
 * The two events every class module raises, which the VBE lists under the
 * Class object. Only a class module lists them: a document module, a UserForm
 * and an Access form or report list their own object instead.
 */
const CLASS_EVENTS: readonly EventHandlerDefinition[] = [
	{
		name: 'Class_Initialize',
		params: '',
		owner: 'Class',
		description: () => t('vba.completion.event.classInitialize'),
	},
	{
		name: 'Class_Terminate',
		params: '',
		owner: 'Class',
		description: () => t('vba.completion.event.classTerminate'),
	},
];

/**
 * Resolves event-procedure stub completions at module level.
 *
 * Results are intentionally scoped by the module being edited. A class module
 * is offered only its own Class_Initialize and Class_Terminate, and a standard
 * module nothing: a `Workbook_Open` there is an ordinary procedure, not a wired
 * event handler.
 */
export function resolveEventHandlerCompletions(
	source: string,
	offset: number,
	ctx: EventHandlerCompletionContext = {},
): EventHandlerCompletion[] {
	if (ctx.moduleKind !== 'document' && ctx.moduleKind !== 'userform' && ctx.moduleKind !== 'class') {
		return [];
	}

	const line = lineCompletionContext(source, offset);
	if (!line) {
		return [];
	}

	const prefix = line.currentWord.toLowerCase();
	const documentType = eventHandlerDocumentTypeForContext(ctx);
	// An Access form raises Form_Load and AddLine_Click, not
	// UserForm_Initialize, so it never reads the UserForm table.
	const definitions = ctx.moduleKind === 'class'
		? CLASS_EVENTS
		: isAccessDesignerClass(ctx.meType)
			? accessEventDefinitions(ctx, prefix)
			: ctx.host === 'vb6' ? vb6EventDefinitions(ctx, prefix) : definitionsForDocumentType(documentType);
	// No handler can match this prefix, so source/scope facts cannot affect output.
	const matching = prefix ? definitions.filter((def) => def.name.toLowerCase().startsWith(prefix)) : definitions;
	if (matching.length === 0) {
		return [];
	}

	const parsed = parseModule(source);
	const blocks = parsed.members.filter((m): m is ProcedureNode | TypeNode | EnumNode =>
		m.kind === 'Procedure' || m.kind === 'Type' || m.kind === 'Enum');
	// Event handlers can only be declared at module level, so bail whenever the
	// cursor sits inside a procedure, Type or Enum body — including an OPEN one
	// whose span may only cover the header (its body runs to the next member /
	// module end), which would otherwise let us offer an invalid nested stub.
	if (insideBlockBody(parsed.members, blocks, offset, lineStartAtAnyBreak(source, offset), source.length)) {
		return [];
	}

	const existing = new Set(
		blocks
			.filter((block) => block.kind === 'Procedure')
			.map((proc) => proc.name.toLowerCase())
			.filter((name) => name.length > 0),
	);

	return matching
		.filter((def) => !existing.has(def.name.toLowerCase()))
		.map((def) => toCompletion(def, line.insertMode));
}

export function eventHandlerDocumentTypeForContext(
	ctx: EventHandlerCompletionContext,
): EventHandlerDocumentType | undefined {
	if (ctx.moduleKind === 'userform') {
		return 'userform';
	}
	if (ctx.moduleKind !== 'document') {
		return undefined;
	}
	return ctx.documentType ?? inferDocumentType(ctx.moduleName);
}

export function eventHandlerProcedureForName(
	name: string,
): EventHandlerProcedureMatch | undefined {
	const definition = ALL_EVENT_DEFINITIONS.find(
		(def) => def.name.toLowerCase() === name.toLowerCase(),
	);
	if (!definition) {
		return undefined;
	}
	const documentType = documentTypeForOwner(definition.owner);
	if (!documentType) {
		return undefined;
	}
	return {
		name: definition.name,
		signature: `${definition.name}(${definition.params})`,
		owner: definition.owner,
		documentType,
		description: resolveEventDescription(definition.description),
	};
}

function definitionsForDocumentType(
	documentType: EventHandlerDocumentType | undefined,
): readonly EventHandlerDefinition[] {
	switch (documentType) {
		case 'workbook':
			return WORKBOOK_EVENTS;
		case 'worksheet':
			return WORKSHEET_EVENTS;
		case 'chart':
			return CHART_EVENTS;
		case 'document':
			return DOCUMENT_EVENTS;
		case 'userform':
			return USERFORM_EVENTS;
		default:
			return [];
	}
}

const ALL_EVENT_DEFINITIONS: readonly EventHandlerDefinition[] = [
	...WORKBOOK_EVENTS,
	...WORKSHEET_EVENTS,
	...CHART_EVENTS,
	...DOCUMENT_EVENTS,
];

/** Any event under `owner_` can match only these overlapping prefixes. */
function canMatchHandlerOwner(owner: string, prefix: string): boolean {
	const lead = `${owner}_`.toLowerCase();
	return lead.startsWith(prefix) || prefix.startsWith(lead);
}

/**
 * The event stubs a VB6 form can declare: its own class's events under the
 * `Form_` (or `MDIForm_`) prefix the VB6 IDE uses whatever the form is
 * named, then each designer control's events under the control's name. A
 * control array's handlers take `Index As Integer` first, as the IDE
 * writes them. Nothing comes from a table: the model's events (transcribed
 * from twinBASIC's documentation) are the only source, so a type the model
 * lacks offers no stubs rather than wrong ones.
 */
function vb6EventDefinitions(ctx: EventHandlerCompletionContext, prefix: string): EventHandlerDefinition[] {
	const model = ctx.model;
	if (!model || ctx.moduleKind !== 'userform') {
		return [];
	}
	const formType = ctx.meType?.includes('|') ? ctx.meType.slice(ctx.meType.lastIndexOf('|') + 1) : ctx.meType ?? 'VB.Form';
	const out: EventHandlerDefinition[] = [];
	const handlerPrefix = getHostType(formType, model)?.displayName === 'MDIForm' ? 'MDIForm' : 'Form';
	if (canMatchHandlerOwner(handlerPrefix, prefix)) {
		for (const event of getHostEvents(formType, model)) {
			out.push(vb6Definition(handlerPrefix, event, getHostType(formType, model)?.displayName ?? formType, false));
		}
	}
	for (const control of ctx.implicitMembers ?? []) {
		if (!canMatchHandlerOwner(control.name, prefix)) {
			continue;
		}
		const owner = getHostType(control.type, model)?.displayName ?? control.type;
		for (const event of getHostEvents(control.type, model)) {
			out.push(vb6Definition(control.name, event, owner, control.array === true));
		}
	}
	return out;
}

function vb6Definition(prefix: string, event: HostMember, owner: string, indexed: boolean): EventHandlerDefinition {
	const params = (event.doc?.params ?? []).map((param) => `${param.name} As ${param.type ?? 'Variant'}`);
	if (indexed) {
		params.unshift('Index As Integer');
	}
	return {
		name: `${prefix}_${event.name}`,
		params: params.join(', '),
		owner,
		description: event.doc?.summary ?? '',
	};
}

/**
 * The event stubs the code behind an Access form or report can declare: the
 * design's own events under `Form_` or `Report_`, which Access uses whatever
 * the design is named, then each section's and control's under its name. The
 * engine hands each member over under the name VBA knows it by, so `Order
 * Date` arrives as `Order_Date` and its handler is `Order_Date_Click`.
 *
 * Nothing comes from a table. The model's events are read from the Access
 * type library, each with the parameter list the VBE writes - `ByVal` and all,
 * which VBA checks: Form_MouseWheel takes `ByVal Page As Boolean` and
 * Form_Unload a plain `Cancel As Integer`, and either declared the other way
 * does not compile. So a type the model lacks, or an event it carries no
 * parameter list for, offers no stub rather than a wrong one.
 */
function accessEventDefinitions(ctx: EventHandlerCompletionContext, prefix: string): EventHandlerDefinition[] {
	const model = ctx.model;
	if (!model || !ctx.meType) {
		return [];
	}
	const out: EventHandlerDefinition[] = [];
	const design = getHostType(ctx.meType, model)?.displayName;
	if (design && canMatchHandlerOwner(design, prefix)) {
		for (const event of getHostEvents(ctx.meType, model)) {
			pushAccessDefinition(out, design, event, design);
		}
	}
	for (const member of ctx.implicitMembers ?? []) {
		if (!canMatchHandlerOwner(member.name, prefix)) {
			continue;
		}
		const owner = getHostType(member.type, model)?.displayName ?? member.type;
		for (const event of getHostEvents(member.eventClass ?? member.type, model)) {
			pushAccessDefinition(out, member.name, event, owner);
		}
	}
	return out;
}

function pushAccessDefinition(out: EventHandlerDefinition[], prefix: string, event: HostMember, owner: string): void {
	const open = event.signature?.indexOf('(') ?? -1;
	const close = event.signature?.lastIndexOf(')') ?? -1;
	if (!event.signature || open < 0 || close < open) {
		return;
	}
	out.push({
		name: `${prefix}_${event.name}`,
		params: event.signature.slice(open + 1, close),
		owner,
		description: event.doc?.summary ?? '',
	});
}

function documentTypeForOwner(
	owner: EventHandlerDefinition['owner'],
): EventHandlerDocumentType | undefined {
	switch (owner) {
		case 'Workbook':
			return 'workbook';
		case 'Worksheet':
			return 'worksheet';
		case 'Chart':
			return 'chart';
		case 'Document':
			return 'document';
		case 'UserForm':
			return 'userform';
		default:
			return undefined;
	}
}

function inferDocumentType(moduleName: string | undefined): EventHandlerDocumentType {
	const lower = moduleName?.toLowerCase() ?? '';
	if (lower === 'thisworkbook') {
		return 'workbook';
	}
	if (lower === 'thisdocument') {
		return 'document';
	}
	if (/^chart\d*$/i.test(moduleName ?? '')) {
		return 'chart';
	}
	return 'worksheet';
}

/**
 * True when `offset` falls inside any procedure, Type or Enum body. A closed
 * block is bounded by its own span; an open one (no End Sub yet) has its body
 * run from its header start to the start of the next module member, or through
 * the module end, since its parsed span may only cover the header line.
 */
function insideBlockBody(
	members: readonly ModuleMember[],
	blocks: readonly (ProcedureNode | TypeNode | EnumNode)[],
	offset: number,
	caretLineStart: number,
	moduleEnd: number,
): boolean {
	let memberStarts: number[] | undefined;
	let searchedOpenBoundary = false;
	return blocks.some((block) => {
		if (block.closed) {
			return offset >= block.span.start && offset <= block.span.end;
		}
		const start = block.span.start;
		// The header's own row is not its body: `Private Sub Workbook_O|` still
		// completes its name, whatever follows it.
		if (offset < start || caretLineStart <= start) {
			return false;
		}
		let bodyEnd: number;
		if (!searchedOpenBoundary) {
			// One open block needs no index, including an early body hit.
			searchedOpenBoundary = true;
			bodyEnd = moduleEnd;
			for (const member of members) {
				const memberStart = member.span.start;
				if (memberStart > start && memberStart < bodyEnd) {
					bodyEnd = memberStart;
				}
			}
		} else {
			// Recovery can leave many open blocks. Build later boundaries
			// once, instead of rescanning all members for every block.
			memberStarts ??= members.map((member) => member.span.start).sort((a, b) => a - b);
			bodyEnd = nextMemberStartAfter(memberStarts, start, moduleEnd);
		}
		// A body that runs to the module end includes a caret at the end.
		return offset < bodyEnd || bodyEnd === moduleEnd;
	});
}

/** First sorted member start strictly after `start`, capped at module end. */
function nextMemberStartAfter(
	memberStarts: readonly number[],
	start: number,
	moduleEnd: number,
): number {
	let lo = 0;
	let hi = memberStarts.length;
	while (lo < hi) {
		const mid = lo + Math.floor((hi - lo) / 2);
		if (memberStarts[mid] <= start) {
			lo = mid + 1;
		} else {
			hi = mid;
		}
	}
	return Math.min(memberStarts[lo] ?? moduleEnd, moduleEnd);
}

function lineCompletionContext(source: string, offset: number): LineCompletionContext | undefined {
	const safeOffset = Math.max(0, Math.min(offset, source.length));
	const lineStart = lineStartAtAnyBreak(source, safeOffset);
	const prefix = source.slice(lineStart, safeOffset);
	const wordMatch = /[\p{L}_][\p{L}\p{M}\p{N}_]*$/u.exec(prefix);
	const currentWord = wordMatch?.[0] ?? '';
	const beforeWord = wordMatch ? prefix.slice(0, wordMatch.index) : prefix;

	const insertMode = /^\s*$/.test(beforeWord) ? 'fullProcedure'
		: /^\s*Private\s+Sub\s+$/i.test(beforeWord) ? 'declarationTail' : undefined;
	// A row continued from the one above (`Const Limit = _`) is not a
	// statement start, so no procedure can be declared there.
	if (!insertMode || (lineStart > 0 && completionLineCursorContext(source, safeOffset).statementStart < lineStart)) {
		return undefined;
	}
	return { currentWord, insertMode };
}

function toCompletion(
	definition: EventHandlerDefinition,
	insertMode: LineCompletionContext['insertMode'],
): EventHandlerCompletion {
	const signature = `${definition.name}(${definition.params})`;
	// A snippet's tab is one indentation level in the editor's own settings.
	const insertText =
		insertMode === 'declarationTail'
			? `${signature}\n\t$0\nEnd Sub`
			: `Private Sub ${signature}\n\t$0\nEnd Sub`;
	return {
		name: definition.name,
		signature,
		detail: t('vba.completion.eventHandlerDetail', { owner: definition.owner }),
		documentation: resolveEventDescription(definition.description),
		insertText,
	};
}
