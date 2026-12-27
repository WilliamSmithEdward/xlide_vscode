// Rule: an event handler's declaration must match its event (issue #195).
// Measured in Excel 16.0 (build 20326, 2026-09-29): a handler that differs
// from its event is refused with "Procedure declaration does not match
// description of event or procedure having the same name".
//
//  - Each parameter's passing: `app_SheetChange(Sh As Object, ...)` is
//    refused, since the event passes Sh ByVal. An event's ByRef parameter,
//    `Cancel As Boolean`, may be written ByRef or plain, not ByVal.
//  - Each parameter's type: Variant, a missing As, or Worksheet for the
//    event's Object is refused. A library prefix is the same type
//    (`Excel.Range`), and an enum parameter may be declared As Long.
//  - The count, and no Optional or ParamArray in place of the event's own.
//  - A Sub: a Function of the event's name is refused.
//
// Names differ freely, and Public or Private both compile. The VBE checks a
// handler only when its body holds something: an empty one compiles
// whatever its declaration.
//
// The handlers judged: `<variable>_<Event>` for a WithEvents variable of an
// Office or MSForms class, a document module's own object (Workbook_,
// Worksheet_, Chart_, Word's Document_), a UserForm's (UserForm_) and its
// controls'. The events come from the type libraries
// (host/eventSignaturesData.ts).
//
// A WithEvents variable of a project class takes the events the class
// declares (issue #220, measured in Excel 16.0). The same checks hold, an
// empty handler compiles here too, and a parameter of a project Enum may be
// declared As Long.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { MemberCompletionContext } from '../../completion/memberAccess';
import type { ModuleNode, ParameterNode, ProcedureNode } from '../../parser/nodes';
import { HOST_EVENT_SIGNATURES } from '../../host/eventSignaturesData';
import { getHostType, resolveHostAlias } from '../../host/hostModel';
import { defTypeFor, isAccessDesignerClass } from '../../symbols/symbolModel';
import type { ModuleSymbolKind } from '../../symbols/symbolModel';
import type { AnalyzeModuleOptions, PushFn } from '../analysisContext';
import { normalizeType, sameByRefType } from '../typeInference';
import { activeModuleMembers } from '../walker';
import { t } from '../../i18n';

/** The events of each class, by lowercased qualified name, read once. */
const EVENTS_BY_CLASS = new Map<string, { name: string; events: Map<string, { name: string; params: string }> }>();
for (const [className, events] of Object.entries(HOST_EVENT_SIGNATURES)) {
	const byName = new Map<string, { name: string; params: string }>();
	for (const [event, params] of Object.entries(events)) {
		byName.set(event.toLowerCase(), { name: event, params });
	}
	EVENTS_BY_CLASS.set(className.toLowerCase(), { name: className, events: byName });
}

/**
 * The events VBA's own UserForm adds to FM20's, which the type library sweep
 * cannot see: a handler with parameters, or a QueryClose passing either one
 * ByVal or as another type, is refused (issue #226, measured in Excel 16.0).
 */
const VBA_USERFORM = 'VBA.UserForm';
EVENTS_BY_CLASS.set(VBA_USERFORM.toLowerCase(), {
	name: VBA_USERFORM,
	events: new Map(Object.entries({
		Initialize: '',
		Terminate: '',
		Activate: '',
		Deactivate: '',
		Resize: '',
		QueryClose: 'Cancel As Integer, CloseMode As Integer',
	}).map(([name, params]) => [name.toLowerCase(), { name, params }])),
});

/** A document module's own object: the prefix its handlers take, and its class. */
const DOCUMENT_OBJECTS: Readonly<Record<string, readonly [string, string]>> = {
	workbook: ['Workbook', 'Excel.Workbook'],
	worksheet: ['Worksheet', 'Excel.Worksheet'],
	chart: ['Chart', 'Excel.Chart'],
	document: ['Document', 'Word.Document'],
};

export function checkEventHandlerSignatures(
	mod: ModuleNode,
	moduleKind: ModuleSymbolKind,
	opts: AnalyzeModuleOptions,
	memberCtx: MemberCompletionContext,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
	/** The module's DefType letters, which type its handlers' untyped parameters. */
	defTypes?: ReadonlyMap<string, string>,
): void {
	// Each prefix a handler may take, with the classes whose events it raises.
	const sources = new Map<string, string[]>();
	const projectSources = new Map<string, { owner: string; events: Map<string, ProjectEvent> }>();
	const add = (prefix: string, ...classes: string[]): void => {
		const known = classes.filter((className) => EVENTS_BY_CLASS.has(className.toLowerCase()));
		if (known.length > 0) {
			sources.set(prefix.toLowerCase(), known);
		}
	};
	// A document module's own object. Its handlers are checked even when
	// empty, unlike a WithEvents variable's, a project class's or a form's
	// (issue #228, measured in Excel 16.0).
	const documentPrefixes = new Set<string>();
	const documentType = opts.documentType
		?? (opts.moduleName?.toLowerCase() === 'thisworkbook' ? 'workbook' : opts.moduleName?.toLowerCase() === 'thisdocument' ? 'document' : undefined);
	if (moduleKind === 'document' && documentType && DOCUMENT_OBJECTS[documentType]) {
		add(...DOCUMENT_OBJECTS[documentType]);
		documentPrefixes.add(DOCUMENT_OBJECTS[documentType][0].toLowerCase());
	}
	if (moduleKind === 'userform' && isAccessDesignerClass(opts.designerClass)) {
		// An Access form or report, and its controls, raise Access's events:
		// `Qty_BeforeUpdate(Cancel As Integer)` compiles there, and
		// `Form_BeforeUpdate(ByVal Cancel As Integer)` does not (issue #227).
		const designer = opts.designerClass!;
		addHostEvents(designer.toLowerCase() === 'access.report' ? 'Report' : 'Form', designer, memberCtx, sources);
		for (const control of opts.implicitMembers ?? []) {
			addHostEvents(control.name, control.eventClass ?? control.type, memberCtx, sources);
		}
	} else if (moduleKind === 'userform') {
		add('UserForm', 'MSForms.UserForm', VBA_USERFORM);
		// A control's handlers take its own events and the extender's
		// (Enter, Exit, BeforeUpdate, AfterUpdate).
		for (const control of opts.implicitMembers ?? []) {
			add(control.name, control.type, 'MSForms.Control');
		}
	}
	const procedures: ProcedureNode[] = [];
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'VariableGroup' && member.withEvents) {
			for (const decl of member.declarations) {
				const project = projectEventsOf(decl.asType, memberCtx);
				if (project) {
					projectSources.set(decl.name.toLowerCase(), project);
					continue;
				}
				const className = eventClassOf(decl.asType, memberCtx);
				if (className) {
					add(decl.name, className);
				} else if (decl.asType) {
					addHostEvents(decl.name, decl.asType, memberCtx, sources);
				}
			}
		} else if (member.kind === 'Procedure') {
			procedures.push(member);
		}
	}
	if (sources.size === 0 && projectSources.size === 0) {
		return;
	}
	const projectEnums = new Set((memberCtx.projectClassMembers ?? []).filter((type) => type.kind === 'enum').map((type) => type.name.toLowerCase()));
	for (const proc of procedures) {
		const lowerName = proc.name.toLowerCase();
		let matchedProject: { prefix: string; projectSource: NonNullable<ReturnType<typeof projectSources.get>>; projectEvent: NonNullable<ReturnType<NonNullable<ReturnType<typeof projectSources.get>>['events']['get']>> } | undefined;
		let matchedHost: { prefix: string; owner: NonNullable<ReturnType<typeof EVENTS_BY_CLASS.get>>; event: NonNullable<ReturnType<NonNullable<ReturnType<typeof EVENTS_BY_CLASS.get>>['events']['get']>> } | undefined;
		for (let idx = lowerName.lastIndexOf('_'); idx > 0; idx = lowerName.lastIndexOf('_', idx - 1)) {
			const prefix = lowerName.slice(0, idx);
			const eventName = lowerName.slice(idx + 1);
			const ps = projectSources.get(prefix);
			const pe = ps?.events.get(eventName);
			if (ps && pe) {
				matchedProject = { prefix, projectSource: ps, projectEvent: pe };
				break;
			}
			const classes = sources.get(prefix);
			const foundHost = classes
				?.map((className) => ({ owner: EVENTS_BY_CLASS.get(className.toLowerCase())!, event: EVENTS_BY_CLASS.get(className.toLowerCase())!.events.get(eventName) }))
				.find((entry) => entry.event !== undefined);
			if (foundHost?.event) {
				matchedHost = { prefix, owner: foundHost.owner, event: foundHost.event };
				break;
			}
		}
		if (matchedProject) {
			if (proc.body.length === 0 && !documentPrefixes.has(matchedProject.prefix)) {
				continue;
			}
			const { projectSource, projectEvent } = matchedProject;
			const problem = mismatch(proc, projectEvent.typed ?? parseEventParams(projectEvent.params), (type) => projectEnums.has(bareType(type)), defTypes);
			if (problem) {
				push(
					'eventHandlerSignature',
					t('vba.diag.eventHandlerSignatures.doesNotMatchTheEventThis', { name: proc.name, owner: projectSource.owner, name2: projectEvent.name, params: projectEvent.params, problem }),
					proc.nameSpan ?? proc.span,
				);
			}
			continue;
		}
		if (!matchedHost) {
			continue;
		}
		if (proc.body.length === 0 && !documentPrefixes.has(matchedHost.prefix)) {
			continue;
		}
		const found = { owner: matchedHost.owner, event: matchedHost.event };
		const problem = mismatch(proc, parseEventParams(found.event.params), (type) => /^(xl|wd|pp|mso|fm)[a-z]/i.test(type), defTypes);
		if (problem) {
			const owner = found.owner.name.slice(found.owner.name.indexOf('.') + 1);
			push(
				'eventHandlerSignature',
				t('vba.diag.eventHandlerSignatures.doesNotMatchTheEventThis', { name: proc.name, owner, name2: found.event.name, params: found.event.params, problem }),
				proc.nameSpan ?? proc.span,
			);
		}
	}
}

/**
 * The events a project class declares, when a WithEvents variable's type
 * names one: the project's types come before the libraries', as in VBA.
 */
function projectEventsOf(
	asType: string | undefined,
	memberCtx: MemberCompletionContext,
): { owner: string; events: Map<string, ProjectEvent> } | undefined {
	const trimmed = asType?.trim();
	// A library-qualified type (`Excel.Application`, `Word.Document`) names
	// that library's class, never a same-named class in this project.
	if (!trimmed || trimmed.includes('.')) {
		return undefined;
	}
	const bare = trimmed.toLowerCase();
	const type = bare ? (memberCtx.projectClassMembers ?? []).find((candidate) => candidate.name.toLowerCase() === bare) : undefined;
	if (!type) {
		return undefined;
	}
	const events = new Map<string, ProjectEvent>();
	for (const member of type.members) {
		const signature = member.signature ?? '';
		const open = signature.indexOf('(');
		if (member.kind === 'event' && open >= 0 && signature.endsWith(')')) {
			events.set(member.name.toLowerCase(), {
				name: member.name,
				params: signature.slice(open + 1, -1),
				...(member.eventParams ? {
					typed: member.eventParams.map((param) => ({ byVal: param.byVal === true, type: param.type ?? 'Variant', isArray: param.isArray })),
				} : {}),
			});
		}
	}
	return { owner: type.name, events };
}

/**
 * A project event: its parameters as written, for the message, and as VBA
 * types them, where an untyped one takes its own module's DefType.
 */
interface ProjectEvent {
	name: string;
	params: string;
	typed?: EventParam[];
}

/**
 * The events a host type declares in its object model, under the prefix a
 * handler takes: Access keeps its events there, read from MSACC.OLB with
 * ByVal where the library passes by value.
 */
function addHostEvents(prefix: string, type: string, memberCtx: MemberCompletionContext, sources: Map<string, string[]>): void {
	const resolved = resolveHostAlias(type, memberCtx.model) ?? type;
	const key = resolved.toLowerCase();
	if (!EVENTS_BY_CLASS.has(key)) {
		const events = new Map<string, { name: string; params: string }>();
		// The type's own list: the member index leaves events out.
		for (const member of getHostType(resolved, memberCtx.model)?.members ?? []) {
			const open = member.signature?.indexOf('(') ?? -1;
			if (member.kind === 'event' && member.signature && open >= 0 && member.signature.endsWith(')')) {
				events.set(member.name.toLowerCase(), { name: member.name, params: member.signature.slice(open + 1, -1) });
			}
		}
		if (events.size === 0) {
			return;
		}
		EVENTS_BY_CLASS.set(key, { name: resolved, events });
	}
	sources.set(prefix.toLowerCase(), [resolved]);
}

/** The class with events a WithEvents variable's declared type names, or undefined. */
function eventClassOf(asType: string | undefined, memberCtx: MemberCompletionContext): string | undefined {
	if (!asType) {
		return undefined;
	}
	const direct = EVENTS_BY_CLASS.get(asType.toLowerCase());
	if (direct) {
		return direct.name;
	}
	const resolved = resolveHostAlias(asType, memberCtx.model);
	return resolved && EVENTS_BY_CLASS.has(resolved.toLowerCase()) ? resolved : undefined;
}

interface EventParam {
	byVal: boolean;
	type: string;
	isArray: boolean;
}

function parseEventParams(params: string): EventParam[] {
	if (params.trim().length === 0) {
		return [];
	}
	return params.split(',').map((part) => {
		const text = part.trim();
		const typeMatch = /\sAs\s+(\S+)$/i.exec(text);
		const name = text.replace(/^(?:ByVal|ByRef)\s+/i, '').split(/\s/)[0];
		return { byVal: /^ByVal\s/i.test(text), type: typeMatch ? typeMatch[1] : 'Variant', isArray: name.endsWith('()') };
	});
}

/** Why the handler differs from the event, or undefined when it matches. */
function mismatch(
	proc: ProcedureNode,
	expected: readonly EventParam[],
	isEnum: (type: string) => boolean,
	defTypes: ReadonlyMap<string, string> | undefined,
): string | undefined {
	if (proc.procKind !== 'Sub') {
		return t('vba.phrase.eventHandlerSignatures.handlerIsSub');
	}
	const actual = proc.params;
	if (actual.length !== expected.length) {
		return expected.length === 1
			? t('vba.phrase.eventHandlerSignatures.paramCountMismatchSingular', { expected: expected.length, actual: actual.length })
			: t('vba.phrase.eventHandlerSignatures.paramCountMismatchPlural', { expected: expected.length, actual: actual.length });
	}
	for (let i = 0; i < actual.length; i++) {
		const param = actual[i];
		const want = expected[i];
		if (param.optional || param.paramArray) {
			return param.optional
				? t('vba.phrase.eventHandlerSignatures.paramOptional', { index: i + 1, name: param.name })
				: t('vba.phrase.eventHandlerSignatures.paramParamArray', { index: i + 1, name: param.name });
		}
		if (Boolean(param.isArray) !== want.isArray) {
			return param.isArray
				? t('vba.phrase.eventHandlerSignatures.paramIsArray', { index: i + 1, name: param.name })
				: t('vba.phrase.eventHandlerSignatures.paramNotArray', { index: i + 1, name: param.name });
		}
		if (param.byVal !== want.byVal) {
			return want.byVal
				? t('vba.phrase.eventHandlerSignatures.paramMustBeByVal', { index: i + 1, name: param.name })
				: t('vba.phrase.eventHandlerSignatures.paramMustBeByRef', { index: i + 1, name: param.name });
		}
		if (!sameType(param, want.type, isEnum, defTypes)) {
			return t('vba.phrase.eventHandlerSignatures.paramTypeMismatch', { index: i + 1, name: param.name, actual: declaredType(param, defTypes), expected: want.type });
		}
	}
	return undefined;
}

function declaredType(param: ParameterNode, defTypes: ReadonlyMap<string, string> | undefined): string {
	if (param.asType) {
		return param.asType;
	}
	if (param.typeSuffix) {
		return t('vba.phrase.eventHandlerSignatures.typeSuffixNote', { suffix: param.typeSuffix });
	}
	const defType = defTypeFor(defTypes, param.name);
	return defType ? t('vba.phrase.eventHandlerSignatures.defTypeNote', { type: defType }) : 'Variant';
}

/**
 * Whether a parameter's type is the event's. A library prefix names the same
 * type, LongPtr is LongLong in 64-bit Office, and an enum - an Office or
 * MSForms one (XlXmlExportResult, fmAction) or the project's own - may be
 * declared As Long but not As LongPtr, as measured.
 */
function sameType(param: ParameterNode, expected: string, isEnum: (type: string) => boolean, defTypes: ReadonlyMap<string, string> | undefined): boolean {
	const suffixTypes: Readonly<Record<string, string>> = { '%': 'integer', '&': 'long', '!': 'single', '#': 'double', '@': 'currency', '$': 'string' };
	// An untyped parameter takes the handler module's DefType, as the
	// event's does its own module's (issue #1493, measured in Excel, Word,
	// PowerPoint and Access 16.0): DefBool C makes `Cancel` the Boolean a
	// library event passes. A type character wins over both.
	const actual = param.asType
		? bareType(param.asType)
		: param.typeSuffix ? suffixTypes[param.typeSuffix] ?? '' : bareType(defTypeFor(defTypes, param.name) ?? 'Variant');
	const want = bareType(expected);
	if (sameByRefType(actual, want)) {
		return true;
	}
	return actual === 'long' && isEnum(expected);
}

function bareType(type: string): string {
	const bare = type.trim().slice(type.trim().lastIndexOf('.') + 1);
	return normalizeType(bare) ?? bare.toLowerCase();
}
