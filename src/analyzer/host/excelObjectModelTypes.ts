// Shared Excel host object-model interfaces, type constants, and builder helpers.

import {
	EXCEL_REFERENCE_HARD_DIAGNOSTIC_TYPES,
	EXCEL_REFERENCE_MEMBER_SETS,
	EXCEL_REFERENCE_PROMOTED_TYPES,
	EXCEL_REFERENCE_PROVENANCE,
	EXCEL_REFERENCE_TYPE_DOCS,
} from './excelReferenceMembers';
import { officeReferenceTypeData } from './officeReferenceTypes';
import type { VbaDoc } from '../docs/docModel';

// Events are retained as a distinct metadata kind for future handler-authoring
// surfaces, but object access (`Workbook.EventName`) exposes only properties and
// methods through hostModel.getHostMembers().
export type HostMemberKind = 'property' | 'method' | 'event';

export interface HostMember {
	name: string;
	kind: HostMemberKind;
	/** Qualified host type this member returns, when stable (for chaining). */
	returns?: string;
	/** Candidate host types this member may return, when the object model is mixed. */
	returnsAnyOf?: readonly string[];
	/** Verified call signature from reference metadata, when available. */
	signature?: string;
	/**
	 * The type a property declares, as the type library states it. Distinct from
	 * `returns`, which names only a modelled object type so a member chain knows
	 * where to go next: `Range.Value` declares Variant, chains nowhere, and still
	 * hovers as `Value As Variant`.
	 */
	declaredType?: string;
	/**
	 * The read/write contract the type library states for a property. Methods
	 * carry none. Surfaced in hover so a caller sees that `Range.Row` cannot be
	 * assigned before they try.
	 */
	access?: 'read-only' | 'read/write' | 'write-only';
	/**
	 * The type library marks this member hidden or restricted (issue #56): the
	 * Object Browser keeps it behind "Show Hidden Members" and the VBE's own
	 * completion leaves it out. The model still CARRIES it - a model that is
	 * complete is the right model, and code that names one must still resolve
	 * and hover - so consumers filter on this flag rather than on a naming
	 * convention. The convention would not do: Excel's library flags 238
	 * members that have no leading underscore (ActiveMenuBar, Assistant,
	 * CheckBoxes ...), and a third-party library need not use underscores at all.
	 */
	hidden?: boolean;
	/**
	 * What the host's oracle can say about this member, when the model has
	 * one. VB6's oracle is twinBASIC, whose VB package source declares each
	 * member it implements: `implemented` means the oracle runs it,
	 * `unimplemented` means the oracle declares it for VB6 compatibility but
	 * does not run it (the member is still real VB6), and `absent` means the
	 * oracle does not know it at all, so no verdict from the oracle can vouch
	 * for the member. Absent for hosts with no oracle.
	 */
	oracle?: 'implemented' | 'unimplemented' | 'absent';
	/** Reference documentation rendered in completion, hover, and call tips. */
	doc?: VbaDoc;
}

export interface HostConstant {
	name: string;
	/** Host enum type this constant belongs to, e.g. "XlDirection". */
	type?: string;
	value?: string | number;
	source?: 'external' | 'verified';
	doc?: VbaDoc;
	/**
	 * The type library hides this constant (issue #1736): it compiles, so it
	 * is resolved, hovered and coloured, and it is never proposed.
	 */
	hidden?: boolean;
}

/**
 * An enumeration the host library declares. Its members are the entries of
 * `constants` whose `type` names it, so the two never disagree; this carries the
 * name itself, which VBA accepts as a declared type (`Dim k As XlAxisType`) and
 * as a qualifier (`XlAxisType.xlCategory`).
 */
export interface HostEnum {
	/** Bare display name, e.g. "XlAxisType". */
	displayName: string;
	/** The reference's description of the enumeration. */
	doc?: VbaDoc;
	/**
	 * The library it came from, stamped when models are merged so a label can
	 * name it. Absent in a single host's own model, where the model's host is
	 * the answer - an enum key carries no library the way a type key does.
	 */
	library?: string;
}

export interface HostType {
	/** Bare display name, e.g. "Worksheet". */
	displayName: string;
	/** Reference/source provenance for generated or promoted host metadata. */
	provenance?: string;
	/**
	 * The reference's own description, remarks and worked example for the type,
	 * rendered when a declaration's type name is hovered or completed. Distinct
	 * from `provenance`, which says where the metadata came from rather than
	 * what the type is.
	 */
	doc?: VbaDoc;
	/**
	 * True only when `members` is complete enough to prove a member is absent.
	 * Curated subsets must leave this false/undefined.
	 */
	exhaustive?: boolean;
	members: HostMember[];
}

export interface HostObjectModel {
	/** Provenance string shown in docs/verification map. */
	source: string;
	/**
	 * Application display name for origin labels ("Excel host method",
	 * "Word type"). Absent means Excel: the default model when no host is
	 * named is Excel's (issue #28).
	 */
	hostName?: string;
	/** Qualified type name (e.g. "Excel.Range") -> type metadata. */
	types: Record<string, HostType>;
	/** Lowercased type name as written in `As <type>` -> qualified type. */
	aliases: Record<string, string>;
	/** Host-injected global identifier (canonical casing) -> qualified type. */
	globals: Record<string, string>;
	/**
	 * Qualified name (in `types`) of the host's hidden Global interface, whose
	 * members VBA calls bare - Word's InchesToPoints, Excel's Union (issue
	 * #34). Absent when the host has none modelled.
	 */
	globalType?: string;
	/**
	 * The global objects of the libraries a project references, in reference
	 * order, whose members VBA binds bare after the host's own: Outlook's
	 * Application, so `Session` and `CreateItem` compile in a workbook that
	 * references Outlook. Set only on a merged model.
	 */
	referencedGlobalTypes?: readonly string[];
	/** Host enum constants, keyed by canonical name. */
	constants?: Record<string, HostConstant>;
	/**
	 * Host enumerations, keyed by canonical name. Separate from `types`, which
	 * holds object types: an enum is a VALUE type, so `Dim k As XlAxisType`
	 * declares a Long and chains nowhere, but the name must still resolve.
	 */
	enums?: Record<string, HostEnum>;
	/**
	 * Verified call signatures for callable members, keyed by qualified type
	 * then lowercased member name. Used by signature help (parameter info).
	 * Only members whose parameter list is transcribed from the Office VBA
	 * reference appear here; absence simply means no call tip is offered.
	 */
	memberSignatures?: Record<string, Record<string, string>>;
	/**
	 * A library whose interfaces are dispatch-only rather than dual, named by
	 * its type prefix, with the bare names of the types in it that are dual.
	 * The VBE refuses a Let to a read-only property of a dispatch-only type
	 * with "Wrong number of arguments or invalid property assignment", not
	 * "Can't assign to read-only property" (issue #198). Only Excel's library
	 * has them: 357 of its 388 dispatch interfaces are not dual, while the
	 * Word, PowerPoint, Access and Office interfaces VBA reaches all are.
	 */
	dispatchOnlyLibrary?: { prefix: string; dualTypes: readonly string[] };
}

export const WORKBOOK = 'Excel.Workbook';
export const WORKSHEET = 'Excel.Worksheet';
export const RANGE = 'Excel.Range';
export const APPLICATION = 'Excel.Application';
export const WORKBOOKS = 'Excel.Workbooks';
export const WORKSHEETS = 'Excel.Worksheets';
export const SHEETS = 'Excel.Sheets';
// Additional core Excel types, transcribed from the Excel COM type library and
// the Office VBA object-model reference to broaden member completion and enable
// deeper member-access chaining (e.g. Range.Font., ws.ListObjects(1).Range.).
export const WINDOW = 'Excel.Window';
export const WINDOWS = 'Excel.Windows';
export const NAME = 'Excel.Name';
export const NAMES = 'Excel.Names';
export const COMMENT = 'Excel.Comment';
export const COMMENTS = 'Excel.Comments';
export const LISTOBJECT = 'Excel.ListObject';
export const LISTOBJECTS = 'Excel.ListObjects';
export const LISTROW = 'Excel.ListRow';
export const LISTROWS = 'Excel.ListRows';
export const LISTCOLUMN = 'Excel.ListColumn';
export const LISTCOLUMNS = 'Excel.ListColumns';
export const PIVOTTABLE = 'Excel.PivotTable';
export const PIVOTTABLES = 'Excel.PivotTables';
export const PIVOTFIELD = 'Excel.PivotField';
export const PIVOTFIELDS = 'Excel.PivotFields';
export const PIVOTITEM = 'Excel.PivotItem';
export const PIVOTITEMS = 'Excel.PivotItems';
export const PIVOTCACHE = 'Excel.PivotCache';
export const PIVOTCACHES = 'Excel.PivotCaches';
export const PIVOTFILTER = 'Excel.PivotFilter';
export const PIVOTFILTERS = 'Excel.PivotFilters';
export const CALCULATEDFIELDS = 'Excel.CalculatedFields';
export const CALCULATEDITEMS = 'Excel.CalculatedItems';
export const CUBEFIELD = 'Excel.CubeField';
export const CUBEFIELDS = 'Excel.CubeFields';
export const QUERYTABLE = 'Excel.QueryTable';
export const QUERYTABLES = 'Excel.QueryTables';
export const PARAMETER = 'Excel.Parameter';
export const PARAMETERS = 'Excel.Parameters';
export const CHART = 'Excel.Chart';
export const CHARTS = 'Excel.Charts';
export const CHARTOBJECT = 'Excel.ChartObject';
export const CHARTOBJECTS = 'Excel.ChartObjects';
export const SERIESCOLLECTION = 'Excel.SeriesCollection';
export const FULLSERIESCOLLECTION = 'Excel.FullSeriesCollection';
export const SERIES = 'Excel.Series';
export const AXES = 'Excel.Axes';
export const AXIS = 'Excel.Axis';
export const AXISTITLE = 'Excel.AxisTitle';
export const CHARTFORMAT = 'Excel.ChartFormat';
export const TICKLABELS = 'Excel.TickLabels';
export const GRIDLINES = 'Excel.Gridlines';
export const DISPLAYUNITLABEL = 'Excel.DisplayUnitLabel';
export const LEADERLINES = 'Excel.LeaderLines';
export const ERRORBARS = 'Excel.ErrorBars';
export const POINTS = 'Excel.Points';
export const POINT = 'Excel.Point';
export const TRENDLINES = 'Excel.Trendlines';
export const TRENDLINE = 'Excel.Trendline';
export const DATALABELS = 'Excel.DataLabels';
export const DATALABEL = 'Excel.DataLabel';
export const SHAPE = 'Excel.Shape';
export const SHAPES = 'Excel.Shapes';
export const SHAPERANGE = 'Excel.ShapeRange';
export const GROUPSHAPES = 'Excel.GroupShapes';
export const COMMENTTHREADED = 'Excel.CommentThreaded';
export const COMMENTSTHREADED = 'Excel.CommentsThreaded';
export const SORT = 'Excel.Sort';
export const SORTFIELDS = 'Excel.SortFields';
export const SORTFIELD = 'Excel.SortField';
export const AUTOFILTER = 'Excel.AutoFilter';
export const FILTERS = 'Excel.Filters';
export const FILTER = 'Excel.Filter';
export const ICON = 'Excel.Icon';
export const ICONSET = 'Excel.IconSet';
export const ICONSETS = 'Excel.IconSets';
export const OLEOBJECT = 'Excel.OLEObject';
export const OLEOBJECTS = 'Excel.OLEObjects';
export const BUTTON = 'Excel.Button';
export const BUTTONS = 'Excel.Buttons';
export const CHECKBOX = 'Excel.CheckBox';
export const CHECKBOXES = 'Excel.CheckBoxes';
export const DROPDOWN = 'Excel.DropDown';
export const DROPDOWNS = 'Excel.DropDowns';
export const OPTIONBUTTON = 'Excel.OptionButton';
export const OPTIONBUTTONS = 'Excel.OptionButtons';
export const GROUPOBJECT = 'Excel.GroupObject';
export const GROUPOBJECTS = 'Excel.GroupObjects';
export const GROUPBOX = 'Excel.GroupBox';
export const GROUPBOXES = 'Excel.GroupBoxes';
export const LABEL = 'Excel.Label';
export const LABELS = 'Excel.Labels';
export const LISTBOX = 'Excel.ListBox';
export const LISTBOXES = 'Excel.ListBoxes';
export const SCROLLBAR = 'Excel.ScrollBar';
export const SCROLLBARS = 'Excel.ScrollBars';
export const SPINNER = 'Excel.Spinner';
export const SPINNERS = 'Excel.Spinners';
export const EDITBOX = 'Excel.EditBox';
export const EDITBOXES = 'Excel.EditBoxes';
export const TEXTBOX = 'Excel.TextBox';
export const TEXTBOXES = 'Excel.TextBoxes';
export const CONNECTIONS = 'Excel.Connections';
export const WORKBOOKCONNECTION = 'Excel.WorkbookConnection';
export const OLEDBCONNECTION = 'Excel.OLEDBConnection';
export const ODBCCONNECTION = 'Excel.ODBCConnection';
export const RANGES = 'Excel.Ranges';
export const MODELCONNECTION = 'Excel.ModelConnection';
export const WORKSHEETDATACONNECTION = 'Excel.WorksheetDataConnection';
export const TEXTCONNECTION = 'Excel.TextConnection';
export const DATAFEEDCONNECTION = 'Excel.DataFeedConnection';
export const MODELTABLES = 'Excel.ModelTables';
export const MODELTABLE = 'Excel.ModelTable';
export const CALCULATEDMEMBER = 'Excel.CalculatedMember';
export const CALCULATEDMEMBERS = 'Excel.CalculatedMembers';
export const MODELTABLECOLUMN = 'Excel.ModelTableColumn';
export const MODELTABLECOLUMNS = 'Excel.ModelTableColumns';
export const SLICERCACHE = 'Excel.SlicerCache';
export const SLICERCACHES = 'Excel.SlicerCaches';
export const SLICER = 'Excel.Slicer';
export const SLICERS = 'Excel.Slicers';
export const SLICERITEM = 'Excel.SlicerItem';
export const SLICERITEMS = 'Excel.SlicerItems';
export const SLICERCACHELEVEL = 'Excel.SlicerCacheLevel';
export const SLICERCACHELEVELS = 'Excel.SlicerCacheLevels';
export const SLICERPIVOTTABLES = 'Excel.SlicerPivotTables';
export const TIMELINESTATE = 'Excel.TimelineState';
export const TIMELINEVIEWSTATE = 'Excel.TimelineViewState';
export const FILLFORMAT = 'Excel.FillFormat';
export const LINEFORMAT = 'Excel.LineFormat';
export const TEXTFRAME = 'Excel.TextFrame';
export const TEXTFRAME2 = 'Excel.TextFrame2';
export const PICTUREFORMAT = 'Excel.PictureFormat';
export const SHADOWFORMAT = 'Excel.ShadowFormat';
export const THREEDFORMAT = 'Excel.ThreeDFormat';
export const CONNECTORFORMAT = 'Excel.ConnectorFormat';
export const CALLOUTFORMAT = 'Excel.CalloutFormat';
export const SHAPENODES = 'Excel.ShapeNodes';
export const SHAPENODE = 'Excel.ShapeNode';
export const COLORFORMAT = 'Excel.ColorFormat';
export const CHARTTITLE = 'Excel.ChartTitle';
export const CHARTAREA = 'Excel.ChartArea';
export const PLOTAREA = 'Excel.PlotArea';
export const LEGEND = 'Excel.Legend';
export const LEGENDENTRY = 'Excel.LegendEntry';
export const LEGENDENTRIES = 'Excel.LegendEntries';
export const LEGENDKEY = 'Excel.LegendKey';
export const CHARTGROUP = 'Excel.ChartGroup';
export const CHARTGROUPS = 'Excel.ChartGroups';
export const DATATABLE = 'Excel.DataTable';
export const WALLS = 'Excel.Walls';
export const FLOOR = 'Excel.Floor';
export const SERIESLINES = 'Excel.SeriesLines';
export const DOWNBARS = 'Excel.DownBars';
export const DROPLINES = 'Excel.DropLines';
export const HILOLINES = 'Excel.HiLoLines';
export const UPBARS = 'Excel.UpBars';
export const DATABAR = 'Excel.Databar';
export const COLORSCALE = 'Excel.ColorScale';
export const COLORSCALECRITERIA = 'Excel.ColorScaleCriteria';
export const COLORSCALECRITERION = 'Excel.ColorScaleCriterion';
export const ICONSETCONDITION = 'Excel.IconSetCondition';
export const ABOVEAVERAGE = 'Excel.AboveAverage';
export const TOP10 = 'Excel.Top10';
export const UNIQUEVALUES = 'Excel.UniqueValues';
export const CELLFORMAT = 'Excel.CellFormat';
export const DISPLAYFORMAT = 'Excel.DisplayFormat';
export const FORMATCOLOR = 'Excel.FormatColor';
export const CONDITIONVALUE = 'Excel.ConditionValue';
export const DATABARBORDER = 'Excel.DataBarBorder';
export const NEGATIVEBARFORMAT = 'Excel.NegativeBarFormat';
export const ICONCRITERIA = 'Excel.IconCriteria';
export const ICONCRITERION = 'Excel.IconCriterion';
export const DRAWINGOBJECTS = 'Excel.DrawingObjects';
export const DRAWING = 'Excel.Drawing';
export const DRAWINGS = 'Excel.Drawings';
export const PICTURE = 'Excel.Picture';
export const PICTURES = 'Excel.Pictures';
export const LINE = 'Excel.Line';
export const LINES = 'Excel.Lines';
export const RECTANGLE = 'Excel.Rectangle';
export const RECTANGLES = 'Excel.Rectangles';
export const OVAL = 'Excel.Oval';
export const OVALS = 'Excel.Ovals';
export const ARC = 'Excel.Arc';
export const ARCS = 'Excel.Arcs';
export const SPARKLINEGROUPS = 'Excel.SparklineGroups';
export const SPARKLINEGROUP = 'Excel.SparklineGroup';
export const SPARKLINE = 'Excel.Sparkline';
export const SPARKPOINTS = 'Excel.SparkPoints';
export const SPARKCOLOR = 'Excel.SparkColor';
export const SPARKAXES = 'Excel.SparkAxes';
export const SPARKHORIZONTALAXIS = 'Excel.SparkHorizontalAxis';
export const SPARKVERTICALAXIS = 'Excel.SparkVerticalAxis';
export const XMLMAP = 'Excel.XmlMap';
export const XMLMAPS = 'Excel.XmlMaps';
export const XPATH = 'Excel.XPath';
export const PUBLISHOBJECT = 'Excel.PublishObject';
export const PUBLISHOBJECTS = 'Excel.PublishObjects';
export const WEBOPTIONS = 'Excel.WebOptions';
export const DEFAULTWEBOPTIONS = 'Excel.DefaultWebOptions';
export const XMLNAMESPACE = 'Excel.XmlNamespace';
export const XMLNAMESPACES = 'Excel.XmlNamespaces';
export const XMLSCHEMA = 'Excel.XmlSchema';
export const XMLSCHEMAS = 'Excel.XmlSchemas';
export const XMLDATABINDING = 'Excel.XmlDataBinding';
export const FONT = 'Excel.Font';
export const INTERIOR = 'Excel.Interior';
export const BORDER = 'Excel.Border';
export const BORDERS = 'Excel.Borders';
export const AREAS = 'Excel.Areas';
export const HYPERLINK = 'Excel.Hyperlink';
export const HYPERLINKS = 'Excel.Hyperlinks';
export const FORMATCONDITION = 'Excel.FormatCondition';
export const FORMATCONDITIONS = 'Excel.FormatConditions';
export const WORKSHEETFUNCTION = 'Excel.WorksheetFunction';
export const STYLE = 'Excel.Style';
export const STYLES = 'Excel.Styles';
export const PAGESETUP = 'Excel.PageSetup';
export const VALIDATION = 'Excel.Validation';

export function p(name: string, returns?: string): HostMember {
	return { name, kind: 'property', returns };
}
export function pAny(name: string, returnsAnyOf: readonly string[]): HostMember {
	return { name, kind: 'property', returnsAnyOf };
}
/**
 * What ActiveSheet can be: the type library declares it Object because a
 * chart sheet can be active too (issue #114). A single Worksheet turned
 * `Set ch = ActiveSheet` and `ActiveSheet.ChartType` into false errors.
 */
export const ACTIVE_SHEET_TYPES: readonly string[] = ['Excel.Worksheet', 'Excel.Chart'];
/**
 * A global that is one of several types, spelled the way member access spells
 * a union receiver (`union:A|B`, see memberAccess.ts UNION_TYPE_PREFIX). The
 * prefix is repeated here rather than imported because memberAccess imports
 * this model at load time.
 */
export function unionTypeKey(types: readonly string[]): string {
	return `union:${types.join('|')}`;
}
export function m(name: string, returns?: string): HostMember {
	return { name, kind: 'method', returns };
}
/**
 * A property whose declared type this model states directly, for the few
 * members the reference dump cannot see: they live on Excel's hidden `_`
 * dispatch interfaces (`_Chart.Type`), which the introspection skips, so
 * nothing else would give them a type to hover.
 */
export function pDeclared(
	name: string,
	declaredType: string,
	access: HostMember['access'],
): HostMember {
	return { name, kind: 'property', declaredType, access };
}

export function mergeHostMembers(
	primary: readonly HostMember[],
	reference: readonly HostMember[],
): HostMember[] {
	const out: HostMember[] = [];
	const byName = new Map<string, HostMember>();
	for (const member of [...primary, ...reference]) {
		const key = member.name.toLowerCase();
		const existing = byName.get(key);
		if (existing) {
			enrichHostMember(existing, member);
			continue;
		}
		const copy = { ...member };
		byName.set(key, copy);
		out.push(copy);
	}
	return out;
}

function enrichHostMember(target: HostMember, source: HostMember): void {
	target.returns ??= source.returns;
	target.returnsAnyOf ??= source.returnsAnyOf;
	target.signature ??= source.signature;
	// The hand-written entries name a chaining type and nothing else, so the
	// generated declaration is where the declared type and read/write contract
	// come from - without this, Range.Value hovers bare.
	target.declaredType ??= source.declaredType;
	target.access ??= source.access;
	target.doc ??= source.doc;
}

export function referenceMembers(displayName: string): readonly HostMember[] {
	return EXCEL_REFERENCE_MEMBER_SETS[displayName] ?? [];
}

/**
 * Merges constant tables, later sets winning name collisions
 * (case-insensitive). Exported so every generated host model can lay its own
 * library's constants over the shared Office table the way Excel does.
 */
export function mergeHostConstants(
	...sets: Array<Readonly<Record<string, HostConstant>>>
): Record<string, HostConstant> {
	const out: Record<string, HostConstant> = {};
	const keysByLowerName = new Map<string, string>();
	for (const set of sets) {
		for (const constant of Object.values(set)) {
			const lowerName = constant.name.toLowerCase();
			const previousKey = keysByLowerName.get(lowerName);
			if (previousKey) {
				delete out[previousKey];
			}
			keysByLowerName.set(lowerName, constant.name);
			out[constant.name] = constant;
		}
	}
	return out;
}

const HOST_BOUND_OFFICE_TYPES = new Map<string, Record<string, HostType>>();

/**
 * The shared Office library's types, bound to the host that loaded them.
 *
 * The Office library has no Application class of its own - the host supplies it -
 * so every `Application` member across its 263 types is declared `As Object` and
 * a chain through one used to stop dead. Binding them to the host's own
 * Application is the same fact the VBE resolves at run time from the project's
 * references. Nothing else is rewritten: `Parent` stays generic because what
 * owns a shared Office object genuinely varies by call site.
 */
export function hostBoundOfficeTypes(applicationType: string): Record<string, HostType> {
	const cached = HOST_BOUND_OFFICE_TYPES.get(applicationType);
	if (cached) {
		return cached;
	}
	const source = officeReferenceTypeData().types;
	const bound: Record<string, HostType> = {};
	for (const [qualified, type] of Object.entries(source)) {
		const index = type.members.findIndex(
			(member) => member.name === 'Application' && !member.returns,
		);
		if (index < 0) {
			bound[qualified] = type;
			continue;
		}
		const members = type.members.slice();
		members[index] = { ...members[index], returns: applicationType };
		bound[qualified] = { ...type, members };
	}
	HOST_BOUND_OFFICE_TYPES.set(applicationType, bound);
	return bound;
}

export function promotedExcelReferenceProvenance(displayName: string): string {
	return EXCEL_REFERENCE_PROVENANCE[displayName] ?? `reference/excel/json/${displayName}.json`;
}

/**
 * Whether the reference dump carried this type's whole member list, so a
 * surface built from it is complete.
 *
 * Complete is not the same as closed. Most of Excel's object model is
 * extensible, and a name absent from an extensible type is deferred to
 * IDispatch rather than refused, so proving absence needs this AND
 * {@link excelTypeResolvesWhenCompiling}. The member-not-found gate asks for
 * both; a document module's own class asks only for this one, because the
 * class is closed whatever its host base is.
 */
export function promotedExcelReferenceExhaustive(displayName: string): boolean | undefined {
	return (EXCEL_REFERENCE_HARD_DIAGNOSTIC_TYPES as readonly string[]).includes(displayName)
		? true
		: undefined;
}

export function promotedExcelHostType(
	displayName: string,
	primary: readonly HostMember[],
): HostType {
	const doc = EXCEL_REFERENCE_TYPE_DOCS[displayName];
	return {
		displayName,
		provenance: promotedExcelReferenceProvenance(displayName),
		exhaustive: promotedExcelReferenceExhaustive(displayName),
		...(doc ? { doc } : {}),
		members: mergeHostMembers(primary, referenceMembers(displayName)),
	};
}

export function promotedExcelReferenceAliases(): Record<string, string> {
	const aliases: Record<string, string> = {};
	for (const displayName of EXCEL_REFERENCE_PROMOTED_TYPES) {
		aliases[displayName.toLowerCase()] = `Excel.${displayName}`;
	}
	return aliases;
}

export function promotedExcelHostTypes(displayNames: readonly string[]): Record<string, HostType> {
	const types: Record<string, HostType> = {};
	for (const displayName of displayNames) {
		types[`Excel.${displayName}`] = promotedExcelHostType(displayName, []);
	}
	return types;
}
