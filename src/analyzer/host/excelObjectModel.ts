// Excel host object-model metadata for member completion.
//
// SOURCE OF TRUTH: the member names below are transcribed from the official
// Microsoft Office VBA object-model reference (learn.microsoft.com/office/vba/
// api/excel.*), verified on 2026-05-30, plus generated Excel reference dumps
// checked into src/analyzer/host/excelReferenceMembers.ts. Promoted generated
// types feed completion, hover, signature help, and receiver chains; only the
// hard-diagnostic subset is marked exhaustive for member-not-found. The
// remaining curated types are common member-completion and receiver-chain
// helpers. Return types are provided only for members whose result type is stable and
// documented, to enable member-access chaining (e.g. ws.Range(...).Offset(...).).
//
// This data is host metadata, NOT VBA language grammar. Per
// docs/xlide_vba_language_service_roadmap.md it must never override core
// MS-VBAL language resolution. LLM-generated member lists are never used here.

import { enumsFromLibrary } from './enumLibrary';
import {
	EXCEL_REFERENCE_ENUM_CONSTANTS,
	EXCEL_REFERENCE_ENUMS,
	EXCEL_REFERENCE_HARD_DIAGNOSTIC_TYPES,
	EXCEL_REFERENCE_PROMOTED_TYPES,
	EXCEL_WORKBOOK_REFERENCE_PROVENANCE,
} from './excelReferenceMembers';
import { OFFICE_REFERENCE_ENUM_CONSTANTS, OFFICE_REFERENCE_ENUMS } from './officeReferenceConstants';
import { MSFORMS_REFERENCE_ENUM_CONSTANTS } from './msformsReferenceMembers';
import { officeReferenceTypeData } from './officeReferenceTypes';
import { buildExcelCoreTypes } from './excelObjectModelCoreTypes';
import { buildExcelVisualTypes } from './excelObjectModelVisualTypes';
import { buildExcelFormatTypes } from './excelObjectModelFormatTypes';
import {
	type HostObjectModel,
	ACTIVE_SHEET_TYPES,
	unionTypeKey,
	promotedExcelReferenceAliases,
	promotedExcelHostTypes,
	mergeHostConstants,
	hostBoundOfficeTypes,
	WORKBOOK,
	WORKSHEET,
	RANGE,
	APPLICATION,
	WORKBOOKS,
	WORKSHEETS,
	SHEETS,
	WINDOW,
	WINDOWS,
	NAME,
	NAMES,
	COMMENT,
	COMMENTS,
	LISTOBJECT,
	LISTOBJECTS,
	LISTROW,
	LISTROWS,
	LISTCOLUMN,
	LISTCOLUMNS,
	PIVOTTABLE,
	PIVOTTABLES,
	CHART,
	CHARTS,
	CHARTOBJECT,
	CHARTOBJECTS,
	SHAPE,
	SHAPES,
	GROUPSHAPES,
	FONT,
	INTERIOR,
	BORDER,
	BORDERS,
	AREAS,
	HYPERLINK,
	HYPERLINKS,
	FORMATCONDITION,
	FORMATCONDITIONS,
	WORKSHEETFUNCTION,
	STYLE,
	STYLES,
	PAGESETUP,
	VALIDATION,
} from './excelObjectModelTypes';

export type {
	HostConstant,
	HostEnum,
	HostMember,
	HostMemberKind,
	HostObjectModel,
	HostType,
} from './excelObjectModelTypes';
export { hostBoundOfficeTypes, mergeHostConstants } from './excelObjectModelTypes';

let EXCEL_OBJECT_MODEL_CACHE: HostObjectModel | undefined;

/**
 * Lazily builds the Excel host object model on first access so the
 * generated-table merge (229 types, ~5,900 member copies) is not paid at
 * extension startup.
 */
export function getExcelObjectModel(): HostObjectModel {
	EXCEL_OBJECT_MODEL_CACHE ??= buildExcelObjectModel();
	return EXCEL_OBJECT_MODEL_CACHE;
}

const buildExcelObjectModel = (): HostObjectModel => ({
	source: `Office VBA object-model reference (learn.microsoft.com) + Excel COM type library, verified 2026-05-30; promoted Excel and Office reference enum constants; promoted Excel reference metadata for ${EXCEL_REFERENCE_PROMOTED_TYPES.join(', ')}; hard member-not-found diagnostics limited to ${EXCEL_REFERENCE_HARD_DIAGNOSTIC_TYPES.join(', ')}; Workbook dump ${EXCEL_WORKBOOK_REFERENCE_PROVENANCE}`,
	hostName: 'Excel',
	globalType: 'Excel.Global',
	aliases: {
		// The shared Office library first, so Excel's own names win any overlap.
		...officeReferenceTypeData().aliases,
		...promotedExcelReferenceAliases(),
		workbook: WORKBOOK,
		worksheet: WORKSHEET,
		range: RANGE,
		application: APPLICATION,
		workbooks: WORKBOOKS,
		worksheets: WORKSHEETS,
		sheets: SHEETS,
		window: WINDOW,
		windows: WINDOWS,
		name: NAME,
		names: NAMES,
		comment: COMMENT,
		comments: COMMENTS,
		listobject: LISTOBJECT,
		listobjects: LISTOBJECTS,
		listrow: LISTROW,
		listrows: LISTROWS,
		listcolumn: LISTCOLUMN,
		listcolumns: LISTCOLUMNS,
		pivottable: PIVOTTABLE,
		pivottables: PIVOTTABLES,
		chart: CHART,
		charts: CHARTS,
		chartobject: CHARTOBJECT,
		chartobjects: CHARTOBJECTS,
		shape: SHAPE,
		shapes: SHAPES,
		font: FONT,
		interior: INTERIOR,
		border: BORDER,
		borders: BORDERS,
		areas: AREAS,
		hyperlink: HYPERLINK,
		hyperlinks: HYPERLINKS,
		formatcondition: FORMATCONDITION,
		formatconditions: FORMATCONDITIONS,
		worksheetfunction: WORKSHEETFUNCTION,
		style: STYLE,
		styles: STYLES,
		pagesetup: PAGESETUP,
		validation: VALIDATION,
	},
	globals: {
		ThisWorkbook: WORKBOOK,
		ActiveWorkbook: WORKBOOK,
		ActiveSheet: unionTypeKey(ACTIVE_SHEET_TYPES),
		ActiveCell: RANGE,
		// The library declares Selection Object: it is whatever is selected, a
		// Range, a Shape, a ChartArea (issue #114). Typing it Range made
		// `Set ca = Selection` a false mismatch; as Object it is a name to
		// complete and a value any object variable can take.
		Selection: 'Object',
		Application: APPLICATION,
		Cells: RANGE,
		Range: RANGE,
		Workbooks: WORKBOOKS,
		Worksheets: WORKSHEETS,
		Sheets: SHEETS,
	},
	constants: mergeHostConstants(
		OFFICE_REFERENCE_ENUM_CONSTANTS,
		// The forms library is referenced by every project carrying a UserForm,
		// and fm* names are legal anywhere in it (issue #41).
		MSFORMS_REFERENCE_ENUM_CONSTANTS,
		EXCEL_REFERENCE_ENUM_CONSTANTS,
	),
	// The host's own enumerations win a shared name, the way its constants do.
	enums: { ...enumsFromLibrary(OFFICE_REFERENCE_ENUMS, 'Office'), ...EXCEL_REFERENCE_ENUMS },
	types: {
		// A Shape's TextFrame2 hands back an Office TextRange2; without the
		// shared library's types the chain dead-ends at that hop.
		...hostBoundOfficeTypes(APPLICATION),
		...promotedExcelHostTypes(EXCEL_REFERENCE_PROMOTED_TYPES),
		...buildExcelCoreTypes(),
		...buildExcelVisualTypes(),
		...buildExcelFormatTypes(),
	},
	// The dual interfaces of EXCEL.EXE's type library (issue #198), read with
	// pythoncom; Application, Workbook, Worksheet, Chart and Global are the
	// coclasses of _Application, _Workbook, _Worksheet, _Chart and _Global.
	// Every other Excel type is dispatch-only.
	dispatchOnlyLibrary: {
		prefix: 'Excel',
		dualTypes: [
			'Adjustments', 'Application', 'CalloutFormat', 'Chart', 'ColorFormat',
			'CubeField', 'CubeFields', 'DefaultWebOptions', 'DiagramNode',
			'DiagramNodeChildren', 'DiagramNodes', 'FillFormat', 'Global',
			'LineFormat', 'Model3DFormat', 'PictureFormat', 'PublishObject',
			'ShadowFormat', 'ShapeNode', 'ShapeNodes', 'Sheets', 'TextEffectFormat',
			'TextFrame2', 'ThreeDFormat', 'TreeviewControl', 'WebOptions',
			'Workbook', 'Workbooks', 'Worksheet',
		],
	},
	// Verified call signatures transcribed from the Office VBA object-model
	// reference (learn.microsoft.com). Parameter lists are reproduced exactly;
	// where a method accepts a large variadic tail (e.g. Application.Run takes
	// Arg1..Arg30) only the leading, commonly-used parameters are listed rather
	// than inventing a synthetic "..." token.
	memberSignatures: {
		[WORKBOOKS]: {
			open:
				'Open(Filename As String, [UpdateLinks], [ReadOnly], [Format], ' +
				'[Password], [WriteResPassword], [IgnoreReadOnlyRecommended], ' +
				'[Origin], [Delimiter], [Editable], [Notify], [Converter], ' +
				'[AddToMru], [Local], [CorruptLoad]) As Workbook',
			add: 'Add([Template]) As Workbook',
			item: 'Item(Index) As Workbook',
		},
		[WORKSHEETS]: {
			add: 'Add([Before], [After], [Count], [Type]) As Worksheet',
			item: 'Item(Index) As Worksheet',
		},
		// Range takes its own Index, so Shapes.Range(Array("A")) is a ShapeRange,
		// not a Shape (issue #197; the reference dump drops property parameters,
		// and EXCEL.EXE's type library gives Range one required Index).
		[SHAPES]: {
			range: 'Range(Index) As ShapeRange',
		},
		[GROUPSHAPES]: {
			range: 'Range(Index) As ShapeRange',
		},
		[SHEETS]: {
			add: 'Add([Before], [After], [Count], [Type])',
			item: 'Item(Index)',
		},
		[WORKBOOK]: {
			close: 'Close([SaveChanges], [Filename], [RouteWorkbook])',
			saveas:
				'SaveAs([Filename], [FileFormat], [Password], [WriteResPassword], ' +
				'[ReadOnlyRecommended], [CreateBackup], ' +
				'[AccessMode As XlSaveAsAccessMode = xlNoChange], ' +
				'[ConflictResolution], [AddToMru], [TextCodepage], ' +
				'[TextVisualLayout], [Local])',
			protect: 'Protect([Password], [Structure], [Windows])',
			unprotect: 'Unprotect([Password])',
			printout:
				'PrintOut([From], [To], [Copies], [Preview], [ActivePrinter], ' +
				'[PrintToFile], [Collate], [PrToFileName], [IgnorePrintAreas])',
		},
		[WORKSHEET]: {
			buttons: 'Buttons([Index])',
			range: 'Range(Cell1, [Cell2]) As Range',
			cells: 'Cells([RowIndex], [ColumnIndex]) As Range',
			protect:
				'Protect([Password], [DrawingObjects], [Contents], [Scenarios], ' +
				'[UserInterfaceOnly], [AllowFormattingCells], ' +
				'[AllowFormattingColumns], [AllowFormattingRows], ' +
				'[AllowInsertingColumns], [AllowInsertingRows], ' +
				'[AllowInsertingHyperlinks], [AllowDeletingColumns], ' +
				'[AllowDeletingRows], [AllowSorting], [AllowFiltering], ' +
				'[AllowUsingPivotTables])',
			unprotect: 'Unprotect([Password])',
			copy: 'Copy([Before], [After])',
			move: 'Move([Before], [After])',
		},
		[RANGE]: {
			range: 'Range(Cell1, [Cell2]) As Range',
			cells: 'Cells([RowIndex], [ColumnIndex]) As Range',
			offset: 'Offset([RowOffset], [ColumnOffset]) As Range',
			resize: 'Resize([RowSize], [ColumnSize]) As Range',
			// Read-only properties with parameters: assigning one is
			// "Assignment to constant not permitted" (issue #198).
			address:
				'Address([RowAbsolute], [ColumnAbsolute], ' +
				'[ReferenceStyle As XlReferenceStyle = xlA1], [External], [RelativeTo]) As String',
			addresslocal:
				'AddressLocal([RowAbsolute], [ColumnAbsolute], ' +
				'[ReferenceStyle As XlReferenceStyle = xlA1], [External], [RelativeTo]) As String',
			find:
				'Find(What, [After], [LookIn], [LookAt], [SearchOrder], ' +
				'[SearchDirection], [MatchCase], [MatchByte], [SearchFormat]) As Range',
			specialcells: 'SpecialCells(Type As XlCellType, [Value]) As Range',
			autofilter:
				'AutoFilter([Field], [Criteria1], [Operator As XlAutoFilterOperator = xlAnd], ' +
				'[Criteria2], [VisibleDropDown])',
			pastespecial:
				'PasteSpecial([Paste As XlPasteType = xlPasteAll], ' +
				'[Operation As XlPasteSpecialOperation = xlPasteSpecialOperationNone], ' +
				'[SkipBlanks], [Transpose])',
		},
		[APPLICATION]: {
			inputbox:
				'InputBox(Prompt, [Title], [Default], [Left], [Top], [HelpFile], ' +
				'[HelpContextID], [Type]) As Variant',
			intersect:
				'Intersect(Arg1 As Range, Arg2 As Range, [Arg3], [Arg4]) As Range',
			union: 'Union(Arg1 As Range, Arg2 As Range, [Arg3], [Arg4]) As Range',
			ontime:
				'OnTime(EarliestTime, Procedure As String, [LatestTime], [Schedule])',
			goto: 'Goto([Reference], [Scroll])',
			wait: 'Wait(Time) As Boolean',
		},
		[NAMES]: {
			add:
				'Add([Name], [RefersTo], [Visible], [MacroType], [ShortcutKey], ' +
				'[Category], [NameLocal], [RefersToLocal], [CategoryLocal], ' +
				'[RefersToR1C1], [RefersToR1C1Local]) As Name',
			item: 'Item(Index) As Name',
		},
		[LISTOBJECTS]: {
			add:
				'Add([SourceType As XlListObjectSourceType], [Source], ' +
				'[LinkSource], [XlListObjectHasHeaders As XlYesNoGuess], ' +
				'[Destination], [TableStyleName]) As ListObject',
			item: 'Item(Index) As ListObject',
		},
		[HYPERLINKS]: {
			add:
				'Add(Anchor As Object, [Address], [SubAddress], [ScreenTip], ' +
				'[TextToDisplay]) As Hyperlink',
		},
		[CHARTOBJECTS]: {
			add: 'Add(Left As Double, Top As Double, Width As Double, Height As Double) As ChartObject',
			item: 'Item(Index) As ChartObject',
		},
	},
});
