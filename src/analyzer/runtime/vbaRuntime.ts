// Built-in VBA runtime metadata (MS-VBAL Phase 9).
//
// A curated, verified subset of the VBA runtime library: the intrinsic
// functions, statements, constants, and global objects available in every VBA
// project regardless of host (MsgBox, Left, CLng, Now, Array, RGB, Err, ...).
// Signatures are transcribed from the Microsoft VBA language reference
// (learn.microsoft.com/office/vba/language) and MS-VBAL; they are never
// LLM-invented.
//
// Names that collide with intrinsic data types or are otherwise context
// ambiguous (Date, Time, String, Error) are intentionally omitted so that
// hovering a type in an `As` position is never mistaken for a function call.
//
// Pure analyzer data: depends on nothing and is reused by hover, identifier
// completion, and (later) signature help. See Phase 9 in
// docs/xlide_vba_language_service_roadmap.md.

/** A built-in VBA runtime function or statement. */
export interface VbaRuntimeFunction {
	/** Canonical VBE name (correct capitalization). */
	name: string;
	/** Full signature line, e.g. `Left(String, Length) As String`. */
	signature: string;
	/** Declared return type, when the entry is a function. */
	returns?: string;
	/** `function` returns a value; `statement` is invoked for effect only. */
	kind: 'function' | 'statement';
	/** Provenance marker - always verified against Microsoft VBA docs. */
	source: 'verified';
	/** Explicitly curated parameter types. Missing entries are treated unknown. */
	params?: readonly VbaRuntimeParam[];
	/** Explicit `Call` statement compatibility. Omitted means allowed. */
	explicitCall?: 'allowed' | 'forbidden';
}

/** Explicit metadata for one runtime parameter. Never inferred from names. */
export interface VbaRuntimeParam {
	name: string;
	type?: string;
	optional?: boolean;
	paramArray?: boolean;
	/** An array parameter of `type` elements: IRR's `ValueArray() As Double`. */
	isArray?: boolean;
	/**
	 * The function raises error 94 (Invalid use of Null) for a Null argument
	 * although the parameter is a Variant: CStr(Null), Chr(Null), Asc(Null).
	 * Measured in Excel 16.0 (build 20326), issue #104. Absent means Null
	 * passes through, which is what Left, Trim, Len and UCase do.
	 */
	nullRaises?: boolean;
}

/** A built-in VBA runtime constant or enum member. */
export interface VbaRuntimeConstant {
	name: string;
	type?: string;
	value?: string | number;
	source: 'verified';
	/** The VBA module of constants that holds it, as in `ColorConstants.vbRed`. */
	module?: string;
}

interface VbaRuntimeObjectMember {
	name: string;
	kind: 'property' | 'method';
	returns?: string;
	signature?: string;
	writable?: boolean;
	writeType?: string;
}

/** A built-in global VBA runtime object or class, such as `Err` or `Collection`. */
export interface VbaRuntimeObject {
	name: string;
	type: string;
	source: 'verified';
	exhaustive: boolean;
	members: readonly VbaRuntimeObjectMember[];
}

function fn(
	name: string,
	signature: string,
	returns?: string,
	params?: readonly VbaRuntimeParam[],
	options?: Pick<VbaRuntimeFunction, 'explicitCall'>,
): VbaRuntimeFunction {
	return { name, signature, returns, kind: 'function', source: 'verified', params, ...options };
}

function stmt(
	name: string,
	signature: string,
	params?: readonly VbaRuntimeParam[],
	options?: Pick<VbaRuntimeFunction, 'explicitCall'>,
): VbaRuntimeFunction {
	return { name, signature, kind: 'statement', source: 'verified', params, ...options };
}

function c(name: string, type?: string, value?: string | number): VbaRuntimeConstant {
	return { name, type, value, source: 'verified' };
}

/** Constants a VBA module of constants holds; the module names them as a qualifier. */
function inModule(module: string, constants: readonly VbaRuntimeConstant[]): VbaRuntimeConstant[] {
	return constants.map((constant) => ({ ...constant, module }));
}

function prop(
	name: string,
	type: string,
	options: Pick<VbaRuntimeObjectMember, 'writable'> = { writable: true },
): VbaRuntimeObjectMember {
	return {
		name,
		kind: 'property',
		returns: type,
		signature: `${name} As ${type}`,
		writeType: type,
		...options,
	};
}

function method(name: string, signature: string): VbaRuntimeObjectMember {
	return { name, kind: 'method', signature };
}

// The `$` forms take a String and raise error 94 for Null; the Variant forms
// take a Variant and hand Null back (issue #104, measured in Excel 16.0).
const LEFT_PARAMS = [
	{ name: 'String', type: 'String' },
	{ name: 'Length', type: 'Long' },
] as const;
const LEFT_VARIANT_PARAMS = [
	{ name: 'String', type: 'Variant' },
	{ name: 'Length', type: 'Long' },
] as const;
const RIGHT_PARAMS = [
	{ name: 'String', type: 'String' },
	{ name: 'Length', type: 'Long' },
] as const;
const RIGHT_VARIANT_PARAMS = [
	{ name: 'String', type: 'Variant' },
	{ name: 'Length', type: 'Long' },
] as const;
const MID_PARAMS = [
	{ name: 'String', type: 'String' },
	{ name: 'Start', type: 'Long' },
	{ name: 'Length', type: 'Long', optional: true },
] as const;
const MID_VARIANT_PARAMS = [
	{ name: 'String', type: 'Variant' },
	{ name: 'Start', type: 'Long' },
	{ name: 'Length', type: 'Long', optional: true },
] as const;
/** A single typed parameter that a Null argument makes raise error 94. */
const NULL_RAISES_PARAM = (name: string, type = 'Variant') => [{ name, type, nullRaises: true }] as const;
const SPACE_PARAMS = [
	{ name: 'Number', type: 'Long' },
] as const;
const STRING_DOLLAR_PARAMS = [
	{ name: 'Number', type: 'Long' },
	{ name: 'Character', type: 'Variant', nullRaises: true },
] as const;
const REPLACE_PARAMS = [
	{ name: 'Expression', type: 'String' },
	{ name: 'Find', type: 'String' },
	{ name: 'Replace', type: 'String' },
	{ name: 'Start', type: 'Long', optional: true },
	{ name: 'Count', type: 'Long', optional: true },
	{ name: 'Compare', type: 'VbCompareMethod', optional: true },
] as const;

/** The verified built-in VBA runtime functions and statements. */
export const VBA_RUNTIME_FUNCTIONS: VbaRuntimeFunction[] = [
	// -- Interaction --------------------------------------------------------
	fn(
		'MsgBox',
		'MsgBox(Prompt As Variant, [Buttons As VbMsgBoxStyle = vbOKOnly], [Title As Variant], [HelpFile As Variant], [Context As Variant]) As VbMsgBoxResult',
		'VbMsgBoxResult',
	),
	fn(
		'InputBox',
		'InputBox(Prompt As Variant, [Title As Variant], [Default As Variant], [XPos As Variant], [YPos As Variant], [HelpFile As Variant], [Context As Variant]) As String',
		'String',
	),
	fn('Environ', 'Environ(Expression As Variant) As String', 'String'),
	fn('Shell', 'Shell(PathName As Variant, [WindowStyle As VbAppWinStyle = vbMinimizedFocus]) As Double', 'Double'),
	fn('DoEvents', 'DoEvents() As Integer', 'Integer', undefined, { explicitCall: 'forbidden' }),
	fn('Erl', 'Erl() As Integer', 'Integer', undefined, { explicitCall: 'forbidden' }),
	// The FUNCTION form. `Error 5` - the statement that raises one - is grammar
	// handled by the parser; `Error` and `Error(5)` read the message text for a
	// code, defaulting to the current Err.Number.
	fn('Error', 'Error([ErrorNumber As Variant]) As String', 'String'),
	fn('Error$', 'Error$([ErrorNumber As Variant]) As String', 'String'),
	fn('CreateObject', 'CreateObject(Class As String, [ServerName As String]) As Object', 'Object'),
	fn('GetObject', 'GetObject([PathName As Variant], [Class As Variant]) As Object', 'Object'),
	stmt('Beep', 'Beep'),
	stmt('Randomize', 'Randomize [Number As Variant]'),
	stmt('Load', 'Load Object'),
	stmt('Unload', 'Unload Object'),
	fn('IMEStatus', 'IMEStatus() As Integer', 'Integer'),
	// Documented VBA functions that answer only on Mac hosts. They are part of
	// the language reference either way, and a Windows-only analyzer reporting
	// them as undeclared is a false positive on portable code (issue #41).
	fn('MacID', 'MacID(Constant As String) As Long', 'Long'),
	fn('MacScript', 'MacScript(Script As String) As Variant', 'Variant'),

	// -- String functions ---------------------------------------------------
	fn('Len', 'Len(Expression As Variant) As Long', 'Long'),
	fn('Left', 'Left(String As Variant, Length As Long) As String', 'String', LEFT_VARIANT_PARAMS),
	fn('Left$', 'Left$(String As String, Length As Long) As String', 'String', LEFT_PARAMS),
	fn('Right', 'Right(String As Variant, Length As Long) As String', 'String', RIGHT_VARIANT_PARAMS),
	fn('Right$', 'Right$(String As String, Length As Long) As String', 'String', RIGHT_PARAMS),
	fn('Mid', 'Mid(String As Variant, Start As Long, [Length As Long]) As String', 'String', MID_VARIANT_PARAMS),
	fn('Mid$', 'Mid$(String As String, Start As Long, [Length As Long]) As String', 'String', MID_PARAMS),
	// The `$` forms of the string functions raise error 94 for Null where the
	// Variant forms hand Null back (issue #104; each measured in Excel 16.0).
	fn('Trim', 'Trim(String As Variant) As String', 'String'),
	fn('Trim$', 'Trim$(String As String) As String', 'String', NULL_RAISES_PARAM('String', 'String')),
	fn('LTrim', 'LTrim(String As Variant) As String', 'String'),
	fn('LTrim$', 'LTrim$(String As String) As String', 'String', NULL_RAISES_PARAM('String', 'String')),
	fn('RTrim', 'RTrim(String As Variant) As String', 'String'),
	fn('RTrim$', 'RTrim$(String As String) As String', 'String', NULL_RAISES_PARAM('String', 'String')),
	fn('UCase', 'UCase(String As Variant) As String', 'String'),
	fn('UCase$', 'UCase$(String As String) As String', 'String', NULL_RAISES_PARAM('String', 'String')),
	fn('LCase', 'LCase(String As Variant) As String', 'String'),
	fn('LCase$', 'LCase$(String As String) As String', 'String', NULL_RAISES_PARAM('String', 'String')),
	fn('Replace', 'Replace(Expression As String, Find As String, Replace As String, [Start As Long = 1], [Count As Long = -1], [Compare As VbCompareMethod = vbBinaryCompare]) As String', 'String', REPLACE_PARAMS),
	fn('Replace$', 'Replace$(Expression As String, Find As String, Replace As String, [Start As Long = 1], [Count As Long = -1], [Compare As VbCompareMethod = vbBinaryCompare]) As String', 'String', REPLACE_PARAMS),
	fn('InStr', 'InStr([Start As Variant], String1 As Variant, String2 As Variant, [Compare As VbCompareMethod]) As Long', 'Long'),
	fn('InStrRev', 'InStrRev(StringCheck As String, StringMatch As String, [Start As Long = -1], [Compare As VbCompareMethod = vbBinaryCompare]) As Long', 'Long'),
	fn('Split', 'Split(Expression As String, [Delimiter As Variant], [Limit As Long = -1], [Compare As VbCompareMethod = vbBinaryCompare]) As String()', 'String()', [
		{ name: 'Expression', type: 'String', nullRaises: true },
		{ name: 'Delimiter', type: 'Variant', optional: true },
		{ name: 'Limit', type: 'Long', optional: true },
		{ name: 'Compare', type: 'VbCompareMethod', optional: true },
	]),
	fn('Join', 'Join(SourceArray As Variant, [Delimiter As Variant]) As String', 'String'),
	fn('StrComp', 'StrComp(String1 As Variant, String2 As Variant, [Compare As VbCompareMethod]) As Integer', 'Integer'),
	fn('StrConv', 'StrConv(String As Variant, Conversion As VbStrConv, [LCID As Long]) As String', 'String'),
	fn('String$', 'String$(Number As Long, Character As Variant) As String', 'String', STRING_DOLLAR_PARAMS),
	fn('Space', 'Space(Number As Long) As String', 'String', SPACE_PARAMS),
	fn('Space$', 'Space$(Number As Long) As String', 'String', SPACE_PARAMS),
	fn('Format', 'Format(Expression As Variant, [Format As Variant], [FirstDayOfWeek As VbDayOfWeek], [FirstWeekOfYear As VbFirstWeekOfYear]) As String', 'String'),
	fn('Chr', 'Chr(CharCode As Long) As String', 'String', NULL_RAISES_PARAM('CharCode', 'Long')),
	fn('ChrW', 'ChrW(CharCode As Long) As String', 'String', NULL_RAISES_PARAM('CharCode', 'Long')),
	fn('Asc', 'Asc(String As String) As Integer', 'Integer', NULL_RAISES_PARAM('String', 'String')),
	fn('AscW', 'AscW(String As String) As Integer', 'Integer'),

	// -- Byte-string functions (the ...B variants operate on byte positions) --
	fn('LenB', 'LenB(Expression As Variant) As Long', 'Long'),
	fn('LeftB', 'LeftB(String As Variant, Length As Long) As String', 'String'),
	fn('LeftB$', 'LeftB$(String As String, Length As Long) As String', 'String'),
	fn('RightB', 'RightB(String As Variant, Length As Long) As String', 'String'),
	fn('RightB$', 'RightB$(String As String, Length As Long) As String', 'String'),
	fn('MidB', 'MidB(String As Variant, Start As Long, [Length As Variant]) As String', 'String'),
	fn('MidB$', 'MidB$(String As String, Start As Long, [Length As Variant]) As String', 'String'),
	fn('InStrB', 'InStrB([Start As Variant], String1 As Variant, String2 As Variant, [Compare As VbCompareMethod]) As Long', 'Long'),
	fn('AscB', 'AscB(String As String) As Integer', 'Integer'),
	fn('ChrB', 'ChrB(CharCode As Byte) As String', 'String'),
	fn('ChrB$', 'ChrB$(CharCode As Byte) As String', 'String'),

	// -- Pointer / memory (hidden but always available in VBA) --------------
	fn('VarPtr', 'VarPtr(Variable) As LongPtr', 'LongPtr'),
	fn('StrPtr', 'StrPtr(StringVariable As String) As LongPtr', 'LongPtr'),
	fn('ObjPtr', 'ObjPtr(ObjectVariable) As LongPtr', 'LongPtr'),

	// -- Type conversion ----------------------------------------------------
	fn('CBool', 'CBool(Expression As Variant) As Boolean', 'Boolean', NULL_RAISES_PARAM('Expression')),
	fn('CByte', 'CByte(Expression As Variant) As Byte', 'Byte', NULL_RAISES_PARAM('Expression')),
	fn('CCur', 'CCur(Expression As Variant) As Currency', 'Currency', NULL_RAISES_PARAM('Expression')),
	fn('CDate', 'CDate(Expression As Variant) As Date', 'Date', NULL_RAISES_PARAM('Expression')),
	fn('CDbl', 'CDbl(Expression As Variant) As Double', 'Double', NULL_RAISES_PARAM('Expression')),
	fn('CDec', 'CDec(Expression As Variant) As Variant', 'Variant', NULL_RAISES_PARAM('Expression')),
	fn('CInt', 'CInt(Expression As Variant) As Integer', 'Integer', NULL_RAISES_PARAM('Expression')),
	fn('CLng', 'CLng(Expression As Variant) As Long', 'Long', NULL_RAISES_PARAM('Expression')),
	fn('CLngLng', 'CLngLng(Expression As Variant) As LongLong', 'LongLong', NULL_RAISES_PARAM('Expression')),
	fn('CLngPtr', 'CLngPtr(Expression As Variant) As LongPtr', 'LongPtr', NULL_RAISES_PARAM('Expression')),
	fn('CSng', 'CSng(Expression As Variant) As Single', 'Single', NULL_RAISES_PARAM('Expression')),
	fn('CStr', 'CStr(Expression As Variant) As String', 'String', NULL_RAISES_PARAM('Expression')),
	fn('CVar', 'CVar(Expression As Variant) As Variant', 'Variant'),
	fn('Val', 'Val(String As String) As Double', 'Double', NULL_RAISES_PARAM('String', 'String')),
	fn('Hex', 'Hex(Number As Variant) As String', 'String'),
	fn('Hex$', 'Hex$(Number As Variant) As String', 'String', NULL_RAISES_PARAM('Number')),
	// Oct(Null) gives Null back (issue #332, measured in Excel 16.0).
	fn('Oct', 'Oct(Number As Variant) As String', 'String'),
	// Oct$(Null) raises 94, as Hex$ does (measured in Excel 16.0).
	fn('Oct$', 'Oct$(Number As Variant) As String', 'String', NULL_RAISES_PARAM('Number')),

	// CVDate is the legacy conversion function the type-conversion reference
	// still documents beside CDate.
	fn('CVDate', 'CVDate(Expression As Variant) As Date', 'Date'),

	// -- Math ---------------------------------------------------------------
	fn('Abs', 'Abs(Number As Variant) As Variant', 'Variant'),
	fn('Int', 'Int(Number As Variant) As Variant', 'Variant'),
	fn('Fix', 'Fix(Number As Variant) As Variant', 'Variant'),
	// Sgn(Null) raises 94; Abs, Int and Hex pass Null through (issue #242).
	fn('Sgn', 'Sgn(Number As Variant) As Integer', 'Integer', NULL_RAISES_PARAM('Number')),
	// Sqr, Exp and Log raise 94 on Null (issue #332, measured in Excel 16.0).
	fn('Sqr', 'Sqr(Number As Double) As Double', 'Double', NULL_RAISES_PARAM('Number', 'Double')),
	fn('Exp', 'Exp(Number As Double) As Double', 'Double', NULL_RAISES_PARAM('Number', 'Double')),
	fn('Log', 'Log(Number As Double) As Double', 'Double', NULL_RAISES_PARAM('Number', 'Double')),
	fn('Sin', 'Sin(Number As Double) As Double', 'Double'),
	fn('Cos', 'Cos(Number As Double) As Double', 'Double'),
	fn('Tan', 'Tan(Number As Double) As Double', 'Double'),
	fn('Atn', 'Atn(Number As Double) As Double', 'Double'),
	fn('Round', 'Round(Number As Variant, [NumDigitsAfterDecimal As Long]) As Double', 'Double'),
	fn('Rnd', 'Rnd([Number As Variant]) As Single', 'Single'),

	// -- Date / time --------------------------------------------------------
	fn('Now', 'Now() As Date', 'Date'),
	// `Time` is both a function and a statement (`Time = #12:00:00 PM#`); the
	// name is what the identifier rules need, and the read form is the one
	// with a signature to show (issue #41).
	fn('Time', 'Time() As Date', 'Date'),
	// `Time$(1)` is Wrong number of arguments (measured in Excel 16.0).
	fn('Time$', 'Time$() As String', 'String'),
	fn('Timer', 'Timer() As Single', 'Single'),
	fn('Year', 'Year(Date As Variant) As Integer', 'Integer'),
	fn('Month', 'Month(Date As Variant) As Integer', 'Integer'),
	fn('Day', 'Day(Date As Variant) As Integer', 'Integer'),
	fn('Hour', 'Hour(Time As Variant) As Integer', 'Integer'),
	fn('Minute', 'Minute(Time As Variant) As Integer', 'Integer'),
	fn('Second', 'Second(Time As Variant) As Integer', 'Integer'),
	fn('Weekday', 'Weekday(Date As Variant, [FirstDayOfWeek As VbDayOfWeek = vbSunday]) As Integer', 'Integer'),
	fn('MonthName', 'MonthName(Month As Long, [Abbreviate As Boolean = False]) As String', 'String'),
	fn('WeekdayName', 'WeekdayName(Weekday As Long, [Abbreviate As Boolean = False], [FirstDayOfWeek As VbDayOfWeek = vbUseSystemDayOfWeek]) As String', 'String'),
	// DateAdd("d", Null, d) raises 94 (issue #332, measured in Excel 16.0).
	fn('DateAdd', 'DateAdd(Interval As String, Number As Double, Date As Variant) As Date', 'Date', [{ name: 'Interval', type: 'String' }, { name: 'Number', type: 'Double', nullRaises: true }, { name: 'Date', type: 'Variant' }]),
	fn('DateDiff', 'DateDiff(Interval As String, Date1 As Variant, Date2 As Variant, [FirstDayOfWeek As VbDayOfWeek], [FirstWeekOfYear As VbFirstWeekOfYear]) As Long', 'Long'),
	fn('DatePart', 'DatePart(Interval As String, Date As Variant, [FirstDayOfWeek As VbDayOfWeek], [FirstWeekOfYear As VbFirstWeekOfYear]) As Integer', 'Integer'),
	fn('DateSerial', 'DateSerial(Year As Integer, Month As Integer, Day As Integer) As Date', 'Date'),
	fn('TimeSerial', 'TimeSerial(Hour As Integer, Minute As Integer, Second As Integer) As Date', 'Date'),
	fn('DateValue', 'DateValue(Date As String) As Date', 'Date'),
	fn('TimeValue', 'TimeValue(Time As String) As Date', 'Date'),

	// -- Arrays / inspection ------------------------------------------------
	fn('Array', 'Array(ParamArray ArgList() As Variant) As Variant', 'Variant', [
		{ name: 'ArgList', type: 'Variant', optional: true, paramArray: true },
	]),
	fn('LBound', 'LBound(ArrayName, [Dimension As Long = 1]) As Long', 'Long'),
	fn('UBound', 'UBound(ArrayName, [Dimension As Long = 1]) As Long', 'Long'),
	fn('IsArray', 'IsArray(VarName As Variant) As Boolean', 'Boolean'),
	fn('IsDate', 'IsDate(Expression As Variant) As Boolean', 'Boolean'),
	fn('IsEmpty', 'IsEmpty(Expression As Variant) As Boolean', 'Boolean'),
	fn('IsError', 'IsError(Expression As Variant) As Boolean', 'Boolean'),
	fn('IsNull', 'IsNull(Expression As Variant) As Boolean', 'Boolean'),
	fn('IsNumeric', 'IsNumeric(Expression As Variant) As Boolean', 'Boolean'),
	fn('IsObject', 'IsObject(Expression As Variant) As Boolean', 'Boolean'),
	fn('VarType', 'VarType(VarName As Variant) As VbVarType', 'VbVarType'),
	fn('TypeName', 'TypeName(VarName As Variant) As String', 'String'),

	// -- Selection / colour -------------------------------------------------
	fn('RGB', 'RGB(Red As Integer, Green As Integer, Blue As Integer) As Long', 'Long'),
	fn('QBColor', 'QBColor(Color As Integer) As Long', 'Long'),
	fn('IIf', 'IIf(Expression As Variant, TruePart As Variant, FalsePart As Variant) As Variant', 'Variant'),
	// Both take a ParamArray (issue #96): any number of choices, any number
	// of expression/value pairs.
	fn('Choose', 'Choose(Index As Single, ParamArray Choice() As Variant) As Variant', 'Variant', [
		{ name: 'Index', type: 'Single' },
		{ name: 'Choice', type: 'Variant', optional: true, paramArray: true },
	]),
	fn('Switch', 'Switch(ParamArray VarExpr() As Variant) As Variant', 'Variant', [
		{ name: 'VarExpr', type: 'Variant', optional: true, paramArray: true },
	]),
	fn('IsMissing', 'IsMissing(ArgName As Variant) As Boolean', 'Boolean'),
	fn('CallByName', 'CallByName(Object As Object, ProcName As String, CallType As VbCallType, [Args As Variant]) As Variant', 'Variant', [
		{ name: 'Object', type: 'Object' },
		{ name: 'ProcName', type: 'String' },
		{ name: 'CallType', type: 'VbCallType' },
		{ name: 'Args', type: 'Variant', optional: true, paramArray: true },
	]),

	// -- Additional string functions ---------------------------------------
	fn('StrReverse', 'StrReverse(Expression As String) As String', 'String', NULL_RAISES_PARAM('Expression', 'String')),
	// Str(Null) gives Null back; only Str$(Null) raises 94 (measured in Excel 16.0).
	fn('Str', 'Str(Number As Variant) As String', 'String'),
	fn('Str$', 'Str$(Number As Variant) As String', 'String', NULL_RAISES_PARAM('Number')),
	fn('Filter', 'Filter(SourceArray As Variant, Match As String, [Include As Boolean = True], [Compare As VbCompareMethod = vbBinaryCompare]) As String()', 'String()'),
	fn('FormatCurrency', 'FormatCurrency(Expression As Variant, [NumDigitsAfterDecimal As Long = -1], [IncludeLeadingDigit As VbTriState = vbUseDefault], [UseParensForNegativeNumbers As VbTriState = vbUseDefault], [GroupDigits As VbTriState = vbUseDefault]) As String', 'String'),
	fn('FormatNumber', 'FormatNumber(Expression As Variant, [NumDigitsAfterDecimal As Long = -1], [IncludeLeadingDigit As VbTriState = vbUseDefault], [UseParensForNegativeNumbers As VbTriState = vbUseDefault], [GroupDigits As VbTriState = vbUseDefault]) As String', 'String'),
	fn('FormatPercent', 'FormatPercent(Expression As Variant, [NumDigitsAfterDecimal As Long = -1], [IncludeLeadingDigit As VbTriState = vbUseDefault], [UseParensForNegativeNumbers As VbTriState = vbUseDefault], [GroupDigits As VbTriState = vbUseDefault]) As String', 'String'),
	fn('FormatDateTime', 'FormatDateTime(Date As Variant, [NamedFormat As VbDateTimeFormat = vbGeneralDate]) As String', 'String'),

	// -- Conversion helpers -------------------------------------------------
	fn('CVErr', 'CVErr(ErrorNumber As Variant) As Variant', 'Variant'),

	// -- Interaction / registry --------------------------------------------
	fn('Command', 'Command() As String', 'String'),
	// `Command$(1)` is Wrong number of arguments (measured in Excel 16.0).
	fn('Command$', 'Command$() As String', 'String'),
	fn('Partition', 'Partition(Number As Variant, Start As Variant, Stop As Variant, Interval As Variant) As String', 'String'),
	fn('GetSetting', 'GetSetting(AppName As String, Section As String, Key As String, [Default As Variant]) As String', 'String'),
	fn('GetAllSettings', 'GetAllSettings(AppName As String, Section As String) As Variant', 'Variant'),
	stmt('SaveSetting', 'SaveSetting AppName As String, Section As String, Key As String, Setting As String'),
	stmt('DeleteSetting', 'DeleteSetting AppName As String, [Section As Variant], [Key As Variant]'),
	stmt('AppActivate', 'AppActivate Title As Variant, [Wait As Boolean]'),
	stmt('SendKeys', 'SendKeys String As String, [Wait As Variant]'),

	// -- File system --------------------------------------------------------
	fn('Dir', 'Dir([PathName As Variant], [Attributes As VbFileAttribute = vbNormal]) As String', 'String'),
	fn('FreeFile', 'FreeFile([RangeNumber As Variant]) As Integer', 'Integer'),
	fn('EOF', 'EOF(FileNumber As Integer) As Boolean', 'Boolean'),
	fn('LOF', 'LOF(FileNumber As Integer) As Long', 'Long'),
	fn('Loc', 'Loc(FileNumber As Integer) As Long', 'Long'),
	fn('Seek', 'Seek(FileNumber As Integer) As Long', 'Long'),
	fn('FileLen', 'FileLen(PathName As String) As Long', 'Long'),
	fn('FileDateTime', 'FileDateTime(PathName As String) As Date', 'Date'),
	fn('GetAttr', 'GetAttr(PathName As String) As VbFileAttribute', 'VbFileAttribute'),
	fn('FileAttr', 'FileAttr(FileNumber As Integer, [ReturnType As Integer]) As Long', 'Long'),
	fn('CurDir', 'CurDir([Drive As Variant]) As String', 'String'),
	stmt('ChDir', 'ChDir Path As String'),
	stmt('ChDrive', 'ChDrive Drive As String'),
	stmt('MkDir', 'MkDir Path As String'),
	stmt('RmDir', 'RmDir Path As String'),
	stmt('Kill', 'Kill PathName As Variant'),
	stmt('FileCopy', 'FileCopy Source As String, Destination As String'),
	// Two words, one identifier as far as the rules are concerned.
	stmt('Line', 'Line Input #FileNumber, VarName'),
	stmt('SetAttr', 'SetAttr PathName As String, Attributes As VbFileAttribute'),
	stmt('Name', 'Name OldPathName As NewPathName'),
	stmt('Reset', 'Reset'),
	stmt('Width', 'Width #FileNumber, Width'),

	// -- Financial ----------------------------------------------------------
	fn('PV', 'PV(Rate As Double, NPer As Double, Pmt As Double, [FV As Variant = 0], [Type As Variant = 0]) As Double', 'Double'),
	fn('FV', 'FV(Rate As Double, NPer As Double, Pmt As Double, [PV As Variant = 0], [Type As Variant = 0]) As Double', 'Double'),
	fn('Pmt', 'Pmt(Rate As Double, NPer As Double, PV As Double, [FV As Variant = 0], [Type As Variant = 0]) As Double', 'Double'),
	fn('IPmt', 'IPmt(Rate As Double, Per As Double, NPer As Double, PV As Double, [FV As Variant = 0], [Type As Variant = 0]) As Double', 'Double'),
	fn('PPmt', 'PPmt(Rate As Double, Per As Double, NPer As Double, PV As Double, [FV As Variant = 0], [Type As Variant = 0]) As Double', 'Double'),
	fn('NPer', 'NPer(Rate As Double, Pmt As Double, PV As Double, [FV As Variant = 0], [Type As Variant = 0]) As Double', 'Double'),
	fn('Rate', 'Rate(NPer As Double, Pmt As Double, PV As Double, [FV As Variant = 0], [Type As Variant = 0], [Guess As Variant = 0.1]) As Double', 'Double'),
	// ValueArray takes an array of Double and nothing else: Array(...), a
	// Variant, or an array of Long or Variant is refused with "Type mismatch:
	// array or user-defined type expected" (issue #218, measured in Excel 16.0).
	fn('NPV', 'NPV(Rate As Double, ValueArray() As Double) As Double', 'Double', [
		{ name: 'Rate', type: 'Double' },
		{ name: 'ValueArray', type: 'Double', isArray: true },
	]),
	fn('IRR', 'IRR(ValueArray() As Double, [Guess As Variant = 0.1]) As Double', 'Double', [
		{ name: 'ValueArray', type: 'Double', isArray: true },
		{ name: 'Guess', type: 'Variant', optional: true },
	]),
	fn('MIRR', 'MIRR(ValueArray() As Double, FinanceRate As Double, ReinvestRate As Double) As Double', 'Double', [
		{ name: 'ValueArray', type: 'Double', isArray: true },
		{ name: 'FinanceRate', type: 'Double' },
		{ name: 'ReinvestRate', type: 'Double' },
	]),
	fn('SLN', 'SLN(Cost As Double, Salvage As Double, Life As Double) As Double', 'Double'),
	fn('SYD', 'SYD(Cost As Double, Salvage As Double, Life As Double, Period As Double) As Double', 'Double'),
	fn('DDB', 'DDB(Cost As Double, Salvage As Double, Life As Double, Period As Double, [Factor As Variant = 2]) As Double', 'Double'),
];

/** The verified built-in VBA runtime constants and enum members. */
export const VBA_RUNTIME_CONSTANTS: VbaRuntimeConstant[] = [
	// Documented in the VBA constants reference (learn.microsoft.com/en-us/
	// office/vba/language/reference/constants-visual-basic-for-applications)
	// but absent until issue #41: every one of these read as an undeclared
	// variable under Option Explicit. Names, values and groups are the type
	// library's (VBE7.DLL, pinned in tests/fixtures/vbaTypeLibrary.json).
	//
	// The reference also lists vbUseCompareOption (-1), which the type library
	// does not have: VBA itself reads it as an undeclared name, Empty without
	// Option Explicit and "Variable not defined" with it (measured 2026-09-18).

	// QueryClose constants (VbQueryClose)
	c('vbAppTaskManager', 'VbQueryClose', 3),
	c('vbAppWindows', 'VbQueryClose', 2),
	c('vbFormCode', 'VbQueryClose', 1),
	c('vbFormControlMenu', 'VbQueryClose', 0),
	c('vbFormMDIForm', 'VbQueryClose', 4),

	// Form constants
	c('vbModal', 'FormShowConstants', 1),
	c('vbModeless', 'FormShowConstants', 0),

	// Colour constants
	...inModule('ColorConstants', [
	c('vbBlack', undefined, 0),
	c('vbBlue', undefined, 16711680),
	c('vbCyan', undefined, 16776960),
	c('vbGreen', undefined, 65280),
	c('vbMagenta', undefined, 16711935),
	c('vbRed', undefined, 255),
	c('vbWhite', undefined, 16777215),
	c('vbYellow', undefined, 65535),
	]),

	// System colour constants
	...inModule('SystemColorConstants', [
	c('vb3DDKShadow', undefined, -2147483627),
	c('vb3DFace', undefined, -2147483633),
	c('vb3DHighlight', undefined, -2147483628),
	c('vb3DLight', undefined, -2147483626),
	c('vb3DShadow', undefined, -2147483632),
	c('vbActiveBorder', undefined, -2147483638),
	c('vbActiveTitleBar', undefined, -2147483646),
	c('vbApplicationWorkspace', undefined, -2147483636),
	c('vbButtonFace', undefined, -2147483633),
	c('vbButtonShadow', undefined, -2147483632),
	c('vbButtonText', undefined, -2147483630),
	c('vbDesktop', undefined, -2147483647),
	c('vbGrayText', undefined, -2147483631),
	c('vbHighlight', undefined, -2147483635),
	c('vbHighlightText', undefined, -2147483634),
	c('vbInactiveBorder', undefined, -2147483637),
	c('vbInactiveCaptionText', undefined, -2147483629),
	c('vbInactiveTitleBar', undefined, -2147483645),
	c('vbInfoBackground', undefined, -2147483624),
	c('vbInfoText', undefined, -2147483625),
	c('vbMenuBar', undefined, -2147483644),
	c('vbMenuText', undefined, -2147483641),
	c('vbMsgBox', undefined, -2147483625),
	c('vbMsgBoxText', undefined, -2147483624),
	c('vbScrollBars', undefined, -2147483648),
	c('vbTitleBarText', undefined, -2147483639),
	c('vbWindowBackground', undefined, -2147483643),
	c('vbWindowFrame', undefined, -2147483642),
	c('vbWindowText', undefined, -2147483640),
	]),

	// Keycode constants - no enumeration is documented for these
	...inModule('KeyCodeConstants', [
	c('vbKey0', undefined, 48),
	c('vbKey1', undefined, 49),
	c('vbKey2', undefined, 50),
	c('vbKey3', undefined, 51),
	c('vbKey4', undefined, 52),
	c('vbKey5', undefined, 53),
	c('vbKey6', undefined, 54),
	c('vbKey7', undefined, 55),
	c('vbKey8', undefined, 56),
	c('vbKey9', undefined, 57),
	c('vbKeyA', undefined, 65),
	c('vbKeyAdd', undefined, 107),
	c('vbKeyB', undefined, 66),
	c('vbKeyBack', undefined, 8),
	c('vbKeyC', undefined, 67),
	c('vbKeyCancel', undefined, 3),
	c('vbKeyCapital', undefined, 20),
	c('vbKeyClear', undefined, 12),
	c('vbKeyControl', undefined, 17),
	c('vbKeyD', undefined, 68),
	c('vbKeyDecimal', undefined, 110),
	c('vbKeyDelete', undefined, 46),
	c('vbKeyDivide', undefined, 111),
	c('vbKeyDown', undefined, 40),
	c('vbKeyE', undefined, 69),
	c('vbKeyEnd', undefined, 35),
	c('vbKeyEscape', undefined, 27),
	c('vbKeyExecute', undefined, 43),
	c('vbKeyF', undefined, 70),
	c('vbKeyF1', undefined, 112),
	c('vbKeyF10', undefined, 121),
	c('vbKeyF11', undefined, 122),
	c('vbKeyF12', undefined, 123),
	c('vbKeyF13', undefined, 124),
	c('vbKeyF14', undefined, 125),
	c('vbKeyF15', undefined, 126),
	c('vbKeyF16', undefined, 127),
	c('vbKeyF2', undefined, 113),
	c('vbKeyF3', undefined, 114),
	c('vbKeyF4', undefined, 115),
	c('vbKeyF5', undefined, 116),
	c('vbKeyF6', undefined, 117),
	c('vbKeyF7', undefined, 118),
	c('vbKeyF8', undefined, 119),
	c('vbKeyF9', undefined, 120),
	c('vbKeyG', undefined, 71),
	c('vbKeyH', undefined, 72),
	c('vbKeyHelp', undefined, 47),
	c('vbKeyHome', undefined, 36),
	c('vbKeyI', undefined, 73),
	c('vbKeyInsert', undefined, 45),
	c('vbKeyJ', undefined, 74),
	c('vbKeyK', undefined, 75),
	c('vbKeyL', undefined, 76),
	c('vbKeyLButton', undefined, 1),
	c('vbKeyLeft', undefined, 37),
	c('vbKeyM', undefined, 77),
	c('vbKeyMButton', undefined, 4),
	c('vbKeyMenu', undefined, 18),
	c('vbKeyMultiply', undefined, 106),
	c('vbKeyN', undefined, 78),
	c('vbKeyNumlock', undefined, 144),
	c('vbKeyNumpad0', undefined, 96),
	c('vbKeyNumpad1', undefined, 97),
	c('vbKeyNumpad2', undefined, 98),
	c('vbKeyNumpad3', undefined, 99),
	c('vbKeyNumpad4', undefined, 100),
	c('vbKeyNumpad5', undefined, 101),
	c('vbKeyNumpad6', undefined, 102),
	c('vbKeyNumpad7', undefined, 103),
	c('vbKeyNumpad8', undefined, 104),
	c('vbKeyNumpad9', undefined, 105),
	c('vbKeyO', undefined, 79),
	c('vbKeyP', undefined, 80),
	c('vbKeyPageDown', undefined, 34),
	c('vbKeyPageUp', undefined, 33),
	c('vbKeyPause', undefined, 19),
	c('vbKeyPrint', undefined, 42),
	c('vbKeyQ', undefined, 81),
	c('vbKeyR', undefined, 82),
	c('vbKeyRButton', undefined, 2),
	c('vbKeyReturn', undefined, 13),
	c('vbKeyRight', undefined, 39),
	c('vbKeyS', undefined, 83),
	c('vbKeySelect', undefined, 41),
	c('vbKeySeparator', undefined, 108),
	c('vbKeyShift', undefined, 16),
	c('vbKeySnapshot', undefined, 44),
	c('vbKeySpace', undefined, 32),
	c('vbKeySubtract', undefined, 109),
	c('vbKeyT', undefined, 84),
	c('vbKeyTab', undefined, 9),
	c('vbKeyU', undefined, 85),
	c('vbKeyUp', undefined, 38),
	c('vbKeyV', undefined, 86),
	c('vbKeyW', undefined, 87),
	c('vbKeyX', undefined, 88),
	c('vbKeyY', undefined, 89),
	c('vbKeyZ', undefined, 90),
	]),

	...inModule('Constants', [
	c('vbObjectError', 'Long', -2147221504),
	c('vbNullString', 'String'),
	c('vbNullChar', 'String'),
	c('vbCrLf', 'String'),
	c('vbNewLine', 'String'),
	c('vbCr', 'String'),
	c('vbLf', 'String'),
	c('vbBack', 'String'),
	c('vbFormFeed', 'String'),
	c('vbTab', 'String'),
	c('vbVerticalTab', 'String'),
	]),

	c('vbOKOnly', 'VbMsgBoxStyle', 0),
	c('vbOKCancel', 'VbMsgBoxStyle', 1),
	c('vbAbortRetryIgnore', 'VbMsgBoxStyle', 2),
	c('vbYesNoCancel', 'VbMsgBoxStyle', 3),
	c('vbYesNo', 'VbMsgBoxStyle', 4),
	c('vbRetryCancel', 'VbMsgBoxStyle', 5),
	c('vbCritical', 'VbMsgBoxStyle', 16),
	c('vbQuestion', 'VbMsgBoxStyle', 32),
	c('vbExclamation', 'VbMsgBoxStyle', 48),
	c('vbInformation', 'VbMsgBoxStyle', 64),
	c('vbDefaultButton1', 'VbMsgBoxStyle', 0),
	c('vbDefaultButton2', 'VbMsgBoxStyle', 256),
	c('vbDefaultButton3', 'VbMsgBoxStyle', 512),
	c('vbDefaultButton4', 'VbMsgBoxStyle', 768),
	c('vbApplicationModal', 'VbMsgBoxStyle', 0),
	c('vbSystemModal', 'VbMsgBoxStyle', 4096),
	c('vbMsgBoxHelpButton', 'VbMsgBoxStyle', 16384),
	c('vbMsgBoxRight', 'VbMsgBoxStyle', 524288),
	c('vbMsgBoxRtlReading', 'VbMsgBoxStyle', 1048576),
	c('vbMsgBoxSetForeground', 'VbMsgBoxStyle', 65536),

	c('vbOK', 'VbMsgBoxResult', 1),
	c('vbCancel', 'VbMsgBoxResult', 2),
	c('vbAbort', 'VbMsgBoxResult', 3),
	c('vbRetry', 'VbMsgBoxResult', 4),
	c('vbIgnore', 'VbMsgBoxResult', 5),
	c('vbYes', 'VbMsgBoxResult', 6),
	c('vbNo', 'VbMsgBoxResult', 7),

	c('vbBinaryCompare', 'VbCompareMethod', 0),
	c('vbTextCompare', 'VbCompareMethod', 1),
	c('vbDatabaseCompare', 'VbCompareMethod', 2),
	// Not VBA's: the Scripting Runtime's CompareMethod, for Dictionary's
	// CompareMode. Offered in every project because references are not
	// modeled, and a project that uses them references scrrun.dll.
	c('BinaryCompare', 'CompareMethod', 0),
	c('TextCompare', 'CompareMethod', 1),
	c('DatabaseCompare', 'CompareMethod', 2),

	c('vbUseDefault', 'VbTriState', -2),
	c('vbTrue', 'VbTriState', -1),
	c('vbFalse', 'VbTriState', 0),

	c('vbGeneralDate', 'VbDateTimeFormat', 0),
	c('vbLongDate', 'VbDateTimeFormat', 1),
	c('vbShortDate', 'VbDateTimeFormat', 2),
	c('vbLongTime', 'VbDateTimeFormat', 3),
	c('vbShortTime', 'VbDateTimeFormat', 4),

	c('vbUseSystemDayOfWeek', 'VbDayOfWeek', 0),
	c('vbSunday', 'VbDayOfWeek', 1),
	c('vbMonday', 'VbDayOfWeek', 2),
	c('vbTuesday', 'VbDayOfWeek', 3),
	c('vbWednesday', 'VbDayOfWeek', 4),
	c('vbThursday', 'VbDayOfWeek', 5),
	c('vbFriday', 'VbDayOfWeek', 6),
	c('vbSaturday', 'VbDayOfWeek', 7),

	c('vbUseSystem', 'VbFirstWeekOfYear', 0),
	c('vbFirstJan1', 'VbFirstWeekOfYear', 1),
	c('vbFirstFourDays', 'VbFirstWeekOfYear', 2),
	c('vbFirstFullWeek', 'VbFirstWeekOfYear', 3),

	c('vbHide', 'VbAppWinStyle', 0),
	c('vbNormalFocus', 'VbAppWinStyle', 1),
	c('vbMinimizedFocus', 'VbAppWinStyle', 2),
	c('vbMaximizedFocus', 'VbAppWinStyle', 3),
	c('vbNormalNoFocus', 'VbAppWinStyle', 4),
	c('vbMinimizedNoFocus', 'VbAppWinStyle', 6),

	c('vbNormal', 'VbFileAttribute', 0),
	c('vbReadOnly', 'VbFileAttribute', 1),
	c('vbHidden', 'VbFileAttribute', 2),
	c('vbSystem', 'VbFileAttribute', 4),
	c('vbVolume', 'VbFileAttribute', 8),
	c('vbDirectory', 'VbFileAttribute', 16),
	c('vbArchive', 'VbFileAttribute', 32),
	c('vbAlias', 'VbFileAttribute', 64),

	c('VbMethod', 'VbCallType', 1),
	c('VbGet', 'VbCallType', 2),
	c('VbLet', 'VbCallType', 4),
	c('VbSet', 'VbCallType', 8),

	c('vbEmpty', 'VbVarType', 0),
	c('vbNull', 'VbVarType', 1),
	c('vbInteger', 'VbVarType', 2),
	c('vbLong', 'VbVarType', 3),
	c('vbSingle', 'VbVarType', 4),
	c('vbDouble', 'VbVarType', 5),
	c('vbCurrency', 'VbVarType', 6),
	c('vbDate', 'VbVarType', 7),
	c('vbString', 'VbVarType', 8),
	c('vbObject', 'VbVarType', 9),
	c('vbError', 'VbVarType', 10),
	c('vbBoolean', 'VbVarType', 11),
	c('vbVariant', 'VbVarType', 12),
	c('vbDataObject', 'VbVarType', 13),
	c('vbDecimal', 'VbVarType', 14),
	c('vbByte', 'VbVarType', 17),
	c('vbLongLong', 'VbVarType', 20),
	c('vbUserDefinedType', 'VbVarType', 36),
	c('vbArray', 'VbVarType', 8192),

	c('vbUpperCase', 'VbStrConv', 1),
	c('vbLowerCase', 'VbStrConv', 2),
	c('vbProperCase', 'VbStrConv', 3),
	c('vbWide', 'VbStrConv', 4),
	c('vbNarrow', 'VbStrConv', 8),
	c('vbKatakana', 'VbStrConv', 16),
	c('vbHiragana', 'VbStrConv', 32),
	c('vbUnicode', 'VbStrConv', 64),
	c('vbFromUnicode', 'VbStrConv', 128),

	c('vbIMENoOp', 'VbIMEStatus', 0),
	c('vbIMEModeNoControl', 'VbIMEStatus', 0),
	c('vbIMEOn', 'VbIMEStatus', 1),
	c('vbIMEModeOn', 'VbIMEStatus', 1),
	c('vbIMEOff', 'VbIMEStatus', 2),
	c('vbIMEModeOff', 'VbIMEStatus', 2),
	c('vbIMEDisable', 'VbIMEStatus', 3),
	c('vbIMEModeDisable', 'VbIMEStatus', 3),
	c('vbIMEHiragana', 'VbIMEStatus', 4),
	c('vbIMEModeHiragana', 'VbIMEStatus', 4),
	c('vbIMEKatakanaDbl', 'VbIMEStatus', 5),
	c('vbIMEModeKatakana', 'VbIMEStatus', 5),
	c('vbIMEKatakanaSng', 'VbIMEStatus', 6),
	c('vbIMEModeKatakanaHalf', 'VbIMEStatus', 6),
	c('vbIMEAlphaDbl', 'VbIMEStatus', 7),
	c('vbIMEModeAlphaFull', 'VbIMEStatus', 7),
	c('vbIMEAlphaSng', 'VbIMEStatus', 8),
	c('vbIMEModeAlpha', 'VbIMEStatus', 8),
	c('vbIMEModeHangulFull', 'VbIMEStatus', 9),
	c('vbIMEModeHangul', 'VbIMEStatus', 10),

	c('vbCalGreg', 'VbCalendar', 0),
	c('vbCalHijri', 'VbCalendar', 1),
];

/** The verified built-in VBA runtime global objects. */
export const VBA_RUNTIME_OBJECTS: VbaRuntimeObject[] = [
	{
		name: 'Debug',
		type: 'VBA.DebugObject',
		source: 'verified',
		exhaustive: true,
		members: [
			method('Assert', 'Assert(BooleanExpression As Boolean)'),
			method('Print', 'Print(ParamArray OutputList As Variant)'),
		],
	},
	{
		name: 'Err',
		type: 'VBA.ErrObject',
		source: 'verified',
		exhaustive: true,
		members: [
			method('Clear', 'Clear()'),
			prop('Description', 'String'),
			prop('HelpContext', 'Long'),
			prop('HelpFile', 'String'),
			prop('LastDllError', 'Long', { writable: false }),
			prop('Number', 'Long'),
			method('Raise', 'Raise(Number As Long, [Source], [Description], [HelpFile], [HelpContext])'),
			prop('Source', 'String'),
		],
	},
	// VBA's collection of the loaded forms, `UserForms.Count` (issue #315,
	// measured in Excel 16.0). VBE7.DLL declares it as a Global property
	// returning an object; its members are the three the VBA reference lists.
	{
		name: 'UserForms',
		type: 'VBA.UserForms',
		source: 'verified',
		exhaustive: true,
		members: [
			prop('Count', 'Long', { writable: false }),
			method('Item', 'Item(Index) As Object'),
			method('Add', 'Add(Name As String) As Object'),
		],
	},
];

/** Built-in VBA runtime classes usable as declared types (not bare global receivers). */
const VBA_RUNTIME_CLASSES: readonly VbaRuntimeObject[] = [
	{
		name: 'Collection',
		type: 'VBA.Collection',
		source: 'verified',
		exhaustive: false,
		members: [
			method('Add', 'Add(Item, [Key], [Before], [After])'),
			prop('Count', 'Long', { writable: false }),
			method('Item', 'Item(Index) As Variant'),
			method('Remove', 'Remove(Index)'),
		],
	},
];

const BY_LOWER = new Map<string, VbaRuntimeFunction>(
	VBA_RUNTIME_FUNCTIONS.map((f) => [f.name.toLowerCase(), f]),
);
const CONSTANTS_BY_LOWER = new Map<string, VbaRuntimeConstant>(
	VBA_RUNTIME_CONSTANTS.map((constant) => [constant.name.toLowerCase(), constant]),
);
const OBJECTS_BY_LOWER = new Map<string, VbaRuntimeObject>(
	VBA_RUNTIME_OBJECTS.map((object) => [object.name.toLowerCase(), object]),
);
const OBJECTS_BY_TYPE_LOWER = new Map<string, VbaRuntimeObject>([
	...VBA_RUNTIME_OBJECTS.map((object): [string, VbaRuntimeObject] => [object.type.toLowerCase(), object]),
	...VBA_RUNTIME_CLASSES.map((object): [string, VbaRuntimeObject] => [object.type.toLowerCase(), object]),
]);
const RUNTIME_CLASS_BY_DECLARED = new Map<string, string>([
	['collection', 'VBA.Collection'],
	['vba.collection', 'VBA.Collection'],
	['errobject', 'VBA.ErrObject'],
	['vba.errobject', 'VBA.ErrObject'],
]);

/** Resolves a built-in VBA runtime function/statement by name (case-insensitive). */
export function resolveRuntimeFunction(
	name: string,
): VbaRuntimeFunction | undefined {
	return BY_LOWER.get(name.toLowerCase());
}

/** Whether this runtime entry may be the target of an explicit `Call` statement. */
export function runtimeAllowsExplicitCall(fn: VbaRuntimeFunction): boolean {
	return fn.explicitCall !== 'forbidden';
}

/** Resolves a built-in VBA runtime constant by name (case-insensitive). */
export function resolveRuntimeConstant(
	name: string,
): VbaRuntimeConstant | undefined {
	return CONSTANTS_BY_LOWER.get(name.toLowerCase());
}

/** The enumerations of the VBA library, as its type library names them. */
export const VBA_LIBRARY_ENUMS = [
	'VbVarType', 'VbMsgBoxStyle', 'VbMsgBoxResult', 'VbFileAttribute', 'VbStrConv', 'VbDayOfWeek',
	'VbFirstWeekOfYear', 'VbIMEStatus', 'VbAppWinStyle', 'VbCompareMethod', 'VbCalendar',
	'VbDateTimeFormat', 'VbTriState', 'VbCallType', 'VbQueryClose', 'FormShowConstants',
];

const VBA_LIBRARY_ENUMS_BY_LOWER = new Map<string, string>(
	VBA_LIBRARY_ENUMS.map((name) => [name.toLowerCase(), name]),
);

/** Resolves one of the VBA library's enumerations to its canonical spelling. */
export function resolveVbaLibraryEnum(name: string): string | undefined {
	return VBA_LIBRARY_ENUMS_BY_LOWER.get(name.toLowerCase());
}

/** The VBA library's modules of constants, and those of functions. */
export const VBA_LIBRARY_CONSTANT_MODULES = ['Constants', 'KeyCodeConstants', 'ColorConstants', 'SystemColorConstants'];
export const VBA_LIBRARY_FUNCTION_MODULES = [
	'Strings', 'Conversion', 'FileSystem', 'DateTime', 'Information', 'Interaction', 'Math', 'Financial',
];

/** What a VBA library name qualifies: an enum's or a module's constants, or a module of functions. */
export interface VbaLibraryQualifier {
	name: string;
	/** The constants it holds; undefined for a module of functions. */
	constants?: readonly VbaRuntimeConstant[];
}

const LIBRARY_QUALIFIERS_BY_LOWER = new Map<string, VbaLibraryQualifier>([
	...VBA_LIBRARY_ENUMS.map((name): [string, VbaLibraryQualifier] => [
		name.toLowerCase(),
		{ name, constants: [...CONSTANTS_BY_LOWER.values()].filter((constant) => constant.type === name) },
	]),
	...VBA_LIBRARY_CONSTANT_MODULES.map((name): [string, VbaLibraryQualifier] => [
		name.toLowerCase(),
		{ name, constants: [...CONSTANTS_BY_LOWER.values()].filter((constant) => constant.module === name) },
	]),
	...VBA_LIBRARY_FUNCTION_MODULES.map((name): [string, VbaLibraryQualifier] => [name.toLowerCase(), { name }]),
]);

/**
 * Resolves a name the VBA library defines that qualifies a member: an enum
 * (`VbMsgBoxResult.vbYes`), a module of constants (`ColorConstants.vbRed`), or
 * a module of functions (`Strings.Left`). VBA reads all of these, and is first
 * in every project's references, so it has the name when a host library has
 * one too - Excel's Constants enum among them.
 */
export function resolveVbaLibraryQualifier(name: string): VbaLibraryQualifier | undefined {
	return LIBRARY_QUALIFIERS_BY_LOWER.get(name.toLowerCase());
}

/** Resolves a built-in VBA runtime global object by name, such as `Err`. */
export function resolveRuntimeObject(
	name: string,
): VbaRuntimeObject | undefined {
	return OBJECTS_BY_LOWER.get(name.toLowerCase());
}

/** Resolves a built-in VBA runtime object type, such as `VBA.ErrObject` or `VBA.Collection`. */
export function resolveRuntimeObjectType(
	typeName: string,
): VbaRuntimeObject | undefined {
	return OBJECTS_BY_TYPE_LOWER.get(typeName.toLowerCase());
}

/** Resolves a declared VBA runtime class name (`Collection`, `VBA.Collection`, `ErrObject`, `VBA.ErrObject`). */
export function resolveRuntimeClassType(
	declaredType: string,
): string | undefined {
	return RUNTIME_CLASS_BY_DECLARED.get(declaredType.trim().toLowerCase());
}
