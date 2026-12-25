// Scalar type-library aliases (TKIND_ALIAS) and OLE Automation enums shipped by
// the default Office VBA libraries (VBE7.DLL, stdole2.tlb, MSO.DLL).
//
// Each entry was verified from the live Office 16.0 type libraries and
// cross-checked against Excel, Word, PowerPoint, and Access 16.0 compilation:
//   - Scalar aliases behave as their underlying primitive for value/object
//     checks, Set/Is/For Each rejection, LongLong narrowing, scalar ByRef
//     compatibility, and dynamic array assignment (`a = b`).
//   - Array ByRef parameters keep distinct alias identity (`ByRef a() As
//     LONG_PTR` rejects `LongPtr()`, and `ByRef a() As Long` rejects
//     `OLE_COLOR()`), so callers must not erase alias names inside
//     `normalizeType()`.

/** Built-in VBA whole-number primitive types (lowercased). */
export const VBA_WHOLE_NUMBER_TYPES: ReadonlySet<string> = new Set([
	'byte', 'integer', 'long', 'longlong', 'longptr',
]);

/** Built-in VBA numeric primitive types (lowercased). */
export const VBA_NUMERIC_TYPES: ReadonlySet<string> = new Set([
	...VBA_WHOLE_NUMBER_TYPES, 'single', 'double', 'currency', 'decimal',
]);

/** Built-in VBA non-object scalar primitive types (lowercased). */
export const VBA_SCALAR_TYPES: ReadonlySet<string> = new Set([
	'string', 'boolean', 'date', ...VBA_NUMERIC_TYPES,
]);

/** Built-in VBA value types assigned without `Set` (scalars plus `Variant`). */
export const VBA_VALUE_TYPES: ReadonlySet<string> = new Set([
	...VBA_SCALAR_TYPES, 'variant',
]);

/** Numeric VBA type-declaration suffix characters mapped to their lowercased type names. */
export const VBA_NUMERIC_SUFFIX_TYPES: Readonly<Record<string, string>> = {
	'%': 'integer', '&': 'long', '^': 'longlong', '@': 'currency', '!': 'single', '#': 'double',
};

/** All VBA type-declaration suffix characters mapped to their lowercased type names. */
export const VBA_SUFFIX_TYPES: Readonly<Record<string, string>> = {
	...VBA_NUMERIC_SUFFIX_TYPES, '$': 'string',
};

type ScalarAliasLibrary = 'VBA' | 'stdole' | 'Office';

type ScalarAliasPrimitive =
	| 'longptr'
	| 'long'
	| 'single'
	| 'currency'
	| 'boolean'
	| 'string';

interface ScalarLibraryTypeAlias {
	readonly name: string;
	readonly library: ScalarAliasLibrary;
	readonly primitive: ScalarAliasPrimitive;
}

function alias(
	name: string,
	library: ScalarAliasLibrary,
	primitive: ScalarAliasPrimitive,
): ScalarLibraryTypeAlias {
	return { name, library, primitive };
}

/**
 * Every scalar TKIND_ALIAS exposed by the default Office type libraries
 * (VBE7.DLL 4.2, stdole 2.0, Office 2.8). Non-scalar dispinterface aliases
 * such as stdole's IFontDisp, IPictureDisp, and IFontEventsDisp are omitted.
 */
const SCALAR_LIBRARY_TYPE_ALIASES: readonly ScalarLibraryTypeAlias[] = [
	// VBA (VBE7.DLL 4.2)
	alias('LONG_PTR', 'VBA', 'longptr'),

	// stdole (OLE Automation 2.0)
	alias('OLE_COLOR', 'stdole', 'long'),
	alias('OLE_HANDLE', 'stdole', 'long'),
	alias('OLE_XPOS_PIXELS', 'stdole', 'long'),
	alias('OLE_YPOS_PIXELS', 'stdole', 'long'),
	alias('OLE_XSIZE_PIXELS', 'stdole', 'long'),
	alias('OLE_YSIZE_PIXELS', 'stdole', 'long'),
	alias('OLE_XPOS_HIMETRIC', 'stdole', 'long'),
	alias('OLE_YPOS_HIMETRIC', 'stdole', 'long'),
	alias('OLE_XSIZE_HIMETRIC', 'stdole', 'long'),
	alias('OLE_YSIZE_HIMETRIC', 'stdole', 'long'),
	alias('OLE_XPOS_CONTAINER', 'stdole', 'single'),
	alias('OLE_YPOS_CONTAINER', 'stdole', 'single'),
	alias('OLE_XSIZE_CONTAINER', 'stdole', 'single'),
	alias('OLE_YSIZE_CONTAINER', 'stdole', 'single'),
	alias('OLE_OPTEXCLUSIVE', 'stdole', 'boolean'),
	alias('OLE_CANCELBOOL', 'stdole', 'boolean'),
	alias('OLE_ENABLEDEFAULTBOOL', 'stdole', 'boolean'),
	alias('FONTBOLD', 'stdole', 'boolean'),
	alias('FONTITALIC', 'stdole', 'boolean'),
	alias('FONTUNDERSCORE', 'stdole', 'boolean'),
	alias('FONTSTRIKETHROUGH', 'stdole', 'boolean'),
	alias('FONTNAME', 'stdole', 'string'),
	alias('FONTSIZE', 'stdole', 'currency'),

	// Office (MSO.DLL 2.8)
	alias('MsoRGBType', 'Office', 'long'),
];

const ALIAS_BY_KEY = new Map<string, ScalarLibraryTypeAlias>();
for (const entry of SCALAR_LIBRARY_TYPE_ALIASES) {
	const bare = entry.name.toLowerCase();
	const qualified = `${entry.library.toLowerCase()}.${bare}`;
	ALIAS_BY_KEY.set(bare, entry);
	ALIAS_BY_KEY.set(qualified, entry);
}

/**
 * Resolves a bare or library-qualified scalar type alias (for example
 * `LONG_PTR`, `VBA.LONG_PTR`, `OLE_COLOR`, `stdole.OLE_COLOR`, `MsoRGBType`,
 * `Office.MsoRGBType`), case-insensitively.
 */
export function resolveScalarLibraryAlias(typeName: string): ScalarLibraryTypeAlias | undefined {
	return ALIAS_BY_KEY.get(typeName.trim().toLowerCase());
}

/** Returns the underlying VBA primitive name for a scalar library alias, if any. */
export function scalarLibraryAliasPrimitive(typeName: string): ScalarAliasPrimitive | undefined {
	return resolveScalarLibraryAlias(typeName)?.primitive;
}

/**
 * Maps a normalized type name to its underlying VBA primitive when it names a
 * scalar library alias; returns `typeName` unchanged otherwise.
 */
export function resolveScalarPrimitiveType(typeName: string): string {
	return scalarLibraryAliasPrimitive(typeName) ?? typeName;
}

/**
 * Canonical array-element key for ByRef array checks: preserves alias identity
 * as distinct from built-in primitives (`LONG_PTR()` != `LongPtr()`,
 * `OLE_COLOR()` != `Long()`), while unifying bare and library-qualified
 * spellings of the same alias (`LONG_PTR` === `VBA.LONG_PTR`).
 */
export function canonicalArrayElementAliasKey(normalizedType: string): string {
	const found = resolveScalarLibraryAlias(normalizedType);
	return found ? `${found.library.toLowerCase()}.${found.name.toLowerCase()}` : normalizedType;
}

/** The enumerations exported by OLE Automation (stdole 2.0). */
const STDOLE_ENUMS: readonly string[] = ['OLE_TRISTATE', 'LoadPictureConstants'];

const STDOLE_ENUM_BY_KEY = new Map<string, string>();
for (const name of STDOLE_ENUMS) {
	const lower = name.toLowerCase();
	STDOLE_ENUM_BY_KEY.set(lower, name);
	STDOLE_ENUM_BY_KEY.set(`stdole.${lower}`, name);
}

/** Resolves a bare or `stdole.`-qualified OLE Automation enum to its canonical name. */
export function resolveStdoleEnum(typeName: string): string | undefined {
	return STDOLE_ENUM_BY_KEY.get(typeName.trim().toLowerCase());
}
