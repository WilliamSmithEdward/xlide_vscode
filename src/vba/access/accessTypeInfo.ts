import { codePageHolds, decodeCodePage, encodeCodePage } from '../codePages';
import { AccessFormatError } from './accessFormat';
import {
	accessDesignMembers,
	accessDesignObjectName,
	accessVbaIdentifier,
	isAccessDesignSection,
	type AccessDesign,
	type AccessDesignMember,
	type AccessDesignObject,
} from './accessDesign';
import {
	ACTIVEX_CONTROL,
	CONTROL_TYPES,
	PROPERTY_CODES,
	TYPE_INFO_ACTIVEX_TAIL_LENGTH,
	TYPE_INFO_CLSID_AT,
	TYPE_INFO_ENTRIES_AT,
	TYPE_INFO_HELD_IDS,
	TYPE_INFO_IDS,
	TYPE_INFO_KIND,
	TYPE_INFO_MAGIC,
	TYPE_INFO_REPORT_IDS,
	TYPE_INFO_SECTIONS,
} from './accessDesignTable';
import { designObjectHolders, type AccessDesignKind } from './accessDesignEdit';

/**
 * The `TypeInfo` stream beside a design: the members VBA sees on the form's
 * class. `Me.Qty` compiles, and `Qty_Click` binds, only for a name listed
 * here - so a control added to the design and not to this stream is one the
 * code behind the form cannot reach.
 *
 * Access keeps the stream rather than rebuilding it, so no rule of the design
 * alone reproduces one Access wrote. The edits are reproduced instead: a new
 * member is appended with the ordinal above the highest present, a removed one
 * drops out while the others keep their ordinals, and a renamed one moves to
 * the end with its ordinal. A freed ordinal below the highest is never
 * reused; the highest, once freed, is the next one given out.
 *
 * A member has two names, because a control is rarely named as VBA would name
 * it: the form wizard names one after its field, so `Order Date` is ordinary,
 * and VBA reaches it as `Me.Order_Date`. An entry stores the identifier, a
 * NUL, the design's name, a NUL - and leaves the design's name empty where
 * the two are the same, which is why `Plain` reads as `Plain\0\0`:
 *
 *     6d 12 00 00  01 00 00 00  "Order_Date" 00 "Order Date" 00
 *     6d 12 00 00  05 00 00 00  "Plain" 00 00
 *
 * Measured on Access 16.0, for controls, sections and an ActiveX control,
 * whose tail follows both names.
 *
 * The names are bytes in a code page, and only a name the page holds is a
 * member at all. Measured on a machine whose ANSI page is 1252: an e-acute is
 * E9 and the euro sign 80, and a control named in Cyrillic gets NO entry and
 * no ordinal, though its design keeps the name in UTF-16. No best fit is
 * tried, and one character out of the page loses the whole name. Renaming a
 * listed control out of the page drops its entry, and renaming one into the
 * page appends it.
 *
 * Which page is the machine's, not the file's. A database created with the
 * Cyrillic collation wrote the same cp1252 bytes. So did one whose
 * PROJECTCODEPAGE had been patched to 1251: VBA went on reading that project
 * as cp1252, and Access wrote 1252 back over the patch on its next save. What
 * a machine with another page writes could not be measured. That it writes
 * its own page is inferred, from the above and from localized Access naming
 * controls in its own script for code to reach through `Me`, which a stream
 * fixed at cp1252 would leave out. PROJECTCODEPAGE is therefore the page to
 * try first, being the page of the machine that last saved the project; the
 * stream's own bytes overrule it where they say otherwise (`typeInfoCodePage`).
 *
 * Ported from pyOpenVBA's `_designs.py`.
 */

/** One entry of the stream, as it is stored. */
export interface AccessTypeInfoEntry {
	/** The member's type id: its class index over its type code. */
	ident: number;
	ordinal: number;
	/** The name the design gives the object, which the designer shows. */
	name: string;
	/** The name VBA compiles against: `name` itself where that is an identifier. */
	identifier: string;
	/** An ActiveX control carries 36 more bytes after its names. */
	tail: Buffer;
}

/**
 * Both names of an entry as the stream held them, NULs included. An entry
 * carried forward writes these back, so what Access wrote never goes through
 * a code page twice. Kept by the entry's identity and not on it, so a copy
 * with another name - a rename, a repair - has none and is encoded afresh.
 */
const STORED_NAMES = new WeakMap<AccessTypeInfoEntry, Buffer>();

/**
 * A name as VBA compares it, which is without regard to case. An entry keeps
 * the case it was first written in: a control bound to a field is listed in
 * the field's case, `COMMENTS` for a text box named `Comments`, and a rename
 * that changes only the case leaves the entry as it was. Measured on Access
 * 16.0, which compiles `Me.cmdSave.Enabled` on the button listed as `cmdsave`
 * (issue #1759).
 */
const fold = (name: string): string => name.toLowerCase();

const PAGE = 'Page';
/** The page a stream is tried in when the project's own does not fit it. */
const FALLBACK_CODE_PAGE = 1252;

/** The members a `TypeInfo` stream lists, in the order it lists them. */
export function readTypeInfo(stream: Buffer, codePage: number): AccessTypeInfoEntry[] {
	if (!stream.subarray(0, 4).equals(TYPE_INFO_MAGIC) || stream.length < TYPE_INFO_ENTRIES_AT) {
		throw new AccessFormatError('This is not a TypeInfo stream.');
	}
	const count = stream.readUInt32LE(12);
	const out: AccessTypeInfoEntry[] = [];
	let at = TYPE_INFO_ENTRIES_AT;
	for (let i = 0; i < count; i += 1) {
		if (at + 8 > stream.length) {
			throw new AccessFormatError('This TypeInfo stream ends inside an entry.');
		}
		const ident = stream.readUInt32LE(at);
		const ordinal = stream.readUInt32LE(at + 4);
		const identifierEnd = stream.indexOf(0, at + 8);
		const nameEnd = identifierEnd < 0 ? -1 : stream.indexOf(0, identifierEnd + 1);
		if (nameEnd < 0) {
			throw new AccessFormatError('This TypeInfo stream ends inside a name.');
		}
		const identifier = decodeCodePage(stream.subarray(at + 8, identifierEnd), codePage);
		const shown = decodeCodePage(stream.subarray(identifierEnd + 1, nameEnd), codePage);
		const stored = Buffer.from(stream.subarray(at + 8, nameEnd + 1));
		at = nameEnd + 1;
		let tail = Buffer.alloc(0);
		if ((ident & 0xff) === CODE_OF_ACTIVEX) {
			tail = Buffer.from(stream.subarray(at, at + TYPE_INFO_ACTIVEX_TAIL_LENGTH));
			at += tail.length;
		}
		const entry = { ident, ordinal, name: shown || identifier, identifier, tail };
		STORED_NAMES.set(entry, stored);
		out.push(entry);
	}
	return out;
}

/**
 * The page a stream's names are in, given the names its design has: the
 * project's, unless the stream's own bytes fit the fallback better. Only an
 * entry with a byte outside ASCII says anything, and a stream with none is
 * the project's page, which is then the page a new name is written in.
 */
export function typeInfoCodePage(
	stream: Buffer,
	designNames: Iterable<string>,
	projectCodePage: number,
): number {
	if (projectCodePage === FALLBACK_CODE_PAGE) {
		return projectCodePage;
	}
	const names = new Set([...designNames].map(fold));
	const fits = (codePage: number): number => readTypeInfo(stream, codePage)
		.filter((entry) => STORED_NAMES.get(entry)!.some((byte) => byte >= 0x80) && names.has(fold(entry.name)))
		.length;
	return fits(FALLBACK_CODE_PAGE) > fits(projectCodePage) ? FALLBACK_CODE_PAGE : projectCodePage;
}

/**
 * The names of the design that the stream lists, which are the ones `Me.` can
 * reach. A control whose name the page cannot hold is in the design and not
 * here.
 */
export function typeInfoListedNames(
	stream: Buffer,
	design: AccessDesign,
	projectCodePage: number,
): Set<string> {
	const names = design.objects.slice(1)
		.map(accessDesignObjectName)
		.filter((name): name is string => name !== undefined);
	const listed = new Set(
		readTypeInfo(stream, typeInfoCodePage(stream, names, projectCodePage)).map((entry) => fold(entry.name)),
	);
	return new Set(names.filter((name) => listed.has(fold(name))));
}

/** The class Access gives a record-source field's member. */
const ACCESS_FIELD_CLASS = 'Access.AccessField';

/**
 * Every member the stream lists, which is the whole of what the design adds to
 * its class: the design's sections and controls, typed from the design, and
 * then the entries the design has no object for. Those are the fields of the
 * record source, `Me.Amount` on a form bound to a table with an Amount
 * column, and they keep the field's own name, so `Unit Price` is reached as
 * `Me.[Unit Price]` and never as `Me.Unit_Price`.
 *
 * Measured on Access 16.0 (issue #206): the compiler takes this list as it
 * stands. A form with no record source refuses `Me.Qyt` and a bare `Qyt`. A
 * bound one lists the fields of a table, a saved query or an SQL string
 * alike, and a column added to the table after the form was saved is refused
 * until the form is saved again, while a dropped one still compiles.
 */
export function typeInfoMembers(
	stream: Buffer,
	design: AccessDesign,
	kind: AccessDesignKind,
	projectCodePage: number,
): AccessDesignMember[] {
	const names = design.objects.slice(1)
		.map(accessDesignObjectName)
		.filter((name): name is string => name !== undefined);
	const entries = readTypeInfo(stream, typeInfoCodePage(stream, names, projectCodePage));
	const listed = new Set(entries.map((entry) => fold(entry.name)));
	const members = accessDesignMembers(design, kind, new Set(names.filter((name) => listed.has(fold(name)))));
	const designNames = new Set(names.map(fold));
	const taken = new Set(members.map((member) => fold(member.name)));
	for (const entry of entries) {
		if (!designNames.has(fold(entry.name)) && !taken.has(fold(entry.identifier))) {
			taken.add(fold(entry.identifier));
			members.push({ name: entry.identifier, type: ACCESS_FIELD_CLASS });
		}
	}
	return members;
}

const CODE_OF_ACTIVEX = [...CONTROL_TYPES]
	.find(([, name]) => name === ACTIVEX_CONTROL)?.[0] ?? -1;

/** A stream listing the entries in that order. */
export function buildTypeInfo(
	kind: AccessDesignKind,
	clsid: Buffer,
	entries: readonly AccessTypeInfoEntry[],
	codePage: number,
): Buffer {
	const kindWord = TYPE_INFO_KIND.get(kind);
	if (kindWord === undefined) {
		throw new AccessFormatError(`Kind must be form or report, not ${kind}.`);
	}
	if (clsid.length !== 16) {
		throw new AccessFormatError('A TypeInfo CLSID is 16 bytes.');
	}
	const head = Buffer.alloc(TYPE_INFO_ENTRIES_AT);
	TYPE_INFO_MAGIC.copy(head, 0);
	head.writeUInt32LE(kindWord, 4);
	head.writeInt32LE(-1, 8);
	head.writeUInt32LE(entries.length, 12);
	clsid.copy(head, TYPE_INFO_CLSID_AT);
	const parts: Buffer[] = [head];
	const nul = Buffer.alloc(1);
	for (const entry of entries) {
		const framed = Buffer.alloc(8);
		framed.writeUInt32LE(entry.ident, 0);
		framed.writeUInt32LE(entry.ordinal, 4);
		const stored = STORED_NAMES.get(entry);
		if (stored) {
			parts.push(framed, stored, entry.tail);
			continue;
		}
		parts.push(
			framed,
			encodeCodePage(entry.identifier, codePage), nul,
			// The design's name is stored only where VBA knows the member by another.
			entry.name === entry.identifier ? Buffer.alloc(0) : encodeCodePage(entry.name, codePage), nul,
			entry.tail,
		);
	}
	return Buffer.concat(parts);
}

/** One member the design has, before its ordinal is decided. */
interface Member {
	name: string;
	identifier: string;
	ident: number;
	tail: Buffer;
}

/**
 * The members a design has - its sections, then its named controls, each in
 * design order - with the type id Access gives each. A type whose id has not
 * been measured on that kind of design is refused rather than guessed.
 */
function membersOf(kind: AccessDesignKind, objects: AccessDesignObject[]): Member[] {
	const ids = TYPE_INFO_SECTIONS.get(kind);
	if (!ids) {
		throw new AccessFormatError(`Kind must be form or report, not ${kind}.`);
	}
	const holders = designObjectHolders(objects);
	const sections: Member[] = [];
	const controls: Member[] = [];
	objects.forEach((object, index) => {
		const name = accessDesignObjectName(object);
		if (index === 0 || !name) {
			return;
		}
		const typeName = object.type === undefined ? '' : (CONTROL_TYPES.get(object.type) ?? '');
		let ident: number | undefined;
		if (isAccessDesignSection(object)) {
			ident = ids.get(typeName);
		} else if (kind === 'report') {
			ident = TYPE_INFO_REPORT_IDS.get(typeName);
		} else {
			const holder = holders.get(index);
			const held = holder !== undefined && !isAccessDesignSection(objects[holder])
				&& (objects[holder].type === undefined
					|| CONTROL_TYPES.get(objects[holder].type!) !== PAGE);
			ident = (held ? TYPE_INFO_HELD_IDS.get(typeName) : undefined)
				?? TYPE_INFO_IDS.get(typeName);
		}
		if (ident === undefined) {
			throw new AccessFormatError(
				`No TypeInfo id has been measured for a ${typeName || object.type} on a ${kind}.`,
			);
		}
		const tail = typeName === ACTIVEX_CONTROL
			? Buffer.alloc(TYPE_INFO_ACTIVEX_TAIL_LENGTH)
			: Buffer.alloc(0);
		(isAccessDesignSection(object) ? sections : controls)
			.push({ name, identifier: accessVbaIdentifier(name), ident, tail });
	});
	return [...sections, ...controls];
}

/** The id a form's record-source field takes, measured on forms bound to a table. */
const FORM_FIELD_IDENT = 7935;

/**
 * The fields the designs' controls are bound to, in design order: each
 * ControlSource that is a field's name, `Qty` or `[Unit Price]`, and not an
 * expression (`=Date()`) or a qualified name.
 */
function boundFields(designs: readonly (AccessDesign | undefined)[]): string[] {
	const code = PROPERTY_CODES.get('ControlSource');
	const out = new Map<string, string>();
	for (const design of designs) {
		for (const object of design?.objects ?? []) {
			const value = object.records.find((record) => record.code === code)?.value;
			const source = value && value.length % 2 === 0 ? value.toString('utf16le').replace(/\0+$/, '').trim() : '';
			const field = /^\[[^\]]+\]$/.test(source) ? source.slice(1, -1) : source;
			if (field && !/^=|[.!\[\]]/.test(field) && !out.has(fold(field))) {
				out.set(fold(field), field);
			}
		}
	}
	return [...out.values()];
}

/** Every id a section or control of the design's kind takes in its stream. */
function designIdents(kind: AccessDesignKind): ReadonlySet<number> {
	return new Set([
		...(TYPE_INFO_SECTIONS.get(kind)?.values() ?? []),
		...(kind === 'report' ? TYPE_INFO_REPORT_IDS.values() : [...TYPE_INFO_IDS.values(), ...TYPE_INFO_HELD_IDS.values()]),
	]);
}

/**
 * An entry as it is carried forward. The identifier Access stored is kept as
 * it is. One that is not an identifier at all is not Access's: this module
 * once read an entry as a single name, and rewrote a member named `Order
 * Date` as exactly that, which `Me.` cannot reach. That one is put right from
 * the design's name.
 */
function carried(entry: AccessTypeInfoEntry): AccessTypeInfoEntry {
	return accessVbaIdentifier(entry.identifier) === entry.identifier
		? entry
		: { ...entry, identifier: accessVbaIdentifier(entry.name) };
}

/**
 * VBA knows a member by its identifier alone, so two members sharing one are
 * a single name to the code behind the design. Access refuses the second
 * control name ("already in use"), and so does this.
 */
function refuseSharedIdentifiers(entries: readonly AccessTypeInfoEntry[]): void {
	const seen = new Map<string, string>();
	for (const entry of entries) {
		const key = entry.identifier.toLowerCase();
		const other = seen.get(key);
		if (other !== undefined) {
			throw new AccessFormatError(
				`${entry.name} and ${other} would both be ${entry.identifier} to VBA, which knows a `
				+ 'member by that name alone. Access refuses the second name as already in use.',
			);
		}
		seen.set(key, entry.name);
	}
}

/**
 * The stream after the design changed, carried forward the way Access carries
 * it. `renamed` maps a member's old name in the design to its new one, and
 * `projectCodePage` is the page to try the stream in first. A member whose
 * name the stream's page cannot hold is left out, as Access leaves it out,
 * and takes no ordinal.
 */
export function updateTypeInfo(
	kind: AccessDesignKind,
	design: AccessDesign,
	existing: Buffer,
	projectCodePage: number,
	renamed: ReadonlyMap<string, string> = new Map(),
	/** The design before the edit, whose bound controls name fields a removed one may have hidden. */
	previous?: AccessDesign,
): Buffer {
	const members = membersOf(kind, design.objects);
	const wanted = new Set(members.map((member) => fold(member.name)));
	const codePage = typeInfoCodePage(
		existing, [...members.map((member) => member.name), ...renamed.keys()], projectCodePage,
	);
	const entries = readTypeInfo(existing, codePage);
	// A rename that changes only the case is no rename to the stream.
	const moves = new Map([...renamed]
		.filter(([from, to]) => fold(from) !== fold(to))
		.map(([from, to]) => [fold(from), to]));
	// A record-source field's entry has no object in the design, and it stays:
	// `Me.Amount` on a form bound to a table compiles from it, and dropping it
	// on any design edit refused the code that reads the field. A removed
	// control's entry goes. A field entry carries no control's or section's
	// id: 7935 on the fixture's Orders form, whose low byte 0xFF is no
	// control's type code. A control that now takes a field's name is listed
	// as the control, as Access lists a text box bound to its field.
	// A field keeps the identifier Access stored, its own name: `Unit Price`
	// is reached as `Me.[Unit Price]`, never as `Me.Unit_Price` (issue #206).
	const idents = designIdents(kind);
	const isFieldEntry = (entry: AccessTypeInfoEntry): boolean => !idents.has(entry.ident);
	const designMembers = new Map(members.map((member) => [fold(member.name), member]));
	const kept = entries
		.filter((entry) => !moves.has(fold(entry.name))
			&& (wanted.has(fold(entry.name)) || isFieldEntry(entry)))
		.map((entry) => {
			const member = designMembers.get(fold(entry.name));
			if (!isFieldEntry(entry)) {
				return carried(entry);
			}
			return member
				? { ...entry, identifier: member.identifier, ident: member.ident, tail: member.tail }
				: entry;
		});
	const moved = entries
		.filter((entry) => moves.has(fold(entry.name)) && wanted.has(fold(moves.get(fold(entry.name))!)))
		.map((entry) => {
			const name = moves.get(fold(entry.name))!;
			return { ...entry, name, identifier: accessVbaIdentifier(name) };
		})
		.filter((entry) => codePageHolds(entry.name, codePage));
	const present = new Set([...kept, ...moved].map((entry) => fold(entry.name)));
	let ordinal = [...kept, ...moved]
		.reduce((most, entry) => Math.max(most, entry.ordinal), -1) + 1;
	// A control named for a field hides the field's entry. Removed or renamed,
	// it leaves the field showing again, and Access lists the field at the next
	// ordinal, after the entries it keeps and before the renamed control
	// (measured in Access 16.0 on a form bound to a table). The fields known
	// here are the ones a control's ControlSource names, in the design before
	// the edit and after it.
	const fieldIdent = entries.find(isFieldEntry)?.ident ?? (kind === 'form' ? FORM_FIELD_IDENT : undefined);
	const restored: AccessTypeInfoEntry[] = [];
	for (const field of fieldIdent === undefined ? [] : boundFields([previous, design])) {
		if (wanted.has(fold(field)) || present.has(fold(field)) || !codePageHolds(field, codePage)) {
			continue;
		}
		present.add(fold(field));
		restored.push({ ident: fieldIdent!, ordinal, name: field, identifier: field, tail: Buffer.alloc(0) });
		ordinal += 1;
	}
	const added: AccessTypeInfoEntry[] = [];
	for (const member of members) {
		if (present.has(fold(member.name)) || !codePageHolds(member.name, codePage)) {
			continue;
		}
		added.push({
			ident: member.ident, ordinal, name: member.name, identifier: member.identifier, tail: member.tail,
		});
		ordinal += 1;
	}
	const next = [...kept, ...restored, ...moved, ...added];
	refuseSharedIdentifiers(next);
	const clsid = existing.subarray(TYPE_INFO_CLSID_AT, TYPE_INFO_CLSID_AT + 16);
	return buildTypeInfo(kind, clsid, next, codePage);
}
