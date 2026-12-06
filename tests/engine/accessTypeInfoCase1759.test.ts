// Issue #1759: a TypeInfo entry keeps the case it was first written with.
// A control bound to a field is listed in the field's case (`COMMENTS` for a
// text box named `Comments`), and a case-only rename (`cmdsave` to
// `cmdSave`) leaves the entry as it was. VBA resolves names without regard
// to case, so the entry is still that control's, and Access 16 compiles
// `Me.cmdSave.Enabled = False` against a CommandButton.

import { describe, expect, it } from 'vitest';
import type { AccessDesign } from '../../src/vba/access/accessDesign';
import {
	buildTypeInfo,
	readTypeInfo,
	typeInfoListedNames,
	typeInfoMembers,
	updateTypeInfo,
	type AccessTypeInfoEntry,
} from '../../src/vba/access/accessTypeInfo';

const LABEL = 100;
const COMMAND_BUTTON = 104;
const TEXT_BOX = 109;

/** A design holding a Detail section and the controls given. */
function designOf(...controls: Array<[number, string]>): AccessDesign {
	const named = (name: string): AccessDesign['objects'][number]['records'] => [
		{ id: 1, code: 20, valueType: 0, width: 0, value: Buffer.from(name, 'utf16le') },
	];
	return {
		header: Buffer.alloc(10),
		trailer: Buffer.alloc(4),
		objects: [
			{ records: named('Design') },
			{ marker: 0xff, type: 152, records: named('Detail') },
			...controls.map(([type, name]) => ({ marker: 0xff, type, records: named(name) })),
		],
	};
}

const entry = (ordinal: number, name: string, ident = 4717): AccessTypeInfoEntry =>
	({ ident, ordinal, name, identifier: name, tail: Buffer.alloc(0) });

// The form of the issue: the stream as Access left it, the design as renamed.
const DESIGN = designOf(
	[TEXT_BOX, 'Comments'], [TEXT_BOX, 'UserName'], [LABEL, 'lblHeading'], [COMMAND_BUTTON, 'cmdSave'],
	[TEXT_BOX, 'STATUS'],
);
const STREAM = buildTypeInfo('form', Buffer.alloc(16), [
	entry(0, 'Detail', 6296), entry(1, 'ID'), entry(2, 'COMMENTS'), entry(3, 'username'),
	entry(4, 'lblheading'), entry(5, 'cmdsave'), entry(6, 'Status'),
], 1252);

describe('a TypeInfo entry in another case than its control (issue #1759)', () => {
	it('is that control, typed from the design and named as the design names it', () => {
		expect(typeInfoMembers(STREAM, DESIGN, 'form', 1252)).toEqual([
			{ name: 'Detail', type: 'Access.Section' },
			{ name: 'Comments', type: 'Access.Textbox' },
			{ name: 'UserName', type: 'Access.Textbox' },
			{ name: 'lblHeading', type: 'Access.Label' },
			{ name: 'cmdSave', type: 'Access.CommandButton' },
			{ name: 'STATUS', type: 'Access.Textbox' },
			// The one entry with no control in any case is a record-source field.
			{ name: 'ID', type: 'Access.AccessField' },
		]);
	});

	it('lists the control under the design s name', () => {
		expect([...typeInfoListedNames(STREAM, DESIGN, 1252)])
			.toEqual(['Detail', 'Comments', 'UserName', 'lblHeading', 'cmdSave', 'STATUS']);
	});

	it('is carried forward as Access wrote it when the design is saved again', () => {
		// Access keeps the entry through a case-only rename; dropping it and
		// appending the new spelling would spend an ordinal and move it.
		const controls = buildTypeInfo('form', Buffer.alloc(16), [
			entry(0, 'Detail', 6296), entry(2, 'COMMENTS'), entry(3, 'username'),
			entry(4, 'lblheading'), entry(5, 'cmdsave'), entry(6, 'Status'),
		], 1252);
		expect(updateTypeInfo('form', DESIGN, controls, 1252).equals(controls)).toBe(true);
		const renamed = updateTypeInfo('form', DESIGN, controls, 1252, new Map([['cmdsave', 'cmdSave']]));
		expect(renamed.equals(controls)).toBe(true);
		// A rename to another name still moves the entry to the end.
		const other = updateTypeInfo(
			'form', designOf([TEXT_BOX, 'Comments'], [TEXT_BOX, 'UserName'], [LABEL, 'lblHeading'],
				[COMMAND_BUTTON, 'btnSave'], [TEXT_BOX, 'STATUS']),
			controls, 1252, new Map([['cmdSave', 'btnSave']]),
		);
		expect(readTypeInfo(other, 1252).map((one) => [one.ordinal, one.name]).pop()).toEqual([5, 'btnSave']);
	});
});
