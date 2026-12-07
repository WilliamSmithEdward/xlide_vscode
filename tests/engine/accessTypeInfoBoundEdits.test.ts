// A form's TypeInfo after a design edit, against the stream Access itself
// writes. The fixtures are the Orders form of a database Access 16.0 made:
// tblOrders (ID, Qty, Order Date, Amount, Unit Price), and a form bound to it
// with text boxes Qty and Order Date bound to their fields. Access then added
// a text box NewOne, renamed Qty to Quantity, or removed Qty, each in its own
// copy. tests/fixtures/access/typeInfoEdits holds each design blob and
// TypeInfo stream, extracted from those databases.
//
// A control named for a field hides the field's entry; renamed or removed, it
// leaves the field listed again at the next ordinal. A field keeps the
// identifier Access stored, `Unit Price` with its space (issue #206).

import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { parseAccessDesign } from '../../src/vba/access/accessDesign';
import { readTypeInfo, typeInfoMembers, updateTypeInfo } from '../../src/vba/access/accessTypeInfo';

const DIR = path.join(__dirname, '..', 'fixtures', 'access', 'typeInfoEdits');
const read = (name: string): Buffer => readFileSync(path.join(DIR, name));
const BASE_DESIGN = parseAccessDesign(read('base.blob'));
const BASE_STREAM = read('base.typeinfo');

describe("a bound form's TypeInfo after a design edit, as Access writes it", () => {
	it.each([
		['add', new Map<string, string>()],
		['rename', new Map([['Qty', 'Quantity']])],
		['remove', new Map<string, string>()],
	])('%s: byte for byte', (edit, renamed) => {
		const written = updateTypeInfo('form', parseAccessDesign(read(`${edit}.blob`)), BASE_STREAM, 1252, renamed, BASE_DESIGN);
		expect(written.equals(read(`${edit}.typeinfo`)), readTypeInfo(written, 1252).map((e) => `${e.ordinal}:${e.name}`).join(' ')).toBe(true);
	});

	it('lists the field a removed control hid, and keeps a field named with a space as stored', () => {
		const design = parseAccessDesign(read('remove.blob'));
		const written = updateTypeInfo('form', design, BASE_STREAM, 1252, new Map(), BASE_DESIGN);
		expect(typeInfoMembers(written, design, 'form', 1252).map((member) => member.name))
			.toEqual(['Detail', 'Order_Date', 'ID', 'Amount', 'Unit Price', 'Qty']);
	});
});
