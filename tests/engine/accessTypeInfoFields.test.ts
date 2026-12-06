// A bound form's TypeInfo lists its record source's fields after its
// controls: ID, Amount and Unit Price on the fixture's Orders form, bound to
// tblOrders. Writing the stream after a design edit dropped every one of
// them, since the design holds no object of their names, and then code that
// reads `Me.Amount` was refused. The entries stay; a removed control's goes.

import { readFileSync } from 'node:fs';
import path from 'node:path';
import { describe, expect, it } from 'vitest';
import { accessDesignObjectName, parseAccessDesign, type AccessDesign } from '../../src/vba/access/accessDesign';
import { readTypeInfo, updateTypeInfo } from '../../src/vba/access/accessTypeInfo';
import { readAccessDesignNames } from '../../src/vba/access/accessVbaWriter';

const DATABASE = path.join(__dirname, '..', 'fixtures', 'binaries', 'AccessBoundFormFixture.accdb');
const TEXT_BOX = 109;
const TEXT_BOX_ID = 4717;
const FIELD_ID = 7935;

const orders = readAccessDesignNames(readFileSync(DATABASE)).find((design) => design.name === 'Orders')!;
const DESIGN = parseAccessDesign(orders.blob!);
const STREAM = orders.typeInfo!;

/** The stream's entries as `ordinal:name/id`. */
function listed(stream: Buffer): string[] {
	return readTypeInfo(stream, 1252).map((entry) => `${entry.ordinal}:${entry.name}/${entry.ident}`);
}

/** The design with a text box of this name added. */
function withTextBox(name: string): AccessDesign {
	return {
		...DESIGN,
		objects: [...DESIGN.objects, {
			marker: 0xff,
			type: TEXT_BOX,
			records: [{ id: 1, code: 20, valueType: 0, width: 0, value: Buffer.from(name, 'utf16le') }],
		}],
	};
}

describe("a bound form's field entries, across a design edit", () => {
	it('are what the fixture lists after its controls', () => {
		expect(listed(STREAM)).toEqual([
			'0:Detail/6296', '1:Qty/4717', '2:Order Date/4717', '3:ID/7935', '4:Amount/7935', '5:Unit Price/7935',
		]);
	});

	it('stay, with their ordinals, when a control is added', () => {
		expect(listed(updateTypeInfo('form', withTextBox('NewOne'), STREAM, 1252))).toEqual([
			'0:Detail/6296', '1:Qty/4717', '2:Order Date/4717', '3:ID/7935', '4:Amount/7935', '5:Unit Price/7935',
			`6:NewOne/${TEXT_BOX_ID}`,
		]);
	});

	it('stay when a control is removed, whose own entry goes', () => {
		const withoutQty: AccessDesign = {
			...DESIGN,
			objects: DESIGN.objects.filter((object, index) => index === 0 || accessDesignObjectName(object) !== 'Qty'),
		};
		expect(listed(updateTypeInfo('form', withoutQty, STREAM, 1252))).toEqual([
			'0:Detail/6296', '2:Order Date/4717', '3:ID/7935', '4:Amount/7935', '5:Unit Price/7935',
		]);
	});

	it('become the control that takes a field name', () => {
		expect(listed(updateTypeInfo('form', withTextBox('Amount'), STREAM, 1252))).toContain(`4:Amount/${TEXT_BOX_ID}`);
		expect(listed(updateTypeInfo('form', withTextBox('Amount'), STREAM, 1252))).not.toContain(`4:Amount/${FIELD_ID}`);
	});
});
