import { describe, expect, it } from 'vitest';
import { formatVbaModule } from '../../src/analyzer/format/formatModule';
import { isSmartBlockClosedAhead } from '../../src/vbaSmartEnter';
import { Package, children } from '../../src/vba/ooxml';
import { ZipArchive } from '../../src/vba/zip';
import { decompress } from '../../src/vba/ovba';
import { composeStdFont } from '../../src/vba/oforms/formStream';

describe('Round 13 binary engine, formatter, and smart-enter regressions', () => {
	it('handles self-closing <Relationships/>, $ tokens, and comments with > / CDATA in ooxml', () => {
		const zip = new ZipArchive();
		zip.write(
			'[Content_Types].xml',
			Buffer.from('<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"></Types>', 'utf8'),
		);
		zip.write(
			'xl/_rels/workbook.xml.rels',
			Buffer.from('<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>', 'utf8'),
		);
		const pkg = new Package(zip);
		const id = pkg.addRelationship('xl/workbook.xml', 'http://example.com/rel', 'xl/file$&1.bin');
		expect(id).toBe('rId1');
		const relsXml = pkg.read('xl/_rels/workbook.xml.rels');
		expect(relsXml).toContain('Target="file$&amp;1.bin"');
		expect(relsXml).toContain('</Relationships>');

		pkg.addOverride('xl/file$&1.bin', 'application/octet-stream');
		expect(pkg.read('[Content_Types].xml')).toContain('PartName="/xl/file$&1.bin"');

		const xml = '<root><!-- a > b --><![CDATA[<ignored/>]]><child/></root>';
		const kids = children(xml, '<root>'.length, xml.indexOf('</root>'));
		expect(kids.map((k) => k.name)).toEqual(['child']);
	});

	it('sets UTF-8 flag (0x0800) on non-ASCII ZIP entry names and rejects >255 byte StdFont names', () => {
		const zip = new ZipArchive();
		zip.write('café.txt', Buffer.from('hi', 'utf8'));
		const bytes = zip.toBytes();
		const reparsed = ZipArchive.read(bytes);
		expect(reparsed.has('café.txt')).toBe(true);
		// Local file header general purpose bit flag at offset 6 must have bit 11 (0x0800) set.
		expect(bytes.readUInt16LE(6) & 0x0800).toBe(0x0800);

		expect(() => composeStdFont('A'.repeat(256), 8)).toThrow(RangeError);
	});

	it('rejects a 1-byte truncated copy token at chunkEnd in ovba decompress', () => {
		// Signature 0x01, chunk header: compressed (bit 15 = 1), sig 0b011, size-1 = 1 (2 data bytes):
		// byte 0 = flagByte 0x01 (copy token), byte 1 = only 1 byte left before chunkEnd, followed by another chunk.
		const header = 0x8000 | (0b011 << 12) | 1;
		const buf = Buffer.from([
			0x01,
			header & 0xff,
			(header >> 8) & 0xff,
			0x01,
			0x00,
			0x00,
			0x00,
		]);
		expect(() => decompress(buf, 'Test')).toThrow(/Truncated copy token/);
	});

	it('balances nested and sibling blocks in isSmartBlockClosedAhead', () => {
		const nested = [
			'Sub Demo()',
			'    If a Then',
			'        If b Then',
			'    End If',
			'End Sub',
		];
		expect(isSmartBlockClosedAhead(nested, 2, { endKeyword: 'End If' })).toBe(false);

		const sibling = [
			'Sub Demo()',
			'    If a Then',
			'    If b Then',
			'    End If',
			'End Sub',
		];
		expect(isSmartBlockClosedAhead(sibling, 1, { endKeyword: 'End If' })).toBe(false);

		const closed = [
			'Sub Demo()',
			'    If a Then',
			'        x = 1',
			'    End If',
			'End Sub',
		];
		expect(isSmartBlockClosedAhead(closed, 1, { endKeyword: 'End If' })).toBe(true);
	});

	it('formats spaced & as binary concatenation while keeping glued suffixes intact', () => {
		const src = [
			'Sub Demo()',
			'    a = x &y',
			'    b = x &"hi"',
			'    c = x&',
			'    d = rs!Field',
			'End Sub',
		].join('\n');
		const formatted = formatVbaModule(src, { tabSize: 4, insertSpaces: true }).text ?? '';
		expect(formatted).toContain('a = x & y');
		expect(formatted).toContain('b = x & "hi"');
		expect(formatted).toContain('c = x&');
		expect(formatted).toContain('d = rs!Field');
	});
});
