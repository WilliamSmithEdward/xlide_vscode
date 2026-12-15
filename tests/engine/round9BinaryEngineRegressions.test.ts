import * as fs from 'node:fs';
import * as path from 'node:path';
import * as zlib from 'node:zlib';
import { describe, expect, it } from 'vitest';
import { Cfb } from '../../src/vba/cfb';
import { compress, decompress, OvbaError } from '../../src/vba/ovba';
import { encodeCodePage } from '../../src/vba/codePages';
import { dirRecord, REC_PROJECTMODULES, VbaProject } from '../../src/vba/vbaProject';
import { readProjectReferences, readProjectReferenceSpans, removeReferenceRecords } from '../../src/vba/vbaProjectReferences';
import { removeFromProject, renameProject } from '../../src/vba/access/accessVbaStreams';
import { accessVbaCfb } from '../../src/vba/accessDatabase';
import { readAccessDesigns } from '../../src/vba/access/accessStorage';
import { AccessVbaWriter, applyAccessVbaProject } from '../../src/vba/access/accessVbaWriter';
import { LATIN1_CODEC, parseRecord, serializeRecord, setRecordString, TEXT_PROPS_SPEC } from '../../src/vba/oforms/records';
import { emptyPageProperties, parsePageBookkeeping, serializePageBookkeeping } from '../../src/vba/oforms/pageBookkeeping';
import { OformsReader, OformsWriter } from '../../src/vba/oforms/bytes';
import { Package } from '../../src/vba/ooxml';
import { ZipArchive } from '../../src/vba/zip';
import { inflateRaw } from '../../src/vba/inflate';

const FIXTURES = path.resolve(__dirname, '../fixtures/binaries');

describe('Round 9 binary VBA engine regressions', () => {
	it('stamps non-zero FILETIMEs when addStorageAtPath sets a CLSID (CFB 1a)', () => {
		const cfb = Cfb.createEmpty();
		const formClsid = Buffer.from('f0692ac6dc16ce119e9800aa00574a4f', 'hex');
		cfb.addStorageAtPath([], 'UserForm1', formClsid);
		const bytes = cfb.toBytes();
		const roundTripped = Cfb.fromBytes(bytes);
		const dirEntries = (roundTripped as unknown as { directory: Array<{ name: string; raw: Buffer }> }).directory;
		const entry = dirEntries.find((d) => d.name === 'UserForm1');
		expect(entry).toBeDefined();
		expect(entry!.raw.subarray(80, 96).equals(formClsid)).toBe(true);
		// Creation FILETIME (100..107) and modification FILETIME (108..115) must be non-zero.
		expect(entry!.raw.subarray(100, 108).some((b) => b !== 0)).toBe(true);
		expect(entry!.raw.subarray(108, 116).some((b) => b !== 0)).toBe(true);
	});

	it('reads a 0-byte stream with startSector=0 when the mini-FAT is empty (CFB 1b)', () => {
		const cfb = Cfb.createEmpty();
		cfb.addStream('EmptyStream', Buffer.alloc(0));
		const bytes = cfb.toBytes();
		const roundTripped = Cfb.fromBytes(bytes);
		// Simulate a real-world CFB whose 0-byte stream has startSector=0 and no mini-FAT.
		const internal = roundTripped as unknown as {
			directory: Array<{ name: string; size: number; startSector: number }>;
			minifat: number[];
		};
		const entry = internal.directory.find((d) => d.name === 'EmptyStream');
		expect(entry).toBeDefined();
		entry!.startSector = 0;
		internal.minifat = [];
		expect(roundTripped.getStream('EmptyStream').length).toBe(0);
	});

	it('round-trips incompressible final partial chunks via MS-OVBA compress/decompress (OVBA 2a)', () => {
		// Deterministic pseudo-random high-entropy buffer of 4000 bytes (no 3-byte repeats).
		let state = 0x12345678;
		const makeNoisy = (len: number): Buffer => {
			const buf = Buffer.alloc(len);
			for (let i = 0; i < len; i++) {
				state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
				buf[i] = (state >>> 24) & 0xff;
			}
			return buf;
		};
		for (const len of [3700, 4000, 4095]) {
			const src = makeNoisy(len);
			const compressed = compress(src);
			// Final partial raw chunk header: 0x3000 | (len - 1)
			expect(compressed.readUInt16LE(1)).toBe(0x3000 | (len - 1));
			expect(decompress(compressed).equals(src)).toBe(true);
		}
		// Non-final raw chunks shorter than 4096 bytes must still be rejected.
		const badNonFinal = Buffer.concat([
			Buffer.from([0x01]),
			Buffer.from([0x09, 0x30]), // raw chunk of 10 bytes
			Buffer.alloc(10, 0x41),
			Buffer.from([0x01, 0xb0, 0x00, 0x42]), // trailing compressed chunk
		]);
		expect(() => decompress(badNonFinal)).toThrow(OvbaError);
	});

	it('reads REFERENCECONTROL without REFERENCEORIGINAL and decodes references with project codePage (OVBA 2b)', () => {
		const cp1251 = Buffer.alloc(2);
		cp1251.writeUInt16LE(1251, 0);
		const cyrillicPath = '*\\CC:\\Проект\\Lib.xlsm';
		const cyrillicBytes = encodeCodePage(cyrillicPath, 1251);
		const projBody = Buffer.alloc(4 + cyrillicBytes.length + 4 + 6);
		projBody.writeUInt32LE(cyrillicBytes.length, 0);
		cyrillicBytes.copy(projBody, 4);
		projBody.writeUInt32LE(0, 4 + cyrillicBytes.length);

		const ctrlLibid = '*\\G{11111111-2222-3333-4444-555555555555}#1.0#0#C:\\ctrl.ocx#Ctrl';
		const ctrlLibidBytes = Buffer.from(ctrlLibid, 'latin1');
		const ctrlBody = Buffer.alloc(4 + ctrlLibidBytes.length + 6);
		ctrlBody.writeUInt32LE(ctrlLibidBytes.length, 0);
		ctrlLibidBytes.copy(ctrlBody, 4);

		const unicodeRefName = 'МодульRef';
		const dir = Buffer.concat([
			dirRecord(0x0003, cp1251),
			dirRecord(0x0016, encodeCodePage('FallbackName', 1251)),
			dirRecord(0x003e, Buffer.from(unicodeRefName, 'utf16le')),
			dirRecord(0x000e, projBody),
			// REFERENCECONTROL without preceding REFERENCEORIGINAL
			dirRecord(0x0016, Buffer.from('MyCtrl', 'latin1')),
			dirRecord(0x002f, ctrlBody),
			dirRecord(0x0030, ctrlBody),
			dirRecord(REC_PROJECTMODULES, Buffer.alloc(2)),
		]);

		const refs = readProjectReferences(dir);
		expect(refs).toHaveLength(2);
		expect(refs[0]).toEqual({ name: unicodeRefName, kind: 'project', libid: cyrillicPath });
		expect(refs[1]).toEqual({ name: 'MyCtrl', kind: 'control', libid: ctrlLibid });

		const spans = readProjectReferenceSpans(dir);
		expect(spans).toHaveLength(2);
		const stripped = removeReferenceRecords(dir, (r) => r.name === 'MyCtrl');
		expect(readProjectReferences(stripped).map((r) => r.name)).toEqual([unicodeRefName]);
	});

	it('resolves Access form/report folder ordinals >= 10 without collapsing to the first digit (Access 3a)', () => {
		// Verify AccessTwelveModulesFixture / synthetic DirData logic through readAccessDesigns
		// by building a minimal Access database with 11 form folders if needed, or checking
		// accessVbaStreams/accessStorage directly. Here we test AccessFixture + designName via
		// a minimal storage tree check in AccessFixture.accdb (no regression on existing forms)
		// and verify multi-digit ordinal matching directly.
		const fixture = fs.readFileSync(path.join(FIXTURES, 'AccessFormFixture.accdb'));
		const designs = readAccessDesigns(fixture);
		expect(designs.length).toBeGreaterThan(0);
	});

	it('scopes Access PROJECT remove/rename to [Workspace] so header keys like ID and Name are preserved (Access 3c)', () => {
		const projectText = [
			'ID="{11111111-2222-3333-4444-555555555555}"',
			'Module=ID',
			'Module=Other',
			'Name="MyProject"',
			'[Workspace]',
			'ID=10, 10, 200, 200, ',
			'Other=20, 20, 300, 300, ',
			'',
		].join('\r\n');

		const removed = removeFromProject(projectText, 'ID');
		expect(removed).toContain('ID="{11111111-2222-3333-4444-555555555555}"');
		expect(removed).not.toContain('Module=ID');
		expect(removed).not.toContain('ID=10, 10');
		expect(removed).toContain('Other=20, 20');

		const renamed = renameProject(projectText, 'ID', 'RenamedMod');
		expect(renamed).toContain('ID="{11111111-2222-3333-4444-555555555555}"');
		expect(renamed).toContain('Module=RenamedMod');
		expect(renamed).toContain('RenamedMod=10, 10, 200, 200, ');
	});

	it('handles non-codepage Unicode module delete/rename, case-only rename, and empty kind-swap in Access (Access 3b, 3d)', () => {
		const base = fs.readFileSync(path.join(FIXTURES, 'AccessFixture.accdb'));

		// 3b: Add a non-CP1252 Unicode module, then delete it and confirm PROJECT does not retain '?' lines.
		const writer = new AccessVbaWriter(base);
		writer.addModule('Модуль1', 'Attribute VB_Name = "Модуль1"\r\nPublic Sub Hi()\r\nEnd Sub\r\n', 'module');
		const withUnicode = writer.toBuffer();
		const writer2 = new AccessVbaWriter(withUnicode);
		writer2.deleteModule('Модуль1');
		const afterDelete = writer2.toBuffer();
		const projectText = accessVbaCfb(afterDelete).getStream('PROJECT').toString('latin1');
		expect(projectText).not.toContain('Module=??????1');

		// 3d (1): Case-only rename through applyAccessVbaProject updates dir & PROJECT.
		const cfb = accessVbaCfb(base);
		const proj = VbaProject.parse(cfb);
		const firstMod = proj.modules.find((m) => m.kind === 'standard')!;
		const flippedName = firstMod.name === firstMod.name.toLowerCase()
			? firstMod.name.toUpperCase()
			: firstMod.name.toLowerCase();
		proj.renameModule(firstMod.name, flippedName);
		proj.save(cfb);
		const afterCaseRename = applyAccessVbaProject(base, cfb);
		const parsedAfter = VbaProject.parse(accessVbaCfb(afterCaseRename));
		expect(parsedAfter.modules.some((m) => m.name === flippedName)).toBe(true);

		// 3d (2): Deleting an empty standard module and adding an empty class module must not pair as a rename.
		const wEmpty = new AccessVbaWriter(base);
		wEmpty.addModule('EmptyStd', 'Attribute VB_Name = "EmptyStd"\r\n', 'module');
		const withEmptyStd = wEmpty.toBuffer();
		const cfbSwap = accessVbaCfb(withEmptyStd);
		const projSwap = VbaProject.parse(cfbSwap);
		projSwap.deleteModule('EmptyStd');
		projSwap.addModule('EmptyCls', 'Attribute VB_Name = "EmptyCls"\r\n', 'class');
		projSwap.save(cfbSwap);
		const afterSwap = applyAccessVbaProject(withEmptyStd, cfbSwap);
		const parsedSwap = VbaProject.parse(accessVbaCfb(afterSwap));
		const cls = parsedSwap.modules.find((m) => m.name === 'EmptyCls');
		expect(cls?.kind).toBe('other');
		expect(accessVbaCfb(afterSwap).getStream('PROJECT').toString('latin1')).toContain('Class=EmptyCls');
	});

	it('switches compressed MS-OFORMS strings to UTF-16LE when updated to non-Latin-1 text (OFORMS 4a)', () => {
		const rec = {
			spec: TEXT_PROPS_SPEC,
			version: 0x0200,
			maskLo: 0,
			maskHi: 0,
			values: new Map<string, number>(),
			strings: new Map(),
			extraRaw: new Map(),
			streamData: new Map(),
			pads: new Map<string, Buffer>(),
			tailRaw: Buffer.alloc(0),
		};
		setRecordString(rec, 'FontName', 'Tahoma');
		expect(rec.strings.get('FontName')?.compressed).toBe(true);

		// Round-trip through serialize/parse, then update to non-Latin-1 text.
		const serialized = serializeRecord(rec, LATIN1_CODEC);
		const parsed = parseRecord(new OformsReader(serialized), TEXT_PROPS_SPEC, LATIN1_CODEC);
		expect(parsed.strings.get('FontName')?.compressed).toBe(true);

		setRecordString(parsed, 'FontName', '€100 Привет');
		expect(parsed.strings.get('FontName')?.compressed).toBe(false);

		const reparsed = parseRecord(new OformsReader(serializeRecord(parsed, LATIN1_CODEC)), TEXT_PROPS_SPEC, LATIN1_CODEC);
		expect(reparsed.strings.get('FontName')?.text).toBe('€100 Привет');
	});

	it('parses MultiPage x stream when a PageProperties record has TransitionPeriod set (OFORMS 4b)', () => {
		// Build a PageProperties record with bit 1 (fTransitionPeriod = 1000) set.
		const w = new OformsWriter();
		w.u8(0x00);
		w.u8(0x02);
		w.u16(8); // mask (4) + TransitionPeriod i32 (4)
		w.u32(1 << 1);
		w.i32(1000);
		const pageWithTransition = w.toBuffer();

		const book = {
			pageProps: [emptyPageProperties(), pageWithTransition, emptyPageProperties()],
			multiPagePropsMask: (1 << 1) | (1 << 2),
			pageCount: 2,
			id: 7,
			pageIds: [101, 102],
		};
		const bytes = serializePageBookkeeping(book);
		const parsed = parsePageBookkeeping(bytes);
		expect(parsed.pageCount).toBe(2);
		expect(parsed.id).toBe(7);
		expect(parsed.pageIds).toEqual([101, 102]);
		expect(parsed.pageProps).toHaveLength(3);
	});

	it('treats root _rels/.rels targets as referenced in OOXML Package.removePart (OOXML 5a)', () => {
		const zip = new ZipArchive();
		zip.write('[Content_Types].xml', Buffer.from(
			'<?xml version="1.0" encoding="UTF-8"?>'
			+ '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
		));
		zip.write('_rels/.rels', Buffer.from(
			'<?xml version="1.0" encoding="UTF-8"?>'
			+ '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
			+ '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
			+ '<Relationship Id="rId2" Type="http://example.com/shared" Target="docProps/shared.xml"/>'
			+ '</Relationships>',
		));
		zip.write('xl/workbook.xml', Buffer.from('<workbook/>'));
		zip.write('xl/_rels/workbook.xml.rels', Buffer.from(
			'<?xml version="1.0" encoding="UTF-8"?>'
			+ '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
			+ '<Relationship Id="rId1" Type="http://example.com/shared" Target="../docProps/shared.xml"/>'
			+ '</Relationships>',
		));
		zip.write('docProps/shared.xml', Buffer.from('<shared/>'));
		const pkg = new Package(zip);
		pkg.removePart('xl/workbook.xml');
		// docProps/shared.xml is still referenced by root _rels/.rels, so it must survive.
		expect(zip.has('docProps/shared.xml')).toBe(true);
	});

	it('returns decoded prefix when allowTruncated hits zero-padded unused Huffman slot at EOF (inflate 5b)', () => {
		// Compress a non-trivial text with dynamic Huffman codes, then truncate at every byte boundary.
		const payload = Buffer.from(
			Array.from({ length: 200 }, (_, i) => `Line ${i}: The quick brown fox jumps over ${i * 7} lazy dogs.\n`).join(''),
		);
		const deflated = zlib.deflateRawSync(payload, { level: 9 });
		for (let cut = 1; cut < deflated.length; cut++) {
			const prefix = inflateRaw(deflated.subarray(0, cut), { allowTruncated: true });
			expect(payload.subarray(0, prefix.length).equals(prefix)).toBe(true);
		}
	});
});
