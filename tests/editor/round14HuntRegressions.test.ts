import { describe, expect, it } from 'vitest';
import * as fs from 'fs';
import * as path from 'path';
import { ZipArchive } from '../../src/vba/zip';
import { Package } from '../../src/vba/ooxml';
import { defaultStory, documentStories, editStoryShape, listStoryShapes } from '../../src/vba/docShapes';
import { editSlideShape, listSlideShapes, presentationSlides, requireSlide } from '../../src/vba/pptShapes';
import { XlsxWorkbook } from '../../src/vba/xlsx';
import { addVbaProjectToPackage } from '../../src/vba/addVbaProject';

const FIXTURES = path.join(__dirname, '..', 'fixtures', 'binaries');
const SRC = path.join(__dirname, '..', '..', 'src');

describe('Round 14 bug, perf, and diagnostics regressions', () => {
	it('docShapes: expands a trailing self-closing <w:p/> when adding a floating shape', () => {
		const zip = ZipArchive.read(fs.readFileSync(path.join(FIXTURES, 'WordShapesFixture.docm')));
		const body = defaultStory(documentStories(zip));
		const xml = zip.read(body.path).toString('utf8');
		// Replace the last </w:p> paragraph with a self-closing <w:p/> right before <w:sectPr
		const sectIdx = xml.lastIndexOf('<w:sectPr');
		expect(sectIdx).toBeGreaterThan(0);
		const patched = xml.slice(0, sectIdx) + '<w:p w14:paraId="12345678"/>' + xml.slice(sectIdx);
		zip.write(body.path, Buffer.from(patched, 'utf8'));

		editStoryShape(zip, body, {
			action: 'add',
			name: 'SelfClosingAnchorBox',
			type: 'rectangle',
			left: 50,
			top: 60,
			width: 120,
			height: 40,
			text: 'Hello',
		});

		const updatedXml = zip.read(body.path).toString('utf8');
		expect(updatedXml).not.toContain('<w:p w14:paraId="12345678"/><w:r>');
		expect(updatedXml).toMatch(/<w:p w14:paraId="12345678"><w:r>[\s\S]*?<\/w:r><\/w:p><w:sectPr/);

		const reopened = ZipArchive.read(zip.toBytes());
		const added = listStoryShapes(reopened, defaultStory(documentStories(reopened)))
			.find((s) => s.name === 'SelfClosingAnchorBox');
		expect(added).toBeDefined();
		expect(added?.left).toBe(50);
		expect(added?.top).toBe(60);
		expect(added?.width).toBe(120);
		expect(added?.height).toBe(40);
	});

	it('pptShapes: moves a p:graphicFrame by updating p:xfrm in place without nesting a:xfrm', () => {
		const zip = ZipArchive.read(fs.readFileSync(path.join(FIXTURES, 'PowerPointShapesFixture.pptm')));
		const slide1 = requireSlide(presentationSlides(zip), 'Slide 1');
		const xml = zip.read(slide1.path).toString('utf8');
		const graphicFrame = [
			'<p:graphicFrame>',
			'<p:nvGraphicFramePr>',
			'<p:cNvPr id="999" name="TableFrame"/>',
			'<p:cNvGraphicFramePr/>',
			'<p:nvPr/>',
			'</p:nvGraphicFramePr>',
			'<p:xfrm><a:off x="127000" y="254000"/><a:ext cx="1270000" cy="635000"/></p:xfrm>',
			'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"/></a:graphic>',
			'</p:graphicFrame>',
		].join('');
		const spTreeClose = xml.lastIndexOf('</p:spTree>');
		expect(spTreeClose).toBeGreaterThan(0);
		zip.write(slide1.path, Buffer.from(xml.slice(0, spTreeClose) + graphicFrame + xml.slice(spTreeClose), 'utf8'));

		editSlideShape(zip, slide1, {
			action: 'update',
			name: 'TableFrame',
			left: 100,
			top: 200,
			width: 300,
			height: 150,
		});

		const updatedXml = zip.read(slide1.path).toString('utf8');
		const frameMatch = /<p:graphicFrame>[\s\S]*?<\/p:graphicFrame>/.exec(updatedXml);
		expect(frameMatch).not.toBeNull();
		// Must not nest <a:xfrm> inside <p:xfrm>
		expect(frameMatch![0]).not.toContain('<a:xfrm');
		expect(frameMatch![0]).toContain('<p:xfrm>');

		const reopened = ZipArchive.read(zip.toBytes());
		const moved = listSlideShapes(reopened, requireSlide(presentationSlides(reopened), 'Slide 1'))
			.find((s) => s.name === 'TableFrame');
		expect(moved).toBeDefined();
		expect(moved?.left).toBe(100);
		expect(moved?.top).toBe(200);
		expect(moved?.width).toBe(300);
		expect(moved?.height).toBe(150);
	});

	it('xlsxShapes/ooxml: deleting a picture preserves shared media referenced by another drawing', () => {
		const book = XlsxWorkbook.fromBuffer(fs.readFileSync(path.join(FIXTURES, 'ShapesPictureChartFixture.xlsm')));
		const zip = ZipArchive.read(book.toBytes());
		const pkg = new Package(zip);

		// Find the media target referenced by drawing1.xml
		const drawing1Rels = pkg.relationships('xl/drawings/drawing1.xml');
		const mediaRel = drawing1Rels.find((r) => r.path.startsWith('xl/media/'));
		expect(mediaRel).toBeDefined();
		const mediaPath = mediaRel!.path;
		expect(pkg.isReferenced(mediaPath)).toBe(true);

		// Add a second drawing rels referencing the same media part
		const relTarget = '../media/' + path.posix.basename(mediaPath);
		zip.write(
			'xl/drawings/_rels/drawing2.xml.rels',
			Buffer.from(
				`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
				+ `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
				+ `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="${relTarget}"/>`
				+ `</Relationships>`,
				'utf8',
			),
		);

		const bookWithSharedMedia = XlsxWorkbook.fromBuffer(zip.toBytes());
		bookWithSharedMedia.editShape('Sheet1', { action: 'delete', name: 'Picture 4' });

		const afterDelete = ZipArchive.read(bookWithSharedMedia.toBytes());
		// Shared media must survive because drawing2.xml.rels still references it
		expect(afterDelete.has(mediaPath)).toBe(true);
		// And once drawing2's rels is removed, Package.isReferenced reports false
		afterDelete.delete('xl/drawings/_rels/drawing2.xml.rels');
		expect(new Package(afterDelete).isReferenced(mediaPath)).toBe(false);
	});

	it('addVbaProject: resolves relative targets and skips rewriting sheets that already have codeName', () => {
		const blankPath = path.join(__dirname, '..', '..', 'assets', 'templates', 'blank.xlsm');
		const templateBytes = fs.readFileSync(blankPath);
		const zip = ZipArchive.read(templateBytes);
		// Convert blank.xlsm into a macro-free workbook without vbaProject.bin so addVbaProjectToPackage can run
		const pkg = new Package(zip);
		for (const rel of pkg.relationships('xl/workbook.xml')) {
			if (rel.path.endsWith('vbaProject.bin')) {
				pkg.removeRelationship('xl/workbook.xml', rel.id);
				pkg.removePart(rel.path);
			}
		}
		// Change workbook content type to macro-free xlsx and use a dot-relative Target in _rels/.rels
		const ct = zip.read('[Content_Types].xml').toString('utf8')
			.replace('sheet.macroEnabled.main+xml', 'sheet.main+xml');
		zip.write('[Content_Types].xml', Buffer.from(ct, 'utf8'));
		const rootRels = zip.read('_rels/.rels').toString('utf8')
			.replace('Target="xl/workbook.xml"', 'Target="./xl/workbook.xml"');
		zip.write('_rels/.rels', Buffer.from(rootRels, 'utf8'));

		// Ensure sheet1 already has codeName="Sheet1" and is preserved untouched
		const sheet1Before = zip.read('xl/worksheets/sheet1.xml').toString('utf8');
		expect(sheet1Before).toContain('codeName="Sheet1"');

		const result = addVbaProjectToPackage(zip.toBytes(), 'xlsm', templateBytes);
		const outZip = ZipArchive.read(result.bytes);
		expect(outZip.has('xl/vbaProject.bin')).toBe(true);
		expect(outZip.read('xl/worksheets/sheet1.xml').toString('utf8')).toBe(sheet1Before);
	});

	it('vbaLiveDiagnostics promotes early-pass diagnostics into lastDiagnostics when full pass adopts them', () => {
		const src = fs.readFileSync(path.join(SRC, 'vbaLiveDiagnostics.ts'), 'utf8');
		const adoptIdx = src.indexOf('scheduler.shouldPublish(key, generation, pass);');
		expect(adoptIdx).toBeGreaterThan(0);
		const block = src.slice(adoptIdx, adoptIdx + 400);
		expect(block).toContain('lastDiagnostics.set(key, {');
	});

	it('vbaCanonicalCaseController ignores self-edits in handleTextDocumentChange', () => {
		const src = fs.readFileSync(path.join(SRC, 'vbaCanonicalCaseController.ts'), 'utf8');
		const fnIdx = src.indexOf('handleTextDocumentChange(');
		expect(fnIdx).toBeGreaterThan(0);
		const block = src.slice(fnIdx, fnIdx + 400);
		expect(block).toContain('this._applyingCanonicalCase.has(event.document)');
	});

	it('vbaTypingAutomation guards editor.edit with try/catch and tracks self-edit ranges in loop iterator sync', () => {
		const src = fs.readFileSync(path.join(SRC, 'vbaTypingAutomation.ts'), 'utf8');
		expect(src).toContain('applying.set(doc, { range: editRange, text: syncEdit.newText });');
		expect(src).toContain('change.range.start.line === selfEdit.range.start.line');
	});
});
