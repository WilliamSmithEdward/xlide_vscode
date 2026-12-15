import { describe, expect, it, vi } from 'vitest';
import { outlineNodeTooltip, type VbaOutlineNode } from '../../src/vbaOutlineCore';
import { encapsulateField } from '../../src/analyzer/refactor/encapsulateField';
import { renameIdentifierInMExpression, extractQueryDependencies } from '../../src/vba/powerQuery/sectionParser';
import { analyzeMFormula, findMIdentifierOccurrences } from '../../src/powerQuery/mLanguage';
import { ZipArchive } from '../../src/vba/zip';
import { XlsxWorkbook } from '../../src/vba/xlsx';

function makeOutlineNode(partial: Partial<VbaOutlineNode> & { symbol: VbaOutlineNode['symbol'] }): VbaOutlineNode {
	return {
		id: partial.id ?? 'sym::test',
		symbol: partial.symbol,
		fullStartLine: partial.fullStartLine ?? 0,
		fullEndLine: partial.fullEndLine ?? 0,
		nameLine: partial.nameLine ?? 11,
		nameCharacter: partial.nameCharacter ?? 0,
		nameEndLine: partial.nameEndLine ?? 11,
		nameEndCharacter: partial.nameEndCharacter ?? 5,
		children: partial.children ?? [],
	};
}

describe('Round 16 bug, perf, QoL, and UI/UX hunt regressions', () => {
	it('formats outlineNodeTooltip in natural word order for typed VBA symbols and PQ steps', () => {
		const fnNode = makeOutlineNode({
			symbol: {
				name: 'CalcTotal',
				kind: 'function',
				detail: 'Public Function As Long',
				visibility: 'public',
				span: { start: 0, end: 10 },
				nameSpan: { start: 0, end: 9 },
			},
			nameLine: 11,
		});
		expect(outlineNodeTooltip(fnNode)).toBe('Public Function CalcTotal As Long (line 12)');

		const localArr = makeOutlineNode({
			symbol: {
				name: 'items',
				kind: 'localVariable',
				detail: 'Local() As String',
				visibility: 'private',
				span: { start: 0, end: 10 },
				nameSpan: { start: 0, end: 5 },
			},
			nameLine: 14,
		});
		expect(outlineNodeTooltip(localArr)).toBe('Local items() As String (line 15)');

		const pqStep = makeOutlineNode({
			id: 'pq-step::Filtered Rows',
			symbol: {
				name: 'Filtered Rows',
				kind: 'localVariable',
				detail: 'Transform (result)',
				visibility: 'public',
				span: { start: 0, end: 10 },
				nameSpan: { start: 0, end: 13 },
			},
			nameLine: 4,
		});
		expect(outlineNodeTooltip(pqStep)).toBe('Step Filtered Rows: Transform (result) (line 5)');
	});

	it('refuses encapsulateField immediately without parsing when caret is not on an identifier', () => {
		const source = 'Option Explicit\nPublic Count As Long\n\nSub Main()\nEnd Sub\n';
		const blankLineOffset = source.indexOf('\n\n') + 1;
		const res = encapsulateField({ source, offset: blankLineOffset });
		expect(res.ok).toBe(false);
	});

	it('preserves lambda parameter scope across commas inside nested let...in expressions', () => {
		const expr = 'let\n    x = 10,\n    Fn = (x) => let a = x + 1, b = x + 2 in a + b,\n    Out = x + Fn(1)\nin\n    Out';
		const renamed = renameIdentifierInMExpression(expr, 'x', 'Total');
		// Outer step `x` and `Out = x + Fn(1)` are renamed; lambda body `a = x + 1, b = x + 2` stays `x`.
		expect(renamed).toContain('Fn = (x) => let a = x + 1, b = x + 2 in a + b');
		expect(renamed).toContain('Out = Total + Fn(1)');

		const deps = extractQueryDependencies('(x) => let a = x + 1, b = x + 2 in a + b', 'Self', ['x', 'OuterQuery']);
		expect(deps).not.toContain('x');

		const occs = findMIdentifierOccurrences(expr, 'x');
		// Only step decl `x = 10` and `Out = x + Fn(1)` should match, not the lambda param or its two uses.
		expect(occs.length).toBe(2);

		const diags = analyzeMFormula(expr);
		expect(diags.filter((d) => d.code === 'pq-unused-step')).toHaveLength(0);
	});

	it('resolves XlsxWorkbook sheetDimensions via ZipArchive.readPrefix without inflating the full sheet', () => {
		const zip = new ZipArchive();
		zip.write('[Content_Types].xml', Buffer.from('<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'));
		zip.write('xl/workbook.xml', Buffer.from(
			'<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="BigSheet" sheetId="1" r:id="rId1"/></sheets></workbook>',
		));
		zip.write('xl/_rels/workbook.xml.rels', Buffer.from(
			'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
		));
		const padding = Array.from({ length: 2000 }, (_, i) => `<row r="${i + 2}"><c r="A${i + 2}" t="inlineStr"><is><t>v_${(i * 2654435761) >>> 0}_${i.toString(36)}</t></is></c></row>`).join('');
		const sheetXml = `<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><dimension ref="A1:Z1000"/><sheetData>${padding}</sheetData></worksheet>`;
		zip.write('xl/worksheets/sheet1.xml', Buffer.from(sheetXml, 'utf8'));

		const wb = XlsxWorkbook.fromBuffer(zip.toBytes());
		const readSpy = vi.spyOn(ZipArchive.prototype, 'read');
		const prefixSpy = vi.spyOn(ZipArchive.prototype, 'readPrefix');
		const summaries = wb.sheetSummaries();
		expect(summaries).toHaveLength(1);
		expect(summaries[0].dimensions).toBe('A1:Z1000');
		expect(prefixSpy).toHaveBeenCalledWith('xl/worksheets/sheet1.xml', expect.any(Number));
		expect(readSpy).not.toHaveBeenCalledWith('xl/worksheets/sheet1.xml');
		readSpy.mockRestore();
		prefixSpy.mockRestore();
	});
});
