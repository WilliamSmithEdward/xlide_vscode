import { describe, it, expect, afterEach } from 'vitest';
import * as zlib from 'zlib';
import { inflateRaw, InflateError } from '../src/vba/inflate';
import { platformCodec } from '../src/vba/containerCodecNode';
import { decompress, OvbaError } from '../src/vba/ovba';
import { findElement, children, decodeXml } from '../src/vba/ooxml';
import { sheetGrid } from '../src/vba/xlsxGrid';
import { buildExcelPowerQueryPreviewScript, buildExcelPreviewWorkerScript } from '../src/powerQuery/pqLivePreview';
import { parseFormMarkup, FormMarkupError } from '../src/vba/oforms/markup';
import { skipSiteDepthsAndTypes } from '../src/vba/oforms/formStream';
import { parseFrmHeader, FrmHeaderError } from '../src/vba/vb6/frmHeader';
import { WebBuffer } from '../src/util/webBuffer';
import { parseModule } from '../src/analyzer/parser/parseModule';
import { forEachSubExpression } from '../src/analyzer/diagnostics/exprWalk';
import type { ExprNode } from '../src/analyzer/parser/ast';
import { analyzeVbaModuleSource } from '../src/vbaModuleAnalysis';
import { analyzePowerQueryGraph } from '../src/powerQuery/mLanguage';
import { parseAccessDesign } from '../src/vba/access/accessDesign';
import { AccessDataPage } from '../src/vba/access/accessDataPage';
import { AccessFormatError, ACCESS_PAGE_SIZE } from '../src/vba/access/accessFormat';
import { Cfb, CfbError } from '../src/vba/cfb';
import { AnalysisWorkerState } from '../src/analysisWorkerLogic';
import {
	forgetHostFiles,
	isHostFilePrimed,
	primeHostFile,
	takeHostFileWrites,
	platformHost,
} from '../src/vba/hostPlatformWeb';
import {
	assertVbaProjectAccess,
	authorizeVbaProject,
	clearVbaProjectAuthorizations,
	revokeVbaProjectAuthorization,
	shareVbaProjectAuthorization,
	VbaProjectLockedError,
	type VbaProjectProtection,
} from '../src/vba/projectProtection';
import { diffLines } from '../src/util/lineDiff';
import { applyModuleEdits } from '../src/moduleParts';
import { vb6DeclaredType } from '../src/vba/vb6/frmScene';
import { decodeCodePage } from '../src/vba/codePages';
import { hostObjectModelForTokens } from '../src/analyzer/host/hostRegistry';

describe('memory leak and crash hardening regressions', () => {
	afterEach(() => {
		forgetHostFiles();
		takeHostFileWrites();
		clearVbaProjectAuthorizations();
	});

	it('caps inflateRaw initial pre-allocation and rejects deflate bombs exceeding maxOutputBytes', () => {
		const payload = Buffer.alloc(1024 * 64, 0x41);
		const deflated = zlib.deflateRawSync(payload);
		// Forged 4 GB expectedSize must not throw RangeError / OOM on a tiny stream.
		const inflated = inflateRaw(deflated, { expectedSize: 0xFFFFFFFF });
		expect(inflated.length).toBe(payload.length);

		// Output exceeding maxOutputBytes must throw InflateError in pure-TS inflateRaw.
		expect(() => inflateRaw(deflated, { maxOutputBytes: 4096 })).toThrow(InflateError);

		// Desktop zlib codec must also enforce maxOutputBytes.
		expect(() => platformCodec.inflateRaw(deflated, { maxOutputBytes: 4096 })).toThrow();
	});

	it('rejects MS-OVBA compressed chunks exceeding 4096 decompressed bytes', () => {
		// 0x01 signature, chunk header 0xB002 (compressed flag=1, sig=0b011, size-1=2 => 3 bytes),
		// flag byte 0x02 (bit0=literal 0x00, bit1=copy token 0x0FFF -> offset=1, length=4098).
		// Total decompressed bytes in chunk = 1 + 4098 = 4099 > 4096.
		const bomb = Buffer.from([0x01, 0x02, 0xB0, 0x02, 0x00, 0xFF, 0x0F]);
		expect(() => decompress(bomb, 'bomb')).toThrow(OvbaError);
	});

	it('handles unclosed start tags in ooxml findElement/children without infinite loops', () => {
		const malformed = '<root><child attr="1"';
		expect(findElement(malformed, 'child')).toBeUndefined();
		expect(children(malformed, 6, malformed.length)).toEqual([]);
	});

	it('caps UserForm XML markup nesting depth instead of overflowing the call stack', () => {
		const depth = 200;
		const xml = '<Form>' + '<Frame>'.repeat(depth) + '</Frame>'.repeat(depth) + '</Form>';
		expect(() => parseFormMarkup(xml)).toThrow(FormMarkupError);
	});

	it('parses deeply nested VBA blocks without stack overflow', () => {
		const depth = 400;
		const lines = [
			'Sub Deep()',
			...Array.from({ length: depth }, () => 'If True Then'),
			'Dim x As Long',
			...Array.from({ length: depth }, () => 'End If'),
			'End Sub',
		];
		const parsed = parseModule(lines.join('\r\n'));
		expect(parsed.members.some((m) => m.kind === 'Procedure')).toBe(true);
	});

	it('analyzes deeply nested arithmetic expressions without stack overflow', () => {
		const depth = 200;
		const expr = '1 + ('.repeat(depth) + '1' + ')'.repeat(depth);
		const src = `Sub DeepExpr()\r\n    Dim x As Double\r\n    x = ${expr}\r\nEnd Sub\r\n`;
		expect(() => analyzeVbaModuleSource({ source: src, moduleName: 'Module1' })).not.toThrow();
	});

	it('bounds AnalysisWorkerState per-document caches and prunes evicted workbooks', () => {
		const state = new AnalysisWorkerState();
		for (let i = 0; i < 30; i++) {
			const projectKey = `proj-${i}`;
			state.handle({
				kind: 'seed',
				projectKey,
				generation: 1,
				modules: [{ moduleName: 'Module1', source: `Sub M${i}()\r\nEnd Sub\r\n`, type: 'standard' }],
			});
			state.handle({
				kind: 'analyze',
				requestId: i + 1,
				docKey: `${projectKey}:module1`,
				projectKey,
				generation: 1,
				source: `Sub M${i}()\r\nEnd Sub\r\n`,
				moduleName: 'Module1',
				moduleType: 'standard',
			});
		}
		const internal = state as unknown as {
			_workbooks: Map<string, unknown>;
			_completedByDoc: Map<string, unknown>;
			_incrementalByDoc: Map<string, unknown>;
		};
		expect(internal._workbooks.size).toBeLessThanOrEqual(24);
		expect(internal._completedByDoc.has('proj-0:module1')).toBe(false);
		expect(internal._incrementalByDoc.has('proj-0:module1')).toBe(false);
	});

	it('evicts old primed files in hostPlatformWeb while retaining pending writes', () => {
		primeHostFile('/p/pending.xlsm', Buffer.from('a'), 1);
		platformHost.writeFile('/p/pending.xlsm', Buffer.from('updated'));
		for (let i = 0; i < 25; i++) {
			primeHostFile(`/p/wb${i}.xlsm`, Buffer.from(`data-${i}`), i + 2);
		}
		// Pending write entry must not be evicted.
		expect(isHostFilePrimed('/p/pending.xlsm')).toBe(true);
		// Earliest non-pending entry must have been evicted.
		expect(isHostFilePrimed('/p/wb0.xlsm')).toBe(false);
		expect(isHostFilePrimed('/p/wb24.xlsm')).toBe(true);
	});

	it('revokes shared project authorization for deleted temp paths', () => {
		const protection: VbaProjectProtection = {
			requiresPassword: true,
			fingerprint: 'fp-1',
			verify: (pw: string) => pw === 'secret',
		};
		expect(authorizeVbaProject('C:\\orig.xlsm', protection, 'secret')).toBe(true);
		shareVbaProjectAuthorization('C:\\orig.xlsm', 'C:\\temp\\copy.xlsm');
		expect(() => assertVbaProjectAccess('C:\\temp\\copy.xlsm', protection)).not.toThrow();

		revokeVbaProjectAuthorization('C:\\temp\\copy.xlsm');
		expect(() => assertVbaProjectAccess('C:\\temp\\copy.xlsm', protection)).toThrow(VbaProjectLockedError);
		// Original authorization remains intact.
		expect(() => assertVbaProjectAccess('C:\\orig.xlsm', protection)).not.toThrow();
	});

	it('walks a 15,000-node left-associative expression chain iteratively without stack overflow', () => {
		let expr: ExprNode = { exprKind: 'LiteralExpr', literalType: 'number', raw: '1', span: { start: 0, end: 1 } };
		for (let i = 0; i < 15_000; i++) {
			expr = {
				exprKind: 'BinaryExpr',
				operator: '+',
				left: expr,
				right: { exprKind: 'LiteralExpr', literalType: 'number', raw: '1', span: { start: 0, end: 1 } },
				span: { start: 0, end: 1 },
			};
		}
		let visited = 0;
		forEachSubExpression(expr, () => { visited++; });
		expect(visited).toBe(30_001);
	});

	it('analyzes a 12,000-node acyclic Power Query dependency chain without stack overflow', () => {
		const queries = Array.from({ length: 12_000 }, (_, i) => ({
			name: `Q${i}`,
			dependencies: i + 1 < 12_000 ? [`Q${i + 1}`] : [],
		}));
		expect(analyzePowerQueryGraph(queries)).toEqual([]);
	});

	it('handles a truncated OPEN_CONTROL marker in parseAccessDesign without RangeError', () => {
		// 12-byte header + 4-byte OPEN_CONTROL marker (0x000000ff) + 2-byte code, missing the 2-byte type.
		const blob = Buffer.alloc(18, 0);
		blob.writeUInt32LE(0xff, 12);
		expect(() => parseAccessDesign(blob)).not.toThrow();
	});

	it('rejects out-of-bounds Access data page slotCount with AccessFormatError', () => {
		const raw = Buffer.alloc(ACCESS_PAGE_SIZE, 0);
		raw[0] = 0x01; // Data page
		raw.writeUInt16LE(5000, 0x0c); // Exceeds max slots per 4096-byte page (2041)
		const page = new AccessDataPage(raw);
		expect(() => page.slots()).toThrow(AccessFormatError);
	});

	it('rejects duplicate FAT sector entries in CFB DIFAT with CfbError', () => {
		const buf = Buffer.alloc(1024, 0);
		// CFB v3 signature
		Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]).copy(buf, 0);
		buf.writeUInt16LE(0x003e, 24);
		buf.writeUInt16LE(0x0003, 26); // v3
		buf.writeUInt16LE(0xfffe, 28);
		buf.writeUInt16LE(9, 30); // 512-byte sectors
		buf.writeUInt16LE(6, 32); // 64-byte mini sectors
		buf.writeUInt32LE(2, 44); // numFatSectors
		buf.writeUInt32LE(0xfffffffe, 48); // rootDirStart
		buf.writeUInt32LE(0x1000, 56); // miniStreamCutoff
		buf.writeUInt32LE(0xfffffffe, 60); // minifatStart
		buf.writeUInt32LE(0xfffffffe, 68); // difatStart
		// Two identical FAT sector pointers (0, 0) in header DIFAT at offset 76
		buf.writeUInt32LE(0, 76);
		buf.writeUInt32LE(0, 80);
		for (let i = 2; i < 109; i++) {
			buf.writeUInt32LE(0xffffffff, 76 + i * 4);
		}
		expect(() => Cfb.fromBytes(buf)).toThrow(CfbError);
	});

	it('handles out-of-range numeric XML entities in decodeXml without RangeError', () => {
		expect(decodeXml('&#x9999999;&#999999999;&amp;')).toBe('&#x9999999;&#999999999;&');
	});

	it('clamps negative col min and huge rowTop/columnLeft coordinates in sheetGrid', () => {
		const grid = sheetGrid('<worksheet><cols><col min="-100000000" max="1" width="10"/></cols></worksheet>');
		expect(Number.isFinite(grid.columnLeft(999_999_999))).toBe(true);
		expect(Number.isFinite(grid.rowTop(999_999_999))).toBe(true);
	});

	it('analyzes a flat 3,000-operator power chain without stack overflow', () => {
		const expr = Array.from({ length: 3000 }, () => '1').join(' ^ ');
		const src = `Sub Pow()\r\n    Dim x As Double\r\n    x = ${expr}\r\nEnd Sub\r\n`;
		expect(() => analyzeVbaModuleSource({ source: src, moduleName: 'Module1' })).not.toThrow();
	});

	it('analyzes an 800-deep Const chain without stack overflow', () => {
		const lines = [
			...Array.from({ length: 800 }, (_, i) => `Private Const C${i} As Long = C${i + 1}`),
			'Private Const C800 As Long = 1',
			'Sub UseConst()',
			'    Dim x As Long',
			'    x = C0',
			'End Sub',
		];
		expect(() => analyzeVbaModuleSource({ source: lines.join('\r\n'), moduleName: 'Module1' })).not.toThrow();
	});

	it('analyzes a cyclic multi-field UDT without exponential blowup or stack overflow', () => {
		const src = [
			'Type Node',
			'    a As Node',
			'    b As Node',
			'    c As Node',
			'    d As Node',
			'    e As Node',
			'    f As Node',
			'    x As Long',
			'End Type',
			'Sub UseNode()',
			'    Dim n As Node',
			'    n.x = 1',
			'End Sub',
		].join('\r\n');
		expect(() => analyzeVbaModuleSource({ source: src, moduleName: 'Module1' })).not.toThrow();
	});

	it('analyzes deeply nested LCase string calls without stack overflow', () => {
		const depth = 200;
		const expr = 'LCase('.repeat(depth) + '"a"' + ')'.repeat(depth);
		const src = `Sub NestedStr()\r\n    Dim s As String\r\n    s = ${expr}\r\nEnd Sub\r\n`;
		expect(() => analyzeVbaModuleSource({ source: src, moduleName: 'Module1' })).not.toThrow();
	});

	it('clamps NaN maxRows and binds EXCEL.EXE to a kill-on-close Job Object in PQ preview scripts', () => {
		const oneShot = buildExcelPowerQueryPreviewScript('C:\\book.xlsm', 'Sales', Number.NaN);
		expect(oneShot).toContain('$maxRows = 100');
		expect(oneShot).not.toContain('NaN');
		expect(oneShot).toContain('ReleaseComObject($wb)');

		const workerScript = buildExcelPreviewWorkerScript();
		expect(workerScript).toContain('BindKillOnClose');
		expect(workerScript).toContain('ReleaseComObject($comObj)');
	});

	it('escapes regex metacharacters in ooxml findElement tag names', () => {
		expect(findElement('<axb></axb><a.b></a.b>', 'a.b')?.start).toBe(11);
	});

	it('handles LSet on cyclic multi-field UDTs without exponential hang', () => {
		const fields = Array.from({ length: 10 }, (_, i) => `    f${i} As A`).join('\r\n');
		const src = [
			'Type A',
			fields,
			'    x As Long',
			'End Type',
			'Type B',
			'    y As Long',
			'End Type',
			'Sub DoLSet()',
			'    Dim a As A, b As B',
			'    LSet a = b',
			'End Sub',
		].join('\r\n');
		expect(() => analyzeVbaModuleSource({ source: src, moduleName: 'Module1' })).not.toThrow();
	});

	it('handles deeply nested parenthesized division in runtimeValues without stack overflow', () => {
		const depth = 150;
		let expr = '1 / 2';
		for (let i = 0; i < depth; i++) {
			expr = `(${expr}) / 2`;
		}
		const src = `Sub Div()\r\n    Dim x As Double\r\n    x = Round(${expr}, 2)\r\nEnd Sub\r\n`;
		expect(() => analyzeVbaModuleSource({ source: src, moduleName: 'Module1' })).not.toThrow();
	});

	it('handles long chained single-line If statements in dataflow without stack overflow', () => {
		const chain = 'If x > 0 Then '.repeat(300) + 'Foo x';
		const src = `Sub ChainedIf()\r\n    Dim x As Long\r\n    ${chain}\r\nEnd Sub\r\n`;
		expect(() => analyzeVbaModuleSource({ source: src, moduleName: 'Module1' })).not.toThrow();
	});

	it('does not infinite-loop on unclosed parenthesis on a Collection inside a For loop', () => {
		const src = [
			'Sub BadColl()',
			'    Dim c As New Collection, i As Long, x As Variant',
			'    c.Add 1',
			'    For i = 1 To 5',
			'        x = c(1',
			'    Next i',
			'End Sub',
		].join('\r\n');
		expect(() => analyzeVbaModuleSource({ source: src, moduleName: 'Module1' })).not.toThrow();
	});

	it('handles a 30-level unresolved Const DAG in linear time without exponential hang', () => {
		const lines = [
			'Private Const C0 As Long = UnknownSymbol',
			...Array.from({ length: 30 }, (_, i) => `Private Const C${i + 1} As Long = C${i} + C${i}`),
			'Sub UseDag()',
			'    Dim x As Long',
			'    x = C30',
			'End Sub',
		];
		expect(() => analyzeVbaModuleSource({ source: lines.join('\r\n'), moduleName: 'Module1' })).not.toThrow();
	});

	it('caps Replace string expansion so Replace(Space(65535), ...) does not OOM', () => {
		const src = 'Sub BigReplace()\r\n    Dim s As String\r\n    s = Replace(Space(65535), " ", Space(65535))\r\nEnd Sub\r\n';
		expect(() => analyzeVbaModuleSource({ source: src, moduleName: 'Module1' })).not.toThrow();
	});

	it('avoids ReDoS on multi-star Like patterns and nested-quantifier RegExp patterns', () => {
		const src = [
			'Sub NoRedos()',
			'    If "aaaaaaaaaaaaaaaaaaaaaaaaaaaaab" Like "*a*a*a*a*a*a*a*a*a*a*a*a*a*a*a*a*a*a*a*a*c" Then',
			'    End If',
			'    Dim re As Object',
			'    Set re = CreateObject("VBScript.RegExp")',
			'    re.Global = True',
			'    re.IgnoreCase = False',
			'    re.MultiLine = False',
			'    re.Pattern = "(a+)+$"',
			'    Dim m As Object',
			'    Set m = re.Execute("aaaaaaaaaaaaaaaaaaaaaaaaaaaa!")(0)',
			'End Sub',
		].join('\r\n');
		expect(() => analyzeVbaModuleSource({ source: src, moduleName: 'Module1' })).not.toThrow();
	});

	it('rejects zero-length runs in skipSiteDepthsAndTypes without spinning', () => {
		const bytes = [0x00, 0x80, 0x00];
		let pos = 0;
		expect(skipSiteDepthsAndTypes({ u8: () => bytes[pos++] ?? 0 }, 1)).toBe(false);
	});

	it('rejects overly deep VB6 .frm nesting with FrmHeaderError', () => {
		const depth = 80;
		const lines = [
			'VERSION 5.00',
			...Array.from({ length: depth }, (_, i) => `Begin VB.Frame F${i}`),
			...Array.from({ length: depth }, () => 'End'),
		];
		expect(() => parseFrmHeader(lines.join('\r\n'))).toThrow(FrmHeaderError);
	});

	it('throws RangeError on out-of-bounds WebBuffer integer reads', () => {
		const buf = WebBuffer.alloc(2);
		expect(() => buf.readUInt32LE(0)).toThrow(RangeError);
		expect(() => buf.readUInt8(2)).toThrow(RangeError);
	});

	it('escapes regex metacharacters in bracketed VBA identifiers across analyzer rules', () => {
		const src = [
			'Sub BracketedMeta()',
			'    Dim [a(b] As New Collection',
			'    Dim [c+d] As Variant',
			'    Dim [e[f] As Object',
			'    Dim item As Variant',
			'    [a(b].Add 1',
			'    [c+d] = CVErr(2042)',
			'    Set [e[f] = Nothing',
			'    For Each item In [a(b]',
			'        Debug.Print item',
			'    Next item',
			'End Sub',
		].join('\r\n');
		expect(() => analyzeVbaModuleSource({ source: src, moduleName: 'Module1' })).not.toThrow();
	});

	it('does not allocate unbounded strings for huge fixed-length String declarations', () => {
		const src = [
			'Sub HugeFixedString()',
			'    Dim s As String * 999999999999',
			'    Dim x As String',
			'    x = s',
			'End Sub',
		].join('\r\n');
		expect(() => analyzeVbaModuleSource({ source: src, moduleName: 'Module1' })).not.toThrow();
	});

	it('evaluates pathological conditional compilation Like patterns in linear time without ReDoS', () => {
		const subject = 'a'.repeat(40) + 'b';
		const pattern = '*a'.repeat(20) + '*c';
		const src = [
			`#If "${subject}" Like "${pattern}" Then`,
			'Sub Unreachable()',
			'End Sub',
			'#Else',
			'Sub Reachable()',
			'End Sub',
			'#End If',
		].join('\r\n');
		const start = Date.now();
		const result = analyzeVbaModuleSource({ source: src, moduleName: 'Module1' });
		expect(Date.now() - start).toBeLessThan(2000);
		expect(result).toBeDefined();
	});

	it('handles large diffs and module edits without variadic spread stack overflow', () => {
		const many = Array.from({ length: 130_000 }, (_, i) => `x = ${i}`);
		const ops = diffLines([], many);
		expect(ops.length).toBe(130_000);
		expect(ops[0]).toEqual({ kind: 'insert', line: 'x = 0' });

		const edited = applyModuleEdits('Sub S()\r\n    Dim a\r\nEnd Sub\r\n', [
			{ startLine: 2, endLine: 2, text: many.join('\r\n') },
		]);
		expect(edited.ok).toBe(true);
		if (edited.ok) {
			expect(edited.source).toContain('x = 129999');
		}
	});

	it('does not crash or retain unbounded entries for unknown VB6 progIds, code pages, or duplicate host tokens', () => {
		expect(vb6DeclaredType('Unknown.FakeControl.1', 'Caption')).toBeUndefined();
		expect(decodeCodePage(Buffer.from('abc', 'ascii'), 59999)).toBe('abc');
		// Duplicate 'excel' tokens collapse to a single 'excel' token (which returns undefined by design)
		// rather than building a redundant merged model entry.
		expect(hostObjectModelForTokens(['excel', 'EXCEL', ' excel '])).toBeUndefined();
		expect(hostObjectModelForTokens(['word', 'WORD', ' word '])?.hostName).toBe('Word');
	});
});
