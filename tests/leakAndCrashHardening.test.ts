import { describe, it, expect, afterEach } from 'vitest';
import * as zlib from 'zlib';
import { inflateRaw, InflateError } from '../src/vba/inflate';
import { platformCodec } from '../src/vba/containerCodecNode';
import { decompress, OvbaError } from '../src/vba/ovba';
import { findElement, children } from '../src/vba/ooxml';
import { parseFormMarkup, FormMarkupError } from '../src/vba/oforms/markup';
import { parseModule } from '../src/analyzer/parser/parseModule';
import { analyzeVbaModuleSource } from '../src/vbaModuleAnalysis';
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
});
