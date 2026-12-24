import { describe, expect, it } from 'vitest';
import * as fs from 'node:fs';
import * as path from 'node:path';

const ROOT = path.resolve(__dirname, '../..');
const SRC_DIR = path.join(ROOT, 'src');
const MAX_LINES = 1200;

// Generated host object-model and Access binary property tables.
const GENERATED_DATA_TABLES = new Set([
	'excelObjectModelData.ts',
	'wordObjectModelData.ts',
	'powerPointObjectModelData.ts',
	'powerpointObjectModelData.ts',
	'accessObjectModelData.ts',
	'outlookObjectModelData.ts',
	'excelReferenceMembers.ts',
	'officeReferenceConstants.ts',
	'accessDesignTable.ts',
]);

function walkTsFiles(dir: string, out: string[] = []): string[] {
	for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
		const full = path.join(dir, entry.name);
		if (entry.isDirectory()) {
			walkTsFiles(full, out);
		} else if (entry.isFile() && entry.name.endsWith('.ts') && !GENERATED_DATA_TABLES.has(entry.name)) {
			out.push(full);
		}
	}
	return out;
}

describe('source module size ceiling', () => {
	it(`keeps every hand-written .ts file under ${MAX_LINES} lines`, () => {
		const offenders: string[] = [];
		for (const file of walkTsFiles(SRC_DIR)) {
			const lineCount = fs.readFileSync(file, 'utf8').split(/\r?\n/).length;
			if (lineCount >= MAX_LINES) {
				offenders.push(`${path.relative(ROOT, file)} (${lineCount} lines)`);
			}
		}
		expect(offenders).toEqual([]);
	});
});
