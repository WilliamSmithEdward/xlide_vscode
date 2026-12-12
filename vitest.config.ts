import fs from 'node:fs';
import path from 'node:path';
import { defineConfig } from 'vitest/config';

const ISOLATED_PREFIXES = [
	'tests/agent/',
	'tests/editor/',
	'tests/web/',
	'tests/oracle/vbeOracle',
];

const ISOLATION_SIGNAL = /\bvi\.(?:mock|doMock|resetModules|stubEnv|stubGlobal)\s*\(/;

function findDynamicIsolatedTests(rootDir: string): string[] {
	const isolated: string[] = [];
	const walk = (dir: string): void => {
		for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
			const full = path.join(dir, entry.name);
			if (entry.isDirectory()) {
				walk(full);
				continue;
			}
			if (!entry.name.endsWith('.test.ts')) {
				continue;
			}
			const rel = path.relative(rootDir, full).replace(/\\/g, '/');
			if (ISOLATED_PREFIXES.some((prefix) => rel.startsWith(prefix))) {
				continue;
			}
			if (ISOLATION_SIGNAL.test(fs.readFileSync(full, 'utf8'))) {
				isolated.push(rel);
			}
		}
	};
	const testsDir = path.join(rootDir, 'tests');
	if (fs.existsSync(testsDir)) {
		walk(testsDir);
	}
	return isolated;
}

const isolatedPatterns = [
	'tests/agent/**/*.test.ts',
	'tests/editor/**/*.test.ts',
	'tests/web/**/*.test.ts',
	'tests/oracle/vbeOracle*.test.ts',
	...findDynamicIsolatedTests(__dirname),
];

export default defineConfig({
	test: {
		coverage: {
			provider: 'v8',
			include: ['src/**'],
		},
		projects: [
			{
				test: {
					name: 'shared',
					environment: 'node',
					isolate: false,
					include: ['tests/**/*.test.ts'],
					exclude: isolatedPatterns,
				},
			},
			{
				test: {
					name: 'isolated',
					environment: 'node',
					isolate: true,
					include: isolatedPatterns,
				},
			},
		],
	},
});
