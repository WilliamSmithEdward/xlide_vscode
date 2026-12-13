// Round-robin Vitest sharding for CI.
//
// Vitest's built-in `--shard=i/N` slices test files in contiguous alphabetical
// chunks, which clusters all heavy `tests/oracle/*` suites onto the last shard.
// Interleaving the sorted file list round-robin (`index % total === shard - 1`)
// spreads heavy suites across distinct runners while guaranteeing every
// `tests/**/*.test.ts` file runs in exactly one shard.
//
// Usage: node .github/scripts/vitest-shard.mjs <shard> <total>

import fs from 'node:fs';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

export function listTestFiles(rootDir = process.cwd()) {
	const files = [];
	const walk = (dir) => {
		for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
			const full = path.join(dir, entry.name);
			if (entry.isDirectory()) {
				walk(full);
			} else if (entry.name.endsWith('.test.ts')) {
				files.push(path.relative(rootDir, full).replace(/\\/g, '/'));
			}
		}
	};
	const testsDir = path.join(rootDir, 'tests');
	if (fs.existsSync(testsDir)) {
		walk(testsDir);
	}
	return files.sort();
}

export function selectShardFiles(files, shard, total) {
	if (!Number.isInteger(shard) || !Number.isInteger(total) || total < 1 || shard < 1 || shard > total) {
		throw new Error(`Invalid shard specification: ${shard}/${total}`);
	}
	return files.filter((_, index) => index % total === shard - 1);
}

const isMain = process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);
if (isMain) {
	const shard = Number(process.argv[2]);
	const total = Number(process.argv[3]);
	const allFiles = listTestFiles();
	const selected = selectShardFiles(allFiles, shard, total);
	console.log(`Vitest balanced shard ${shard}/${total}: ${selected.length} of ${allFiles.length} test files`);
	const vitestBin = path.resolve('node_modules/vitest/vitest.mjs');
	const result = spawnSync(process.execPath, [vitestBin, 'run', ...selected], {
		stdio: 'inherit',
	});
	if (result.error) {
		console.error(result.error.message);
		process.exit(1);
	}
	process.exit(result.status ?? 1);
}
