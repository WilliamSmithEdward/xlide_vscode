// Shared harness for standalone benchmark scripts in scripts/benchmarks/.
// Bundles an inline TypeScript entry into a temporary CommonJS module via
// esbuild, loads it, cleans up the scratch directory, and provides consistent
// CLI flag parsing and warmup/median/p95 measurement helpers.

import { build } from 'esbuild';
import { execFileSync } from 'node:child_process';
import { mkdtempSync, rmdirSync, unlinkSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { cpus, tmpdir } from 'node:os';
import { dirname, join, relative } from 'node:path';
import { performance } from 'node:perf_hooks';
import { fileURLToPath } from 'node:url';

export const REPO_ROOT = dirname(dirname(dirname(fileURLToPath(import.meta.url))));

export function parseArgValue(flag, argv = process.argv) {
	const prefix = `${flag}=`;
	const hit = argv.find((arg) => arg.startsWith(prefix));
	return hit ? hit.slice(prefix.length) : undefined;
}

export function parseRounds(defaultRounds = 15, { min = 3, max = 100, argv = process.argv } = {}) {
	const raw = parseArgValue('--rounds', argv);
	const rounds = raw === undefined ? defaultRounds : Number(raw);
	if (!Number.isInteger(rounds) || rounds < min || rounds > max) {
		throw new Error(`rounds must be an integer from ${min} to ${max}`);
	}
	return rounds;
}

/**
 * Builds an esbuild plugin that replaces matching source files with their
 * contents at a given git revision (for `--baseline=<ref>` comparisons).
 */
export function gitBaselinePlugin(ref, overrides, name = 'baseline') {
	if (!ref) {
		return undefined;
	}
	const list = Array.isArray(overrides) || overrides instanceof Set ? [...overrides] : [overrides];
	const exactPaths = new Set();
	const customEntries = [];
	for (const entry of list) {
		if (typeof entry === 'string') {
			exactPaths.add(entry.replaceAll('\\', '/'));
		} else {
			customEntries.push(entry);
		}
	}
	return {
		name,
		setup(builder) {
			if (exactPaths.size > 0) {
				builder.onLoad({ filter: /\.ts$/ }, (args) => {
					const rel = relative(REPO_ROOT, args.path).replaceAll('\\', '/');
					if (!exactPaths.has(rel)) {
						return undefined;
					}
					return {
						contents: execFileSync('git', ['show', `${ref}:${rel}`], {
							cwd: REPO_ROOT,
							encoding: 'utf8',
						}),
						loader: 'ts',
						resolveDir: dirname(args.path),
					};
				});
			}
			for (const entry of customEntries) {
				const repoPath = entry.repoPath.replaceAll('\\', '/');
				builder.onLoad({ filter: entry.filter }, (args) => ({
					contents: execFileSync('git', ['show', `${ref}:${repoPath}`], {
						cwd: REPO_ROOT,
						encoding: 'utf8',
					}),
					loader: 'ts',
					resolveDir: args?.path
						? dirname(args.path)
						: (entry.resolveDir ?? dirname(join(REPO_ROOT, repoPath))),
				}));
			}
		},
	};
}

/**
 * Bundles inline TypeScript exports with esbuild into a temporary CJS file,
 * requires it, and always cleans up the scratch directory.
 */
export async function loadBenchmarkApi({
	contents,
	plugins = [],
	prefix = 'xlide-bench-',
	resolveDir = REPO_ROOT,
	platform = 'node',
	inject,
	baselineFlag = '--baseline',
	baselineOverrides,
}) {
	const resolvedPlugins = [...plugins.filter(Boolean)];
	if (baselineOverrides) {
		const ref = parseArgValue(baselineFlag);
		const plugin = gitBaselinePlugin(ref, baselineOverrides);
		if (plugin) {
			resolvedPlugins.push(plugin);
		}
	}
	const scratch = mkdtempSync(join(tmpdir(), prefix));
	const bundle = join(scratch, 'benchmark.cjs');
	try {
		const result = await build({
			plugins: resolvedPlugins,
			stdin: { contents, resolveDir, loader: 'ts' },
			bundle: true,
			platform,
			...(inject ? { inject } : {}),
			format: 'cjs',
			write: false,
		});
		writeFileSync(bundle, result.outputFiles[0].contents);
		return createRequire(import.meta.url)(bundle);
	} finally {
		try {
			unlinkSync(bundle);
		} catch (error) {
			if (error?.code !== 'ENOENT') {
				throw error;
			}
		}
		rmdirSync(scratch);
	}
}

/** Runs warmup + timed rounds and returns `{ name, medianMs, p95Ms }`. */
export function measureBenchmark(name, run, { rounds = 15, warmup = 3 } = {}) {
	for (let i = 0; i < warmup; i++) {
		run();
	}
	const samples = [];
	for (let i = 0; i < rounds; i++) {
		const start = performance.now();
		run();
		samples.push(performance.now() - start);
	}
	samples.sort((a, b) => a - b);
	return {
		name,
		medianMs: +samples[Math.floor(samples.length / 2)].toFixed(3),
		p95Ms: +samples[Math.ceil(samples.length * 0.95) - 1].toFixed(3),
	};
}

export function createBenchmarkMeasurer(rounds = 15, warmup = 3) {
	const rows = [];
	const measure = (name, run) => {
		const row = measureBenchmark(name, run, { rounds, warmup });
		rows.push(row);
		return row;
	};
	return { rows, measure };
}

export function benchmarkEnvironment(extra = {}) {
	return {
		node: process.version,
		cpu: cpus()[0]?.model,
		...extra,
	};
}
