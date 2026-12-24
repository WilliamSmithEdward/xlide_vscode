// Structural guard: every diagnostic rule function that emits diagnostics (takes
// a `push: PushFn`) must be wired into DIAGNOSTIC_RULE_REGISTRY, otherwise it is
// defined-but-never-run in production (analyzeModule only executes the registry).
//
// This catches the "added a rule + metadata + audit but forgot the registry
// entry" mistake, which tsc and corpusProvenance do not cover on their own.

import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { describe, it, expect } from 'vitest';

describe('diagnostic rule registry coverage', () => {
	it('wires every push-taking rule function into DIAGNOSTIC_RULE_REGISTRY', () => {
		const diagnosticsDir = join(process.cwd(), 'src', 'analyzer', 'diagnostics');
		const registryFiles = readdirSync(diagnosticsDir)
			.filter((f) => /^registry.*\.ts$/.test(f))
			.sort();
		const registry = registryFiles
			.map((f) => readFileSync(join(diagnosticsDir, f), 'utf-8'))
			.join('\n');
		const rulesDir = join(diagnosticsDir, 'rules');
		const ruleFiles = readdirSync(rulesDir).filter((f) => f.endsWith('.ts')).sort();
		const ruleSources = new Map<string, string>(
			ruleFiles.map((file) => [file, readFileSync(join(rulesDir, file), 'utf-8')]),
		);

		const pushFunctions: Array<{ file: string; name: string }> = [];
		for (const [file, text] of ruleSources) {
			for (const match of text.matchAll(/export function (\w+)\s*\(/g)) {
				const name = match[1];
				// Signature window: from the declaration to the body's opening brace.
				const braceIndex = text.indexOf('{', match.index ?? 0);
				const signature = braceIndex >= 0 ? text.slice(match.index ?? 0, braceIndex) : '';
				if (!/\bpush\s*:\s*PushFn\b/.test(signature)) {
					continue; // not a diagnostic-emitting rule entry point
				}
				pushFunctions.push({ file, name });
			}
		}

		// A function is wired if it is directly referenced in a registry*.ts file,
		// or if it is a decomposed helper exported from a subfile and invoked from
		// another rules/*.ts file whose own entry point is wired into the registry.
		const wiredKeys = new Set<string>();
		const wiredFiles = new Set<string>();
		for (const fn of pushFunctions) {
			if (new RegExp(`\\b${fn.name}\\b`).test(registry)) {
				wiredKeys.add(`${fn.file}:${fn.name}`);
				wiredFiles.add(fn.file);
			}
		}

		let changed = true;
		while (changed) {
			changed = false;
			for (const fn of pushFunctions) {
				const key = `${fn.file}:${fn.name}`;
				if (wiredKeys.has(key)) {
					continue;
				}
				const refPattern = new RegExp(`\\b${fn.name}\\b`);
				for (const otherFile of wiredFiles) {
					if (otherFile === fn.file) {
						continue;
					}
					if (refPattern.test(ruleSources.get(otherFile) ?? '')) {
						wiredKeys.add(key);
						wiredFiles.add(fn.file);
						changed = true;
						break;
					}
				}
			}
		}

		const unregistered = pushFunctions
			.filter((fn) => !wiredKeys.has(`${fn.file}:${fn.name}`))
			.map((fn) => `${fn.name} (rules/${fn.file})`);

		// Sanity: the scan actually found the rule functions (guards against a
		// regex change silently making this test vacuous).
		expect(pushFunctions.length).toBeGreaterThan(60);
		expect(unregistered).toEqual([]);
	});
});
