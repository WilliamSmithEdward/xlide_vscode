import * as fs from 'fs';
import * as path from 'path';
import { describe, expect, it, vi } from 'vitest';

vi.mock('vscode', async () => (await import('../helpers/vscodeMock')).vscodeMock());

import {
	gitFileAtRevision,
	gitFileRef,
	gitRevisionHash,
	isSafeGitRevision,
	type GitRunner,
} from '../../src/gitFileHistory';
import { discoverVbaTestsFromModule, validateVbaTestDirectivesFromModule } from '../../src/vbaTestRunner';
import { redactPath } from '../../src/supportBundle';

describe('round 5 hunt regressions', () => {
	describe('git revision option-injection hardening', () => {
		it('rejects leading-dash, whitespace, and control-character revisions', () => {
			expect(isSafeGitRevision('HEAD')).toBe(true);
			expect(isSafeGitRevision('main~2')).toBe(true);
			expect(isSafeGitRevision('0123456789abcdef0123456789abcdef01234567')).toBe(true);
			expect(isSafeGitRevision('--output=/tmp/pwn')).toBe(false);
			expect(isSafeGitRevision('-n')).toBe(false);
			expect(isSafeGitRevision('')).toBe(false);
			expect(isSafeGitRevision('HEAD --output=/tmp/pwn')).toBe(false);
			expect(isSafeGitRevision('HEAD\x00')).toBe(false);
		});

		it('never invokes git for unsafe revisions and uses --end-of-options for safe ones', async () => {
			const calls: string[][] = [];
			const git: GitRunner = {
				run: vi.fn(async (args) => {
					calls.push([...args]);
					return { code: 0, stdout: Buffer.from('a'.repeat(40)), stderr: '' };
				}),
			};
			const ref = { root: '/repo', relativePath: 'Book.xlsm' };

			expect(await gitFileAtRevision(ref, '--output=/tmp/pwn', git)).toBeUndefined();
			expect(await gitRevisionHash(ref, '--output=/tmp/pwn', git)).toBeUndefined();
			expect(calls).toHaveLength(0);

			await gitFileAtRevision(ref, 'HEAD', git);
			await gitRevisionHash(ref, 'HEAD', git);
			expect(calls[0]).toEqual(['show', '--end-of-options', 'HEAD:Book.xlsm']);
			expect(calls[1]).toEqual(['rev-parse', '--verify', '--end-of-options', 'HEAD^{commit}']);
		});

		it('allows filenames starting with ".." and rejects cross-drive Windows paths in gitFileRef', async () => {
			const root = process.platform === 'win32' ? 'C:\\repo' : '/repo';
			const git: GitRunner = {
				run: vi.fn(async () => ({ code: 0, stdout: Buffer.from(`${root}\n`), stderr: '' })),
			};
			const validDotDot = await gitFileRef(path.join(root, '..notes.xlsm'), git);
			expect(validDotDot?.relativePath).toBe('..notes.xlsm');

			if (process.platform === 'win32') {
				expect(await gitFileRef('D:\\other\\Book.xlsm', git)).toBeUndefined();
			}
		});
	});

	describe('VBA test directive parsing', () => {
		it('does not execute misspelled @xlide-test-* directives as active tests', () => {
			const source = [
				`'@xlide-test-skp reason="broken"`,
				'Public Sub ShouldNotRun()',
				'End Sub',
			].join('\n');
			const mod = { name: 'TestMod', type: 'standard', source };
			const discovered = discoverVbaTestsFromModule(mod);
			expect(discovered).toHaveLength(0);

			const diagnostics = validateVbaTestDirectivesFromModule(mod);
			expect(diagnostics.some((d) => d.message.toLowerCase().includes('unknown'))).toBe(true);
		});

		it('preserves "--" inside quoted test metadata values', () => {
			const source = [
				`'@xlide-test-skip reason="Blocked -- see #123" -- trailing comment`,
				'Public Sub SkippedTest()',
				'End Sub',
			].join('\n');
			const mod = { name: 'TestMod', type: 'standard', source };
			const discovered = discoverVbaTestsFromModule(mod);
			expect(discovered).toHaveLength(1);
			expect(discovered[0].metadata.skipReason).toBe('Blocked -- see #123');

			const diagnostics = validateVbaTestDirectivesFromModule(mod);
			expect(diagnostics).toHaveLength(0);
		});
	});

	describe('supportBundle.redactPath', () => {
		it('does not leak Windows directory segments when run on any platform', () => {
			expect(redactPath('C:\\Users\\alice.smith\\Documents\\Book1')).toBe('<redacted>');
			expect(redactPath('C:\\Users\\alice.smith\\Documents\\Book1.xlsm')).toBe('<redacted>.xlsm');
		});
	});

	describe('webview scripts regression guards', () => {
		it('forwards failFast on runAll and rerunFailed and preserves discovery errors in vbaTests.js', () => {
			const js = fs.readFileSync(
				path.resolve(__dirname, '..', '..', 'assets', 'webview', 'vbaTests.js'),
				'utf8',
			);
			expect(js).toContain("vscode.postMessage({ type: 'runAll', failFast: filterState.failFast })");
			expect(js).toContain("vscode.postMessage({ type: 'rerunFailed', failFast: filterState.failFast })");
			expect(js).toContain("selectedSummary.dataset.hasError !== 'true'");
		});
	});
});
