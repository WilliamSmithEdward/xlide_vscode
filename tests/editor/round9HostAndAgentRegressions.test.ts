import * as fs from 'node:fs';
import * as os from 'node:os';
import * as path from 'node:path';
import { execFileSync } from 'node:child_process';
import { afterEach, describe, expect, it, vi } from 'vitest';

const configOverrides = new Map<string, unknown>();

vi.mock('vscode', () => {
	class EventEmitter<T> {
		private readonly listeners: Array<(e: T) => void> = [];
		readonly event = (listener: (e: T) => void) => {
			this.listeners.push(listener);
			return { dispose: () => { const i = this.listeners.indexOf(listener); if (i >= 0) { this.listeners.splice(i, 1); } } };
		};
		fire(data: T): void { for (const l of [...this.listeners]) { l(data); } }
		dispose(): void { this.listeners.length = 0; }
	}
	class CancellationTokenSource {
		token = { isCancellationRequested: false, onCancellationRequested: () => ({ dispose() {} }) };
		cancel() { this.token.isCancellationRequested = true; }
		dispose() {}
	}
	class LanguageModelTextPart { constructor(public readonly value: string) {} }
	class LanguageModelToolResult { constructor(public readonly content: unknown[]) {} }
	return {
		EventEmitter,
		CancellationTokenSource,
		LanguageModelTextPart,
		LanguageModelToolResult,
		workspace: {
			workspaceFolders: [{ uri: { fsPath: 'C:\\ws' } }],
			getConfiguration: (section?: string) => ({
				get: <T>(key: string, fallback?: T): T | undefined => {
					const full = section ? `${section}.${key}` : key;
					return configOverrides.has(full) ? configOverrides.get(full) as T : fallback;
				},
			}),
			createFileSystemWatcher: () => ({
				onDidChange: () => ({ dispose() {} }),
				onDidCreate: () => ({ dispose() {} }),
				onDidDelete: () => ({ dispose() {} }),
				dispose() {},
			}),
		},
		window: {
			showWarningMessage: vi.fn(async () => 'Allow'),
		},
		extensions: {
			getExtension: () => undefined,
		},
	};
});

vi.mock('../../src/util/powershell', async (original) => ({
	...(await original<typeof import('../../src/util/powershell')>()),
	runPowerShell: vi.fn(),
}));
vi.mock('../../src/officeHostLauncher', async (original) => ({
	...(await original<typeof import('../../src/officeHostLauncher')>()),
	openFileInHost: vi.fn(async () => ({})),
}));

import * as vscode from 'vscode';
import { runPowerShell } from '../../src/util/powershell';
import {
	buildExcelLaunchScript,
	buildHostOpenScript,
	buildPowerPointMacroLaunchScript,
	buildWordMacroLaunchScript,
	openFileInHost,
} from '../../src/officeHostLauncher';
import { buildMcpToolDefinitions } from '../../src/agentMcpProvider';
import {
	wasFileOpenedByXlide,
	forgetFileOpenedByXlide,
	runWriteWithHostCoordination,
} from '../../src/officeWriteCoordinator';
import { GitChangeMarks, watchRepositoriesForMarks } from '../../src/gitChangeMarks';
import { gitModuleCompareDeps } from '../../src/gitModuleCompare';
import { gitFileRef } from '../../src/gitFileHistory';
import type { ProjectEngine } from '../../src/projectEngine';

const tempDirs: string[] = [];
afterEach(() => {
	configOverrides.clear();
	vi.restoreAllMocks();
	vi.mocked(runPowerShell).mockReset();
	vi.mocked(openFileInHost).mockReset();
	for (const dir of tempDirs.splice(0)) {
		fs.rmSync(dir, { recursive: true, force: true });
	}
});

describe('Round 9 extension host and agent tool regressions', () => {
	it('passes a defined toolInvocationToken through bundled MCP tool definitions so write diffs open (#1)', async () => {
		let seenToken: unknown = 'not-called';
		const tools = new Map([
			['xlide_writeModule', {
				async invoke(options: vscode.LanguageModelToolInvocationOptions<Record<string, unknown>>) {
					seenToken = options.toolInvocationToken;
					return new vscode.LanguageModelToolResult([new vscode.LanguageModelTextPart('ok')]);
				},
			}],
		]);
		const defs = buildMcpToolDefinitions(tools, [{ name: 'xlide_writeModule', displayName: 'Write Module' }]);
		const result = await defs[0].invoke({ filePath: 'C:\\ws\\Book.xlsm', moduleName: 'M1', source: '' }, new AbortController().signal);
		expect(result.isError).toBeUndefined();
		expect(seenToken).toBeDefined();
	});

	it('uses two-pass FullName matching with Test-XlideOtherLocalFile across Excel, Word, and PowerPoint launcher scripts (#2)', () => {
		const scripts = [
			buildExcelLaunchScript({ filePath: 'C:\\projB\\Report.xlsm', attachToRunning: true, mode: { kind: 'open', readOnly: true } }),
			buildExcelLaunchScript({ filePath: 'C:\\projB\\Report.xlsm', attachToRunning: true, mode: { kind: 'macroReadOnly', macroName: 'M.Run' } }),
			buildWordMacroLaunchScript('C:\\projB\\Report.docm', 'M.Run'),
			buildPowerPointMacroLaunchScript('C:\\projB\\Report.pptm', 'M.Run'),
			buildHostOpenScript({ host: 'word', filePath: 'C:\\projB\\Report.docm', attachToRunning: true, readOnly: true }),
			buildHostOpenScript({ host: 'powerpoint', filePath: 'C:\\projB\\Report.pptm', attachToRunning: true, readOnly: true }),
		];
		for (const script of scripts) {
			expect(script).toContain('function Test-XlideOtherLocalFile($openPath)');
			expect(script).toContain('if ($__f.FullName -ieq $targetPath)');
			expect(script).toContain('($__f.Name -ieq $targetName) -and -not (Test-XlideOtherLocalFile $__f.FullName)');
			expect(script).not.toContain('-or ($wb.Name -ieq $targetName)');
			expect(script).not.toContain('-or ($d.Name -ieq $targetName)');
			expect(script).not.toContain('-or ($p.Name -ieq $targetName)');
		}
	});

	it('restores block-mode read-only closes in Word and PowerPoint as read-only regardless of reopenAfterClose/reopenMode (#3)', async () => {
		if (process.platform !== 'win32') {
			return;
		}
		for (const filePath of ['C:\\work\\Report.docm', 'C:\\work\\Deck.pptm']) {
			forgetFileOpenedByXlide(filePath);
			for (const cfg of [
				{ reopenAfterClose: false, reopenMode: 'lastState' },
				{ reopenAfterClose: true, reopenMode: 'readWrite' },
			]) {
				configOverrides.set('xlide.officeIntegration.coordinationMode', 'block');
				configOverrides.set('xlide.officeIntegration.reopenAfterClose', cfg.reopenAfterClose);
				configOverrides.set('xlide.officeIntegration.reopenMode', cfg.reopenMode);
				configOverrides.set('xlide.officeIntegration.reopenReadOnlyAfterSave', false);

				vi.mocked(runPowerShell).mockReturnValue({
					cancel: () => undefined,
					result: Promise.resolve({
						stdoutLines: ['XLIDE_CLOSE|found=True|closed=True|locked=False|wasReadOnly=True|unsaved=False'],
						stderrLines: [],
						exitCode: 0,
						timedOut: false,
					}),
				} as never);
				vi.mocked(openFileInHost).mockClear();
				vi.mocked(openFileInHost).mockResolvedValue({} as never);

				let attempts = 0;
				await runWriteWithHostCoordination(filePath, async () => {
					attempts++;
					if (attempts === 1) {
						throw new Error('EBUSY: resource busy or locked');
					}
					return 'ok';
				});

				expect(vi.mocked(openFileInHost)).toHaveBeenCalledTimes(1);
				expect(vi.mocked(openFileInHost).mock.calls[0][0]).toBe(filePath);
				expect(vi.mocked(openFileInHost).mock.calls[0][1]).toMatchObject({ readOnly: true, background: true });
				expect(wasFileOpenedByXlide(filePath)).toBe(false);
			}
		}
	});

	it('queues an in-flight invalidation and normalizes Windows path keys in GitChangeMarks (#4)', async () => {
		const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'xlide-gcm-'));
		tempDirs.push(dir);
		const bookUpper = path.join(dir, 'Book.xlsm');
		const bookLower = bookUpper.replace(/^[A-Za-z]:/, (m) => m.toLowerCase());
		const bookAlt = bookUpper.replace(/^[A-Za-z]:/, (m) => m.toUpperCase());
		let resolveFirst!: () => void;
		let callCount = 0;
		const firstStarted = new Promise<void>((resolve) => {
			resolveFirst = resolve;
		});
		let releaseFirst!: () => void;
		const head1 = 'a'.repeat(40);
		const head2 = 'b'.repeat(40);
		const marks = new GitChangeMarks({
			git: {
				async run(args) {
					if (args[0] === 'rev-parse' && args[1] === '--show-toplevel') {
						return { code: 0, stdout: Buffer.from(`${dir.replace(/\\/g, '/')}\n`), stderr: '' };
					}
					if (args[0] === 'ls-files') {
						return { code: 0, stdout: Buffer.from('Book.xlsm\n'), stderr: '' };
					}
					if (args[0] === 'rev-parse' && args.includes('--verify')) {
						callCount++;
						if (callCount === 1) {
							resolveFirst();
							await new Promise<void>((resolve) => { releaseFirst = resolve; });
							return { code: 0, stdout: Buffer.from(`${head1}\n`), stderr: '' };
						}
						return { code: 0, stdout: Buffer.from(`${head2}\n`), stderr: '' };
					}
					return { code: 1, stdout: Buffer.alloc(0), stderr: '' };
				},
			},
			stat: () => ({ mtimeMs: 100, size: 50 }),
			async currentModules() {
				return [{ name: 'Module1', source: 'Sub A()\nEnd Sub' }];
			},
			async modulesAtRevision(_p, _ref, rev) {
				return [{ name: 'Module1', source: rev === head1 ? 'Sub Old()\nEnd Sub' : 'Sub A()\nEnd Sub' }];
			},
		});

		const changed = new Promise<void>((resolve) => {
			let fires = 0;
			marks.onDidChange(() => {
				fires++;
				if (fires === 2) { resolve(); }
			});
		});

		// Kick off first computation with uppercase drive letter.
		marks.marksFor(bookAlt);
		await firstStarted;
		// Invalidate mid-flight with lowercase drive letter (like vscode.Uri.fsPath).
		marks.invalidate(bookLower);
		releaseFirst();
		await changed;

		expect(callCount).toBe(2);
		expect(marks.marksFor(bookAlt)?.head).toBe(head2);
		expect(marks.marksFor(bookAlt)?.byModule.size).toBe(0);
		marks.dispose();
	});

	it('watches .git/refs/heads/** for branch commits in watchRepositoriesForMarks (#4)', () => {
		const patterns: string[] = [];
		const spy = vi.spyOn(vscode.workspace, 'createFileSystemWatcher').mockImplementation((glob) => {
			patterns.push(String(glob));
			return {
				onDidChange: () => ({ dispose() {} }),
				onDidCreate: () => ({ dispose() {} }),
				onDidDelete: () => ({ dispose() {} }),
				dispose() {},
			} as unknown as vscode.FileSystemWatcher;
		});
		const marks = new GitChangeMarks({
			git: { async run() { return { code: 1, stdout: Buffer.alloc(0), stderr: '' }; } },
			async currentModules() { return []; },
			async modulesAtRevision() { return undefined; },
		});
		const disposables = watchRepositoriesForMarks(marks);
		expect(patterns).toContain('**/.git/{HEAD,index,packed-refs}');
		expect(patterns).toContain('**/.git/refs/heads/**');
		for (const d of disposables) { d.dispose(); }
		marks.dispose();
		spy.mockRestore();
	});

	it('reads the committed .vbp manifest at revision for VB6 projects (#6)', async () => {
		const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'xlide-vb6-git-'));
		tempDirs.push(dir);
		const git = (...args: string[]) => execFileSync('git', args, { cwd: dir, stdio: 'pipe' });
		git('init');
		git('config', 'user.email', 'test@example.com');
		git('config', 'user.name', 'Test');

		// Commit 1: before the .vbp existed
		fs.writeFileSync(path.join(dir, 'README.md'), 'init\n');
		git('add', 'README.md');
		git('commit', '-m', 'init');
		const beforeVbp = git('rev-parse', 'HEAD').toString('utf8').trim();

		// Commit 2: .vbp with Module1 and RemovedMod
		const vbpPath = path.join(dir, 'App.vbp');
		fs.writeFileSync(vbpPath, 'Type=Exe\r\nModule=Module1; Module1.bas\r\nModule=RemovedMod; RemovedMod.bas\r\n');
		fs.writeFileSync(path.join(dir, 'Module1.bas'), 'Attribute VB_Name = "Module1"\r\nPublic Sub A()\r\nEnd Sub\r\n');
		fs.writeFileSync(path.join(dir, 'RemovedMod.bas'), 'Attribute VB_Name = "RemovedMod"\r\nPublic Sub Gone()\r\nEnd Sub\r\n');
		git('add', '.');
		git('commit', '-m', 'add vb6 project');

		// Working tree removes RemovedMod from .vbp and deletes its file
		fs.writeFileSync(vbpPath, 'Type=Exe\r\nModule=Module1; Module1.bas\r\n');
		fs.unlinkSync(path.join(dir, 'RemovedMod.bas'));

		const fakeBridge = {
			async call() {
				return [{ name: 'Module1', source: 'Attribute VB_Name = "Module1"\r\nPublic Sub A()\r\nEnd Sub\r\n', filePath: path.join(dir, 'Module1.bas') }];
			},
		} as unknown as ProjectEngine;
		const deps = gitModuleCompareDeps(fakeBridge);
		const ref = await gitFileRef(vbpPath, deps.git);
		expect(ref).toBeDefined();

		// At HEAD, RemovedMod must be returned from the committed .vbp even though it was removed from disk.
		const atHead = await deps.modulesAtRevision(vbpPath, ref!, 'HEAD');
		expect(atHead?.map((m) => m.name).sort()).toEqual(['Module1', 'RemovedMod']);

		// Before .vbp existed, modulesAtRevision must return undefined (not []).
		const before = await deps.modulesAtRevision(vbpPath, ref!, beforeVbp);
		expect(before).toBeUndefined();
	}, 20_000);
});
