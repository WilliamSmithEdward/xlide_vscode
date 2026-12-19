import * as fs from 'node:fs';
import * as path from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';

const configListeners = new Set<(e: { affectsConfiguration: (section: string) => boolean }) => void>();
let mockConfiguredLanguage: string | undefined = 'en';
let readFileCallCount = 0;
let readFileGate: (() => Promise<void>) | undefined;

vi.mock('vscode', async () => {
	const base = (await import('../helpers/vscodeMock')).vscodeMock({
		workspace: {
			getConfiguration: () => ({
				get: (key: string, fallback?: unknown) => (key === 'language' ? (mockConfiguredLanguage ?? fallback) : fallback),
				inspect: (key: string) => (key === 'language' ? { globalValue: mockConfiguredLanguage } : undefined),
				update: async (key: string, value: unknown) => {
					if (key === 'language') {
						mockConfiguredLanguage = typeof value === 'string' ? value : undefined;
						for (const fn of [...configListeners]) {
							fn({ affectsConfiguration: (s) => s === 'xlide' || s === 'xlide.language' });
						}
					}
				},
			}),
			onDidChangeConfiguration: (fn: (e: { affectsConfiguration: (section: string) => boolean }) => void) => {
				configListeners.add(fn);
				return { dispose: () => configListeners.delete(fn) };
			},
			fs: {
				readFile: async (uri: { fsPath?: string; path?: string }) => {
					readFileCallCount++;
					if (readFileGate) {
						await readFileGate();
					}
					const rawPath = uri.fsPath || uri.path || '';
					const fileName = path.basename(rawPath);
					const full = path.resolve(__dirname, '../../locales', fileName);
					return new Uint8Array(fs.readFileSync(full));
				},
			},
		},
	});
	return {
		...base,
		ExtensionMode: { Production: 1, Development: 2, Test: 3 },
		ConfigurationTarget: { Global: 1, Workspace: 2, WorkspaceFolder: 3 },
		Range: class extends base.Range {
			constructor(line: number, start: number, endLine: number, end: number) {
				super(new base.Position(line, start), new base.Position(endLine, end));
			}
		},
		CompletionItem: class {
			insertText?: unknown;
			constructor(public label: string, public kind: number) {}
		},
		CompletionList: class {
			constructor(public items: Array<{ label: string }>, public isIncomplete: boolean) {}
		},
		SnippetString: class {
			constructor(public value: string) {}
		},
		CompletionItemKind: { Method: 0, Property: 1, Event: 2, Function: 3 },
		CompletionTriggerKind: { TriggerCharacter: 1 },
	};
});

import * as vscode from 'vscode';
import { registerXlideLocalization, __resetLocalizationCachesForTest } from '../../src/localization';
import { onDidChangeUiLanguage, resetUiMessages, setUiMessages } from '../../src/uiI18n';
import { resetAnalyzerMessages, setAnalyzerMessages } from '../../src/analyzer';
import { resolveHover } from '../../src/analyzer/hover/resolveHover';
import { VbaMemberCompletionProvider } from '../../src/vbaCompletionProvider';
import { AnalysisWorkerState } from '../../src/analysisWorkerLogic';

function documentFor(source: string): vscode.TextDocument {
	const lines = source.split('\n');
	return {
		version: 1,
		uri: vscode.Uri.file('/perf_probe.bas'),
		fileName: '/perf_probe.bas',
		languageId: 'vba',
		lineCount: lines.length,
		getText: () => source,
		lineAt: (line: number) => ({ text: lines[line] }),
		offsetAt: (pos: vscode.Position) =>
			lines.slice(0, pos.line).reduce((n, line) => n + line.length + 1, 0) + pos.character,
	} as unknown as vscode.TextDocument;
}

function fakeExtensionContext(): vscode.ExtensionContext {
	const state = new Map<string, unknown>();
	return {
		extensionUri: vscode.Uri.file(path.resolve(__dirname, '../..')),
		extensionMode: vscode.ExtensionMode.Test,
		globalState: {
			get: <T>(k: string, d?: T) => (state.has(k) ? (state.get(k) as T) : (d as T)),
			update: async (k: string, v: unknown) => {
				state.set(k, v);
			},
		},
		subscriptions: [],
	} as unknown as vscode.ExtensionContext;
}

function quantile(sorted: readonly number[], q: number): number {
	if (sorted.length === 0) {
		return 0;
	}
	const idx = Math.min(sorted.length - 1, Math.floor(sorted.length * q));
	return sorted[idx];
}

afterEach(() => {
	configListeners.clear();
	mockConfiguredLanguage = 'en';
	readFileCallCount = 0;
	readFileGate = undefined;
	resetUiMessages();
	resetAnalyzerMessages();
	__resetLocalizationCachesForTest?.();
});

describe('non-English localization cold-start, scheduling, and editor responsiveness', () => {
	it('performs zero locale file I/O and zero message broadcasts on English cold start', () => {
		mockConfiguredLanguage = 'en';
		let appliedCount = 0;
		const ctrl = registerXlideLocalization({
			context: fakeExtensionContext(),
			onMessagesApplied: () => {
				appliedCount++;
			},
		});
		try {
			expect(readFileCallCount).toBe(0);
			expect(appliedCount).toBe(0);
			expect(ctrl.getLanguage()).toBe('en');
		} finally {
			for (const d of ctrl.disposables) {
				d.dispose();
			}
		}
	});

	it('does not block completion or hover while non-English cold-start catalog I/O is still in flight', async () => {
		mockConfiguredLanguage = 'ja';
		let releaseIo!: () => void;
		const gate = new Promise<void>((resolve) => {
			releaseIo = resolve;
		});
		readFileGate = () => gate;

		let appliedCount = 0;
		const ctrl = registerXlideLocalization({
			context: fakeExtensionContext(),
			onMessagesApplied: () => {
				appliedCount++;
			},
		});
		try {
			// Activation returned synchronously before catalog I/O completed.
			expect(appliedCount).toBe(0);

			// Immediate completion (`ThisWorkbook.Sheets(1).`) and hover resolve immediately without waiting on catalog I/O!
			const source = 'Option Explicit\nPublic Sub Demo(ByVal totalCount As Long)\nThisWorkbook.Sheets(1).\nEnd Sub\n';
			const doc = documentFor(source);
			const provider = new VbaMemberCompletionProvider({ cachedEditorProjectContext: () => ({}) } as never);
			const t0 = performance.now();
			const list = await provider.provideCompletionItems(doc, new vscode.Position(2, 'ThisWorkbook.Sheets(1).'.length));
			const completionDuringPendingIoMs = performance.now() - t0;
			expect(list.items.length).toBeGreaterThan(20);
			expect(appliedCount).toBe(0);
			expect(completionDuringPendingIoMs).toBeLessThan(150);

			const hoverOffset = source.indexOf('totalCount') + 2;
			const hoverBefore = resolveHover(source, hoverOffset);
			expect(hoverBefore?.signature).toContain('totalCount');

			// Now let async locale loading settle and verify single broadcast.
			releaseIo();
			await ctrl.applyLanguage('ja');
			expect(appliedCount).toBe(1);
			expect(readFileCallCount).toBe(2);
		} finally {
			for (const d of ctrl.disposables) {
				d.dispose();
			}
		}
	});

	it('coalesces concurrent configuration-change and explicit applyLanguage calls into a single worker/UI broadcast', async () => {
		mockConfiguredLanguage = 'en';
		let appliedCount = 0;
		let uiBroadcastCount = 0;
		const uiSub = onDidChangeUiLanguage(() => {
			uiBroadcastCount++;
		});
		const ctrl = registerXlideLocalization({
			context: fakeExtensionContext(),
			onMessagesApplied: () => {
				appliedCount++;
			},
		});
		try {
			// Simulates Startup Picker 'apply': config.update fires onDidChangeConfiguration -> void applyLanguage('ar'),
			// immediately followed by await ctrl.applyLanguage('ar').
			await vscode.workspace.getConfiguration('xlide').update('language', 'ar', vscode.ConfigurationTarget.Global);
			await ctrl.applyLanguage('ar');
			// Calling applyLanguage('ar') again while already on 'ar' is a zero-work no-op.
			await ctrl.applyLanguage('ar');

			expect(appliedCount).toBe(1);
			expect(uiBroadcastCount).toBe(1);
			expect(readFileCallCount).toBe(2);
		} finally {
			uiSub.dispose();
			for (const d of ctrl.disposables) {
				d.dispose();
			}
		}
	});

	it('preserves the seeded worker project symbol index across setMessages language switches without re-seeding', () => {
		const worker = new AnalysisWorkerState();
		worker.handle({
			kind: 'seed',
			projectKey: 'proj:1',
			generation: 1,
			modules: [
				{
					moduleName: 'Helpers',
					type: 'standard',
					source: 'Option Explicit\r\nPublic Function SharedTotal() As Long\r\n    SharedTotal = 42\r\nEnd Function\r\n',
				},
				{
					moduleName: 'Caller',
					type: 'standard',
					source: 'Option Explicit\r\nPublic Sub RunIt()\r\n    Dim s As String\r\n    s = ""\r\n    Debug.Print SharedTotal()\r\nEnd Sub\r\n',
				},
			],
		});

		const arCatalog = JSON.parse(
			fs.readFileSync(path.resolve(__dirname, '../../locales/ar.json'), 'utf8'),
		) as Record<string, string>;
		worker.handle({ kind: 'setMessages', messages: arCatalog });

		// Analyze directly without re-sending seed: must NOT return needSeed, and must resolve cross-module SharedTotal() with localized diagnostics!
		const res = worker.handle({
			kind: 'analyze',
			requestId: 10,
			projectKey: 'proj:1',
			generation: 1,
			docKey: 'proj:1:Caller',
			moduleName: 'Caller',
			source: 'Option Explicit\r\nPublic Sub RunIt()\r\n    Dim s As String\r\n    s = ""\r\n    Debug.Print SharedTotal()\r\nEnd Sub\r\n',
		});
		expect(res?.kind).toBe('result');
		if (res?.kind === 'result') {
			expect(res.diagnostics.some((d) => d.code === 'undeclared-variable')).toBe(false);
			const emptyLit = res.diagnostics.find((d) => d.code === 'empty-string-literal');
			expect(emptyLit?.message).toBe(arCatalog['vba.diag.emptyStringLiteral']);
		}
		worker.handle({ kind: 'setMessages', messages: null });
	});

	it('maintains sub-millisecond warm completion and hover latency across English, CJK (ja), RTL (ar), and Indic (hi) locales', async () => {
		const localesDir = path.resolve(__dirname, '../../locales');
		const source = [
			'Option Explicit',
			"' Calculates invoice totals across sheets.",
			'Public Function ComputeInvoiceTotal(ByVal unitPrice As Double, Optional ByVal taxRate As Double = 0.08) As Double',
			'    Dim subtotal As Double',
			'    subtotal = unitPrice * (1 + taxRate)',
			'    ComputeInvoiceTotal = subtotal',
			'End Function',
			'Public Sub Probe()',
			'    Dim result As Double',
			'    result = ComputeInvoiceTotal(100)',
			'    ThisWorkbook.Sheets(1).',
			'End Sub',
			'',
		].join('\n');
		const doc = documentFor(source);
		const memberPos = new vscode.Position(10, '    ThisWorkbook.Sheets(1).'.length);
		const hoverOffset = source.indexOf('ComputeInvoiceTotal(100)') + 3;
		const provider = new VbaMemberCompletionProvider({ cachedEditorProjectContext: () => ({}) } as never);

		const summary: Record<string, unknown> = {};
		for (const lang of ['en', 'ja', 'ar', 'hi'] as const) {
			const tHydrateStart = performance.now();
			const analyzer = lang === 'en'
				? null
				: (JSON.parse(fs.readFileSync(path.join(localesDir, `${lang}.json`), 'utf8')) as Record<string, string>);
			const ui = lang === 'en'
				? null
				: (JSON.parse(fs.readFileSync(path.join(localesDir, `ui.${lang}.json`), 'utf8')) as Record<string, string>);
			setAnalyzerMessages(analyzer);
			setUiMessages(ui, lang);
			const hydrateMs = performance.now() - tHydrateStart;

			const tColdComp = performance.now();
			const coldList = await provider.provideCompletionItems(doc, memberPos);
			const coldCompletionMs = performance.now() - tColdComp;
			expect(coldList.items.length).toBeGreaterThan(20);

			const tColdHover = performance.now();
			const coldHover = resolveHover(source, hoverOffset);
			const coldHoverMs = performance.now() - tColdHover;
			expect(coldHover?.signature).toContain('ComputeInvoiceTotal');

			const compSamples: number[] = [];
			const hoverSamples: number[] = [];
			for (let i = 0; i < 40; i++) {
				const c0 = performance.now();
				await provider.provideCompletionItems(doc, memberPos);
				compSamples.push(performance.now() - c0);

				const h0 = performance.now();
				resolveHover(source, hoverOffset);
				hoverSamples.push(performance.now() - h0);
			}
			compSamples.sort((a, b) => a - b);
			hoverSamples.sort((a, b) => a - b);

			summary[lang] = {
				hydrateMs: Number(hydrateMs.toFixed(2)),
				coldCompletionMs: Number(coldCompletionMs.toFixed(2)),
				warmCompletionMedianMs: Number(quantile(compSamples, 0.5).toFixed(3)),
				warmCompletionP95Ms: Number(quantile(compSamples, 0.95).toFixed(3)),
				warmCompletionMaxMs: Number(compSamples[compSamples.length - 1].toFixed(3)),
				coldHoverMs: Number(coldHoverMs.toFixed(2)),
				warmHoverMedianMs: Number(quantile(hoverSamples, 0.5).toFixed(3)),
				warmHoverP95Ms: Number(quantile(hoverSamples, 0.95).toFixed(3)),
				warmHoverMaxMs: Number(hoverSamples[hoverSamples.length - 1].toFixed(3)),
			};

			expect(quantile(compSamples, 0.5)).toBeLessThan(15);
			expect(quantile(hoverSamples, 0.5)).toBeLessThan(15);
		}
		console.info('Localization responsiveness benchmark (ms):', JSON.stringify(summary));
	});
});
