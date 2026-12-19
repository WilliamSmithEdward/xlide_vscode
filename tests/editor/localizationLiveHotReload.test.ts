import * as fs from 'node:fs';
import * as path from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';

interface FakePanelRecord {
	viewType: string;
	title: string;
	visible: boolean;
	htmlSets: number;
	html: string;
	postedMessages: unknown[];
	dispose: () => void;
}

const createdPanels: FakePanelRecord[] = [];
const configListeners = new Set<(e: { affectsConfiguration: (section: string) => boolean }) => void>();

vi.mock('vscode', async () => {
	const base = (await import('../helpers/vscodeMock')).vscodeMock({
		window: {
			createWebviewPanel: (viewType: string, title: string) => {
				const disposeListeners = new Set<() => void>();
				const messageListeners = new Set<(msg: unknown) => void>();
				const viewStateListeners = new Set<(e: unknown) => void>();
				let currentHtml = '';
				const record: FakePanelRecord = {
					viewType,
					title,
					visible: true,
					htmlSets: 0,
					get html() {
						return currentHtml;
					},
					set html(val: string) {
						currentHtml = val;
						record.htmlSets++;
					},
					postedMessages: [],
					dispose: () => {
						for (const fn of [...disposeListeners]) {
							fn();
						}
					},
				};
				createdPanels.push(record);
				const panel = {
					get title() {
						return record.title;
					},
					set title(v: string) {
						record.title = v;
					},
					get visible() {
						return record.visible;
					},
					webview: {
						get html() {
							return record.html;
						},
						set html(v: string) {
							record.html = v;
						},
						cspSource: 'vscode-webview://test',
						asWebviewUri: (uri: unknown) => uri,
						postMessage: async (msg: unknown) => {
							record.postedMessages.push(msg);
							return true;
						},
						onDidReceiveMessage: (fn: (msg: unknown) => void) => {
							messageListeners.add(fn);
							return { dispose: () => messageListeners.delete(fn) };
						},
					},
					reveal: () => {},
					dispose: () => record.dispose(),
					onDidDispose: (fn: () => void) => {
						disposeListeners.add(fn);
						return { dispose: () => disposeListeners.delete(fn) };
					},
					onDidChangeViewState: (fn: (e: unknown) => void) => {
						viewStateListeners.add(fn);
						return { dispose: () => viewStateListeners.delete(fn) };
					},
				};
				return panel;
			},
		},
		workspace: {
			onDidChangeConfiguration: (fn: (e: { affectsConfiguration: (section: string) => boolean }) => void) => {
				configListeners.add(fn);
				return { dispose: () => configListeners.delete(fn) };
			},
		},
	});
	return {
		...base,
		ViewColumn: { Active: 1, Beside: 2 },
	};
});

import * as vscode from 'vscode';
import '../../src/uiI18nCatalog';
import { notifyUiLanguageChanged, resetUiMessages, setUiMessages } from '../../src/uiI18n';
import { resetAnalyzerMessages, setAnalyzerMessages } from '../../src/analyzer';
import { openVbaTestResults, setVbaTestResultsRunning } from '../../src/vbaTestResultsWebview';
import { openPowerQueryEditor } from '../../src/powerQuery/pqEditorWebview';

const LOCALES_DIR = path.resolve(__dirname, '../../locales');
const arUi = JSON.parse(fs.readFileSync(path.join(LOCALES_DIR, 'ui.ar.json'), 'utf8')) as Record<string, string>;
const arAnalyzer = JSON.parse(fs.readFileSync(path.join(LOCALES_DIR, 'ar.json'), 'utf8')) as Record<string, string>;
const jaUi = JSON.parse(fs.readFileSync(path.join(LOCALES_DIR, 'ui.ja.json'), 'utf8')) as Record<string, string>;
const jaAnalyzer = JSON.parse(fs.readFileSync(path.join(LOCALES_DIR, 'ja.json'), 'utf8')) as Record<string, string>;

afterEach(() => {
	for (const p of [...createdPanels]) {
		p.dispose();
	}
	createdPanels.length = 0;
	configListeners.clear();
	resetUiMessages();
	resetAnalyzerMessages();
});

describe('live open-webview hot-reload on xlide.language switch', () => {
	it('hot-reloads Power Query Editor in-place via postMessage without replacing webview.html (preserving dirty M edits and live previews)', () => {
		openPowerQueryEditor(
			'C:/work/Book.xlsm',
			{ listQueries: async () => [] } as never,
			{ onDidChangeTreeData: () => ({ dispose: () => {} }) } as never,
			{
				onDidSaveQuery: () => ({ dispose: () => {} }),
				onDidNotifyQueryChanged: () => ({ dispose: () => {} }),
			} as never,
			() => {},
		);
		const pqPanel = createdPanels.find((p) => p.viewType === 'xlide.powerQueryEditor')!;
		expect(pqPanel).toBeDefined();
		expect(pqPanel.htmlSets).toBe(1);
		expect(pqPanel.html).toContain('<html lang="en" dir="ltr">');
		const i18nMessages = () => pqPanel.postedMessages.filter((m) => (m as { type?: string }).type === 'i18n');

		// Synchronous onDidChangeConfiguration before async catalog load must NOT replace webview.html
		for (const fn of [...configListeners]) {
			fn({ affectsConfiguration: (s) => s === 'xlide' || s === 'xlide.language' });
		}
		expect(pqPanel.htmlSets).toBe(1);
		expect(i18nMessages()).toHaveLength(0);

		// Once catalogs finish loading and notifyUiLanguageChanged() fires, PQ updates in-place via postMessage!
		setAnalyzerMessages(arAnalyzer);
		setUiMessages(arUi, 'ar');
		notifyUiLanguageChanged();

		expect(pqPanel.htmlSets).toBe(1);
		expect(i18nMessages()).toHaveLength(1);
		expect(i18nMessages()[0]).toMatchObject({
			type: 'i18n',
			lang: 'ar',
			dir: 'rtl',
		});
	});

	it('waits for post-catalog notifyUiLanguageChanged on HTML-reloaded panels and preserves active rerun state in VBA Test Results', () => {
		const extUri = vscode.Uri.file(path.resolve(__dirname, '../..'));
		openVbaTestResults(
			{ extensionUri: extUri, subscriptions: [] } as unknown as vscode.ExtensionContext,
			{
				filePath: 'C:/work/Book.xlsm',
				projectName: 'Book.xlsm',
				startedAt: '2026-01-01T00:00:00.000Z',
				durationMs: 25,
				discovery: {
					filePath: 'C:/work/Book.xlsm',
					tests: [],
					unfilteredTestCount: 1,
					modulesScanned: 1,
					modulesIgnored: 0,
					contract: 'test',
				},
				results: [{
					test: {
						id: 'Tests.FailingTest',
						moduleName: 'Tests',
						procedureName: 'FailingTest',
						qualifiedName: 'Tests.FailingTest',
						line: 5,
						column: 1,
						annotationLine: 4,
						metadata: { tags: [] },
					},
					status: 'failed',
					durationMs: 12,
					error: 'Expected 1, got 2',
				}],
			},
			{ onRerunFailed: async () => {} },
		);

		const resultsPanel = createdPanels.find((p) => p.viewType === 'xlideVbaTestResults')!;
		expect(resultsPanel).toBeDefined();
		expect(resultsPanel.html).toContain('<html lang="en" dir="ltr">');
		expect(resultsPanel.htmlSets).toBe(1);

		// Mark rerun active
		setVbaTestResultsRunning('C:/work/Book.xlsm', true);

		// Synchronous onDidChangeConfiguration before applyLanguage finishes must NOT prematurely render stale English!
		for (const fn of [...configListeners]) {
			fn({ affectsConfiguration: (s) => s === 'xlide' || s === 'xlide.language' });
		}
		expect(resultsPanel.htmlSets).toBe(1);

		// Switch to Arabic RTL -> re-renders once with <html lang="ar" dir="rtl"> and keeps Rerun Failed disabled!
		setAnalyzerMessages(arAnalyzer);
		setUiMessages(arUi, 'ar');
		notifyUiLanguageChanged();
		expect(resultsPanel.htmlSets).toBe(2);
		expect(resultsPanel.html).toContain('<html lang="ar" dir="rtl">');
		expect(resultsPanel.html).toContain('data-initial-running="true"');

		// Switch to Japanese LTR -> re-renders with <html lang="ja" dir="ltr">
		setAnalyzerMessages(jaAnalyzer);
		setUiMessages(jaUi, 'ja');
		notifyUiLanguageChanged();
		expect(resultsPanel.htmlSets).toBe(3);
		expect(resultsPanel.html).toContain('<html lang="ja" dir="ltr">');
	});
});
