import * as fs from 'node:fs';
import * as path from 'node:path';
import * as vm from 'node:vm';
import * as vscode from 'vscode';
import { describe, expect, it, vi } from 'vitest';

vi.mock('vscode', async () => (await import('../helpers/vscodeMock')).vscodeMock());

import { disposeAll } from '../../src/util/disposables';
import { escapeAttr, escapeHtml } from '../../src/util/htmlEscape';
import {
	renderWebviewErrorPageHtml,
	renderWebviewMessagePageHtml,
	statHtml,
	webviewHeadHtml,
} from '../../src/webview/page';
import {
	bindWebviewLanguageRefresh,
	bridgeWebviewMessages,
	createXlideWebviewPanel,
	registerOwnedPanel,
	safePostWebviewMessage,
} from '../../src/webview/panelRegistry';
import { renderLocalizedWebviewTemplate, renderStarfallWebviewHtml } from '../../src/webview/templates';
import { notifyUiLanguageChanged, resetUiMessages, setUiMessages } from '../../src/uiI18n';

describe('shared webview abstractions', () => {
	it('escapes HTML and attributes consistently', () => {
		expect(escapeHtml(`<div "a" 'b' & c>`)).toBe('&lt;div &quot;a&quot; &#39;b&#39; &amp; c&gt;');
		expect(escapeAttr(`a"b'c`)).toBe('a&quot;b&#39;c');
	});

	it('builds unified CSP head blocks with optional img/worker/style overrides', () => {
		const basic = webviewHeadHtml('abc123', 'My Panel');
		expect(basic).toContain(`default-src 'none'; style-src 'nonce-abc123'; script-src 'nonce-abc123';`);
		expect(basic).toContain('<title>My Panel</title>');

		const noScript = webviewHeadHtml('abc123', 'Static', { allowScripts: false });
		expect(noScript).not.toContain('script-src');

		const custom = webviewHeadHtml('abc123', 'Designer', {
			imgSrc: 'data: blob:',
			workerSrc: 'blob:',
			styleSrc: "'unsafe-inline'",
		});
		expect(custom).toContain(`img-src data: blob:; worker-src blob:; style-src 'unsafe-inline'; script-src 'nonce-abc123';`);
	});

	it('renders the StarfallCSS error page with nonce-pinned stylesheet and data-sf tokens', () => {
		const html = renderWebviewErrorPageHtml({
			title: 'Error',
			heading: 'Failed to load',
			subtitle: 'Project.xlsm',
			error: 'Something went wrong',
			help: 'Try again',
		});
		expect(html).toContain('data-sf="xlide-page"');
		expect(html).toContain('data-sf="xlide-error-box"');
		expect(html).toMatch(/@layer sf\.reset,\s*sf\.tokens/);
		expect(html).toContain('Something went wrong');
		expect(html).toContain('Try again');
	});

	it('renders statHtml with StarfallCSS slots', () => {
		const html = statHtml(42, 'Issues');
		expect(html).toContain('data-sf="xlide-stat"');
		expect(html).toContain('data-sf="@value"');
		expect(html).toContain('data-sf="@label"');
	});

	it('protects slots during localized template rendering', () => {
		try {
			setUiMessages({ 'ui.webviews.globalSettings.title': 'LOCALIZED_TITLE' }, 'ar');
			const html = renderLocalizedWebviewTemplate({
				assetRelativePath: 'assets/webview/globalSettings.html',
				substitutions: { nonce: 'n1', toastClass: '', toastState: '' },
				slots: {
					head: '<title>XLIDE Global Settings</title>',
					css: '/* XLIDE Global Settings */',
					problemBanner: '',
					sections: '<section>XLIDE Global Settings</section>',
					toastText: '',
					i18nJson: '{}',
					commonScript: '',
					toastScript: '',
					js: 'console.log("XLIDE Global Settings");',
				},
				localizedReplacements: [
					['<h1>XLIDE Global Settings</h1>', '<h1>LOCALIZED_TITLE</h1>'],
				],
			});
			expect(html).toContain('<html lang="ar" dir="rtl">');
			expect(html).toContain('<h1>LOCALIZED_TITLE</h1>');
			expect(html).toContain('console.log("XLIDE Global Settings");');
		} finally {
			resetUiMessages();
		}
	});

	it('renders StarfallCSS webview HTML with shared head, CSS, JS asset, and nonce', () => {
		const html = renderStarfallWebviewHtml({
			htmlAssetPath: 'assets/webview/pqEditor.html',
			title: 'Power Query Test',
			nonce: 'fixednonce123',
			jsAssetPath: 'assets/webview/pqEditor.js',
			slots: { i18nJson: '{}' },
		});
		expect(html).toContain(`script-src 'nonce-fixednonce123';`);
		expect(html).toContain('<title>Power Query Test</title>');
		expect(html).toMatch(/@layer sf\.reset,\s*sf\.tokens/);
		expect(html).toContain('<script nonce="fixednonce123">');
	});

	it('injects assets/webview/common.js automatically when {{commonScript}} is present', () => {
		const html = renderStarfallWebviewHtml({
			htmlAssetPath: 'assets/webview/globalSettings.html',
			title: 'Settings Test',
			nonce: 'commonnonce456',
			jsAssetPath: 'assets/webview/globalSettings.js',
			substitutions: { toastClass: '', toastState: '' },
			slots: {
				problemBanner: '',
				sections: '',
				toastText: '',
				i18nJson: '{"updateFailedFallback":"Custom error"}',
				toastScript: '',
			},
		});
		expect(html).toContain('window.xlideWebview');
		expect(html).toContain('<script type="application/json" id="xlide-i18n">{"updateFailedFallback":"Custom error"}</script>');
		expect(html).toContain('<script nonce="commonnonce456">');
	});

	it('renders script-free message pages with optional body and help', () => {
		const html = renderWebviewMessagePageHtml({
			title: 'Loading',
			heading: 'Preparing Workspace',
			subtitle: 'Book.xlsm',
			bodyHtml: '<p data-sf="xlide-subtle">Almost ready...</p>',
			help: 'Wait a moment.',
		});
		expect(html).toContain('data-sf="xlide-page"');
		expect(html).toContain('data-sf="xlide-main"');
		expect(html).toContain('<h1 data-sf="xlide-heading">Preparing Workspace</h1>');
		expect(html).toContain('<div class="subtle" data-sf="xlide-subtle">Book.xlsm</div>');
		expect(html).toContain('<p data-sf="xlide-subtle">Almost ready...</p>');
		expect(html).toContain('Wait a moment.');
		expect(html).not.toContain('script-src');
	});

	it('serializes async webview messages when serialized is enabled and supports bypassQueue', async () => {
		let receive: ((message: { id: number; urgent?: boolean }) => Promise<void>) | undefined;
		const postMessage = vi.fn(async () => true);
		const webview = {
			postMessage,
			onDidReceiveMessage: vi.fn((handler: (message: { id: number; urgent?: boolean }) => Promise<void>) => {
				receive = handler;
				return { dispose: vi.fn() };
			}),
		} as unknown as vscode.Webview;

		const events: string[] = [];
		let releaseFirst!: () => void;
		const firstBlocked = new Promise<void>((resolve) => {
			releaseFirst = resolve;
		});
		const onError = vi.fn();

		const sub = bridgeWebviewMessages<{ id: number; urgent?: boolean }>(
			webview,
			async (message) => {
				events.push(`start:${message.id}`);
				if (message.id === 1) {
					await firstBlocked;
				}
				if (message.id === 2) {
					throw new Error('boom');
				}
				events.push(`end:${message.id}`);
			},
			{
				serialized: true,
				bypassQueue: (message) => message.urgent === true,
				onError,
			},
		);

		const p1 = receive!({ id: 1 });
		const p2 = receive!({ id: 2 });
		const p3 = receive!({ id: 3 });
		await Promise.resolve();
		const pUrgent = receive!({ id: 99, urgent: true });

		await pUrgent;
		expect(events).toEqual(['start:1', 'start:99', 'end:99']);

		releaseFirst();
		await Promise.all([p1, p2, p3]);

		expect(events).toEqual(['start:1', 'start:99', 'end:99', 'end:1', 'start:2', 'start:3', 'end:3']);
		expect(postMessage).toHaveBeenCalledWith({ type: 'error', error: 'boom' });
		expect(onError).toHaveBeenCalledTimes(1);
		sub.dispose();
	});

	it('defers language refresh while hidden or busy and flushes when visible and idle', () => {
		let viewStateHandler: ((event: vscode.WebviewPanelOnDidChangeViewStateEvent) => void) | undefined;
		const panel = {
			visible: false,
			onDidChangeViewState: vi.fn((handler: (event: vscode.WebviewPanelOnDidChangeViewStateEvent) => void) => {
				viewStateHandler = handler;
				return { dispose: vi.fn() };
			}),
		} as unknown as vscode.WebviewPanel & { visible: boolean };

		let busy = false;
		const render = vi.fn();
		const binding = bindWebviewLanguageRefresh(panel, render, { isBusy: () => busy });

		try {
			// Hidden panel defers rebuild on language change.
			setUiMessages({ 'ui.test.key': 'fr' }, 'fr');
			notifyUiLanguageChanged();
			expect(render).not.toHaveBeenCalled();

			// Becoming visible flushes the deferred rebuild.
			panel.visible = true;
			viewStateHandler?.({ webviewPanel: panel } as vscode.WebviewPanelOnDidChangeViewStateEvent);
			expect(render).toHaveBeenCalledTimes(1);

			// Busy panel defers rebuild until idle + flushIfDirty().
			busy = true;
			setUiMessages({ 'ui.test.key': 'de' }, 'de');
			notifyUiLanguageChanged();
			expect(render).toHaveBeenCalledTimes(1);

			busy = false;
			binding.flushIfDirty();
			expect(render).toHaveBeenCalledTimes(2);
		} finally {
			binding.dispose();
			resetUiMessages();
		}
	});

	it('registers and splices owned panels from subscriptions on dispose', () => {
		let disposeHandler: (() => void) | undefined;
		const panel = {
			onDidDispose: vi.fn((handler: () => void) => {
				disposeHandler = handler;
				return { dispose: vi.fn() };
			}),
			dispose: vi.fn(),
		} as unknown as vscode.WebviewPanel;
		const subscriptions: vscode.Disposable[] = [];
		const onDispose = vi.fn();

		registerOwnedPanel(subscriptions, panel, onDispose);
		expect(subscriptions).toContain(panel);

		disposeHandler?.();
		expect(onDispose).toHaveBeenCalledTimes(1);
		expect(subscriptions).not.toContain(panel);
	});

	it('creates webview panels with XLIDE sandbox defaults via createXlideWebviewPanel', () => {
		const fakePanel = { dispose: vi.fn() } as unknown as vscode.WebviewPanel;
		vi.mocked(vscode.window.createWebviewPanel).mockReset().mockReturnValue(fakePanel);

		const defaultPanel = createXlideWebviewPanel('xlide.test', 'Test Title');
		expect(defaultPanel).toBe(fakePanel);
		expect(vscode.window.createWebviewPanel).toHaveBeenLastCalledWith(
			'xlide.test',
			'Test Title',
			vscode.ViewColumn.Active,
			{ enableScripts: true, localResourceRoots: [] },
		);

		createXlideWebviewPanel('xlide.testRetain', 'Retained', {
			viewColumn: vscode.ViewColumn.Beside,
			retainContextWhenHidden: true,
		});
		expect(vscode.window.createWebviewPanel).toHaveBeenLastCalledWith(
			'xlide.testRetain',
			'Retained',
			vscode.ViewColumn.Beside,
			{ enableScripts: true, localResourceRoots: [], retainContextWhenHidden: true },
		);
	});

	it('wires and cleans up dismissal events through window.xlideWebview.bindDismiss', () => {
		const docListeners = new Map<string, Set<(ev: unknown) => void>>();
		const winListeners = new Map<string, Set<(ev: unknown) => void>>();
		const makeTarget = (map: Map<string, Set<(ev: unknown) => void>>) => ({
			addEventListener: (type: string, fn: (ev: unknown) => void) => {
				if (!map.has(type)) {
					map.set(type, new Set());
				}
				map.get(type)!.add(fn);
			},
			removeEventListener: (type: string, fn: (ev: unknown) => void) => {
				map.get(type)?.delete(fn);
			},
		});
		const fakeWindow = {
			...makeTarget(winListeners),
			xlideWebview: undefined as
				| { bindDismiss: (fn: (ev: unknown) => void, opts?: Record<string, boolean>) => () => void }
				| undefined,
		};
		const fakeDocument = makeTarget(docListeners);
		const commonSource = fs.readFileSync(
			path.resolve(__dirname, '../../assets/webview/common.js'),
			'utf8',
		);
		vm.runInNewContext(commonSource, { window: fakeWindow, document: fakeDocument });

		const dismissed: string[] = [];
		const dispose = fakeWindow.xlideWebview!.bindDismiss(
			(ev) => dismissed.push(String((ev as { tag: string }).tag)),
			{ click: true, scroll: true, resize: true, blur: true },
		);

		for (const fn of docListeners.get('keydown') ?? []) {
			fn({ key: 'Enter', tag: 'enter' });
			fn({ key: 'Escape', tag: 'esc' });
		}
		for (const fn of docListeners.get('click') ?? []) {
			fn({ tag: 'click' });
		}
		for (const fn of docListeners.get('scroll') ?? []) {
			fn({ tag: 'scroll' });
		}
		for (const fn of winListeners.get('resize') ?? []) {
			fn({ tag: 'resize' });
		}
		for (const fn of winListeners.get('blur') ?? []) {
			fn({ tag: 'blur' });
		}
		expect(dismissed).toEqual(['esc', 'click', 'scroll', 'resize', 'blur']);

		dispose();
		for (const set of [...docListeners.values(), ...winListeners.values()]) {
			expect(set.size).toBe(0);
		}
	});

	it('posts safely via safePostWebviewMessage and disposes collections via disposeAll', async () => {
		expect(await safePostWebviewMessage(undefined, { type: 'noop' })).toBe(false);

		const okView = { postMessage: vi.fn(async () => true) } as unknown as vscode.Webview;
		expect(await safePostWebviewMessage(okView, { type: 'ping' })).toBe(true);
		expect(okView.postMessage).toHaveBeenCalledWith({ type: 'ping' });

		const deadView = {
			postMessage: vi.fn(async () => {
				throw new Error('Webview is disposed');
			}),
		} as unknown as vscode.Webview;
		expect(await safePostWebviewMessage(deadView, { type: 'ping' })).toBe(false);

		const order: number[] = [];
		disposeAll([
			{ dispose: () => order.push(1) },
			{ dispose: () => order.push(2) },
		]);
		expect(order).toEqual([1, 2]);
	});
});
