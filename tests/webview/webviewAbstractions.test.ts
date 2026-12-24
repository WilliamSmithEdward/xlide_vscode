import { describe, expect, it } from 'vitest';
import { escapeAttr, escapeHtml } from '../../src/util/htmlEscape';
import { renderWebviewErrorPageHtml, statHtml, webviewHeadHtml } from '../../src/webview/page';
import { renderLocalizedWebviewTemplate } from '../../src/webview/templates';
import { resetUiMessages, setUiMessages } from '../../src/uiI18n';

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
		expect(html).toContain('@layer sf.reset, sf.tokens');
		expect(html).toContain('Something went wrong');
		expect(html).toContain('Try again');
	});

	it('renders statHtml with StarfallCSS slots', () => {
		const html = statHtml(42, 'Issues');
		expect(html).toContain('data-sf="xlide-stat"');
		expect(html).toContain('data-sf="xlide-stat::value"');
		expect(html).toContain('data-sf="xlide-stat::label"');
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
});
