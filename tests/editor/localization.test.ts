import { describe, expect, it } from 'vitest';
import {
	DEFAULT_XLIDE_LANGUAGE,
	LOCALIZATION_ISSUES_URL,
	LOCALIZATION_POPUP_COPY,
	LOCALIZATION_README_URL,
	normalizeXlideLanguage,
	renderLanguagePickerHtml,
	XLIDE_LANGUAGE_OPTIONS,
	XLIDE_LANGUAGE_VALUES,
} from '../../src/localizationCore';
import { AnalysisWorkerState } from '../../src/analysisWorkerLogic';
import { resetAnalyzerMessages } from '../../src/analyzer';

describe('XLIDE localization UX and worker propagation (#1875)', () => {
	it('normalizes supported language codes with en fallback', () => {
		expect(normalizeXlideLanguage('en')).toBe('en');
		expect(normalizeXlideLanguage('JA')).toBe('ja');
		expect(normalizeXlideLanguage(' ja ')).toBe('ja');
		expect(normalizeXlideLanguage('fr')).toBe(DEFAULT_XLIDE_LANGUAGE);
		expect(normalizeXlideLanguage(undefined)).toBe(DEFAULT_XLIDE_LANGUAGE);
		expect(XLIDE_LANGUAGE_OPTIONS.map((o) => o.code)).toEqual([...XLIDE_LANGUAGE_VALUES]);
	});

	it('provides complete localized popup copy for every supported language', () => {
		for (const lang of XLIDE_LANGUAGE_VALUES) {
			const copy = LOCALIZATION_POPUP_COPY[lang];
			expect(copy.title.length).toBeGreaterThan(0);
			expect(copy.bannerLinkText).toBe('locales/README.md');
			expect(copy.disclaimerLinkText).toBe('WilliamSmithEdward/xlide_vscode');
			expect(copy.dontShowAgain.length).toBeGreaterThan(0);
		}
	});

	it('renders the language picker popup with banner, dropdown, checkbox, and localized disclaimer', () => {
		const html = renderLanguagePickerHtml('en', true, false);
		expect(html).toContain('XLIDE is now actively developing localization support!');
		expect(html).toContain(LOCALIZATION_README_URL);
		expect(html).toContain('value="en" selected');
		expect(html).toContain('value="ja"');
		expect(html).toContain("Don&#39;t show this again");
		expect(html).toContain('Non-English language has been fully AI generated.');
		expect(html).toContain(LOCALIZATION_ISSUES_URL);
		expect(html).toContain('applyCopy(select.value)');
	});

	it('propagates setMessages to AnalysisWorkerState and invalidates cached diagnostics', () => {
		const worker = new AnalysisWorkerState();
		const source = 'Sub Demo()\r\n    Dim s As String\r\n    s = ""\r\nEnd Sub\r\n';
		try {
			const enRes = worker.handle({
				kind: 'analyze',
				requestId: 1,
				docKey: 'doc:test',
				source,
				moduleName: 'Module1',
			});
			expect(enRes?.kind).toBe('result');
			if (enRes?.kind === 'result') {
				const emptyStr = enRes.diagnostics.find((d) => d.code === 'empty-string-literal');
				expect(emptyStr?.message).toContain('use vbNullString instead');
			}

			worker.handle({
				kind: 'setMessages',
				messages: {
					'vba.diag.emptyStringLiteral': '空の文字列の代わりに vbNullString を使用してください。',
				},
			});

			const jaRes = worker.handle({
				kind: 'analyze',
				requestId: 2,
				docKey: 'doc:test',
				source,
				moduleName: 'Module1',
			});
			expect(jaRes?.kind).toBe('result');
			if (jaRes?.kind === 'result') {
				const emptyStr = jaRes.diagnostics.find((d) => d.code === 'empty-string-literal');
				expect(emptyStr?.message).toBe('空の文字列の代わりに vbNullString を使用してください。');
			}
		} finally {
			worker.handle({ kind: 'setMessages', messages: null });
			resetAnalyzerMessages();
		}
	});
});
