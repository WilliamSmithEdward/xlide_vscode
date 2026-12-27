import * as fs from 'node:fs';
import * as path from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import {
	DEFAULT_XLIDE_LANGUAGE,
	detectPreferredXlideLanguage,
	LOCALIZATION_ISSUES_URL,
	LOCALIZATION_POPUP_COPY,
	LOCALIZATION_README_URL,
	normalizeXlideLanguage,
	renderLanguagePickerHtml,
	resolveInitialPopupLanguage,
	XLIDE_LANGUAGE_OPTIONS,
	XLIDE_LANGUAGE_VALUES,
} from '../../src/localizationCore';
import '../../src/uiI18nCatalog';
import {
	getCanonicalUiMessages,
	resetUiMessages,
	setUiMessages,
	uiT,
	validateUiLocaleCatalog,
} from '../../src/uiI18n';
import { buildXlideSidebarModel } from '../../src/xlideSidebarModel';
import { AnalysisWorkerState } from '../../src/analysisWorkerLogic';
import { resetAnalyzerMessages, getCanonicalAnalyzerMessages } from '../../src/analyzer';
import '../../src/analyzer/i18nCatalog';

const SRC_ROOT = path.resolve(__dirname, '../../src');

function collectExtensionTsFiles(dir: string): string[] {
	const out: string[] = [];
	for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
		const full = path.join(dir, entry.name);
		if (entry.isDirectory()) {
			if (entry.name === 'analyzer') {
				continue;
			}
			out.push(...collectExtensionTsFiles(full));
		} else if (entry.isFile() && entry.name.endsWith('.ts')) {
			out.push(full);
		}
	}
	return out;
}

afterEach(() => {
	resetUiMessages();
	resetAnalyzerMessages();
});

describe('XLIDE localization UX, UI i18n seam, and worker propagation (#1875)', () => {
	it('normalizes supported language codes with en fallback', () => {
		expect(normalizeXlideLanguage('en')).toBe('en');
		expect(normalizeXlideLanguage('JA')).toBe('ja');
		expect(normalizeXlideLanguage(' ja ')).toBe('ja');
		expect(normalizeXlideLanguage('xx-unknown')).toBe(DEFAULT_XLIDE_LANGUAGE);
		expect(normalizeXlideLanguage(undefined)).toBe(DEFAULT_XLIDE_LANGUAGE);
		expect(XLIDE_LANGUAGE_OPTIONS.map((o) => o.code)).toEqual([...XLIDE_LANGUAGE_VALUES]);
	});

	it('sorts every enumerated language list A to Z by the English language name', () => {
		const actualEnglishNames = XLIDE_LANGUAGE_OPTIONS.map((o) => o.label);
		const sortedEnglishNames = [...actualEnglishNames].sort((a, b) =>
			a.localeCompare(b, 'en', { sensitivity: 'base' }),
		);
		expect(actualEnglishNames).toEqual(sortedEnglishNames);
		expect(XLIDE_LANGUAGE_OPTIONS[0]?.code).toBe('bn');
		expect(XLIDE_LANGUAGE_OPTIONS[2]?.code).toBe('en');
		expect(XLIDE_LANGUAGE_OPTIONS[XLIDE_LANGUAGE_OPTIONS.length - 1]?.code).toBe('vi');
		expect(XLIDE_LANGUAGE_OPTIONS.map((o) => o.code)).toEqual([...XLIDE_LANGUAGE_VALUES]);

		// package.json xlide.language enum must match the exact A-to-Z order
		const pkg = JSON.parse(fs.readFileSync(path.resolve(__dirname, '../../package.json'), 'utf8')) as {
			contributes: { configuration: { properties: { 'xlide.language': { enum: string[] } } } };
		};
		expect(pkg.contributes.configuration.properties['xlide.language'].enum).toEqual([...XLIDE_LANGUAGE_VALUES]);

		// locales/README.md Shipped Languages table must follow the exact A-to-Z order
		const readme = fs.readFileSync(path.resolve(__dirname, '../../locales/README.md'), 'utf8');
		const tableCodes = [...readme.matchAll(/^\|\s*`([a-z-]+)`\s*\|/gm)].map((m) => m[1]);
		expect(tableCodes).toEqual([...XLIDE_LANGUAGE_VALUES]);
	});

	it('auto-detects vscode.env.language for the initial popup and falls back to en when unavailable', () => {
		expect(detectPreferredXlideLanguage('ja')).toBe('ja');
		expect(detectPreferredXlideLanguage('ja-JP')).toBe('ja');
		expect(detectPreferredXlideLanguage('JA_jp')).toBe('ja');
		expect(detectPreferredXlideLanguage('de-DE')).toBe('de');
		expect(detectPreferredXlideLanguage('de-AT')).toBe('de');
		expect(detectPreferredXlideLanguage('es-MX')).toBe('es');
		expect(detectPreferredXlideLanguage('fr-CA')).toBe('fr');
		expect(detectPreferredXlideLanguage('pt-BR')).toBe('pt-br');
		expect(detectPreferredXlideLanguage('pt-PT')).toBe('pt-br');
		expect(detectPreferredXlideLanguage('pt')).toBe('pt-br');
		expect(detectPreferredXlideLanguage('zh-CN')).toBe('zh-cn');
		expect(detectPreferredXlideLanguage('zh-Hans')).toBe('zh-cn');
		expect(detectPreferredXlideLanguage('zh')).toBe('zh-cn');
		expect(detectPreferredXlideLanguage('zh-TW')).toBe('zh-tw');
		expect(detectPreferredXlideLanguage('zh-HK')).toBe('zh-tw');
		expect(detectPreferredXlideLanguage('zh-Hant')).toBe('zh-tw');
		expect(detectPreferredXlideLanguage('ko-KR')).toBe('ko');
		expect(detectPreferredXlideLanguage('it-IT')).toBe('it');
		expect(detectPreferredXlideLanguage('hi-IN')).toBe('hi');
		expect(detectPreferredXlideLanguage('ar-SA')).toBe('ar');
		expect(detectPreferredXlideLanguage('ar-EG')).toBe('arz');
		expect(detectPreferredXlideLanguage('arz-EG')).toBe('arz');
		expect(detectPreferredXlideLanguage('bn-BD')).toBe('bn');
		expect(detectPreferredXlideLanguage('id-ID')).toBe('id');
		expect(detectPreferredXlideLanguage('in-ID')).toBe('id');
		expect(detectPreferredXlideLanguage('ur-PK')).toBe('ur');
		expect(detectPreferredXlideLanguage('ru-RU')).toBe('ru');
		expect(detectPreferredXlideLanguage('he-IL')).toBe('he');
		expect(detectPreferredXlideLanguage('iw-IL')).toBe('he');
		expect(detectPreferredXlideLanguage('pcm-NG')).toBe('pcm');
		expect(detectPreferredXlideLanguage('mr-IN')).toBe('mr');
		expect(detectPreferredXlideLanguage('vi-VN')).toBe('vi');
		expect(detectPreferredXlideLanguage('te-IN')).toBe('te');
		expect(detectPreferredXlideLanguage('sw-KE')).toBe('sw');
		expect(detectPreferredXlideLanguage('ha-NG')).toBe('ha');
		expect(detectPreferredXlideLanguage('en-US')).toBe('en');
		expect(detectPreferredXlideLanguage('tlh-KL')).toBe('en');
		expect(detectPreferredXlideLanguage('')).toBe('en');
		expect(detectPreferredXlideLanguage(undefined)).toBe('en');

		// Unconfigured xlide.language uses detected vscode.env.language
		expect(resolveInitialPopupLanguage(undefined, 'ja-JP')).toBe('ja');
		expect(resolveInitialPopupLanguage(undefined, 'ar-EG')).toBe('arz');
		expect(resolveInitialPopupLanguage(undefined, 'he-IL')).toBe('he');
		expect(resolveInitialPopupLanguage(undefined, 'de-DE')).toBe('de');
		expect(resolveInitialPopupLanguage(undefined, 'zh-Hant')).toBe('zh-tw');
		expect(resolveInitialPopupLanguage(undefined, 'tlh-KL')).toBe('en');
		// Explicit user setting takes precedence over vscode.env.language
		expect(resolveInitialPopupLanguage('en', 'ja-JP')).toBe('en');
		expect(resolveInitialPopupLanguage('fr', 'en-US')).toBe('fr');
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
		const enHtml = renderLanguagePickerHtml('en', true, false);
		expect(enHtml).toContain('XLIDE is now actively developing localization support!');
		expect(enHtml).toContain(LOCALIZATION_README_URL);
		expect(enHtml).toContain('value="en" lang="en" selected');
		expect(enHtml).toContain('value="ja" lang="ja"');
		expect(enHtml).toContain('id="languageSelect" dir="ltr"');
		expect(enHtml).not.toContain('<option value="ar" lang="ar" dir="rtl"');
		expect(enHtml).toContain("Don&#39;t show this again");
		expect(enHtml).toContain('Non-English language has been fully AI generated.');
		expect(enHtml).toContain(LOCALIZATION_ISSUES_URL);
		expect(enHtml).toContain('applyCopy(select.value)');

		const jaHtml = renderLanguagePickerHtml('ja', true, false);
		expect(jaHtml).toContain('<html lang="ja" dir="ltr">');
		expect(jaHtml).toContain('value="ja" lang="ja" selected');
		expect(jaHtml).toContain(LOCALIZATION_POPUP_COPY.ja.disclaimerBefore);

		const arHtml = renderLanguagePickerHtml('ar', true, false);
		expect(arHtml).toContain('<html lang="ar" dir="rtl">');
		expect(arHtml).toContain('value="ar" lang="ar" selected');
		expect(arHtml).toContain(LOCALIZATION_POPUP_COPY.ar.disclaimerBefore);
	});

	it('localizes runtime extension UI surfaces via setUiMessages with per-key en fallback', () => {
		expect(uiT('ui.views.sidebar.sectionWelcome')).toBe('Welcome');
		setUiMessages({
			'ui.views.sidebar.sectionWelcome': 'ようこそ',
		});
		const model = buildXlideSidebarModel({});
		expect(model[0]?.label).toBe('ようこそ');
		// Unoverridden keys still fall back to canonical English
		expect(model[1]?.label).toBe('Agentic AI');
	});

	it('guardrail: every literal uiT(...) key in src/ exists in canonical UI messages and has no positional placeholders', () => {
		const canonical = getCanonicalUiMessages();
		expect(Object.keys(canonical).length).toBeGreaterThan(1300);

		const files = collectExtensionTsFiles(SRC_ROOT);
		const callRe = /\buiT\(\s*(['"])([^'"]+)\1/g;
		const missingInCatalog: Array<{ file: string; key: string }> = [];

		for (const file of files) {
			const content = fs.readFileSync(file, 'utf8');
			callRe.lastIndex = 0;
			let match: RegExpExecArray | null;
			while ((match = callRe.exec(content)) !== null) {
				const key = match[2];
				if (!(key in canonical)) {
					missingInCatalog.push({ file: path.relative(SRC_ROOT, file), key });
				}
			}
		}
		expect(missingInCatalog).toEqual([]);

		const positionalTemplates = Object.entries(canonical)
			.filter(([, value]) => /\{\d+\}/.test(value))
			.map(([key]) => key);
		expect(positionalTemplates).toEqual([]);

		// Zero orphaned UI keys: every canonical UI key must either be covered by a known dynamic/slice prefix
		// or referenced directly in non-catalog extension source files.
		const nonCatalogSrc = files
			.filter((file) => !/uiI18n.*Catalog\.ts$/.test(path.basename(file)))
			.map((file) => fs.readFileSync(file, 'utf8'))
			.join('\n');
		const dynamicUiPrefixes = [
			'ui.webviews.pqEditor.',
			'ui.webviews.formDesigner.',
			'ui.webviews.globalSettings.card.',
			'ui.webviews.globalSettings.option.',
			'ui.webviews.shapeEditor.preset.',
			'ui.webviews.shapeEditor.ui.',
			'ui.views.sidebar.agentStep',
		];
		const orphanedUiKeys = Object.keys(canonical).filter(
			(key) => !dynamicUiPrefixes.some((prefix) => key.startsWith(prefix)) && !nonCatalogSrc.includes(key),
		);
		expect(orphanedUiKeys, 'Orphaned canonical UI key(s) not referenced in src/:').toEqual([]);
	});

	it('guardrail: prevents accidental untranslated multi-word English copies in non-creole locale packs', () => {
		const localesDir = path.resolve(__dirname, '../../locales');
		const enAnalyzer = getCanonicalAnalyzerMessages();
		const enUi = getCanonicalUiMessages();
		const multiWordEnglishRe = /[A-Za-z]{3,}\s+[a-z]{2,}/;
		// Genuine cross-language cognates or technical expressions that coincide verbatim with English.
		const allowedVerbatimKeys = new Set([
			'vba.completion.keyword.debugPrintStatement', // e.g. German/Hausa "Debug.Print statement" / cognates
			'vba.phrase.declarationsMembers.paramArray',
		]);

		const localeFiles = fs.readdirSync(localesDir).filter((name) => name.endsWith('.json')).sort();
		const failures: string[] = [];
		for (const file of localeFiles) {
			const lang = file.replace(/^ui\./, '').replace(/\.json$/, '');
			// Nigerian Pidgin (pcm) is an English-lexifier creole with legitimate shared short phrases.
			if (lang === 'pcm') {
				continue;
			}
			const enMap = file.startsWith('ui.') ? enUi : enAnalyzer;
			const trMap = JSON.parse(fs.readFileSync(path.join(localesDir, file), 'utf8')) as Record<string, string>;
			const identical: string[] = [];
			for (const [key, enVal] of Object.entries(enMap)) {
				if (allowedVerbatimKeys.has(key)) {
					continue;
				}
				if (trMap[key] === enVal && multiWordEnglishRe.test(enVal)) {
					identical.push(`${key}=${JSON.stringify(enVal)}`);
				}
			}
			// Allow at most 2 incidental cognates per catalog (e.g., identical 2-word loanwords), catching any bulk paste of English.
			if (identical.length > 2) {
				failures.push(`${file} has ${identical.length} untranslated multi-word English entries: ${identical.slice(0, 5).join(', ')}`);
			}
		}
		expect(failures).toEqual([]);
	});

	it('validates every shipped locales/ui.*.json pack against the canonical UI catalog', () => {
		const localesDir = path.resolve(__dirname, '../../locales');
		const uiFiles = fs.readdirSync(localesDir)
			.filter((name) => name.startsWith('ui.') && name.endsWith('.json'))
			.sort();
		if (uiFiles.length === 0) {
			return;
		}
		const canonical = getCanonicalUiMessages();
		const canonicalKeys = Object.keys(canonical);
		const strayControlRe = /[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFD]/;

		for (const file of uiFiles) {
			const raw = fs.readFileSync(path.join(localesDir, file), 'utf8');
			expect(strayControlRe.test(raw), `${file} contains stray control or replacement characters`).toBe(false);
			const catalog = JSON.parse(raw) as Record<string, string>;
			expect(validateUiLocaleCatalog(catalog), `${file} validation issues`).toEqual([]);
			const missing = canonicalKeys.filter((k) => !(k in catalog));
			expect(missing, `${file} missing canonical UI keys`).toEqual([]);
		}
	});

	it('guardrail: preserves reserved VBA/M keywords, brands, file extensions, setting IDs, and UI button cross-references across all 46 locale catalogs', () => {
		const localesDir = path.resolve(__dirname, '../../locales');
		const allFiles = fs.readdirSync(localesDir).filter((name) => name.endsWith('.json')).sort();
		const enAnalyzer = getCanonicalAnalyzerMessages();
		const enUi = getCanonicalUiMessages();
		const stripPh = (s: string): string => s.replace(/\{[a-zA-Z0-9_]+\}/g, '');

		const invariantTokens = [
			'Option Explicit', 'Option Base', 'Option Compare', 'Option Private Module',
			'On Error Resume Next', 'On Error GoTo 0', 'On Error GoTo -1',
			'ParamArray', 'ByRef', 'ByVal', 'WithEvents', 'PtrSafe', 'AddressOf',
			'LongLong', 'LongPtr', 'LBound', 'UBound', 'ReDim', 'TypeOf', 'DoEvents',
			'Debug.Print', 'Debug.Assert', 'Err.Raise', 'Err.Clear', 'Err.Number', 'Err.Description',
			'VB_Name', 'VB_GlobalNameSpace', 'VB_Creatable', 'VB_PredeclaredId', 'VB_Exposed',
			'#If', '#ElseIf', '#Else', '#End If', '#Const', '#shared', '#sections', '#table',
			'@Folder', '@IgnoreModule', '@Ignore', '@TestModule', '@TestMethod',
			'XLIDE', 'Excel', 'PowerPoint', 'Power Query', 'VBA', 'VB6', 'VBE', 'VS Code', 'UserForm',
		];
		const invariantChecks = invariantTokens.map((tok) => {
			const escaped = tok.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
			const prefix = /^[A-Za-z0-9_]/.test(tok) ? '(?<![A-Za-z0-9_])' : '';
			const suffix = /[A-Za-z0-9_]$/.test(tok) ? '(?![A-Za-z0-9_])' : '';
			return { tok, re: new RegExp(prefix + escaped + suffix) };
		});
		const fileExtRe = /(?<![A-Za-z0-9])\.(bas|cls|frm|frx|vbp|xlsm|xlsb|xlsx|xls|xlam|docm|dotm|pptm|potm|accdb|mdb|pq|json)(?![A-Za-z0-9])/g;
		const settingIdRe = /\bxlide\.[A-Za-z0-9_.]+\b/g;

		interface KeyExpectations {
			key: string;
			backticks: string[];
			exts: string[];
			settingIds: string[];
			invariants: string[];
		}
		const buildExpectations = (enMap: Readonly<Record<string, string>>): KeyExpectations[] => {
			const list: KeyExpectations[] = [];
			for (const [key, enRaw] of Object.entries(enMap)) {
				const enWithoutFences = enRaw.replace(/```[\s\S]*?```/g, '');
				const backticks = [...enWithoutFences.matchAll(/`([^`\n]+)`/g)].map((m) => m[1]);
				const enNoPh = stripPh(enRaw);
				const exts = [...new Set(enNoPh.match(fileExtRe) ?? [])].map((e) => e.toLowerCase());
				const settingIds = [...new Set(enNoPh.match(settingIdRe) ?? [])];
				const invariants = invariantChecks.filter(({ re }) => re.test(enNoPh)).map(({ tok }) => tok);
				if (backticks.length > 0 || exts.length > 0 || settingIds.length > 0 || invariants.length > 0) {
					list.push({ key, backticks, exts, settingIds, invariants });
				}
			}
			return list;
		};
		const analyzerExpectations = buildExpectations(enAnalyzer);
		const uiExpectations = buildExpectations(enUi);

		for (const file of allFiles) {
			const isUi = file.startsWith('ui.');
			const expectations = isUi ? uiExpectations : analyzerExpectations;
			const trMap = JSON.parse(fs.readFileSync(path.join(localesDir, file), 'utf8')) as Record<string, string>;

			for (const exp of expectations) {
				const trRaw = trMap[exp.key];
				if (typeof trRaw !== 'string') {
					continue;
				}
				if (exp.backticks.length > 0) {
					const trWithoutFences = trRaw.replace(/```[\s\S]*?```/g, '');
					for (const bt of exp.backticks) {
						expect(trWithoutFences.includes(bt), `${file} [${exp.key}] missing backticked token "${bt}"`).toBe(true);
					}
				}
				if (exp.exts.length > 0 || exp.settingIds.length > 0 || exp.invariants.length > 0) {
					const trNoPh = stripPh(trRaw);
					if (exp.exts.length > 0) {
						const trLower = trNoPh.toLowerCase();
						for (const ext of exp.exts) {
							expect(trLower.includes(ext), `${file} [${exp.key}] missing extension ${ext}`).toBe(true);
						}
					}
					for (const sid of exp.settingIds) {
						expect(trNoPh.includes(sid), `${file} [${exp.key}] missing setting ID ${sid}`).toBe(true);
					}
					for (const tok of exp.invariants) {
						expect(trNoPh.includes(tok), `${file} [${exp.key}] missing technical token "${tok}"`).toBe(true);
					}
				}
			}

			if (isUi) {
				expect(
					trMap['ui.webviews.pqEditor.noQueriesEmpty']?.includes(trMap['ui.webviews.pqEditor.addQuery']),
					`${file} pqEditor.noQueriesEmpty must quote pqEditor.addQuery`,
				).toBe(true);
				expect(
					trMap['ui.webviews.pqEditor.clickQueryExcelHint']?.includes(trMap['ui.webviews.pqEditor.queryExcel']),
					`${file} pqEditor.clickQueryExcelHint must quote pqEditor.queryExcel`,
				).toBe(true);
			}
		}
	}, 30_000);

	it('propagates setMessages to AnalysisWorkerState and invalidates cached diagnostics', () => {
		const worker = new AnalysisWorkerState();
		const source = 'Sub Demo()\r\n    Dim s As String\r\n    s = ""\r\nEnd Sub\r\n';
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
		worker.handle({ kind: 'setMessages', messages: null });
	});
});
