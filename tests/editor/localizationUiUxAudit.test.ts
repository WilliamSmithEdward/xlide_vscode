import * as fs from 'node:fs';
import * as path from 'node:path';
import * as vm from 'node:vm';
import { afterEach, describe, expect, it, vi } from 'vitest';

vi.mock('vscode', async () => (await import('../helpers/vscodeMock')).vscodeMock());

import '../../src/uiI18nCatalog';
import { fakeConfig } from '../helpers/fakeConfig';
import { getCanonicalAnalyzerMessages, resetAnalyzerMessages, setAnalyzerMessages } from '../../src/analyzer';
import { getCanonicalUiMessages, resetUiMessages, setUiMessages, textDirectionForLanguage, uiT } from '../../src/uiI18n';
import {
	renderLanguagePickerHtml,
	XLIDE_LANGUAGE_OPTIONS,
	XLIDE_LANGUAGE_VALUES,
	type XlideLanguage,
} from '../../src/localizationCore';
import { buildXlideSidebarModel } from '../../src/xlideSidebarModel';
import { renderXlideSidebarHtml } from '../../src/xlideSidebar';
import {
	buildXlideGlobalSettingsModel,
	renderXlideGlobalSettingsHtml,
} from '../../src/globalSettingsWebview';
import { buildProjectAnalysisResultsModel } from '../../src/projectAnalysisResultsModel';
import { renderProjectAnalysisResultsHtml } from '../../src/projectAnalysisWebview';
import { renderVbaTestsHtml } from '../../src/vbaTestsWebview';
import { renderVbaTestResultsHtml } from '../../src/vbaTestResultsWebview';
import { type ModuleSyncPlan } from '../../src/moduleSyncPlan';
import { renderModuleSyncHtml } from '../../src/moduleSyncWebview';
import { renderModuleSearchHtml } from '../../src/moduleSearchPanel';
import { shapeEditorModel } from '../../src/shapeEditorModel';
import { renderShapeEditorHtml } from '../../src/shapeEditor';
import { renderPowerQueryEditorShellHtmlForTest } from '../../src/powerQuery/pqEditorWebview';
import { renderModuleDependencyGraphHtml } from '../../src/moduleDependencyGraphWebview';
import { buildModuleDependencyGraph, formatDependencyGraphMermaid } from '../../src/vbaCallGraph';
import { renderProjectHealthHtml } from '../../src/projectHealthWebview';
import { buildObjectBrowserModel } from '../../src/vbaObjectBrowserCore';
import { renderObjectBrowserHtml } from '../../src/vbaObjectBrowserWebview';
import { renderFormSceneHtml } from '../../src/vba/oforms/preview';
import { parseFrmHeader } from '../../src/vba/vb6/frmHeader';
import { sceneOfFrmHeader } from '../../src/vba/vb6/frmScene';

const REPO_ROOT = path.resolve(__dirname, '../..');
const LOCALES_DIR = path.join(REPO_ROOT, 'locales');

function loadLocalePair(lang: XlideLanguage): {
	analyzer: Record<string, string> | null;
	ui: Record<string, string> | null;
} {
	if (lang === 'en') {
		return { analyzer: null, ui: null };
	}
	const analyzer = JSON.parse(fs.readFileSync(path.join(LOCALES_DIR, `${lang}.json`), 'utf8')) as Record<string, string>;
	const ui = JSON.parse(fs.readFileSync(path.join(LOCALES_DIR, `ui.${lang}.json`), 'utf8')) as Record<string, string>;
	return { analyzer, ui };
}

function extractScriptBlocks(html: string): Array<{ isJson: boolean; body: string }> {
	const scripts: Array<{ isJson: boolean; body: string }> = [];
	const re = /<script\b([^>]*)>([\s\S]*?)<\/script>/gi;
	let match: RegExpExecArray | null;
	while ((match = re.exec(html)) !== null) {
		const isJson = /\btype\s*=\s*["']application\/json["']/i.test(match[1]);
		scripts.push({ isJson, body: match[2] });
	}
	return scripts;
}

function extractStyleBlocks(html: string): string[] {
	const styles: string[] = [];
	const re = /<style\b[^>]*>([\s\S]*?)<\/style>/gi;
	let match: RegExpExecArray | null;
	while ((match = re.exec(html)) !== null) {
		styles.push(match[1]);
	}
	return styles;
}

function stripScriptAndStyle(html: string): string {
	return html
		.replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, '')
		.replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, '');
}

afterEach(() => {
	resetUiMessages();
	resetAnalyzerMessages();
});

describe('multi-language UI/UX, HTML/JS syntax, CSS cleanliness, and VSIX bundling audit', () => {
	it('renders all 14 webview surfaces across all 24 languages with valid <html lang dir>, aligned dropdowns, valid <script> syntax, clean <style>, and zero double-escaping', () => {
		const sampleDepGraph = buildModuleDependencyGraph([
			{
				module: 'ModMain',
				source: [
					'Option Explicit',
					'Public Sub RunAll()',
					'    ModA.StepA',
					'    ModHub.Process',
					'End Sub',
				].join('\n'),
			},
			{
				module: 'ModA',
				source: [
					'Option Explicit',
					'Public Sub StepA()',
					'    ModB.StepB',
					'    ModHub.Process',
					'End Sub',
				].join('\n'),
			},
			{
				module: 'ModB',
				source: [
					'Option Explicit',
					'Public Sub StepB()',
					'    ModA.StepA',
					'    ModHub.Process',
					'End Sub',
				].join('\n'),
			},
			{
				module: 'ModHub',
				source: [
					'Option Explicit',
					'Public Sub Process()',
					'    ModUtil.LogMsg',
					'End Sub',
				].join('\n'),
			},
			{
				module: 'ModUtil',
				source: 'Option Explicit\nPublic Sub LogMsg()\nEnd Sub',
			},
			{
				module: 'ModIsolated',
				source: 'Option Explicit\nPublic Sub Unused()\nEnd Sub',
			},
		]);
		const sampleDepGraphData = {
			filePath: 'C:/work/Book.xlsm',
			projectName: 'Book.xlsm',
			graph: sampleDepGraph,
			mermaid: formatDependencyGraphMermaid(sampleDepGraph),
		};

		const sampleProjectHealthData = {
			filePath: 'C:/work/Book.xlsm',
			projectName: 'Book.xlsm',
			procedures: [
				{
					project: 'Book.xlsm',
					module: 'ModBilling',
					procedure: 'ProcessInvoices',
					line: 14,
					loc: 145,
					params: 6,
					complexity: 18,
					maxNesting: 5,
					rating: 'high' as const,
				},
				{
					project: 'Book.xlsm',
					module: 'ModBilling',
					procedure: 'ValidateRow',
					line: 170,
					loc: 65,
					params: 3,
					complexity: 9,
					maxNesting: 3,
					rating: 'warn' as const,
				},
				{
					project: 'Book.xlsm',
					module: 'ModUtils',
					procedure: 'TrimLabel',
					line: 5,
					loc: 8,
					params: 1,
					complexity: 1,
					maxNesting: 0,
					rating: 'ok' as const,
				},
			],
			missingOptionExplicit: [
				{
					project: 'Book.xlsm',
					module: 'ModLegacy',
					source: 'Public Sub RunLegacy()\nEnd Sub\n',
				},
			],
		};

		const sampleObjectBrowserModel = buildObjectBrowserModel({
			projectLabel: 'Book.xlsm',
			projectHost: 'excel',
			modules: [
				{
					name: 'ModBilling',
					kind: 'standard',
					source: [
						'Option Explicit',
						'Public Enum InvoiceStatus',
						'    StatusDraft = 0',
						'    StatusSent = 1',
						'End Enum',
						'Public Function CalcTotal(ByVal qty As Long) As Double',
						'    CalcTotal = qty * 1.5',
						'End Function',
					].join('\n'),
				},
			],
		});

		const sampleScene = sceneOfFrmHeader(parseFrmHeader([
			'VERSION 5.00',
			'Begin VB.Form OrderForm',
			'   Caption         =   "Customer Order"',
			'   ClientHeight    =   2400',
			'   ClientWidth     =   3600',
			'   Begin VB.CommandButton btnSubmit',
			'      Caption         =   "Submit"',
			'      Height          =   375',
			'      Left            =   120',
			'      TabIndex        =   0',
			'      Top             =   120',
			'      Width           =   1215',
			'   End',
			'End',
			'',
		].join('\r\n')), { formName: 'OrderForm' });

		for (const lang of XLIDE_LANGUAGE_VALUES) {
			const { analyzer, ui } = loadLocalePair(lang);
			setAnalyzerMessages(analyzer);
			setUiMessages(ui, lang);

			const sidebarModel = buildXlideSidebarModel({
				language: lang,
				projectChoices: [{ label: 'Book.xlsm', filePath: 'C:/work/Book.xlsm' }],
				activeProject: {
					label: 'Book.xlsm',
					filePath: 'C:/work/Book.xlsm',
					settingsPath: 'C:/work/Book.xlide_settings.json',
					selectionSource: 'sidebar',
					settingsState: 'missing',
				},
			});

			const globalSettingsModel = buildXlideGlobalSettingsModel(fakeConfig({ language: lang }));

			const analysisModel = buildProjectAnalysisResultsModel({
				filePath: 'C:/work/Book.xlsm',
				moduleCount: 1,
				errorCount: 1,
				warningCount: 0,
				summary: {
					byCategory: { semantic: 1 },
					byDiagnosticKind: { compile: 1 },
					vbeCompileEquivalentCount: 1,
					nonVbeCompileEquivalentCount: 0,
					suppressedCount: 0,
				},
				problems: [{
					moduleName: 'Module1',
					moduleType: 'standard',
					line: 4,
					column: 2,
					endColumn: 8,
					severity: 'error',
					code: 'undeclared-variable',
					ruleTitle: 'Undeclared variable',
					category: 'semantic',
					vbeCompileEquivalent: true,
					diagnosticKind: 'compile',
					message: 'Variable is not declared.',
				}],
				suppressedProblems: [],
			});

			const syncPlan: ModuleSyncPlan = {
				direction: 'export',
				projectPath: 'C:/work/Book.xlsm',
				folderPath: 'C:/work/src',
				exportMode: 'exportAll',
				folderLayout: 'flat',
				title: 'Export modules: Book.xlsm',
				warnings: [],
				items: [{
					id: 'Module1',
					moduleName: 'Module1',
					relativeFile: 'Module1.bas',
					moduleKindLabel: 'Standard Module',
					status: 'will-create',
					statusLabel: uiT('ui.webviews.moduleSyncPlan.status.willCreate'),
					detail: 'New module',
					defaultSelected: true,
					selectable: true,
					existsInProject: true,
					existsInRepo: false,
					unsupportedDirectCreation: false,
					leftSource: 'file',
					rightSource: 'repo',
					leftTitle: 'File: Module1',
					rightTitle: 'Repo: Module1.bas',
					leftCode: 'Option Explicit\n',
					rightCode: '',
					leftRawCode: 'Option Explicit\n',
					rightRawCode: '',
					diff: [{ leftNumber: 1, left: 'Option Explicit', right: '', kind: 'removed' }],
					diffWithHeaders: [{ leftNumber: 1, left: 'Option Explicit', right: '', kind: 'removed' }],
				}],
			};

			const shapeModel = shapeEditorModel(
				{ host: 'excel', fileName: 'Book.xlsm', surface: 'Sheet1' },
				[{ macro: 'Module1.RunNow', proc: 'RunNow', module: 'Module1' }],
			);

			const surfaces: ReadonlyArray<readonly [string, string]> = [
				['languagePicker', renderLanguagePickerHtml(lang, true, false)],
				['sidebar', renderXlideSidebarHtml(sidebarModel, { mcpEditMirror: true })],
				['globalSettings', renderXlideGlobalSettingsHtml(globalSettingsModel)],
				['projectAnalysis', renderProjectAnalysisResultsHtml(analysisModel, {
					visibleSeverities: ['error', 'warning', 'information'],
					visibleSeveritiesSource: 'default',
					untrackedRules: [],
					untrackedRulesSource: 'default',
					projectUntrackedRules: [],
					ruleSeverityOverrides: {},
					ruleSeverityOverridesSource: 'default',
				})],
				['vbaTests', renderVbaTestsHtml({
					filePath: 'C:/work/Book.xlsm',
					projectName: 'Book.xlsm',
					support: {
						state: 'installed',
						title: uiT('ui.webviews.vbaTests.support.installedTitle'),
						description: uiT('ui.webviews.vbaTests.support.installedDesc'),
						canInstall: false,
						canRun: true,
					},
					runtime: {
						state: 'installed',
						title: 'Excel COM Ready',
						description: 'Ready',
						canRun: true,
					},
					discovery: {
						totalTests: 1,
						taggedTests: 1,
						untaggedTests: 0,
						tags: [{ name: 'smoke', testCount: 1 }],
						tests: [{
							id: 'Tests.TestOne',
							qualifiedName: 'Tests.TestOne',
							moduleName: 'Tests',
							procedureName: 'TestOne',
							line: 3,
							tags: ['smoke'],
						}],
					},
				})],
				['vbaTestResults', renderVbaTestResultsHtml({
					filePath: 'C:/work/Book.xlsm',
					projectName: 'Book.xlsm',
					startedAt: '2026-01-01T00:00:00.000Z',
					durationMs: 42,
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
							id: 'Tests.TestOne',
							moduleName: 'Tests',
							procedureName: 'TestOne',
							qualifiedName: 'Tests.TestOne',
							line: 3,
							column: 1,
							annotationLine: 2,
							metadata: { tags: ['smoke'] },
						},
						status: 'timeout',
						durationMs: 5000,
						error: 'Timed out',
					}],
				})],
				['moduleSync', renderModuleSyncHtml(syncPlan)],
				['moduleSearch', renderModuleSearchHtml()],
				['shapeEditor', renderShapeEditorHtml(shapeModel)],
				['pqEditor', renderPowerQueryEditorShellHtmlForTest('C:/work/Book.xlsm')],
				['moduleDependencyGraph', renderModuleDependencyGraphHtml(sampleDepGraphData)],
				['projectHealth', renderProjectHealthHtml(sampleProjectHealthData)],
				['objectBrowser', renderObjectBrowserHtml(sampleObjectBrowserModel, { canRefresh: true })],
				['formDesigner', renderFormSceneHtml(sampleScene, { editable: true, formName: 'OrderForm' })],
			];

			const expectedDir = textDirectionForLanguage(lang);
			for (const [surfaceName, html] of surfaces) {
				const ctx = `[${lang}] ${surfaceName}`;
				expect(html, `${ctx} <html lang dir>`).toContain(`<html lang="${lang}" dir="${expectedDir}">`);

				const styles = extractStyleBlocks(html);
				for (const style of styles) {
					expect(style, `${ctx} leaked JS function into <style>`).not.toContain('function xlideAccentPaletteCss');
				}

				const markup = stripScriptAndStyle(html);
				expect(/&amp;(?:quot|apos|lt|gt|amp|#\d+|#x[0-9a-f]+);/i.test(markup), `${ctx} double-escaped HTML entity`).toBe(false);

				const scripts = extractScriptBlocks(html);
				expect(scripts.length, `${ctx} expected at least 1 <script>`).toBeGreaterThan(0);
				for (let i = 0; i < scripts.length; i++) {
					if (scripts[i].isJson) {
						expect(
							() => JSON.parse(scripts[i].body),
							`${ctx} script #${i} failed JSON parse`,
						).not.toThrow();
					} else {
						expect(
							() => new vm.Script(scripts[i].body, { filename: `${surfaceName}.${lang}.script${i}.js` }),
							`${ctx} script #${i} failed JS syntax parse`,
						).not.toThrow();
					}
				}
			}

			// Global Settings, Startup Picker, and Sidebar language dropdowns must never put dir="rtl" on individual options (keeps all 24 rows aligned).
			const gsHtml = surfaces.find(([name]) => name === 'globalSettings')![1];
			const pickerHtml = surfaces.find(([name]) => name === 'languagePicker')![1];
			const sbHtml = surfaces.find(([name]) => name === 'sidebar')![1];
			expect(gsHtml).not.toMatch(/<option\b[^>]*\bdir="rtl"/i);
			expect(pickerHtml).not.toMatch(/<option\b[^>]*\bdir="rtl"/i);
			expect(sbHtml).not.toMatch(/data-select-option[^>]*\bdir="rtl"/i);
			for (const opt of XLIDE_LANGUAGE_OPTIONS) {
				expect(gsHtml, `[${lang}] Global Settings missing native label ${opt.nativeLabel}`).toContain(opt.nativeLabel);
			}
			expect(gsHtml).not.toContain('>Pt Br<');
			expect(gsHtml).not.toContain('>Zh Cn<');

			// Sidebar agent instructions step backticks must stay balanced so inline <code> conversion is clean.
			for (let step = 1; step <= 6; step++) {
				const text = uiT(`ui.views.sidebar.agentStep${step}`);
				const tickCount = (text.match(/`/g) ?? []).length;
				expect(tickCount % 2, `[${lang}] unbalanced backticks in agentStep${step}: ${text}`).toBe(0);
			}
		}
	}, 30_000);

	it('keeps every locale JSON file packaged in the VSIX (.vscodeignore does not exclude locales/*.json)', () => {
		const vscodeignore = fs.readFileSync(path.join(REPO_ROOT, '.vscodeignore'), 'utf8')
			.split(/\r?\n/)
			.map((line) => line.trim())
			.filter((line) => line.length > 0 && !line.startsWith('#'));

		const excludesLocales = vscodeignore.some((pattern) => (
			pattern === 'locales' ||
			pattern === 'locales/' ||
			pattern === 'locales/**' ||
			pattern === 'locales/*.json' ||
			pattern === '**/*.json'
		));
		expect(excludesLocales).toBe(false);

		for (const lang of XLIDE_LANGUAGE_VALUES) {
			if (lang === 'en') {
				continue;
			}
			expect(fs.existsSync(path.join(LOCALES_DIR, `${lang}.json`)), `missing locales/${lang}.json`).toBe(true);
			expect(fs.existsSync(path.join(LOCALES_DIR, `ui.${lang}.json`)), `missing locales/ui.${lang}.json`).toBe(true);
		}
	});

	it('matches every static localizedReplacements needle against its target webview HTML template', () => {
		const pairs: ReadonlyArray<readonly [string, string]> = [
			['src/moduleSearchPanel.ts', 'assets/webview/moduleSearch.html'],
			['src/globalSettingsWebview.ts', 'assets/webview/globalSettings.html'],
			['src/moduleSyncWebview.ts', 'assets/webview/moduleSync.html'],
			['src/shapeEditor.ts', 'assets/webview/shapeEditor.html'],
			['src/vbaTestsWebview.ts', 'assets/webview/vbaTests.html'],
			['src/vbaTestResultsWebview.ts', 'assets/webview/vbaTestResults.html'],
			['src/powerQuery/pqEditorHtml.ts', 'assets/webview/pqEditor.html'],
			['src/projectAnalysisWebview.ts', 'assets/webview/projectAnalysis.html'],
		];
		const missed: string[] = [];
		for (const [tsRel, htmlRel] of pairs) {
			const ts = fs.readFileSync(path.join(REPO_ROOT, tsRel), 'utf8');
			const html = fs.readFileSync(path.join(REPO_ROOT, htmlRel), 'utf8');
			for (const match of ts.matchAll(/\[\s*'([^']+)'\s*,/g)) {
				const needle = match[1];
				if ((needle.includes('<') || needle.includes('>') || needle.includes('=')) && !needle.startsWith('<title>')) {
					if (!html.includes(needle)) {
						missed.push(`${tsRel} -> ${htmlRel}: ${needle}`);
					}
				}
			}
		}
		expect(missed).toEqual([]);
	});

	it('emits zero unlocalized visible English text or attributes across all rendered webviews under pseudolocale', () => {
		const buildPseudo = (canonical: Readonly<Record<string, string>>): Record<string, string> => {
			const out: Record<string, string> = {};
			const phRe = /\{[A-Za-z_][A-Za-z0-9_]*\}/g;
			for (const [k, tpl] of Object.entries(canonical)) {
				const phs = tpl.match(phRe) ?? [];
				out[k] = phs.length > 0 ? `⟪${k}⟫${phs.join('⟪|⟫')}⟪/${k}⟫` : `⟪${k}⟫`;
			}
			return out;
		};

		setAnalyzerMessages(buildPseudo(getCanonicalAnalyzerMessages()));
		setUiMessages(buildPseudo(getCanonicalUiMessages()), 'ja');

		const sampleDepGraph = buildModuleDependencyGraph([
			{ module: 'ModMain', source: 'Option Explicit\nPublic Sub RunAll()\n    ModA.StepA\nEnd Sub' },
			{ module: 'ModA', source: 'Option Explicit\nPublic Sub StepA()\nEnd Sub' },
		]);
		const sampleDepGraphData = {
			filePath: 'C:/work/Book.xlsm',
			projectName: 'Book.xlsm',
			graph: sampleDepGraph,
			mermaid: formatDependencyGraphMermaid(sampleDepGraph),
		};
		const sampleProjectHealthData = {
			filePath: 'C:/work/Book.xlsm',
			projectName: 'Book.xlsm',
			procedures: [{
				project: 'Book.xlsm', module: 'ModBilling', procedure: 'ProcessInvoices',
				line: 14, loc: 145, params: 6, complexity: 18, maxNesting: 5, rating: 'high' as const,
			}],
			missingOptionExplicit: [{ project: 'Book.xlsm', module: 'ModLegacy', source: 'Public Sub RunLegacy()\nEnd Sub\n' }],
		};
		const sampleObjectBrowserModel = buildObjectBrowserModel({
			projectLabel: 'Book.xlsm',
			projectHost: 'excel',
			modules: [{ name: 'ModBilling', kind: 'standard', source: 'Option Explicit\nPublic Sub CalcTotal()\nEnd Sub\n' }],
		});
		const sampleScene = sceneOfFrmHeader(parseFrmHeader([
			'VERSION 5.00',
			'Begin VB.Form OrderForm',
			'   Caption         =   "OrderFormCaption"',
			'   ClientHeight    =   2400',
			'   ClientWidth     =   3600',
			'End',
			'',
		].join('\r\n')), { formName: 'OrderForm' });

		const sidebarModel = buildXlideSidebarModel({
			language: 'ja',
			projectChoices: [{ label: 'Book.xlsm', filePath: 'C:/work/Book.xlsm' }],
			activeProject: {
				label: 'Book.xlsm',
				filePath: 'C:/work/Book.xlsm',
				settingsPath: 'C:/work/Book.xlide_settings.json',
				selectionSource: 'sidebar',
				settingsState: 'missing',
			},
		});
		const globalSettingsModel = buildXlideGlobalSettingsModel(fakeConfig({ language: 'ja' }));
		const analysisModel = buildProjectAnalysisResultsModel({
			filePath: 'C:/work/Book.xlsm',
			moduleCount: 1,
			errorCount: 1,
			warningCount: 0,
			summary: {
				byCategory: { semantic: 1 },
				byDiagnosticKind: { compile: 1 },
				vbeCompileEquivalentCount: 1,
				nonVbeCompileEquivalentCount: 0,
				suppressedCount: 0,
			},
			problems: [{
				moduleName: 'Module1', moduleType: 'standard', line: 4, column: 2, endColumn: 8,
				severity: 'error', code: 'undeclared-variable', ruleTitle: '⟪rule.title⟫',
				category: 'semantic', vbeCompileEquivalent: true, diagnosticKind: 'compile',
				message: '⟪diag.msg⟫',
			}],
			suppressedProblems: [],
		});
		const syncPlan: ModuleSyncPlan = {
			direction: 'export',
			projectPath: 'C:/work/Book.xlsm',
			folderPath: 'C:/work/src',
			exportMode: 'exportAll',
			folderLayout: 'flat',
			title: '⟪sync.title⟫',
			warnings: [],
			items: [{
				id: 'Module1', moduleName: 'Module1', relativeFile: 'Module1.bas',
				moduleKindLabel: '⟪kind⟫', status: 'will-create', statusLabel: '⟪status⟫',
				detail: '⟪detail⟫', defaultSelected: true, selectable: true,
				existsInProject: true, existsInRepo: false, unsupportedDirectCreation: false,
				leftSource: 'file', rightSource: 'repo', leftTitle: '⟪left⟫', rightTitle: '⟪right⟫',
				leftCode: 'Option Explicit\n', rightCode: '', leftRawCode: 'Option Explicit\n', rightRawCode: '',
				diff: [], diffWithHeaders: [],
			}],
		};
		const shapeModel = shapeEditorModel(
			{ host: 'excel', fileName: 'Book.xlsm', surface: 'Sheet1' },
			[{ macro: 'Module1.RunNow', proc: 'RunNow', module: 'Module1' }],
		);

		const surfaces: ReadonlyArray<readonly [string, string]> = [
			['sidebar', renderXlideSidebarHtml(sidebarModel, { mcpEditMirror: true })],
			['globalSettings', renderXlideGlobalSettingsHtml(globalSettingsModel)],
			['projectAnalysis', renderProjectAnalysisResultsHtml(analysisModel, {
				visibleSeverities: ['error', 'warning', 'information'],
				visibleSeveritiesSource: 'default',
				untrackedRules: [],
				untrackedRulesSource: 'default',
				projectUntrackedRules: [],
				ruleSeverityOverrides: {},
				ruleSeverityOverridesSource: 'default',
			})],
			['vbaTests', renderVbaTestsHtml({
				filePath: 'C:/work/Book.xlsm',
				projectName: 'Book.xlsm',
				support: { state: 'installed', title: '⟪sup.t⟫', description: '⟪sup.d⟫', actionLabel: '⟪sup.act⟫', canInstall: false, canRun: true },
				runtime: { state: 'installed', title: '⟪rt.t⟫', description: '⟪rt.d⟫', canRun: true },
				discovery: {
					totalTests: 1, taggedTests: 1, untaggedTests: 0,
					tags: [{ name: 'smoke', testCount: 1 }],
					tests: [{ id: 'Tests.TestOne', qualifiedName: 'Tests.TestOne', moduleName: 'Tests', procedureName: 'TestOne', line: 3, tags: ['smoke'] }],
				},
			})],
			['vbaTestResults', renderVbaTestResultsHtml({
				filePath: 'C:/work/Book.xlsm',
				projectName: 'Book.xlsm',
				startedAt: '2026-01-01T00:00:00.000Z',
				durationMs: 42,
				discovery: { filePath: 'C:/work/Book.xlsm', tests: [], unfilteredTestCount: 1, modulesScanned: 1, modulesIgnored: 0, contract: '⟪contract⟫' },
				results: [{
					test: { id: 'Tests.TestOne', moduleName: 'Tests', procedureName: 'TestOne', qualifiedName: 'Tests.TestOne', line: 3, column: 1, annotationLine: 2, metadata: { tags: ['smoke'] } },
					status: 'timeout', durationMs: 5000, error: '⟪err⟫',
				}],
			})],
			['moduleSync', renderModuleSyncHtml(syncPlan)],
			['moduleSearch', renderModuleSearchHtml()],
			['shapeEditor', renderShapeEditorHtml(shapeModel)],
			['pqEditor', renderPowerQueryEditorShellHtmlForTest('C:/work/Book.xlsm')],
			['moduleDependencyGraph', renderModuleDependencyGraphHtml(sampleDepGraphData)],
			['projectHealth', renderProjectHealthHtml(sampleProjectHealthData)],
			['objectBrowser', renderObjectBrowserHtml(sampleObjectBrowserModel, { canRefresh: true })],
			['formDesigner', renderFormSceneHtml(sampleScene, { editable: true, formName: 'OrderForm' })],
		];

		const nativeLanguageWords = new Set<string>();
		for (const opt of XLIDE_LANGUAGE_OPTIONS) {
			for (const w of opt.nativeLabel.split(/[^A-Za-z]+/).filter(Boolean)) {
				nativeLanguageWords.add(w.toLowerCase());
			}
		}

		const allowedWords = new Set([
			...nativeLanguageWords,
			'xlide', 'vba', 'vbe', 'vb6', 'excel', 'word', 'access', 'powerpoint', 'outlook',
			'office', 'scripting', 'vbscript', 'windows', 'vs', 'code', 'json', 'csv', 'xml',
			'sql', 'odbc', 'oledb', 'pq', 'ok', 'fx', 'mod', 'ole',
			'loc', 'id', 'utf', 'bom', 'crlf', 'lf', 'rtl', 'ltr', 'mermaid', 'markdown', 'com',
			'book', 'xlsm', 'work', 'src', 'bas', 'module1', 'modmain', 'moda', 'modbilling',
			'modlegacy', 'sheet1', 'orderform', 'orderformcaption', 'tests', 'testone', 'smoke',
			'runnow', 'calctotal', 'processinvoices', 'runlegacy', 'trueup', 'option', 'explicit',
			'public', 'sub', 'end', 'let', 'in', 'amp', 'lt', 'gt', 'quot', 'nbsp', 'apos',
			'px', 'pt', 'ms', 'kb', 'mb', 'twips', 'rgba', 'rgb', 'hsl', 'svg', 'html', 'css',
			'xlide_settings', 'settings', 'ui',
			// VB6/MSForms control class names in the Form Designer toolbox
			'label', 'frame', 'image', 'timer', 'line', 'shape', 'data',
		]);

		const leaks: string[] = [];
		const checkChunk = (surface: string, kind: string, raw: string): void => {
			const clean = raw
				.replace(/⟪[^⟪⟫]*⟫/g, ' ')
				.replace(/&(?:#\d+|#x[0-9a-f]+|[a-z]+);/gi, ' ')
				.replace(/https?:\/\/\S+/g, ' ')
				.replace(/\bxlide\.[A-Za-z0-9_.]+\b/g, ' ')
				.replace(/\b[a-z][a-z0-9]*(?:-[a-z0-9]+)+\b/g, ' ')
				.replace(/\b[A-Za-z_][A-Za-z0-9_]*\d[A-Za-z0-9_]*\b/g, ' ')
				.replace(/[\d.,:;_+\-*/=<>!?()[\]{}'"`~@#$%^&|\\]/g, ' ');
			const bad = clean
				.split(/\s+/)
				.filter((w) => /^[A-Za-z]{2,}$/.test(w) && !allowedWords.has(w.toLowerCase()) && !/[a-z][A-Z]/.test(w));
			if (bad.length > 0) {
				leaks.push(`[${surface}:${kind}] [${bad.join(', ')}] in ${JSON.stringify(raw.replace(/\s+/g, ' ').trim().slice(0, 120))}`);
			}
		};

		for (const [name, html] of surfaces) {
			// Strip <script>, <style>, comments, and the intentionally English LLM agent-instructions textarea.
			const markup = stripScriptAndStyle(html)
				.replace(/<!--[\s\S]*?-->/g, '')
				.replace(/<textarea\b[^>]*id="agent-instructions-text"[^>]*>[\s\S]*?<\/textarea>/gi, '');
			for (const m of markup.matchAll(/>([^<>]+)</g)) {
				checkChunk(name, 'text', m[1]);
			}
			for (const m of markup.matchAll(/\b(title|placeholder|aria-label|alt)="([^"]*)"/gi)) {
				checkChunk(name, `attr:${m[1]}`, m[2]);
			}
		}

		expect(leaks, 'Unlocalized English text/attributes in rendered webviews under pseudolocale:').toEqual([]);
	}, 30_000);
});
