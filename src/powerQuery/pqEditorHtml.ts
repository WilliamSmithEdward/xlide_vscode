// HTML shell renderer for the Power Query Editor webview, backed by external
// templates in assets/webview/pqEditor.html and assets/webview/pqEditor.js.

import * as path from 'path';
import { escapeAttr, escapeHtml, scriptJson } from '../webview/html';
import { renderStarfallWebviewHtml } from '../webview/templates';
import { getUiMessageSlice, uiT } from '../uiI18n';
import '../uiI18nWebviewsCatalog';
import '../uiI18nPolishBatch3Catalog';

export function renderPowerQueryEditorShellHtmlForTest(projectPath: string): string {
	const title = uiT('ui.webviews.pqEditor.htmlTitle', { fileName: path.basename(projectPath) });
	const i18nJson = scriptJson(getUiMessageSlice('ui.webviews.pqEditor.'));

	const localizedReplacements: ReadonlyArray<readonly [string, string]> = [
		['aria-label="Power Query actions"', `aria-label="${escapeAttr(uiT('ui.webviews.pqEditor.ribbonAria'))}"`],
		['>+ Query</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.addQuery'))}</button>`],
		['>+ Database</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.addDatabase'))}</button>`],
		['>+ Parameter</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.addParameter'))}</button>`],
		['>+ Group</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.addGroup'))}</button>`],
		['>Filter</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.stepFilter'))}</button>`],
		['>Add Column</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.stepAddColumn'))}</button>`],
		['>Choose Cols</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.stepChooseCols'))}</button>`],
		['>Remove Cols</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.stepRemoveCols'))}</button>`],
		['>Sort</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.stepSort'))}</button>`],
		['>Group By</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.stepGroupBy'))}</button>`],
		['>Change Type</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.stepChangeType'))}</button>`],
		['>+ Custom Step</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.stepCustom'))}</button>`],
		['>Query Excel</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.queryExcel'))}</button>`],
		['>Open M Code (IntelliSense)</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.openMCode'))}</button>`],
		['>Save</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.save'))}</button>`],
		['>Refresh</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.refresh'))}</button>`],
		['aria-label="Dismiss error"', `aria-label="${escapeAttr(uiT('ui.webviews.pqEditor.dismissErrorAria'))}"`],
		['aria-label="Step M expression"', `aria-label="${escapeAttr(uiT('ui.webviews.pqEditor.fxInputAria'))}"`],
		[
			'placeholder="Select an Applied Step to edit its M expression (Enter to apply, Shift+Enter for newline, Esc to revert)..."',
			`placeholder="${escapeAttr(uiT('ui.webviews.pqEditor.fxPlaceholder'))}"`,
		],
		['title="Expand or collapse multi-line formula bar"', `title="${escapeAttr(uiT('ui.webviews.pqEditor.expandFxTitle'))}"`],
		['aria-label="Toggle multi-line formula bar"', `aria-label="${escapeAttr(uiT('ui.webviews.pqEditor.expandFxAria'))}"`],
		['>Apply Step</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.applyStep'))}</button>`],
		['aria-label="Resize formula bar"', `aria-label="${escapeAttr(uiT('ui.webviews.pqEditor.sashFxAria'))}"`],
		[
			'title="Drag to resize formula bar (double-click to reset)"',
			`title="${escapeAttr(uiT('ui.webviews.pqEditor.sashFxTitle'))}"`,
		],
		['<span>Queries</span>', `<span>${escapeHtml(uiT('ui.webviews.pqEditor.queriesHeading'))}</span>`],
		[
			'aria-label="Filter queries" placeholder="Filter queries..."',
			`aria-label="${escapeAttr(uiT('ui.webviews.pqEditor.filterQueriesAria'))}" placeholder="${escapeAttr(uiT('ui.webviews.pqEditor.filterQueriesPlaceholder'))}"`,
		],
		['aria-label="Workbook Power Queries"', `aria-label="${escapeAttr(uiT('ui.webviews.pqEditor.queriesListAria'))}"`],
		['aria-label="Resize Queries sidebar"', `aria-label="${escapeAttr(uiT('ui.webviews.pqEditor.sashLeftAria'))}"`],
		[
			'title="Drag to resize Queries sidebar (double-click to reset)"',
			`title="${escapeAttr(uiT('ui.webviews.pqEditor.sashLeftTitle'))}"`,
		],
		['aria-label="Query views"', `aria-label="${escapeAttr(uiT('ui.webviews.pqEditor.tabsAria'))}"`],
		['>Data Preview</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.tabDataPreview'))}</button>`],
		['>Dependencies</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.tabDependencies'))}</button>`],
		['>M Formula</button>', `>${escapeHtml(uiT('ui.webviews.pqEditor.tabMFormula'))}</button>`],
		['aria-label="Resize Query Settings panel"', `aria-label="${escapeAttr(uiT('ui.webviews.pqEditor.sashRightAria'))}"`],
		[
			'title="Drag to resize Query Settings panel (double-click to reset)"',
			`title="${escapeAttr(uiT('ui.webviews.pqEditor.sashRightTitle'))}"`,
		],
		['<span>Query Settings</span>', `<span>${escapeHtml(uiT('ui.webviews.pqEditor.querySettingsHeading'))}</span>`],
		['>Loading Power Queries...</span>', `>${escapeHtml(uiT('ui.webviews.pqEditor.loadingStatus'))}</span>`],
	];

	return renderStarfallWebviewHtml({
		htmlAssetPath: 'assets/webview/pqEditor.html',
		title,
		jsAssetPath: 'assets/webview/pqEditor.js',
		slots: { i18nJson },
		localizedReplacements,
	});
}
