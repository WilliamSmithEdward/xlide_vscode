import * as fs from 'node:fs';
import * as path from 'node:path';
import { describe, expect, it, vi } from 'vitest';

vi.mock('vscode', () => ({
	workspace: {
		workspaceFolders: [
			{ uri: { fsPath: '\\\\FileServer\\Shared\\Repo', path: '//FileServer/Shared/Repo' } },
		],
	},
}));

import { isInWorkspaceFolder } from '../../src/util/workspaceUris';

const REPO = path.resolve(__dirname, '..', '..');

describe('Round 11 bug, perf, and UIUX regressions', () => {
	it('treats Windows UNC workspace paths case-insensitively in isInWorkspaceFolder', () => {
		expect(isInWorkspaceFolder('\\\\fileserver\\shared\\repo\\Book.xlsm')).toBe(true);
		expect(isInWorkspaceFolder('\\\\FILESERVER\\SHARED\\REPO\\sub\\Data.xlsx')).toBe(true);
		expect(isInWorkspaceFolder('\\\\other\\shared\\repo\\Book.xlsm')).toBe(false);
	});

	it('hardens Form Designer, Project Analysis, Module Sync, and VBA Tests webviews', () => {
		const formDesignerJs = fs.readFileSync(path.join(REPO, 'assets', 'webview', 'formDesigner.js'), 'utf8');
		expect(formDesignerJs).toContain('e.target instanceof HTMLInputElement');
		expect(formDesignerJs).toContain('e.target.blur();');

		const formDesignerHostSrc = fs.readFileSync(path.join(REPO, 'src', 'webview', 'formDesignerHost.ts'), 'utf8');
		expect(formDesignerHostSrc).toContain('renderWebviewErrorPageHtml');

		const vbaFormSrc = fs.readFileSync(path.join(REPO, 'src', 'vbaFormPreview.ts'), 'utf8');
		expect(vbaFormSrc).toContain("type: 'markupError'");
		expect(vbaFormSrc).not.toContain('style="font-family:sans-serif;padding:16px"');

		const vb6FormSrc = fs.readFileSync(path.join(REPO, 'src', 'vb6FormDesigner.ts'), 'utf8');
		expect(vb6FormSrc).not.toContain('style="font-family:sans-serif;padding:16px"');

		const analysisWebviewSrc = fs.readFileSync(path.join(REPO, 'src', 'projectAnalysisWebview.ts'), 'utf8');
		expect(analysisWebviewSrc).toContain('moduleLocationOfDocument(document)');

		const analysisJs = fs.readFileSync(path.join(REPO, 'assets', 'webview', 'projectAnalysis.js'), 'utf8');
		expect(analysisJs).toContain('createDocumentFragment()');
		expect(analysisJs).toContain('new Intl.Collator()');
		expect(analysisJs).toContain('No findings match the current filters.');

		const moduleSyncJs = fs.readFileSync(path.join(REPO, 'assets', 'webview', 'moduleSync.js'), 'utf8');
		expect(moduleSyncJs).toContain('const hadPendingSettings = settingsSaveTimer !== undefined;');

		const vbaTestsSrc = fs.readFileSync(path.join(REPO, 'src', 'vbaTestsWebview.ts'), 'utf8');
		expect(vbaTestsSrc).not.toContain("style-src 'unsafe-inline'");
	});

	it('wires Outline toggle checkmarks, PQ resolveProjectPath, and xlide_listProjects .xlsx discovery', () => {
		const pkg = JSON.parse(fs.readFileSync(path.join(REPO, 'package.json'), 'utf8'));
		const cmds = pkg.contributes.commands as Array<{ command: string; toggled?: string }>;
		expect(cmds.find((c) => c.command === 'xlide.outline.toggleFollowCursor')?.toggled).toBe('xlide.outlineFollowCursor');
		expect(cmds.find((c) => c.command === 'xlide.outline.toggleAutoExpandCollapse')?.toggled).toBe('xlide.outlineAutoExpandCollapse');

		const sharedSrc = fs.readFileSync(path.join(REPO, 'src', 'commands', 'shared.ts'), 'utf8');
		expect(sharedSrc).toContain('XLIDE_PQ_SCHEME');
		expect(sharedSrc).toContain('decodePowerQueryUri');

		const agentToolsReadSrc = fs.readFileSync(path.join(REPO, 'src', 'agentToolsRead.ts'), 'utf8');
		expect(agentToolsReadSrc).toContain('findPowerQueryXlsxFiles()');
		const agentToolsPqSrc = fs.readFileSync(path.join(REPO, 'src', 'agentToolsPowerQuery.ts'), 'utf8');
		expect(agentToolsPqSrc).toContain("typeof formula !== 'string'");
		expect(agentToolsPqSrc).toContain('presentAgentModuleWrite(filePath, pqAgentReviewKey(queryName)');
		const agentDiffSrc = fs.readFileSync(path.join(REPO, 'src', 'xlideAgentDiff.ts'), 'utf8');
		expect(agentDiffSrc).toContain('preserveFocus: true');
	});
});
