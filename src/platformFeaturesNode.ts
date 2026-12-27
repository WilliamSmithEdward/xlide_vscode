// The desktop platform: everything XLIDE can do when there is a shell, a
// local Office install, a git binary and a worker thread.
//
// The browser build never reaches this module - webBuild.js aliases it to
// platformFeaturesWeb.ts - which is what keeps child_process, worker_threads
// and the test host out of the web bundle.

import type * as vscode from 'vscode';
import { AnalysisWorkerClient } from './analysisWorkerClient';
import { registerAgentTools } from './agentTools';
import { registerOfficeAppCommands } from './commands/officeAppCommands';
import { registerModuleSyncCommands } from './commands/moduleSyncCommands';
import { registerLinkedExportSync } from './linkedExportSync';
import { registerSupportBundleCommands } from './commands/supportBundleCommands';
import { registerVbaTestCommands } from './commands/vbaTestCommands';
import type { CommandDeps } from './commands/shared';
import { GitChangeMarks, watchRepositoriesForMarks } from './gitChangeMarks';
import { gitModuleCompareDeps, registerGitCompareCommands } from './gitModuleCompare';
import { registerVbaGitBlameCommands } from './vbaGitBlame';
import { mirrorMcpEdits } from './mcpEditMirror';
import type { ProjectEngine } from './projectEngine';
import type { ProjectExplorer } from './projectExplorer';
import { registerFormPreview } from './vbaFormPreview';
import { registerVb6FormDesigner } from './vb6FormDesigner';
import { cleanupStaleVbaTestHostTempDirsAsync } from './vbaTestTempFiles';
import { disposeActiveVbaTestHostSessions } from './vbaTestHostSession';
import type { VbaSymbolIndex } from './vbaSymbolIndex';
import type { XlideFileSystemProvider } from './xlideFileSystem';
import type { XlidePowerQueryFileSystemProvider } from './powerQuery/pqFileSystem';
import type { ChangeMarks, PlatformFeatures, TempDirCleanup } from './platformFeatures';

export const platformFeatures: PlatformFeatures = {
	name: 'desktop',

	createChangeMarks(bridge: ProjectEngine, log: (line: string) => void): ChangeMarks {
		return new GitChangeMarks(gitModuleCompareDeps(bridge), log);
	},

	watchRepositories(marks: ChangeMarks): vscode.Disposable[] {
		return watchRepositoriesForMarks(marks as GitChangeMarks);
	},

	createAnalysisWorker(scriptPath: string, log: (line: string) => void) {
		return new AnalysisWorkerClient(scriptPath, log);
	},

	registerDesigners(context: vscode.ExtensionContext, bridge: ProjectEngine): void {
		registerFormPreview(context, bridge);
		registerVb6FormDesigner(context, bridge);
	},

	registerAgentTools(
		context: vscode.ExtensionContext,
		bridge: ProjectEngine,
		explorer: ProjectExplorer,
		fsProvider: XlideFileSystemProvider,
		vbaIndex: VbaSymbolIndex,
		log?: (line: string) => void,
		pqFsProvider?: XlidePowerQueryFileSystemProvider,
	): vscode.Disposable[] {
		return registerAgentTools(context, bridge, explorer, fsProvider, vbaIndex, undefined, log, pqFsProvider);
	},

	mirrorMcpEdits(
		context: vscode.ExtensionContext,
		bridge: ProjectEngine,
		explorer: ProjectExplorer,
		log: (line: string) => void,
	): vscode.Disposable[] {
		return [mirrorMcpEdits({
			bridge,
			treeListsProject: (filePath) => explorer.listsProject(filePath),
			log,
			version: String(context.extension.packageJSON.version),
		})];
	},

	registerPlatformCommands(deps: CommandDeps): vscode.Disposable[] {
		return [
			...registerOfficeAppCommands(deps),
			...registerModuleSyncCommands(deps),
			...registerLinkedExportSync(deps),
			...registerSupportBundleCommands(deps),
			...registerVbaTestCommands(deps),
			...registerGitCompareCommands(deps.bridge),
			...registerVbaGitBlameCommands(deps.bridge),
		];
	},

	async cleanupStaleTempDirs(): Promise<TempDirCleanup | undefined> {
		return cleanupStaleVbaTestHostTempDirsAsync();
	},

	disposeActiveSessions(): void {
		disposeActiveVbaTestHostSessions();
	},
};
