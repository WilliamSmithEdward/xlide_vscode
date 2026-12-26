import * as vscode from 'vscode';
import { ProjectEngine } from './projectEngine';
import { ProjectExplorer } from './projectExplorer';
import { XlideFileSystemProvider } from './xlideFileSystem';
import { VbaSymbolIndex } from './vbaSymbolIndex';
import type { VbaProjectIndexService } from './vbaProjectIndexService';
import { type CommandDeps } from './commands/shared';
import { registerAnalysisCommands } from './commands/analysisCommands';
import { registerMiscCommands } from './commands/miscCommands';
import { registerProjectCrudCommands } from './commands/projectCrudCommands';
import { registerRefactorCommands } from './commands/refactorCommands';
import { registerFormatCommands } from './commands/formatCommands';
import { registerProductivityCommands } from './commands/productivityCommands';
import { registerShapeCommands } from './commands/shapeCommands';
import { platformFeatures } from './platformFeatures';
import { registerXlideCommand } from './xlideCommandRegistration';
import { ModuleSearchPanel } from './moduleSearchPanel';
import type { XlideNode } from './projectExplorer';

/**
 * Composition root for the XLIDE command palette/explorer commands.
 * Each domain registers its own commands against the shared CommandDeps;
 * see src/commands/ for the per-domain modules.
 *
 * The groups that need a shell, a local Office install, a git binary or a
 * real filesystem come from platformFeatures, so the browser build never
 * imports them (see src/platformFeatures.ts).
 */
export function registerCommands(
    context: vscode.ExtensionContext,
    bridge: ProjectEngine,
    explorer: ProjectExplorer,
    fsProvider: XlideFileSystemProvider,
    out: vscode.OutputChannel,
    vbaIndex: VbaSymbolIndex,
    projectIndexService?: VbaProjectIndexService,
): vscode.Disposable[] {
    const deps: CommandDeps = { context, bridge, explorer, fsProvider, out, vbaIndex, projectIndexService };
    let search: ModuleSearchPanel | undefined;

    return [
        registerXlideCommand('xlide.findInTree', (node?: XlideNode) => {
            search?.dispose();
            search = new ModuleSearchPanel(deps, node ?? explorer.selectedNode);
        }),
        new vscode.Disposable(() => search?.dispose()),
        ...registerMiscCommands(deps),
        ...registerProjectCrudCommands(deps),
        ...registerAnalysisCommands(deps),
        ...registerRefactorCommands(deps),
        ...registerProductivityCommands(deps),
        ...registerFormatCommands(deps),
        ...registerShapeCommands(deps),
        ...platformFeatures.registerPlatformCommands(deps),
    ];
}
