// Canonical English (`en`) UI message catalog for Slice 3:
// Commands, Notifications, QuickPicks, InputBoxes, Dialogs, Status Bars, and Code Actions.
//
// Pure TypeScript with zero `vscode` and zero Node-builtin dependencies so it
// can be imported safely from both desktop and web-bundled modules.

import { registerCanonicalUiMessages } from './uiI18n';

const CANONICAL_UI_COMMANDS_MESSAGES: Readonly<Record<string, string>> = {
    // 1. vbaCodeActions.ts
    'ui.commands.codeAction.analyzeCurrentModule': 'XLIDE: Analyze Current Module',
    'ui.commands.codeAction.analyzeCurrentModuleCommandTitle': 'Analyze Current Module',
    'ui.commands.codeAction.exportCurrentModule': 'XLIDE: Export/Sync Current Module',
    'ui.commands.codeAction.exportCurrentModuleCommandTitle': 'Export/Sync Current Module',
    'ui.commands.codeAction.addScriptingReference': 'Add a reference to Microsoft Scripting Runtime',
    'ui.commands.codeAction.addLibraryReference': 'Add a reference to the {library} object library',
    'ui.commands.codeAction.addProjectReferenceCommandTitle': 'Add project reference',
    'ui.commands.codeAction.implementInterface': 'Implement Interface',
    'ui.commands.codeAction.introduceParameter': 'Introduce Parameter',
    'ui.commands.codeAction.moveToModule': 'Move to Module',
    'ui.commands.codeAction.generateDocComment': 'Generate Procedure Doc Comment',
    'ui.commands.codeAction.wrapInErrorHandler': 'Wrap Procedure in Error Handler',
    'ui.commands.codeAction.wrapInExcelStateGuard': 'Wrap Procedure in Application State Guard',
    'ui.commands.codeAction.generateClassProperties': 'Generate Property Get/Let/Set from Class Fields',
    'ui.commands.codeAction.alignAsClauses': "Align 'As' Clauses",
    'ui.commands.codeAction.surroundWithRegion': 'Surround Selection with Region',

    // 2. officeWriteCoordinator.ts
    'ui.commands.coordinator.unsavedChangesInApp':
        'XLIDE: "{name}" has unsaved changes in {appName}, so XLIDE did not close it. Save or discard those changes in {appName}, close the file, and save again.',

    // 3. projectPasswordPrompt.ts
    'ui.commands.password.title': 'Unlock VBA project',
    'ui.commands.password.prompt':
        'Enter the VBA project password for {name}. Access lasts for this XLIDE session.',
    'ui.commands.password.promptRetry':
        'Incorrect password. Enter the VBA project password for {name}. Access lasts for this XLIDE session.',

    // 4. xlideFileSystem.ts
    'ui.commands.fs.signatureDropped':
        'XLIDE: "{name}" had a VBA digital signature that was invalidated by this edit. Re-sign the project externally to restore trust.',
    'ui.commands.fs.retryButton': 'Retry',
    'ui.commands.fs.revealFileButton': 'Reveal File',
    'ui.commands.fs.cannotOpenKnownHolder':
        'XLIDE: Cannot open "{name}" - it is open in {holder}. Close the file and try again.',
    'ui.commands.fs.cannotOpenUnknownHolder':
        'XLIDE: Cannot open "{name}" - it appears to be open in {holder}. Close the file and try again.',
    'ui.commands.fs.cannotSaveKnownHolder':
        'XLIDE: Cannot save "{name}" - it is open in {holder}. Close the file and try again.',
    'ui.commands.fs.cannotSaveUnknownHolder':
        'XLIDE: Cannot save "{name}" - it appears to be open in {holder}. Close the file and try again.',
    'ui.commands.fs.createDirectoryNotSupported': 'XLIDE: createDirectory not supported',
    'ui.commands.fs.deleteNotSupported': 'XLIDE: delete not supported via file system',
    'ui.commands.fs.renameNotSupported': 'XLIDE: rename not supported via file system',
    'ui.commands.fs.lockedOnOpen': 'XLIDE: "{name}" is open in {holder}. Close it and click Retry.',
    'ui.commands.fs.lockedOnSave': 'XLIDE: "{name}" is open in {holder}. Close it and save again.',
    'ui.commands.fs.saveErrorPrefix': 'XLIDE: {message}',

    // 5. xlideDirtyModuleBackups.ts
    'ui.commands.dirtyBackup.defaultModuleLabel': 'module',
    'ui.commands.dirtyBackup.saveNowButton': 'Save Now',
    'ui.commands.dirtyBackup.revertButton': 'Revert',
    'ui.commands.dirtyBackup.restoredPrompt':
        'XLIDE restored unsaved edits for "{label}". Save to write them to the project, or revert the file to discard them.',

    // 6. xlideAgentDiff.ts
    'ui.commands.agentDiff.diffTitle': '{displayName}: before agent edit ↔ current',
    'ui.commands.agentDiff.pqRevertUnavailable': 'Power Query revert is unavailable.',
    'ui.commands.agentDiff.pqDeleteUnavailable': 'Power Query delete is unavailable.',
    'ui.commands.agentDiff.changedAfterWriteWarning':
        'XLIDE: "{targetName}" changed again after the agent\'s write, so reverting would discard the newer edit too. Use Review Agent Change to compare, then edit manually.',
    'ui.commands.agentDiff.revertFailedError': 'XLIDE: Could not revert "{targetName}": {error}',

    // 7. agentTools.ts & 8. agentMcpProvider.ts
    'ui.commands.agent.aFile': 'a file',
    'ui.commands.agent.readOutsideWorkspaceTitle': 'Read a File Outside the Workspace',
    'ui.commands.agent.readOutsideWorkspaceMessage':
        'Let the agent read {shown}?\n\nIt is not in any folder of this workspace.',
    'ui.commands.agent.revertAllButton': 'Revert All',
    'ui.commands.agent.revertAllTitleOne': 'Revert 1 agent change?',
    'ui.commands.agent.revertAllTitleMany': 'Revert {count} agent changes?',
    'ui.commands.agent.revertAllDetail':
        'Each module goes back to what it held before the agent wrote it, and a module the agent created is removed. A module changed again since the agent wrote it is left as it is.',
    'ui.commands.agent.writeModuleInvocation': 'Writing VBA module "{moduleName}"',
    'ui.commands.agent.writeModuleTitle': 'Write VBA Module',
    'ui.commands.agent.writeModuleMessage':
        'Write changes to **{moduleName}** in `{filePath}`?\n\nThis will overwrite the module source and save the project.',
    'ui.commands.agent.editModuleInvocation': 'Editing VBA module "{moduleName}"',
    'ui.commands.agent.editModuleTitle': 'Edit VBA Module',
    'ui.commands.agent.editModuleMessageOne':
        'Apply 1 edit to **{moduleName}** in `{filePath}`?\n\nThis changes the named lines of the module and saves the project.',
    'ui.commands.agent.editModuleMessageMany':
        'Apply {count} edits to **{moduleName}** in `{filePath}`?\n\nThis changes the named lines of the module and saves the project.',
    'ui.commands.agent.renameModuleInvocation': 'Renaming module "{moduleName}" to "{newName}"',
    'ui.commands.agent.renameModuleTitle': 'Rename VBA Module',
    'ui.commands.agent.renameModuleMessage': 'Rename module **{moduleName}** to **{newName}** in `{filePath}`?',
    'ui.commands.agent.deleteModuleInvocation': 'Deleting module "{moduleName}"',
    'ui.commands.agent.deleteModuleTitle': 'Delete VBA Module',
    'ui.commands.agent.deleteModuleMessage':
        'Permanently delete module **{moduleName}** from `{filePath}`?\n\nThis cannot be undone.',
    'ui.commands.agent.allTestsScope': 'all tests',
    'ui.commands.agent.runTestsInvocation': 'Running XLIDE VBA tests for "{filePath}"',
    'ui.commands.agent.runTestsTitle': 'Run XLIDE VBA Tests',
    'ui.commands.agent.runTestsMessage':
        'Run **{scope}** in `{filePath}` through the XLIDE owned read-only {app} test host?',
    'ui.commands.agent.runTestsMessageFailFast':
        'Run **{scope}** in `{filePath}` through the XLIDE owned read-only {app} test host?\n\nFail-fast is enabled.',
    'ui.commands.agent.createProjectInvocation': 'Creating project "{filePath}"',
    'ui.commands.agent.createProjectTitle': 'Create New Macro-Enabled File',
    'ui.commands.agent.createProjectMessage': 'Create a new macro-enabled {app} file at `{filePath}`?',
    'ui.commands.agent.writeCellsInvocation': 'Writing cells to "{sheet}" in "{filePath}"',
    'ui.commands.agent.writeCellsTitle': 'Write Excel Cells',
    'ui.commands.agent.writeCellsMessage': 'Write data to sheet **{sheet}** starting at `{startCell}` in `{filePath}`?',
    'ui.commands.agent.addReferenceInvocation': 'Adding a {library} reference to "{filePath}"',
    'ui.commands.agent.addReferenceTitle': 'Add Project Reference',
    'ui.commands.agent.addReferenceMessage':
        'Add a reference to the **{library}** object library to `{filePath}`?',
    'ui.commands.agent.removeReferenceInvocation': 'Removing the {library} reference from "{filePath}"',
    'ui.commands.agent.removeReferenceTitle': 'Remove Project Reference',
    'ui.commands.agent.removeReferenceMessage':
        'Remove the reference to **{library}** from `{filePath}`? Code that names it early bound will stop compiling.',
    'ui.commands.agent.shapeAddTitle': 'Add shape',
    'ui.commands.agent.shapeDeleteTitle': 'Delete shape',
    'ui.commands.agent.shapeChangeTitle': 'Change shape',
    'ui.commands.agent.shapeDefaultType': 'shape',
    'ui.commands.agent.shapeAtRange': 'at `{range}`',
    'ui.commands.agent.shapeAtCoords': 'at {left}, {top}',
    'ui.commands.agent.shapeNamedPart': ' named **{name}**',
    'ui.commands.agent.shapeAddTarget': 'a {type}{namedPart}{atPart}',
    'ui.commands.agent.shapeMacroLink': ', running `{macro}` on a click',
    'ui.commands.agent.shapeNoMacroLink': ', with no macro',
    'ui.commands.agent.shapeLookHidden': 'hidden',
    'ui.commands.agent.shapeLookShown': 'shown',
    'ui.commands.agent.shapeLookRestyled': 'restyled',
    'ui.commands.agent.shapeLookRotated': 'turned to {rotation} degrees',
    'ui.commands.agent.shapeLookMovedFront': 'moved to the front',
    'ui.commands.agent.shapeLookMovedBack': 'moved to the back',
    'ui.commands.agent.shapeLookMovedOther': 'moved {zOrder}',
    'ui.commands.agent.shapeOnSurfacePart': ' on **{surface}**',
    'ui.commands.agent.editShapeInvocation': '{actionTitle} in "{filePath}"',
    'ui.commands.agent.editShapeOnSurfaceInvocation': '{actionTitle} on "{surface}" in "{filePath}"',
    'ui.commands.agent.editShapeAddMessage': 'Add {details} in `{filePath}`?',
    'ui.commands.agent.editShapeUpdateMessage': 'Change {details} in `{filePath}`?',
    'ui.commands.agent.editShapeDeleteMessage': 'Delete {details} in `{filePath}`?',
    'ui.commands.agent.exportModulesInvocation': 'Exporting VBA modules for "{filePath}"',
    'ui.commands.agent.exportModulesTitle': 'Export VBA Modules',
    'ui.commands.agent.exportModulesLayoutPart': ', layout **{folderLayout}**',
    'ui.commands.agent.exportModulesToFolderPart': ' to folder `{exportFolder}`',
    'ui.commands.agent.exportModulesConfiguredFolderPart': ' using configured folder',
    'ui.commands.agent.exportModulesMessage':
        'Export all modules for `{filePath}` using mode **{exportMode}**{layoutPart}{folderPart}?\n\nThis writes files and updates <project>.xlide_settings.json.',
    'ui.commands.agent.importModulesInvocation': 'Importing VBA modules into "{filePath}"',
    'ui.commands.agent.importModulesTitle': 'Import VBA Modules',
    'ui.commands.agent.importModulesBaseDetail':
        'This writes modules into the file and updates <project>.xlide_settings.json.',
    'ui.commands.agent.importModulesPlanSummary':
        'From `{folderPath}` ({importMode}): {updateCount} to update, {createCount} to create, {deleteCount} to delete, {skippedCount} skipped.',
    'ui.commands.agent.importModulesMessage': 'Import modules into `{filePath}`?\n\n{detail}',
    'ui.commands.agent.configureExportModeInvocation': 'Configuring export mode for "{filePath}"',
    'ui.commands.agent.configureExportModeTitle': 'Configure Export Mode',
    'ui.commands.agent.configureExportModeMessage':
        'Set export mode for {filePathSpan} to {exportModeSpan}?\n\nThis updates <project>.xlide_settings.json beside the project.',
    'ui.commands.agent.writeQueryInvocation': 'Writing Power Query "{queryName}"',
    'ui.commands.agent.writeQueryTitle': 'Write Power Query',
    'ui.commands.agent.writeQueryMessage':
        'Write Power Query **{queryName}** in `{filePath}`?\n\nThis updates the workbook DataMashup and saves the file.',
    'ui.commands.agent.renameQueryInvocation': 'Renaming Power Query "{queryName}" to "{newName}"',
    'ui.commands.agent.renameQueryTitle': 'Rename Power Query',
    'ui.commands.agent.renameQueryMessage': 'Rename Power Query **{queryName}** to **{newName}** in `{filePath}`?',
    'ui.commands.agent.deleteQueryInvocation': 'Deleting Power Query "{queryName}"',
    'ui.commands.agent.deleteQueryTitle': 'Delete Power Query',
    'ui.commands.agent.deleteQueryMessage': 'Delete Power Query **{queryName}** from `{filePath}`?',
    'ui.commands.mcp.serverLabel': 'XLIDE VBA Tools',
    'ui.commands.mcp.allowButton': 'Allow',
    'ui.commands.mcp.readOutsideWorkspacePrompt':
        'Let the agent read "{shown}"? It is not in any folder of this workspace.',

    // 9. vbaNavigationProviders.ts
    'ui.commands.rename.notProjectModule': 'XLIDE cannot rename here: this is not a project VBA module.',
    'ui.commands.rename.noSymbolAtCursor': 'No symbol at cursor.',
    'ui.commands.rename.cannotRenameBangKey': 'Cannot rename a bang (!) dictionary key.',
    'ui.commands.rename.notRenameableMember':
        'Cannot rename \'{word}\': it is not a renameable member in this project.',
    'ui.commands.rename.isModuleName':
        '\'{name}\' is a module name here, and a module\'s name belongs to the component rather than to the text of any module. Use Rename Module in the XLIDE Explorer: it renames the component and updates every reference, including Implements and Interface_Member prefixes.',
    'ui.commands.rename.notRenameableSymbol': '\'{name}\' is not a renameable VBA symbol in this project.',
    'ui.commands.rename.ambiguousMoreSuffix': ', and {extraCount} more',
    'ui.commands.rename.ambiguousRefsOne':
        'Renamed \'{oldName}\' to \'{newName}\', but left 1 unqualified reference alone because another module exports the same name and nothing proves which was meant: {where}{more}. Qualify those calls, or check them by hand.',
    'ui.commands.rename.ambiguousRefsMany':
        'Renamed \'{oldName}\' to \'{newName}\', but left {count} unqualified references alone because another module exports the same name and nothing proves which was meant: {where}{more}. Qualify those calls, or check them by hand.',
    'ui.commands.rename.undoRenameButton': 'Undo Rename',
    'ui.commands.rename.renamedAcrossModules': 'Renamed \'{oldName}\' to \'{newName}\' across {touched} modules.',

    // 10. gitModuleCompare.ts
    'ui.commands.git.kindModified': 'modified',
    'ui.commands.git.kindAdded': 'added',
    'ui.commands.git.kindRemoved': 'removed',
    'ui.commands.git.noCommits': 'XLIDE: git has no commits for "{name}".',
    'ui.commands.git.readingModuleHistoryProgress':
        'XLIDE: Reading {moduleName} out of {count} commits of {name}',
    'ui.commands.git.readHistoryFailed': 'XLIDE: Could not read the history of "{moduleName}": {error}',
    'ui.commands.git.unchangedInLastCommit': 'XLIDE: "{moduleName}" did not change in the last 1 commit of {name}.',
    'ui.commands.git.unchangedInLastCommits':
        'XLIDE: "{moduleName}" did not change in the last {count} commits of {name}.',
    'ui.commands.git.commitDidNotChangeModule': 'XLIDE: commit {commit} did not change "{moduleName}".',
    'ui.commands.git.historyPickerTitleOne':
        '{moduleName}: 1 commit changed it, of the last {totalCommits} that touched {name}',
    'ui.commands.git.historyPickerTitleMany':
        '{moduleName}: {changedCount} commits changed it, of the last {totalCommits} that touched {name}',
    'ui.commands.git.historyPickerPlaceholder': 'Pick a commit to see what it changed in the module',
    'ui.commands.git.beforeInitialCommitLabel': 'before',
    'ui.commands.git.historyDiffAddedTitle': '{moduleName}: added in {rightLabel}',
    'ui.commands.git.historyDiffRemovedTitle': '{moduleName}: removed in {rightLabel}',
    'ui.commands.git.historyDiffModifiedTitle': '{moduleName}: {leftLabel} ↔ {rightLabel}',
    'ui.commands.git.readAtRevisionFailed': 'XLIDE: Could not read "{name}" at {revision}: {error}',
    'ui.commands.git.notInHeadNothingToRestore':
        'XLIDE: "{name}" is not in HEAD, so there is nothing to restore from.',
    'ui.commands.git.moduleNotInHead':
        'XLIDE: "{moduleName}" is not in HEAD. It was added since the last commit; delete it from the tree if you want the committed state.',
    'ui.commands.git.readProjectFailed': 'XLIDE: Could not read "{name}": {error}',
    'ui.commands.git.alreadyMatchesHeadStatus': 'XLIDE: {moduleName} already matches HEAD',
    'ui.commands.git.restoreButton': 'Restore',
    'ui.commands.git.restoreConfirmTitle': 'Restore "{moduleName}" from HEAD?',
    'ui.commands.git.restoreConfirmDetail':
        'The module\'s current text is replaced by the version in the last commit. Undo in the editor brings it back.',
    'ui.commands.git.restoreEditRefused': 'XLIDE: Could not restore "{moduleName}": the editor refused the edit.',
    'ui.commands.git.restoredDirtyStatus':
        'XLIDE: Restored {moduleName} from HEAD in the editor; save to write it into {name}',
    'ui.commands.git.restoredSaveFailed': 'XLIDE: Restored "{moduleName}" in the editor, but it could not be saved.',
    'ui.commands.git.restoredStatus': 'XLIDE: Restored {moduleName} from HEAD',
    'ui.commands.git.notFormMarkup':
        'XLIDE: Git module compare and restore apply to VBA code modules, not form markup views.',
    'ui.commands.git.selectModulePrompt':
        'XLIDE: Select a module in the XLIDE tree, or open one, to compare it with git.',
    'ui.commands.git.selectProjectPrompt':
        'XLIDE: Select a file in the XLIDE tree, or open one of its modules, to compare it with git.',
    'ui.commands.git.notInRepo': 'XLIDE: "{name}" is not inside a git repository.',
    'ui.commands.git.notTracked':
        'XLIDE: "{name}" is not tracked by git yet, so there is no committed version to compare with.',
    'ui.commands.git.gitUnavailable': 'XLIDE: {message}. Install git, or set "git.path" in your settings.',
    'ui.commands.git.gitFailed': 'XLIDE: git failed for "{name}": {error}',
    'ui.commands.git.pickCommitTitle': 'Compare {name} with a commit',
    'ui.commands.git.pickCommitPlaceholder': 'The commit to compare the current module with',
    'ui.commands.git.notInRevisionNothingToCompare':
        'XLIDE: "{name}" is not in {revision}, so there is nothing to compare with.',
    'ui.commands.git.compareFailed': 'XLIDE: Could not compare "{name}" with {revision}: {error}',
    'ui.commands.git.noChangesSinceStatus': 'XLIDE: No VBA changes in {name} since {revision}',
    'ui.commands.git.projectChangesPickerTitleOne': '{name}: 1 module differs from {revision}',
    'ui.commands.git.projectChangesPickerTitleMany': '{name}: {count} modules differ from {revision}',
    'ui.commands.git.projectChangesPickerPlaceholder': 'Pick a module to see its diff',
    'ui.commands.git.diffModifiedTitle': '{moduleName}: {label} ↔ current',
    'ui.commands.git.diffRemovedTitle': '{moduleName}: {label} ↔ removed',
    'ui.commands.git.diffAddedTitle': '{moduleName}: not in {label} ↔ current',

    // 11. linkedExportSync.ts
    'ui.commands.linkedSync.statusBarAmbiguousText': '$(warning) XLIDE: Multiple projects share this folder',
    'ui.commands.linkedSync.statusBarAmbiguousTooltip':
        'This export folder is configured by multiple projects: {projects}.',
    'ui.commands.linkedSync.statusBarAutoImportOnText': '$(sync) XLIDE: Auto-Import On ({projectName})',
    'ui.commands.linkedSync.statusBarAutoImportOnTooltip':
        'Saving this file automatically imports "{moduleName}" into {projectPath}. Click to pause auto-import on save.',
    'ui.commands.linkedSync.statusBarAutoImportOffText': '$(sync-ignored) XLIDE: Auto-Import Off ({projectName})',
    'ui.commands.linkedSync.statusBarAutoImportOffTooltip':
        'Linked to {projectPath} (IntelliSense active). Click to enable automatic import on save, or run "XLIDE: Import Current File into Office Project".',
    'ui.commands.linkedSync.createdModuleStatus': 'XLIDE: Created {moduleName} into {projectName}',
    'ui.commands.linkedSync.importedModuleStatus': 'XLIDE: Imported {moduleName} into {projectName}',
    'ui.commands.linkedSync.unsupportedReason': 'unsupported',
    'ui.commands.linkedSync.skippedModuleStatus': 'XLIDE: Skipped {moduleName} ({reason})',
    'ui.commands.linkedSync.alreadyUpToDateStatus': 'XLIDE: {moduleName} is already up to date in {projectName}',
    'ui.commands.linkedSync.overwriteOfficeFileButton': 'Overwrite Office File',
    'ui.commands.linkedSync.openImportPreviewButton': 'Open Import Preview',
    'ui.commands.linkedSync.externalDriftPrompt':
        'XLIDE: "{moduleName}" in {projectName} was modified outside this file since your last sync. Auto-import paused for this save.',
    'ui.commands.linkedSync.autoImportFailed': 'XLIDE: Auto-import failed for {moduleName}: {error}',
    'ui.commands.linkedSync.openExportedFileToToggle':
        'XLIDE: Open an exported .bas, .cls, or .frm file inside a project export folder to toggle auto-import on save.',
    'ui.commands.linkedSync.ambiguousFolderForToggle':
        'XLIDE: Multiple projects share this export folder ({projects}). Configure distinct export folders to use auto-import on save.',
    'ui.commands.linkedSync.notInExportFolder':
        'XLIDE: This file is not inside a configured XLIDE export folder. Export your Office project to a folder first.',
    'ui.commands.linkedSync.autoImportEnabledStatus': 'XLIDE: Auto-import on save enabled for {projectName}',
    'ui.commands.linkedSync.autoImportDisabledStatus': 'XLIDE: Auto-import on save disabled for {projectName}',
    'ui.commands.linkedSync.toggleErrorPrefix': 'Failed to toggle auto-import on save',
    'ui.commands.linkedSync.openExportedFileToImport':
        'XLIDE: Open an exported .bas, .cls, or .frm file to import it into its Office project.',
    'ui.commands.linkedSync.saveBeforeImport': 'XLIDE: Save the current file before importing it.',
    'ui.commands.linkedSync.ambiguousFolderForImport':
        'XLIDE: Multiple projects share this export folder ({projects}). Use "Import Modules from Folder" on the target project instead.',
    'ui.commands.linkedSync.excludedByIgnore': 'XLIDE: This file or its project is excluded by .xlideignore.',
    'ui.commands.linkedSync.rootFolderLabel': '(root)',
    'ui.commands.linkedSync.noFolderAnnotationLabel': '(none)',
    'ui.commands.linkedSync.folderMismatchPrompt':
        'XLIDE: "{relativeName}" is in disk subfolder "{diskFolder}", which differs from its \'@Folder\' annotation ("{annotatedFolder}"). Adjust \'@Folder\' on import?',
    'ui.commands.linkedSync.importCurrentFileErrorPrefix': 'Failed to import current file',

    // 12. commands/analysisCommands.ts
    'ui.commands.analysis.moduleChangedWarning':
        'XLIDE: The module changed since it was analyzed, so this action could land on the wrong location. Re-run analysis, then try again.',
    'ui.commands.analysis.thisFindingFallback': 'this analysis finding',
    'ui.commands.analysis.scope.block': 'block',
    'ui.commands.analysis.scope.member': 'member',
    'ui.commands.analysis.scope.module': 'module',
    'ui.commands.analysis.ignoreScopeInvalid': 'Ignore {scope} is not valid for \'{finding}\'.',
    'ui.commands.analysis.ignoreEditRejected': 'VS Code rejected the analysis ignore edit.',
    'ui.commands.analysis.addedIgnoreDirectiveStatus':
        'XLIDE: Added {scope} analysis ignore directive for \'{code}\'.',
    'ui.commands.analysis.progress.readingModules': 'Reading VBA modules...',
    'ui.commands.analysis.progress.buildingContext': 'Building project context...',
    'ui.commands.analysis.progress.upToDate': 'Analysis up to date (no changes since the last run).',
    'ui.commands.analysis.progress.remaining': '; remaining: {names}',
    'ui.commands.analysis.progress.analyzedModule': 'Analyzed {name} ({completed}/{total}){remaining}',
    'ui.commands.analysis.progress.analyzingModulesOne': 'Analyzing 1 module...',
    'ui.commands.analysis.progress.analyzingModulesMany': 'Analyzing {count} modules...',
    'ui.commands.analysis.progress.analyzingModule': 'Analyzing {name} ({current}/{total})...',
    'ui.commands.analysis.progress.preparingResults': 'Preparing results...',
    'ui.commands.analysis.chatUnavailableCopiedPrompt':
        'XLIDE: Could not open VS Code Chat. The Copilot prompt was copied to the clipboard.',
    'ui.commands.analysis.openModuleToAnalyzeCurrent':
        'XLIDE: Open a VBA module from a macro-enabled file to analyze the current module.',
    'ui.commands.analysis.modulePassedStatus': 'XLIDE: "{moduleName}" passed analysis (no unsuppressed problems).',
    'ui.commands.analysis.moduleProblemsStatus':
        'XLIDE: "{moduleName}" has {errorCount} error(s) and {warningCount} warning(s).',
    'ui.commands.analysis.noFileToValidate': 'XLIDE: No file selected to validate.',
    'ui.commands.analysis.validatingProgress': 'XLIDE: Validating "{name}"...',
    'ui.commands.analysis.validationPassedStatus': 'XLIDE: "{name}" passed validation (no issues).',
    'ui.commands.analysis.validationIssuesWarning':
        'XLIDE: "{name}" has {count} validation issue(s). See XLIDE Output for details.',
    'ui.commands.analysis.noFileForReferenceMap': 'XLIDE: No file selected to export a reference map.',
    'ui.commands.analysis.exportReferenceMapPickerTitle': 'Export Project Reference Map',
    'ui.commands.analysis.exportReferenceMapPickerPlaceholder': 'Choose an export format for the reference map',
    'ui.commands.analysis.referenceMapFormatMarkdown': 'Markdown',
    'ui.commands.analysis.referenceMapFormatMarkdownDesc': 'Module summary and cross-module reference tables (.md)',
    'ui.commands.analysis.referenceMapFormatMermaid': 'Mermaid',
    'ui.commands.analysis.referenceMapFormatMermaidDesc': 'Mermaid graph LR dependency diagram',
    'ui.commands.analysis.referenceMapFormatJson': 'JSON',
    'ui.commands.analysis.referenceMapFormatJsonDesc': 'Structured module and edge data (.json)',
    'ui.commands.analysis.referenceMapFormatCsv': 'CSV',
    'ui.commands.analysis.referenceMapFormatCsvDesc': 'Comma-separated edge list (from,to,symbols)',
    'ui.commands.analysis.exportedReferenceMapStatus':
        'XLIDE: Exported {format} reference map for "{name}" ({edgeCount} reference(s)).',
    'ui.commands.analysis.exportReferenceMapErrorPrefix': 'Failed to export reference map',
    'ui.commands.analysis.validationErrorPrefix': 'Validation failed',
    'ui.commands.analysis.analyzeCurrentModuleErrorPrefix': 'Failed to analyze current module',
    'ui.commands.analysis.noFileToAnalyze': 'XLIDE: No file selected to analyze.',
    'ui.commands.analysis.analyzingProgress': 'XLIDE: Analyzing "{name}"...',
    'ui.commands.analysis.projectPassedStatus':
        'XLIDE: "{name}" passed analysis (no problems across {moduleCount} module(s)).',
    'ui.commands.analysis.projectProblemsStatus':
        'XLIDE: "{name}" has {errorCount} error(s) and {warningCount} warning(s).',
    'ui.commands.analysis.analysisFailedError': 'XLIDE: Analysis failed: {error}',

    // 13. commands/formatCommands.ts
    'ui.commands.format.selectFilePrompt':
        'XLIDE: Select a file in the XLIDE tree, or open one of its modules, to format its modules.',
    'ui.commands.format.checkingProgress': 'XLIDE: Checking {count} modules in {name}',
    'ui.commands.format.allAlreadyFormattedStatus': 'XLIDE: All {count} modules in {name} are already formatted',
    'ui.commands.format.formatButton': 'Format',
    'ui.commands.format.confirmTitle': 'Format {plannedCount} of {totalCount} modules in {name}?',
    'ui.commands.format.confirmDetail':
        'Each module is re-indented, its keywords are cased, and its spacing is normalized. A module with unsaved edits is formatted in its editor and left for you to save.',
    'ui.commands.format.formattingProgress': 'XLIDE: Formatting {count} modules in {name}',
    'ui.commands.format.formattedSummaryBase': 'XLIDE: Formatted {formatted} of {totalCount} modules in {name}',
    'ui.commands.format.leftUnsavedPart': '{leftUnsaved} left unsaved',
    'ui.commands.format.failedPart': '{failed} failed, see the XLIDE output',
    'ui.commands.format.errorPrefix': 'Format All Modules failed',

    // 14. commands/miscCommands.ts
    'ui.commands.misc.smokeNoProject': 'XLIDE Smoke: No project found in the workspace.',
    'ui.commands.misc.smokePickProjectTitle': 'XLIDE Smoke Test: pick a project',
    'ui.commands.misc.smokeProgress': 'XLIDE: Running smoke test...',
    'ui.commands.misc.smokeNoModules': 'XLIDE Smoke: project has no VBA modules.',
    'ui.commands.misc.smokeOk':
        'XLIDE Smoke: OK - {moduleCount} modules, read "{targetName}" ({charCount} chars). See XLIDE Output for details.',
    'ui.commands.misc.smokeFailed': 'XLIDE Smoke FAILED: {error}',

    // 15. commands/moduleSyncCommands.ts
    'ui.commands.moduleSync.selectImportFolderLabel': 'Select folder to import from',
    'ui.commands.moduleSync.selectExportFolderLabel': 'Select export folder',
    'ui.commands.moduleSync.adjustFolderButton': 'Adjust @Folder',
    'ui.commands.moduleSync.keepAsIsButton': 'Keep As-Is',
    'ui.commands.moduleSync.folderMismatchExtra': ' (+{extraCount} more)',
    'ui.commands.moduleSync.folderMismatchOne':
        'XLIDE: 1 module file has a disk subfolder that differs from its \'@Folder\' annotation ({sample}{extra}). Adjust \'@Folder\' annotations on import to match disk folders?',
    'ui.commands.moduleSync.folderMismatchMany':
        'XLIDE: {count} module files have a disk subfolder that differs from its \'@Folder\' annotation ({sample}{extra}). Adjust \'@Folder\' annotations on import to match disk folders?',
    'ui.commands.moduleSync.openLocalModuleToExport':
        'XLIDE: Open a local VBA module to export the current module.',
    'ui.commands.moduleSync.saveBeforeExport': 'XLIDE: Save the current module before exporting it.',
    'ui.commands.moduleSync.exportCurrentStatus': 'XLIDE: {summary} [mode={exportMode}]',
    'ui.commands.moduleSync.exportResultMessage': 'XLIDE: {summary}',
    'ui.commands.moduleSync.importFailedWarning':
        'XLIDE: {summary}. Copy redacted diagnostics if you need to troubleshoot.',
    'ui.commands.moduleSync.importSuccessStatus': 'XLIDE: {summary} into {name}',
    'ui.commands.moduleSync.exportErrorPrefix': 'Failed to export modules',
    'ui.commands.moduleSync.exportCurrentErrorPrefix': 'Failed to export current module',
    'ui.commands.moduleSync.importErrorPrefix': 'Import failed',

    // 16. commands/officeAppCommands.ts
    'ui.commands.officeApp.couldNotOpenInApp': 'XLIDE: Could not open {name} in {app}.',
    'ui.commands.officeApp.couldNotOpenProject': 'XLIDE: Could not open the project: {error}',
    'ui.commands.officeApp.couldNotOpenInAppWithDetail': 'XLIDE: Could not open {name} in {app}: {error}',
    'ui.commands.officeApp.failedToOpenProject': 'Failed to open project: {error}',
    'ui.commands.officeApp.alreadyOpenUnsaved':
        'XLIDE: {name} is already open for editing in {app} with unsaved changes, so XLIDE left it as it is. XLIDE cannot save to the file while it is open for editing: save or close it in {app} first.',
    'ui.commands.officeApp.alreadyOpenCouldNotReopen':
        'XLIDE: {name} is already open for editing in {app}, and XLIDE could not reopen it read-only. XLIDE cannot save to the file until it is closed there.',
    'ui.commands.officeApp.anotherAppWindow': 'another {app} window',
    'ui.commands.officeApp.lockedElsewhere':
        'XLIDE: {name} is open read-only, but {holder} still has it open for editing, so XLIDE cannot save to it. Close that copy to let XLIDE save.',
    'ui.commands.officeApp.noReadOnlyOpen':
        'XLIDE: {app} has no read-only open, so {name} opened for editing. XLIDE cannot save to it while it is open.',
    'ui.commands.officeApp.macroHostWarning': 'XLIDE: {message}',
    'ui.commands.officeApp.appBusyCannotRunMacro':
        'XLIDE: {appName} is busy, so the macro could not run. A dialog may be open in {appName} (for example a MsgBox from a previous run); close it, then press F5 again.',
    'ui.commands.officeApp.failedToRunMacro': 'XLIDE: Failed to run macro: {error}',
    'ui.commands.officeApp.openModuleToRunMacro': 'XLIDE: Open a VBA module to run a macro.',
    'ui.commands.officeApp.defaultAppName': 'the application',
    'ui.commands.officeApp.cursorNotInSubOrFunction': 'XLIDE: Cursor is not inside a Sub or Function.',
    'ui.commands.officeApp.requiredParamOne':
        'XLIDE: "{name}" has required parameter ({params}) and cannot be run with F5, which passes no arguments. Make it Optional, or call it from a parameterless Sub.',
    'ui.commands.officeApp.requiredParamMany':
        'XLIDE: "{name}" has required parameters ({params}) and cannot be run with F5, which passes no arguments. Make them Optional, or call it from a parameterless Sub.',
    'ui.commands.officeApp.openedRunFromDialog':
        'XLIDE: Opened {name}. Run "{moduleName}.{procedureName}" from the application\'s macro dialog.',

    // 17. commands/projectCrudCommands.ts
    'ui.commands.crud.moduleAlreadyExists': 'A module named "{name}" already exists in this project.',
    'ui.commands.crud.newUserFormPrompt': 'New UserForm name',
    'ui.commands.crud.newAccessFormPrompt': 'New form name',
    'ui.commands.crud.newAccessReportPrompt': 'New report name',
    'ui.commands.crud.failedToCreateUserForm': 'XLIDE: Failed to create the UserForm',
    'ui.commands.crud.failedToCreateAccessForm': 'XLIDE: Failed to create the form',
    'ui.commands.crud.failedToCreateAccessReport': 'XLIDE: Failed to create the report',
    'ui.commands.crud.noRenameToUndo':
        'XLIDE: there is no rename to undo. Only the most recent rename can be put back, and only until something else writes to the project.',
    'ui.commands.crud.undoRenameSuccess': 'XLIDE: {summary}',
    'ui.commands.crud.undoRenameFailed': 'XLIDE: could not undo the rename - {error}',
    'ui.commands.crud.newProjectDialogTitle': 'XLIDE: New Macro-Enabled File',
    'ui.commands.crud.filterExcelXlsm': 'Excel Macro-Enabled Workbook',
    'ui.commands.crud.filterExcelXlsb': 'Excel Binary Workbook',
    'ui.commands.crud.filterExcelXlam': 'Excel Add-In',
    'ui.commands.crud.filterExcelXltm': 'Excel Macro-Enabled Template',
    'ui.commands.crud.filterWordDocm': 'Word Macro-Enabled Document',
    'ui.commands.crud.filterWordDotm': 'Word Macro-Enabled Template',
    'ui.commands.crud.filterPowerPointPptm': 'PowerPoint Macro-Enabled Presentation',
    'ui.commands.crud.filterPowerPointPotm': 'PowerPoint Macro-Enabled Template',
    'ui.commands.crud.filterAccessAccdb': 'Access Database',
    'ui.commands.crud.filterAccessAccda': 'Access Add-In',
    'ui.commands.crud.filterAccessMdb': 'Access 2002-2003 Database',
    'ui.commands.crud.filterAccessMda': 'Access 2002-2003 Add-In',
    'ui.commands.crud.creatingFileProgress': 'XLIDE: Creating "{name}"...',
    'ui.commands.crud.createdFileInfo': 'XLIDE: Created "{name}".',
    'ui.commands.crud.createFileErrorPrefix': 'Failed to create file',
    'ui.commands.crud.addVbaProjectDetailExcel':
        'It starts with ThisWorkbook and a module for each worksheet and chart sheet, the way Excel starts one. Excel keeps a project only while it holds code: saved in Excel before you write any, the workbook loses it again.',
    'ui.commands.crud.addVbaProjectDetailWord': 'It starts with ThisDocument, the way Word starts one.',
    'ui.commands.crud.addVbaProjectDetailPowerPoint':
        'It starts empty, the way PowerPoint starts one; add modules to it from the tree.',
    'ui.commands.crud.addVbaProjectTitle': 'Add a VBA project to {name}?',
    'ui.commands.crud.addVbaProjectButton': 'Add VBA Project',
    'ui.commands.crud.addedVbaProjectStatus': 'XLIDE: added a VBA project to {name}',
    'ui.commands.crud.failedToAddVbaProject': 'XLIDE: Could not add a VBA project',
    'ui.commands.crud.newModulePrompt': 'New module name',
    'ui.commands.crud.failedToCreateModule': 'XLIDE: Failed to create module',
    'ui.commands.crud.newClassModulePrompt': 'New class module name',
    'ui.commands.crud.failedToCreateClassModule': 'XLIDE: Failed to create class module',
    'ui.commands.crud.openFormMarkupError': 'XLIDE: {error}',
    'ui.commands.crud.renameModulePrompt': 'Rename "{moduleName}" to',
    'ui.commands.crud.notProjectClassModule': '"{moduleName}" is not a project-defined class module.',
    'ui.commands.crud.renamedButReferencesFailed': 'XLIDE: Module was renamed, but reference updates failed',
    'ui.commands.crud.renameFailed': 'XLIDE: Rename failed',
    'ui.commands.crud.cannotDeleteDocumentModule': 'Cannot delete "{moduleName}": document modules are protected.',
    'ui.commands.crud.deleteButton': 'Delete',
    'ui.commands.crud.deleteModuleConfirm': 'Delete module "{moduleName}" from "{projectName}"?',
    'ui.commands.crud.deleteFailed': 'XLIDE: Delete failed',
    'ui.commands.crud.alreadyReferencesLibrary': 'XLIDE: this project already references {name}.',
    'ui.commands.crud.addedReferenceInfo': 'XLIDE: added a reference to {name}.',
    'ui.commands.crud.failedToAddReference': 'XLIDE: Failed to add the reference',
    'ui.commands.crud.doesNotReferenceLibrary': 'XLIDE: this project does not reference {name}.',
    'ui.commands.crud.removedReferenceInfo': 'XLIDE: removed the reference to {name}.',
    'ui.commands.crud.failedToRemoveReference': 'XLIDE: Failed to remove the reference',
    'ui.commands.crud.declaresNoReferences': 'XLIDE: this project declares no references.',
    'ui.commands.crud.removeReferencePickerTitle': 'XLIDE: Remove Project Reference',
    'ui.commands.crud.removeReferencePickerPlaceholder': 'Which reference?',
    'ui.commands.crud.namingListMore': '{firstThree} and {extraCount} more',
    'ui.commands.crud.removeAnywayButton': 'Remove Anyway',
    'ui.commands.crud.confirmRemoveReferenceOne':
        '{listed} names {library} early bound. Removing the reference can prevent compilation or break this code when it runs.',
    'ui.commands.crud.confirmRemoveReferenceMany':
        '{listed} name {library} early bound. Removing the reference can prevent compilation or break this code when it runs.',
    'ui.commands.crud.alreadyHasAllSupportedReferences':
        'XLIDE: this project already has all supported references.',
    'ui.commands.crud.addReferencePickerTitle': 'XLIDE: Add Project Reference',
    'ui.commands.crud.addReferencePickerPlaceholder': 'Which object library?',
    'ui.commands.crud.referenceEditsNotAppliedClass': 'VS Code did not apply the class reference edits.',
    'ui.commands.crud.referenceEditsNotAppliedForm': 'VS Code did not apply the form reference edits.',
    'ui.commands.crud.referenceEditsNotAppliedStandard': 'VS Code did not apply the standard module reference edits.',

    // 18. commands/refactorCommands.ts
    'ui.commands.refactor.notProjectModule': 'XLIDE: this document is not a module of a project.',
    'ui.commands.refactor.couldNotReadProjectModules': 'XLIDE: could not read the project\'s modules: {error}',
    'ui.commands.refactor.refusalPrefix': 'XLIDE: {reason}',
    'ui.commands.refactor.couldNotApply': 'XLIDE: the refactoring could not be applied.',
    'ui.commands.refactor.workspaceEditDeclined':
        'VS Code declined to apply the workspace edit to the open document.',
    'ui.commands.refactor.otherModuleUpdateFailed':
        'XLIDE: \'{moduleName}\' was not updated: {error}. The other edits were applied; check the project before running it.',
    'ui.commands.refactor.appliedStatus': 'XLIDE: {title}',
    'ui.commands.refactor.openModuleFirst': 'XLIDE: open a VBA module first.',
    'ui.commands.refactor.pickInterfaceTitle': 'Implement which interface?',
    'ui.commands.refactor.noOtherStandardModule':
        'XLIDE: the project has no other standard module to move this to.',
    'ui.commands.refactor.pickTargetModuleTitle': 'Move the procedure to which module?',

    // 19. commands/shapeCommands.ts
    'ui.commands.shape.rowChangedWarning':
        'XLIDE: The shape row changed while this action was open. Select it again and retry.',
    'ui.commands.shape.openFailed': 'XLIDE: Opening the shape failed: {error}',
    'ui.commands.shape.addFailed': 'XLIDE: Adding a shape failed: {error}',
    'ui.commands.shape.deleteFailed': 'XLIDE: Deleting the shape failed: {error}',
    'ui.commands.shape.linkFailed': 'XLIDE: Linking the shape to a Sub failed: {error}',
    'ui.commands.shape.unlinkFailed': 'XLIDE: Unlinking the shape failed: {error}',
    'ui.commands.shape.openSubFailed': 'XLIDE: Opening the Sub failed: {error}',
    'ui.commands.shape.thisModuleFallback': 'this module',
    'ui.commands.shape.noWorksheetForModule': 'XLIDE: No worksheet in "{name}" has {moduleName} as its module.',
    'ui.commands.shape.deleteConfirm': 'Delete shape "{shapeName}" from {surface} in "{projectName}"?',
    'ui.commands.shape.deletedStatus': 'XLIDE: Deleted shape "{shapeName}" from {surface}.',
    'ui.commands.shape.noPublicSubToRun':
        'XLIDE: The project has no Public Sub without required parameters for a shape to run. Write one first.',
    'ui.commands.shape.runsNowDetail': 'Runs now',
    'ui.commands.shape.linkPickerTitle': 'Link "{shapeName}" to a Sub',
    'ui.commands.shape.linkPickerPlaceholder': 'The Sub a click on the shape runs',
    'ui.commands.shape.linkedStatus': 'XLIDE: "{shapeName}" runs {macro}.',
    'ui.commands.shape.unlinkedStatus': 'XLIDE: "{shapeName}" runs no macro now.',
    'ui.commands.shape.notPublicSubWarning': 'XLIDE: {macro} is not a Public Sub in "{name}".',

    // 20. commands/supportBundleCommands.ts
    'ui.commands.support.exportDialogTitle': 'XLIDE support bundle export',
    'ui.commands.support.exportButton': 'Export',
    'ui.commands.support.chooseExtrasButton': 'Choose Extras',
    'ui.commands.support.copyDiagnosticsButton': 'Copy Diagnostics',
    'ui.commands.support.extraAnonymizedAnalysisLabel': 'Anonymized file analysis report',
    'ui.commands.support.extraAnonymizedAnalysisDescription':
        'Counts by rule/module type only; no source or module names',
    'ui.commands.support.extraSelectedLogsLabel': 'Selected recent XLIDE logs',
    'ui.commands.support.extraSelectedLogsDescription': 'Recent XLIDE-authored output lines with paths redacted',
    'ui.commands.support.extrasPickerTitle': 'XLIDE Support Bundle: Optional Extras',
    'ui.commands.support.extrasPickerPlaceholder': 'Choose only the extras you want included in this export.',
    'ui.commands.support.diagnosticsCopiedStatus': 'XLIDE: Redacted diagnostics copied to clipboard.',
    'ui.commands.support.saveDialogTitle': 'Export XLIDE Support Bundle (redacted JSON; no VBA source)',
    'ui.commands.support.jsonFilterLabel': 'JSON',
    'ui.commands.support.exportedStatus': 'XLIDE: Support bundle exported to {path}',
    'ui.commands.support.exportErrorPrefix': 'Failed to export support bundle',
    'ui.commands.support.copyDiagnosticsErrorPrefix': 'Failed to copy diagnostics',
    'ui.commands.support.performanceSnapshotCopiedInfo': 'XLIDE: Performance snapshot copied to clipboard.',
    'ui.commands.support.copyPerformanceSnapshotErrorPrefix': 'Failed to copy performance snapshot',

    // 21. commands/vbaTestCommands.ts
    'ui.commands.vbaTest.noFailedToRerun': 'XLIDE: No failed VBA tests to rerun for "{name}".',
    'ui.commands.vbaTest.runningProgress': 'XLIDE: Running VBA tests for "{name}"...',
    'ui.commands.vbaTest.runningWithScopeProgress': 'XLIDE: Running VBA tests ({scope}) for "{name}"...',
    'ui.commands.vbaTest.progress.discovering': 'Discovering tests...',
    'ui.commands.vbaTest.progress.runningOne': 'Running 1 test in owned {host}...',
    'ui.commands.vbaTest.progress.runningMany': 'Running {count} tests in owned {host}...',
    'ui.commands.vbaTest.installSupportFirst':
        'XLIDE: Install XlideAssert.bas from the Unit Tests GUI before running tests for "{name}".',
    'ui.commands.vbaTest.comBlockedWarning': 'XLIDE: {description}',
    'ui.commands.vbaTest.alreadyInProgress':
        'XLIDE: A VBA test run is already in progress ({activeRun}). Wait for it to finish.',
    'ui.commands.vbaTest.artifactWriteFailed': 'XLIDE: VBA test artifacts could not be written: {error}',
    'ui.commands.vbaTest.runFailedError': 'XLIDE: VBA tests failed: {error}',
    'ui.commands.vbaTest.selectAtLeastOne': 'XLIDE: Select at least one VBA test to run for "{name}".',
    'ui.commands.vbaTest.noTestsMatched': 'XLIDE: No VBA tests matched {selection} in "{label}".',
    'ui.commands.vbaTest.noTestsDiscovered':
        'XLIDE: No VBA tests were discovered in "{label}". Add \'@xlide-test\' above a no-argument standard-module Sub.',
    'ui.commands.vbaTest.finishedWithFailures':
        'XLIDE: "{label}" VBA tests finished with {failed} failed, {timeout} timed out, {hostError} host error(s), {xpass} unexpected passed, {passed} passed, {skipped} skipped.',
    'ui.commands.vbaTest.discoveredButSkipped':
        'XLIDE: "{label}" VBA tests were discovered but {skipped} were skipped.',
    'ui.commands.vbaTest.allPassed': 'XLIDE: "{label}" passed {passed} VBA test(s).',
    'ui.commands.vbaTest.supportExistsWrongType':
        'XLIDE: "{moduleName}" already exists as a {type} module. Rename it before installing the test support module.',
    'ui.commands.vbaTest.supportAlreadyInstalled': 'XLIDE: "{moduleName}" is already installed in "{projectName}".',
    'ui.commands.vbaTest.updateButton': 'Update',
    'ui.commands.vbaTest.confirmUpdateSupport': 'Update the existing "{moduleName}" module in "{projectName}"?',
    'ui.commands.vbaTest.supportUpdatedInfo': 'XLIDE: "{moduleName}" updated in "{projectName}".',
    'ui.commands.vbaTest.supportInstalledInfo': 'XLIDE: "{moduleName}" installed in "{projectName}".',
    'ui.commands.vbaTest.cursorNotInProcedure': 'XLIDE: Cursor is not inside a VBA procedure.',
    'ui.commands.vbaTest.openLocalModuleForTests': 'XLIDE: Open a local VBA module to run module tests.',
    'ui.commands.vbaTest.openModuleFromTargetProject':
        'XLIDE: Open a VBA module from "{projectName}" before running current-scope tests from this panel.',
    'ui.commands.vbaTest.saveBeforeRunningTests': 'XLIDE: Save the current module before running VBA tests.',
    'ui.commands.vbaTest.noFileSelected': 'XLIDE: No file selected to test.',

    // 22. commands/shared.ts
    'ui.commands.shared.didNotOpenAnalysisDocument': 'VS Code did not open the analysis source document.',

    // 23. commands/analysisCommands.ts (Dependency Graph & Project Health)
    'ui.commands.analysis.noFileForDependencyGraph': 'XLIDE: No file selected for the module dependency graph.',
    'ui.commands.analysis.dependencyGraphErrorPrefix': 'XLIDE: Could not open module dependency graph',
    'ui.commands.analysis.noFileForProjectHealth': 'XLIDE: No file selected for Project Health.',
    'ui.commands.analysis.projectHealthErrorPrefix': 'XLIDE: Could not open Project Health',
    'ui.commands.analysis.objectBrowserErrorPrefix': 'XLIDE: Could not open Object Browser',

    // 23b. vbaCodeTagsView.ts & vbaGitBlame.ts
    'ui.commands.tags.copiedLocation': 'Copied tag location: {location}',
    'ui.commands.tags.copiedText': 'Copied tag text ({badge})',
    'ui.commands.gitBlame.openVbaModule': 'XLIDE: Open a VBA module to toggle inline Git blame.',
    'ui.commands.gitBlame.loading': 'XLIDE: Loading Git blame...',
    'ui.commands.gitBlame.enabled': 'XLIDE: Inline Git blame enabled',
    'ui.commands.gitBlame.disabled': 'XLIDE: Inline Git blame disabled',
    'ui.commands.gitBlame.notInRepo': 'XLIDE: This file is not inside a Git repository.',
    'ui.commands.gitBlame.untracked': 'XLIDE: This file has not been committed to Git yet.',
    'ui.commands.gitBlame.unavailable': 'XLIDE: Git blame unavailable: {detail}',
    'ui.commands.gitBlame.uncommitted': 'Not committed yet',
    'ui.commands.gitBlame.uncommittedHover': 'Not committed yet (working copy or unsaved buffer change).',
    'ui.commands.gitBlame.commitLabel': 'Commit',
    'ui.commands.gitBlame.authorLabel': 'Author',
    'ui.commands.gitBlame.dateLabel': 'Date',
    'ui.commands.gitBlame.truncatedHistoryNote': 'Binary module history limited to the most recent {limit} commits.',

    // 24. commands/productivityCommands.ts
    'ui.commands.productivity.openModuleFirst': 'XLIDE: Open a VBA module first.',
    'ui.commands.productivity.couldNotApplyEdit': 'XLIDE: Could not apply the edit.',
    'ui.commands.productivity.docComment.summaryPlaceholder': 'Describe {name}.',
    'ui.commands.productivity.docComment.paramPlaceholder': 'The {name} value ({type}).',
    'ui.commands.productivity.docComment.returnsPlaceholder': 'The return value ({returnType}).',
    'ui.commands.productivity.docComment.noProcedure':
        'XLIDE: Place the cursor inside a Sub, Function, or Property to generate a doc comment.',
    'ui.commands.productivity.docComment.alreadyDocumented':
        'XLIDE: This procedure already has an XML doc comment.',
    'ui.commands.productivity.docComment.insertedStatus': 'XLIDE: Generated doc comment for {name}',
    'ui.commands.productivity.errorHandler.noProcedure':
        'XLIDE: Place the cursor inside a Sub, Function, or Property to wrap it in an error handler.',
    'ui.commands.productivity.errorHandler.alreadyHandled':
        'XLIDE: This procedure already contains an On Error GoTo handler.',
    'ui.commands.productivity.errorHandler.wrappedStatus': 'XLIDE: Wrapped procedure in error handler',
    'ui.commands.productivity.errorHandler.wrappedExcelStateStatus':
        'XLIDE: Wrapped procedure in error handler with application state guard',
    'ui.commands.productivity.classProperties.noFields':
        'XLIDE: Select one or more Private or Dim class fields (such as mName or _count) without existing properties.',
    'ui.commands.productivity.classProperties.generatedStatus': 'XLIDE: Generated Property accessors',
    'ui.commands.productivity.alignAs.alreadyAlignedStatus': 'XLIDE: As clauses are already aligned',
    'ui.commands.productivity.alignAs.alignedStatus': 'XLIDE: Aligned As clauses',
    'ui.commands.productivity.newModuleFromTemplate.noProject':
        'XLIDE: Select a project in the XLIDE Explorer, or open a project module first.',
    'ui.commands.productivity.newModuleFromTemplate.pickTitle': 'New VBA Module from Template',
    'ui.commands.productivity.newModuleFromTemplate.pickPlaceholder': 'Choose a module template',
    'ui.commands.productivity.newModuleFromTemplate.namePrompt': 'Enter a name for the new VBA module',
    'ui.commands.productivity.newModuleFromTemplate.moduleAlreadyExists':
        'A module named "{name}" already exists in this project',
    'ui.commands.productivity.newModuleFromTemplate.createdStatus': 'XLIDE: Created module {name}',
    'ui.commands.productivity.newModuleFromTemplate.failedError':
        'XLIDE: Failed to create module from template: {error}',
    'ui.commands.productivity.template.kindStandard': 'Standard module (default: {defaultName})',
    'ui.commands.productivity.template.kindClass': 'Class module (default: {defaultName})',
    'ui.commands.productivity.template.kindStandardCustom': 'Custom standard module (default: {defaultName})',
    'ui.commands.productivity.template.kindClassCustom': 'Custom class module (default: {defaultName})',
    'ui.commands.productivity.template.customDefaultDesc': 'Custom VBA module template',
    'ui.commands.productivity.template.utility.title': 'Utility Module',
    'ui.commands.productivity.template.utility.desc':
        'Standard module with Option Explicit and structured error handling',
    'ui.commands.productivity.template.class.title': 'Class Module',
    'ui.commands.productivity.template.class.desc':
        'Class module with Initialize/Terminate lifecycle hooks and encapsulated properties',
    'ui.commands.productivity.template.interface.title': 'Interface Class',
    'ui.commands.productivity.template.interface.desc':
        'Abstract interface contract to implement via Implements',
    'ui.commands.productivity.template.tests.title': 'Unit Test Module',
    'ui.commands.productivity.template.tests.desc':
        'XLIDE unit test module using @xlide-test and XlideAssert',
    'ui.commands.productivity.template.events.title': 'Form Event Handler',
    'ui.commands.productivity.template.events.desc':
        'Generic Form_Load and Form_Unload lifecycle event handlers',
    'ui.commands.productivity.template.events.excel.title': 'Worksheet Event Handler',
    'ui.commands.productivity.template.events.excel.desc':
        'Excel Worksheet_Change scaffold with Application.EnableEvents guard',
    'ui.commands.productivity.template.events.word.title': 'Document Event Handler',
    'ui.commands.productivity.template.events.word.desc':
        'Word Document_Open and Document_Close lifecycle handlers',
    'ui.commands.productivity.template.events.powerpoint.title': 'Application Event Class',
    'ui.commands.productivity.template.events.powerpoint.desc':
        'PowerPoint WithEvents Application class with App_SlideShowBegin',
    'ui.commands.productivity.template.events.access.title': 'Form Event Handler',
    'ui.commands.productivity.template.events.access.desc':
        'Access Form_Load and Form_Current event handlers',
};

registerCanonicalUiMessages(CANONICAL_UI_COMMANDS_MESSAGES);
