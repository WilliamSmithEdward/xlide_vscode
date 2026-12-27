// Canonical English (`en`) UI messages for webview and form-designer surfaces
// (moduleSearch, moduleSync, projectAnalysis, globalSettings, vbaTests,
// shapeEditor, formDesigner, vb6FormDesigner, vbaFormPreview).

import { registerCanonicalUiMessages } from './uiI18n';

const CANONICAL_UI_WEBVIEWS_EXTRA_MESSAGES: Readonly<Record<string, string>> = {
    // Module Search (Find / Replace)
    'ui.webviews.moduleSearch.previewSelectedCount': 'Preview selected ({count})',
    'ui.webviews.moduleSearch.workerFailed': 'Search worker failed.',
    'ui.webviews.moduleSearch.scopeProjectNamed': 'Project: {name}',
    'ui.webviews.moduleSearch.scopeModuleNamed': 'Module: {name}',
    'ui.webviews.moduleSearch.selectMatchAria': 'Select {module} line {line}',
    'ui.webviews.moduleSearch.lineLabel': 'Line {line}',
    'ui.webviews.moduleSearch.matchesFoundSearching': '{count} match(es) found; searching\u2026',
    'ui.webviews.moduleSearch.matchesDone': '{count} match(es).',
    'ui.webviews.moduleSearch.matchesDoneIncomplete':
        '{count} match(es). Search incomplete; Replace All is disabled. Narrow the scope or select individual results.',
    'ui.webviews.moduleSearch.changeTruncated': '\u2026 [change truncated]',
    'ui.webviews.moduleSearch.previewSummary':
        'Preview: {count} replacement(s) in {modules} module(s). Review before applying.',
    'ui.webviews.moduleSearch.appliedStatus':
        '{count} replacement(s) applied to documents. Normal Save / Auto Save settings apply; use Undo to revert.',

    // Module Sync Preview
    'ui.webviews.moduleSync.modulesListAria': 'Modules to sync',
    'ui.webviews.moduleSync.resizeListAria': 'Resize module list',
    'ui.webviews.moduleSync.selectModuleAria': 'Select {moduleName}',
    'ui.webviews.moduleSync.sourcePrefix': 'Source: {source}',
    'ui.webviews.moduleSync.selectedCount': '{count} selected',
    'ui.webviews.moduleSync.skippingImportCount': '{count} will show skipping import warning',
    'ui.webviews.moduleSync.autoSavingSettings': 'auto-saving settings',
    'ui.webviews.moduleSync.settingsChangedAutoSaving': 'Settings changed. Auto-saving...',
    'ui.webviews.moduleSync.settingsFileDetail': 'Settings file: {path}',
    'ui.webviews.moduleSync.source.projectOverride': 'Project override',
    'ui.webviews.moduleSync.source.currentSession': 'Current session',
    'ui.webviews.moduleSync.source.machineSetting': 'VS Code machine setting',
    'ui.webviews.moduleSync.source.unknown': 'Unknown',
    'ui.webviews.moduleSync.source.builtInDefault': 'Built-in default',
    'ui.webviews.moduleSync.source.projectSidecar': 'Project sidecar',
    'ui.webviews.moduleSync.source.notSaved': 'Not saved',
    'ui.webviews.moduleSync.copyTooltip.left': 'Copy left code to clipboard.',
    'ui.webviews.moduleSync.copyTooltip.right': 'Copy right code to clipboard.',
    'ui.webviews.moduleSync.copyTooltip.noRepoCode': 'No repo file code to copy.',
    'ui.webviews.moduleSync.copyTooltip.repoMissing': 'Repo file does not exist yet.',
    'ui.webviews.moduleSync.copyTooltip.noFileCode': 'No module code in the file to copy.',
    'ui.webviews.moduleSync.copyTooltip.fileMissing': 'The module does not exist in the file yet.',
    'ui.webviews.moduleSync.copyTooltip.noLeftCode': 'No left-side code to copy.',
    'ui.webviews.moduleSync.copyTooltip.noRightCode': 'No right-side code to copy.',
    'ui.webviews.moduleSync.modeDesc.exportTrueUp':
        'Export every module in the file to the selected folder, then delete stale .bas/.cls module files that no longer exist in the file.',
    'ui.webviews.moduleSync.modeDesc.exportAll':
        'Export every module in the file to the selected folder. XLIDE will create missing module files and update changed files, but will not delete stale files.',
    'ui.webviews.moduleSync.modeDesc.importTrueUp':
        'Import/update selected .bas/.cls files, then delete file-only standard/class modules missing from the folder. New standard/class modules can be created; existing document modules and UserForm .cls code-behind are updated on name match; document modules and UserForm code-behind are never created or deleted by this mode.',
    'ui.webviews.moduleSync.modeDesc.importUpdate':
        'Import/update selected .bas/.cls files without deleting existing file modules. New standard/class modules can be created; existing document modules and UserForm .cls code-behind are updated on name match; missing document modules and UserForm code-behind are skipped because XLIDE cannot create them directly.',
    'ui.webviews.moduleSync.tooltip.folderExport':
        'Folder XLIDE will compare against and write selected file modules into: {folderPath}',
    'ui.webviews.moduleSync.tooltip.folderImport':
        'Folder XLIDE will compare against and import selected module files from: {folderPath}',
    'ui.webviews.moduleSync.tooltip.folderSource': 'This folder is saved per file.',
    'ui.webviews.moduleSync.tooltip.chooseFolderExport':
        'Choose the folder to compare with this file and receive exported module files.',
    'ui.webviews.moduleSync.tooltip.chooseFolderImport':
        'Choose the folder containing module files to compare with and import into this file.',
    'ui.webviews.moduleSync.tooltip.modeSource':
        'This mode uses a project override when present, otherwise the built-in default.',
    'ui.webviews.moduleSync.tooltip.folderLayout':
        'By @Folder Annotation (default) mirrors Rubberduck @Folder("A.B") paths into subfolders. Flat stores all modules in one folder.',
    'ui.webviews.moduleSync.tooltip.layoutSource':
        'This layout uses a project override when present, otherwise the built-in default (By @Folder Annotation).',
    'ui.webviews.moduleSync.tooltip.selectPendingImport':
        'Select every pending import row that will create, update, or delete a module under the current import mode.',
    'ui.webviews.moduleSync.tooltip.selectPendingExport':
        'Select every pending export row that will create, overwrite, or remove files under the current export mode.',
    'ui.webviews.moduleSync.tooltip.clear': 'Clear the current module selection without changing files.',
    'ui.webviews.moduleSync.tooltip.applyImport': 'Apply the selected import changes to the file.',
    'ui.webviews.moduleSync.tooltip.applyExport': 'Apply the selected export changes to the folder.',
    'ui.webviews.moduleSync.tooltip.cancel': 'Close this preview without applying changes.',
    'ui.webviews.moduleSync.tooltip.toggleHeaders':
        'Toggle hidden VBA Attribute header lines in the diff preview and copy buttons.',

    // Project Analysis Results
    'ui.webviews.projectAnalysis.visibleCountShown': '{count} shown',
    'ui.webviews.projectAnalysis.visibleCountShownWithHidden': '{count} shown, {hidden} non-tracked/suppressed visible',
    'ui.webviews.projectAnalysis.sortedAscendingTitle': 'Sorted ascending. Click to sort descending.',
    'ui.webviews.projectAnalysis.sortedDescendingTitle': 'Sorted descending. Click to sort ascending.',
    'ui.webviews.projectAnalysis.toast.trackedGlobally': 'Tracked {code} globally',
    'ui.webviews.projectAnalysis.toast.trackedInFile': 'Tracked {code} in this file',
    'ui.webviews.projectAnalysis.toast.untrackedGlobally': 'Untracked {code} globally',
    'ui.webviews.projectAnalysis.toast.untrackedInFile': 'Untracked {code} in this file',
    'ui.webviews.projectAnalysis.evidence.compileError': 'compile-error',
    'ui.webviews.projectAnalysis.evidence.deterministicRuntimeError': 'deterministic-runtime-error',
    'ui.webviews.projectAnalysis.evidence.runtimeRisk': 'runtime-risk',
    'ui.webviews.projectAnalysis.evidence.stylePolicy': 'style-policy',
    'ui.webviews.projectAnalysis.evidence.compile': 'compile',
    'ui.webviews.projectAnalysis.evidence.runtime': 'runtime',
    'ui.webviews.projectAnalysis.evidence.analysis': 'analysis',
    'ui.webviews.projectAnalysis.evidence.structural': 'structural',
    'ui.webviews.projectAnalysis.evidence.unknown': 'unknown',

    // Global Settings Rule Categories
    'ui.webviews.globalSettings.ruleCategory.syntax': 'syntax',
    'ui.webviews.globalSettings.ruleCategory.lexer': 'lexer',
    'ui.webviews.globalSettings.ruleCategory.parser': 'parser',
    'ui.webviews.globalSettings.ruleCategory.realtimeRecovery': 'realtime-recovery',
    'ui.webviews.globalSettings.ruleCategory.declaration': 'declaration',
    'ui.webviews.globalSettings.ruleCategory.semantic': 'semantic',
    'ui.webviews.globalSettings.ruleCategory.projectSymbol': 'project-symbol',
    'ui.webviews.globalSettings.ruleCategory.moduleKind': 'module-kind',
    'ui.webviews.globalSettings.ruleCategory.officeHost': 'office-host',
    'ui.webviews.globalSettings.ruleCategory.style': 'style',

    // VBA Tests webview
    'ui.webviews.vbaTests.filterSummary': '{includeCount} include, {excludeCount} exclude',
    'ui.webviews.vbaTests.selectedSummary': '{selectedCount} selected, {totalCount} discovered',

    // Shape Editor webview
    'ui.webviews.shapeEditor.ui.addSubtitle': 'On {surface} in {fileName} ({hostName})',
    'ui.webviews.shapeEditor.ui.editSubtitle': '{kind} on {surface} in {fileName}',
    'ui.webviews.shapeEditor.ui.nameHintAuto': 'Leave empty for the name {hostName} would give it.',
    'ui.webviews.shapeEditor.ui.stackBack': 'At the back, of {count} shapes that stack here.',
    'ui.webviews.shapeEditor.ui.stackFront': 'In front of the others, of {count} shapes that stack here.',
    'ui.webviews.shapeEditor.ui.stackPosition': 'Number {position} from the back, of {count} shapes that stack here.',
    'ui.webviews.shapeEditor.ui.macroNotPublicSub': '{macro}  (not a Public Sub in this project)',
    'ui.webviews.shapeEditor.ui.dash.solid': 'Solid',
    'ui.webviews.shapeEditor.ui.dash.dot': 'Round dot',
    'ui.webviews.shapeEditor.ui.dash.dash': 'Dash',
    'ui.webviews.shapeEditor.ui.dash.lgDash': 'Long dash',
    'ui.webviews.shapeEditor.ui.dash.dashDot': 'Dash dot',
    'ui.webviews.shapeEditor.ui.dash.lgDashDot': 'Long dash dot',
    'ui.webviews.shapeEditor.ui.dash.lgDashDotDot': 'Long dash dot dot',
    'ui.webviews.shapeEditor.ui.dash.sysDash': 'Square dot dash',
    'ui.webviews.shapeEditor.ui.dash.sysDot': 'Square dot',
    'ui.webviews.shapeEditor.ui.dash.sysDashDot': 'Square dash dot',
    'ui.webviews.shapeEditor.ui.dash.sysDashDotDot': 'Square dash dot dot',
    'ui.webviews.shapeEditor.ui.look.auto': "Automatic, from the shape's style",
    'ui.webviews.shapeEditor.ui.look.fillNone': 'No fill',
    'ui.webviews.shapeEditor.ui.look.fillSolid': 'Solid color',
    'ui.webviews.shapeEditor.ui.look.fillOther': 'Gradient, picture or pattern (kept as it is)',
    'ui.webviews.shapeEditor.ui.look.lineNone': 'No outline',
    'ui.webviews.shapeEditor.ui.look.lineSolid': 'Solid line',
    'ui.webviews.shapeEditor.ui.look.lineOther': 'Gradient or pattern (kept as it is)',

    // Form Designer webview
    'ui.webviews.formDesigner.notRendered': '\u26a0 not rendered: {items}',

    // VB6 Form Designer
    'ui.commands.vb6Designer.headerMissingForReplace':
        'The document no longer opens with a form header this text can replace; edit the file in the text editor.',
    'ui.commands.vb6Designer.controlHasNoEvents': 'XLIDE: {control} has no events.',
    'ui.commands.vb6Designer.unnamedControlHasNoEvents': 'XLIDE: this control has no events.',

    // VBA Form Preview & F5 Launch
    'ui.commands.formDesigner.couldNotPaste': 'XLIDE: could not paste: {error}',
    'ui.commands.formDesigner.couldNotDelete': 'XLIDE: could not delete: {error}',
    'ui.commands.formDesigner.previewFormNeedsUserForm':
        'XLIDE: Preview Form needs a UserForm - pick one in the explorer or focus its document.',
    'ui.commands.formDesigner.notAModuleOfProject': 'XLIDE: {moduleName} is not a module of {projectName}.',
    'ui.commands.formDesigner.f5NoFormProject':
        'XLIDE: F5 found no form project - focus a designer or a module document.',
    'ui.commands.formDesigner.f5PendingChangesNotSaved':
        'XLIDE: F5 did not launch - the pending changes could not be saved.',
    'ui.commands.formDesigner.couldNotShowForm': 'XLIDE: could not show the form: {error}',
    'ui.commands.formDesigner.couldNotShowReport': 'XLIDE: could not show the report: {error}',
    'ui.commands.formDesigner.showOnLaunchTitle': 'Show {formModule} on launch?',
    'ui.commands.formDesigner.showOnLaunchDetail':
        'XLIDE can add a small launcher macro ({subName}, in module XlideRun) to {fileName} and run it, so F5 behaves like the VBE\'s. Each form gets its own sub; they stay in the project and are safe to delete. "{alwaysLabel}" remembers this in the xlide.formRun.injectShowMacro setting.',
    'ui.commands.formDesigner.yesButton': 'Yes',
    'ui.commands.formDesigner.alwaysButton': 'Always',
    'ui.commands.formDesigner.noButton': 'No',
    'ui.commands.formDesigner.vb6NoAssociation':
        'XLIDE: your changes are saved, but no application is registered to open {fileName}, so there is nothing for F5 to launch. XLIDE does not build or run VB6 projects.',
    'ui.commands.formDesigner.vb6NoAssociationWithCandidates':
        'XLIDE: your changes are saved, but no application is registered to open {fileName}, so there is nothing for F5 to launch. Windows offers {candidates} under Open With. XLIDE does not build or run VB6 projects.',
    'ui.commands.formDesigner.showingInHost': 'XLIDE: showing {name} in {appName}...',
    'ui.commands.formDesigner.openingInVisualBasic': 'XLIDE: opening {fileName} in Visual Basic...',
    'ui.commands.formDesigner.openingInHostApplication': 'XLIDE: opening {fileName} in its host application...',
};

registerCanonicalUiMessages(CANONICAL_UI_WEBVIEWS_EXTRA_MESSAGES);
