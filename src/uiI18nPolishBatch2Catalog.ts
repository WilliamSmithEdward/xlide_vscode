// Canonical English (`en`) UI messages for webview/command i18n zero-baseline polish
// (vbaTests, shapeEditor, formDesigner, vb6FormDesigner, vbaFormPreview).

import { registerCanonicalUiMessages } from './uiI18n';

const CANONICAL_UI_POLISH_BATCH2_MESSAGES: Readonly<Record<string, string>> = {
    // 1. VBA Tests webview (assets/webview/vbaTests.js + src/vbaTestsWebview.ts)
    'ui.webviews.vbaTests.filterSummary': '{includeCount} include, {excludeCount} exclude',
    'ui.webviews.vbaTests.selectedSummary': '{selectedCount} selected, {totalCount} discovered',

    // 2. Shape Editor webview (assets/webview/shapeEditor.js + src/shapeEditor.ts)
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

    // 3. Form Designer webview (assets/webview/formDesigner.js + src/vba/oforms/preview.ts)
    'ui.webviews.formDesigner.notRendered': '\u26a0 not rendered: {items}',

    // 4. VB6 Form Designer (src/vb6FormDesigner.ts)
    'ui.commands.vb6Designer.headerMissingForReplace':
        'The document no longer opens with a form header this text can replace; edit the file in the text editor.',
    'ui.commands.vb6Designer.controlHasNoEvents': 'XLIDE: {control} has no events.',
    'ui.commands.vb6Designer.unnamedControlHasNoEvents': 'XLIDE: this control has no events.',

    // 5. VBA Form Preview & F5 Launch (src/vbaFormPreview.ts)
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
};

registerCanonicalUiMessages(CANONICAL_UI_POLISH_BATCH2_MESSAGES);
