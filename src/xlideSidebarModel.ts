import './uiI18nViewsCatalog';
import { uiT } from './uiI18n';
import { projectIdentityKey } from './projectIdentity';
import { containerAppNameForPath } from './macroContainerUi';
import { officeHostForPath } from './officeHostApps';
import type { ProjectTargetSource } from './projectTarget';
import {
    DEFAULT_XLIDE_LANGUAGE,
    normalizeXlideLanguage,
    XLIDE_LANGUAGE_OPTIONS,
    xlideLanguageOptionFor,
    type XlideLanguage,
} from './localizationCore';

type XlideSidebarNodeKind = 'section' | 'status' | 'action' | 'select';
type XlideSidebarStatus = 'pass' | 'warn' | 'fail' | 'unknown';

interface XlideSidebarActiveProject {
    label: string;
    filePath: string;
    settingsPath: string;
    selectionSource: ProjectTargetSource;
    settingsState: 'missing' | 'valid' | 'invalid';
    settingsMessage?: string;
}

interface XlideSidebarProjectChoice {
    label: string;
    filePath: string;
    description?: string;
}

interface XlideSidebarCommand {
    command: string;
    title: string;
    arguments?: unknown[];
    tooltip?: string;
    ctrlCommand?: string;
    ctrlTitle?: string;
    ctrlArguments?: unknown[];
    ctrlTooltip?: string;
}

interface XlideSidebarSelectOption {
    label: string;
    value: string;
    description?: string;
}

interface XlideSidebarNode {
    id: string;
    kind: XlideSidebarNodeKind;
    label: string;
    description?: string;
    tooltip?: string;
    status?: XlideSidebarStatus;
    disabled?: boolean;
    value?: string;
    options?: XlideSidebarSelectOption[];
    command?: XlideSidebarCommand;
    children?: XlideSidebarNode[];
    /** The dialog an action node opens in the sidebar itself, in place of a command. */
    dialog?: 'agentInstructions';
}

interface XlideSidebarModelInput {
    projectChoices?: readonly XlideSidebarProjectChoice[];
    activeProject?: XlideSidebarActiveProject;
    language?: XlideLanguage;
}

function buildXlideSidebarModel(input: XlideSidebarModelInput): XlideSidebarNode[] {
    const projectArg = input.activeProject ? projectCommandArg(input.activeProject) : undefined;
    return [
        welcomeSection(),
        agenticAiSection(),
        section('projectActions', uiT('ui.views.sidebar.sectionProjectActions'), [
            targetProjectNode(input.projectChoices ?? [], input.activeProject),
            projectActionNode(
                'projectActions.analyzeProject',
                uiT('ui.views.sidebar.analyzeProject'),
                undefined,
                'xlide.analyzeProject',
                uiT('ui.views.sidebar.analyzeProjectTooltip'),
                projectArg,
            ),
            projectActionNode(
                'projectActions.dependencyGraph',
                uiT('ui.views.sidebar.dependencyGraph'),
                undefined,
                'xlide.openModuleDependencyGraph',
                uiT('ui.views.sidebar.dependencyGraphTooltip'),
                projectArg,
            ),
            projectActionNode(
                'projectActions.projectHealth',
                uiT('ui.views.sidebar.projectHealth'),
                undefined,
                'xlide.openProjectHealth',
                uiT('ui.views.sidebar.projectHealthTooltip'),
                projectArg,
            ),
            actionNode(
                'projectActions.objectBrowser',
                uiT('ui.views.sidebar.objectBrowser'),
                undefined,
                'xlide.openObjectBrowser',
                uiT('ui.views.sidebar.objectBrowserTooltip'),
                projectArg ? [projectArg] : [],
            ),
            projectActionNode(
                'projectActions.exportModules',
                uiT('ui.views.sidebar.exportModules'),
                undefined,
                'xlide.exportModulesToFolder',
                uiT('ui.views.sidebar.exportModulesTooltip'),
                projectArg,
            ),
            projectActionNode(
                'projectActions.importModules',
                uiT('ui.views.sidebar.importModules'),
                undefined,
                'xlide.importModulesFromFolder',
                uiT('ui.views.sidebar.importModulesTooltip'),
                projectArg,
            ),
            ...openActionNodes(input.activeProject, projectArg),
            projectActionNode(
                'projectActions.runVbaTests',
                uiT('ui.views.sidebar.unitTests'),
                undefined,
                'xlide.runVbaTests',
                uiT('ui.views.sidebar.unitTestsTooltip'),
                projectArg,
            ),
        ]),
        section('settings', uiT('ui.views.sidebar.sectionSettings'), [
            actionNode(
                'settings.openGlobal',
                uiT('ui.views.sidebar.globalSettings'),
                uiT('ui.views.sidebar.globalSettingsDesc'),
                'xlide.openGlobalSettings',
                uiT('ui.views.sidebar.globalSettingsTooltip'),
            ),
            languageNode(normalizeXlideLanguage(input.language ?? DEFAULT_XLIDE_LANGUAGE)),
        ]),
        section('support', uiT('ui.views.sidebar.sectionSupport'), [
            actionNode(
                'support.copyDiagnostics',
                uiT('ui.views.sidebar.copyDiagnostics'),
                undefined,
                'xlide.copyDiagnostics',
                uiT('ui.views.sidebar.copyDiagnosticsTooltip'),
            ),
            actionNode(
                'support.exportBundle',
                uiT('ui.views.sidebar.exportSupportBundle'),
                undefined,
                'xlide.exportSupportBundle',
                uiT('ui.views.sidebar.exportSupportBundleTooltip'),
            ),
        ]),
    ];
}

function welcomeSection(): XlideSidebarNode {
    return section('welcome', uiT('ui.views.sidebar.sectionWelcome'), [
        statusNode(
            'welcome.tree',
            uiT('ui.views.sidebar.fileTree'),
            uiT('ui.views.sidebar.fileTreeDesc'),
            'unknown',
            uiT('ui.views.sidebar.fileTreeTooltip'),
        ),
    ]);
}

function agenticAiSection(): XlideSidebarNode {
    return section('agenticAi', uiT('ui.views.sidebar.sectionAgenticAi'), [
        {
            id: 'agenticAi.instructions',
            kind: 'action',
            label: uiT('ui.views.sidebar.agentInstructions'),
            tooltip: uiT('ui.views.sidebar.agentInstructionsTooltip'),
            dialog: 'agentInstructions',
        },
    ]);
}

function section(id: string, label: string, children: XlideSidebarNode[]): XlideSidebarNode {
    return { id, kind: 'section', label, children };
}

function languageNode(language: XlideLanguage): XlideSidebarNode {
    const selected = xlideLanguageOptionFor(language);
    return {
        id: 'settings.language',
        kind: 'select',
        label: uiT('ui.views.sidebar.language'),
        description: selected.nativeLabel,
        tooltip: uiT('ui.views.sidebar.languageTooltip'),
        value: selected.code,
        options: XLIDE_LANGUAGE_OPTIONS.map((option) => ({
            label: option.nativeLabel,
            value: option.code,
        })),
    };
}

function statusNode(
    id: string,
    label: string,
    description: string,
    status: XlideSidebarStatus,
    tooltip: string,
    command?: XlideSidebarCommand,
    disabled = false,
): XlideSidebarNode {
    return { id, kind: 'status', label, description, status, tooltip, command, disabled };
}

function targetProjectNode(
    choices: readonly XlideSidebarProjectChoice[],
    project: XlideSidebarActiveProject | undefined,
): XlideSidebarNode {
    if (choices.length > 0) {
        const optionValues = new Set(choices.map((choice) => projectIdentityKey(choice.filePath)));
        const options = [
            ...(project ? [] : [{ label: uiT('ui.views.sidebar.selectProjectOption'), value: '' }]),
            ...(project && !optionValues.has(projectIdentityKey(project.filePath))
                ? [{
                    label: project.label,
                    value: project.filePath,
                    description: project.filePath,
                }]
                : []),
            ...choices.map((choice) => ({
                label: choice.label,
                value: choice.filePath,
                description: choice.description,
            })),
        ];
        return {
            id: 'project.targetProject',
            kind: 'select',
            label: uiT('ui.views.sidebar.targetFile'),
            description: project ? project.label : uiT('ui.views.sidebar.selectProject'),
            status: project ? 'pass' : 'warn',
            tooltip: project
                ? uiT('ui.views.sidebar.targetSelectedTooltip', {
                    filePath: project.filePath,
                    source: selectionSourceLabel(project.selectionSource),
                })
                : uiT('ui.views.sidebar.targetChooseTooltip'),
            value: project?.filePath ?? '',
            options,
        };
    }
    if (!project) {
        return statusNode(
            'project.targetProject',
            uiT('ui.views.sidebar.targetFile'),
            uiT('ui.views.sidebar.noneSelected'),
            'unknown',
            uiT('ui.views.sidebar.targetNoneTooltip'),
        );
    }
    return statusNode(
        'project.targetProject',
        uiT('ui.views.sidebar.targetFile'),
        project.label,
        'pass',
        uiT('ui.views.sidebar.targetSelectedTooltip', {
            filePath: project.filePath,
            source: selectionSourceLabel(project.selectionSource),
        }),
    );
}

/**
 * The open-in-application actions for the selected file, named after the
 * application that owns it. Excel, Word and PowerPoint get the pair (normal
 * and read-only); Access has no read-only open, and a VB6 project opens
 * through whatever the operating system has registered for it.
 */
function openActionNodes(
    project: XlideSidebarActiveProject | undefined,
    projectArg: unknown | undefined,
): XlideSidebarNode[] {
    const app = project ? containerAppNameForPath(project.filePath) : uiT('ui.views.sidebar.officeApplication');
    const host = project ? officeHostForPath(project.filePath) : undefined;
    const open = projectActionNode(
        'projectActions.openInApp',
        uiT('ui.views.sidebar.openInApp', { app }),
        undefined,
        'xlide.openInOfficeApp',
        uiT('ui.views.sidebar.openInAppTooltip', { app }),
        projectArg,
    );
    if (project && (host === undefined || host === 'access')) {
        return [open];
    }
    return [
        open,
        projectActionNode(
            'projectActions.openInAppReadOnly',
            uiT('ui.views.sidebar.openInAppReadOnly', { app }),
            undefined,
            'xlide.openInOfficeAppReadOnly',
            uiT('ui.views.sidebar.openInAppReadOnlyTooltip', { app }),
            projectArg,
        ),
    ];
}

function actionNode(
    id: string,
    label: string,
    description: string | undefined,
    command: string,
    tooltip: string,
    args: unknown[] = [],
): XlideSidebarNode {
    return {
        id,
        kind: 'action',
        label,
        description,
        tooltip,
        command: { command, title: label, arguments: args },
    };
}

function projectActionNode(
    id: string,
    label: string,
    description: string | undefined,
    command: string,
    tooltip: string,
    projectArg: unknown | undefined,
): XlideSidebarNode {
    if (!projectArg) {
        return {
            id,
            kind: 'action',
            label,
            description,
            tooltip: uiT('ui.views.sidebar.selectTargetBeforeActionTooltip'),
            disabled: true,
        };
    }
    return actionNode(id, label, description, command, tooltip, [projectArg]);
}

function projectCommandArg(project: XlideSidebarActiveProject): { kind: 'project'; label: string; filePath: string } {
    return {
        kind: 'project',
        label: project.label,
        filePath: project.filePath,
    };
}

function selectionSourceLabel(source: XlideSidebarActiveProject['selectionSource']): string {
    switch (source) {
        case 'activeEditor':
            return uiT('ui.views.sidebar.sourceActiveEditor');
        case 'singleProject':
            return uiT('ui.views.sidebar.sourceSingleProject');
        case 'sidebarSelection':
            return uiT('ui.views.sidebar.sourceSidebarSelection');
        case 'lastOpened':
            return uiT('ui.views.sidebar.sourceLastOpened');
        default:
            return uiT('ui.views.sidebar.sourceCurrentContext');
    }
}

export {
    buildXlideSidebarModel,
    type XlideSidebarActiveProject,
    type XlideSidebarCommand,
    
    type XlideSidebarNode,
    
    type XlideSidebarProjectChoice,
    
};
