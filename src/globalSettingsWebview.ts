import * as vscode from 'vscode';
import {
    allDiagnosticRuleMetadata,
    allowedDiagnosticSeverityOverridesForCode,
    type DiagnosticRuleMetadata,
    type DiagnosticSeverityOverride,
} from './analyzer/diagnostics/ruleMetadata';
import { ANALYSIS_SEVERITIES, type AnalysisSeverityFilter } from './analysisSettingsCore';
import {
    XLIDE_GLOBAL_SETTING_KEYS,
    clearXlideGlobalAnalysisRuleSeverityOverride,
    resetXlideGlobalSettingValue,
    resolvedXlideGlobalSettingsFromConfig,
    setXlideGlobalAnalysisRuleSeverityOverride,
    setXlideGlobalSettingValue,
    validateXlideGlobalSettingsFromConfig,
    xlideGlobalSettingCards,
    type ResolvedXlideGlobalSetting,
    type XlideGlobalSettingCard,
    type XlideGlobalSettingKey,
    type XlideGlobalSettingSection,
    type XlideGlobalSettingsProblem,
} from './globalSettings';
import { escapeAttr, escapeHtml, scriptJson } from './webview/html';
import { sf, sfSlot } from './webview/sf';
import { bindWebviewLanguageRefresh, bridgeWebviewMessages, createXlideWebviewPanel } from './webview/panelRegistry';
import { renderStarfallWebviewHtml } from './webview/templates';
import { registerXlideCommand } from './xlideCommandRegistration';
import { errorMessage } from './util/errors';
import { disposeAll } from './util/disposables';
import { xlideLanguageOptionFor, type XlideLanguage } from './localizationCore';
import { uiT } from './uiI18n';
import { CANONICAL_UI_WEBVIEWS_MESSAGES } from './uiI18nWebviewsCatalog';
import './uiI18nWebviewsExtraCatalog';

interface XlideGlobalSettingsRuleOption {
    code: string;
    title: string;
    category: string;
    defaultSeverity: string;
    diagnosticKind: string;
    source: string;
    allowedSeverityOverrides: readonly DiagnosticSeverityOverride[];
}

interface XlideGlobalSettingsModel {
    settings: ResolvedXlideGlobalSetting<unknown>[];
    problems: XlideGlobalSettingsProblem[];
    rules: XlideGlobalSettingsRuleOption[];
}

interface XlideGlobalSettingsMessage {
    type?: unknown;
    key?: unknown;
    value?: unknown;
    code?: unknown;
    severity?: unknown;
}

const SETTING_KEY_SET = new Set<string>(XLIDE_GLOBAL_SETTING_KEYS);
const NON_LANGUAGE_GLOBAL_SETTING_SECTIONS: readonly string[] = [
    ...XLIDE_GLOBAL_SETTING_KEYS
        .filter((key) => key !== 'language')
        .map((key) => `xlide.${key}`),
    'xlide.excelIntegration',
    'xlide.attachToRunningExcel',
];

function affectsNonLanguageXlideSetting(event: vscode.ConfigurationChangeEvent): boolean {
    if (NON_LANGUAGE_GLOBAL_SETTING_SECTIONS.some((section) => event.affectsConfiguration(section))) {
        return true;
    }
    return event.affectsConfiguration('xlide') && !event.affectsConfiguration('xlide.language');
}

const SETTING_SECTIONS: ReadonlyArray<{ id: XlideGlobalSettingSection; titleKey: string }> = [
    { id: 'office', titleKey: 'ui.webviews.globalSettings.section.office' },
    { id: 'editor', titleKey: 'ui.webviews.globalSettings.section.editor' },
    { id: 'docs', titleKey: 'ui.webviews.globalSettings.section.docs' },
    { id: 'analysis', titleKey: 'ui.webviews.globalSettings.section.analysis' },
];

function registerXlideGlobalSettingsWebview(out: vscode.OutputChannel): vscode.Disposable {
    let panel: vscode.WebviewPanel | undefined;
    let renderDirty = false;
    let suppressConfigRender = false;

    const render = (initialError?: string) => {
        if (!panel) {
            return;
        }
        renderDirty = false;
        panel.title = uiT('ui.webviews.globalSettings.title');
        panel.webview.html = renderXlideGlobalSettingsHtml(
            panel.webview,
            buildXlideGlobalSettingsModel(vscode.workspace.getConfiguration('xlide')),
            initialError,
        );
    };

    const command = registerXlideCommand('xlide.openGlobalSettings', () => {
        if (panel) {
            panel.reveal(vscode.ViewColumn.Active);
            render();
            return;
        }

        // No retainContextWhenHidden: the document is rebuilt on every
        // config change and scroll/search restore via vscode.getState.
        panel = createXlideWebviewPanel(
            'xlide.globalSettings',
            uiT('ui.webviews.globalSettings.title'),
        );
        const panelDisposables: vscode.Disposable[] = [];
        // Serialize message handling so a read-modify-write update (e.g. a
        // rule-severity override) sees the previous message's committed config
        // instead of racing its async config.update and silently losing the
        // earlier change. VS Code does not await async message handlers.
        panelDisposables.push(
            bridgeWebviewMessages<XlideGlobalSettingsMessage>(
                panel.webview,
                async (message) => {
                    const isBulkReset = message?.type === 'resetAllSettings';
                    if (isBulkReset) {
                        suppressConfigRender = true;
                    }
                    // The xlide configuration watcher below is the single render
                    // trigger for applied updates; rendering here too would rebuild
                    // the document twice per change.
                    const applied = await applyXlideGlobalSettingsMessage(
                        vscode.workspace.getConfiguration('xlide'),
                        message,
                    );
                    if (isBulkReset) {
                        suppressConfigRender = false;
                        if (applied && panel) {
                            if (panel.visible !== false) {
                                render();
                            } else {
                                renderDirty = true;
                            }
                        }
                    }
                },
                {
                    serialized: true,
                    postError: false,
                    onError: async (err) => {
                        suppressConfigRender = false;
                        const error = errorMessage(err);
                        const message = uiT('ui.webviews.globalSettings.updateFailed', { error });
                        out.appendLine(`[globalSettings] Settings update failed: ${error}`);
                        render(message);
                        try {
                            await panel?.webview.postMessage({
                                type: 'error',
                                error: message,
                            });
                        } catch {
                            // Panel may have been disposed before error delivery.
                        }
                    },
                },
            ),
            bindWebviewLanguageRefresh(panel, () => render()),
        );
        panel.onDidChangeViewState?.((event) => {
            if (event.webviewPanel.visible && renderDirty) {
                render();
            }
        }, undefined, panelDisposables);
        panel.onDidDispose(() => {
            disposeAll(panelDisposables);
            panel = undefined;
            renderDirty = false;
            suppressConfigRender = false;
        });
        render();
    });

    const configWatcher = vscode.workspace.onDidChangeConfiguration((event) => {
        if (suppressConfigRender) {
            return;
        }
        if (affectsNonLanguageXlideSetting(event)) {
            if (panel && panel.visible !== false) {
                render();
            } else if (panel) {
                renderDirty = true;
            }
        }
    });

    return vscode.Disposable.from(command, configWatcher, {
        dispose: () => panel?.dispose(),
    });
}

function buildXlideGlobalSettingsModel(
    config: vscode.WorkspaceConfiguration,
): XlideGlobalSettingsModel {
    return {
        settings: resolvedXlideGlobalSettingsFromConfig(config),
        problems: validateXlideGlobalSettingsFromConfig(config),
        rules: allDiagnosticRuleMetadata().map(ruleOption),
    };
}

async function applyXlideGlobalSettingsMessage(
    config: vscode.WorkspaceConfiguration,
    message: XlideGlobalSettingsMessage,
): Promise<boolean> {
    if (!message || typeof message !== 'object' || typeof message.type !== 'string') {
        return false;
    }
    if (message.type === 'updateSetting') {
        if (!isXlideGlobalSettingKey(message.key)) {
            return false;
        }
        await setXlideGlobalSettingValue(config, message.key, message.value);
        return true;
    }
    if (message.type === 'resetSetting') {
        if (!isXlideGlobalSettingKey(message.key)) {
            return false;
        }
        await resetXlideGlobalSettingValue(config, message.key);
        return true;
    }
    if (message.type === 'resetAllSettings') {
        const confirmLabel = uiT('ui.webviews.globalSettings.resetAllConfirmButton');
        const choice = await vscode.window.showWarningMessage(
            uiT('ui.webviews.globalSettings.resetAllConfirm'),
            { modal: true },
            confirmLabel,
        );
        if (choice !== confirmLabel) {
            return false;
        }
        for (const key of XLIDE_GLOBAL_SETTING_KEYS) {
            await resetXlideGlobalSettingValue(config, key);
        }
        return true;
    }
    if (message.type === 'setRuleSeverityOverride') {
        if (typeof message.code !== 'string') {
            return false;
        }
        if (typeof message.severity === 'string' && message.severity.trim().length > 0) {
            await setXlideGlobalAnalysisRuleSeverityOverride(config, message.code, message.severity);
        } else {
            await clearXlideGlobalAnalysisRuleSeverityOverride(config, message.code);
        }
        return true;
    }
    return false;
}

function renderXlideGlobalSettingsHtml(
    webviewOrModel: vscode.Webview | XlideGlobalSettingsModel,
    maybeModel?: XlideGlobalSettingsModel,
    initialError?: string,
): string {
    const model = maybeModel ?? webviewOrModel as XlideGlobalSettingsModel;
    const settingProblems = settingProblemsByKey(model.problems);
    return renderStarfallWebviewHtml({
        htmlAssetPath: 'assets/webview/globalSettings.html',
        title: uiT('ui.webviews.globalSettings.title'),
        jsAssetPath: 'assets/webview/globalSettings.js',
        substitutions: {
            toastState: initialError ? ' data-state="open"' : '',
        },
        slots: {
            problemBanner: model.problems.length > 0 ? `<div class="problemBanner">${escapeHtml(model.problems.length === 1
                ? model.problems[0].message
                : uiT('ui.webviews.globalSettings.problemsNeedAttention', { count: model.problems.length }))}</div>` : '',
            sections: SETTING_SECTIONS.map((section) => renderSettingsSection(model, settingProblems, {
                id: section.id,
                title: uiT(section.titleKey),
            })).join('\n        '),
            toastText: initialError ? escapeHtml(initialError) : '',
            i18nJson: scriptJson({
                updateFailedFallback: uiT('ui.webviews.globalSettings.updateFailedFallback'),
            }),
        },
        localizedReplacements: [
            ['<h1>XLIDE Global Settings</h1>', `<h1>${escapeHtml(uiT('ui.webviews.globalSettings.title'))}</h1>`],
            ['<div class="subtitle">VS Code / Machine</div>', `<div class="subtitle">${escapeHtml(uiT('ui.webviews.globalSettings.subtitle'))}</div>`],
            ['>Reset All Settings</button>', `>${escapeHtml(uiT('ui.webviews.globalSettings.resetAll'))}</button>`],
        ],
    });
}

function renderSettingsSection(
    model: XlideGlobalSettingsModel,
    problems: ReadonlyMap<string, XlideGlobalSettingsProblem[]>,
    section: { id: XlideGlobalSettingSection; title: string },
): string {
    const cards = xlideGlobalSettingCards().filter((card) => card.section === section.id);
    return `<section class="section" aria-label="${escapeAttr(section.title)}">
        <div class="sectionHeader"><h2>${escapeHtml(section.title)}</h2></div>
        <div class="grid">
            ${cards.map((card) => renderSettingControl(model, problems, card)).join('\n            ')}
        </div>
    </section>`;
}

function renderSettingControl(
    model: XlideGlobalSettingsModel,
    problems: ReadonlyMap<string, XlideGlobalSettingsProblem[]>,
    card: XlideGlobalSettingCard,
): string {
    switch (card.control.kind) {
        case 'text':
            return renderTextSetting(model, problems, card.key, card.label);
        case 'boolean':
            return renderBooleanSetting(model, problems, card.key, card.label);
        case 'enum':
            return renderEnumSetting(model, problems, card.key, card.label, card.control.values);
        case 'severityFilter':
            return renderVisibleSeveritiesSetting(model, problems, card.key, card.label);
        case 'rulePicker':
            return renderRulePickerSetting(model, problems, card.key, card.label);
        case 'ruleSeverityOverrides':
            return renderRuleSeverityOverridesSetting(model, problems, card.key, card.label);
    }
}

function renderTextSetting(
    model: XlideGlobalSettingsModel,
    problems: ReadonlyMap<string, XlideGlobalSettingsProblem[]>,
    key: XlideGlobalSettingKey,
    title: string,
): string {
    const value = String(settingValue(model, key, ''));
    return renderSettingCard(model, problems, key, title, `
        <input data-sf="${sf('xlide-input')}" type="text" data-setting-kind="text" data-setting-key="${escapeAttr(key)}" value="${escapeAttr(value)}" aria-label="${escapeAttr(title)}">
    `);
}

function renderBooleanSetting(
    model: XlideGlobalSettingsModel,
    problems: ReadonlyMap<string, XlideGlobalSettingsProblem[]>,
    key: XlideGlobalSettingKey,
    title: string,
): string {
    const checked = settingValue<boolean>(model, key, false) === true ? ' checked' : '';
    return renderSettingCard(model, problems, key, title, `
        <label class="checkRow">
            <input type="checkbox" data-setting-kind="boolean" data-setting-key="${escapeAttr(key)}"${checked}>
            <span>${escapeHtml(title)}</span>
        </label>
    `);
}

function renderEnumSetting(
    model: XlideGlobalSettingsModel,
    problems: ReadonlyMap<string, XlideGlobalSettingsProblem[]>,
    key: XlideGlobalSettingKey,
    title: string,
    values: readonly string[],
): string {
    const current = String(settingValue(model, key, values[0] ?? ''));
    const optionLabel = (value: string): string => (
        key === 'language'
            ? xlideLanguageOptionFor(value as XlideLanguage).nativeLabel
            : settingOptionLabel(value)
    );
    const optionLang = (value: string): string => (
        key === 'language'
            ? ` lang="${escapeAttr(value)}"`
            : ''
    );
    return renderSettingCard(model, problems, key, title, `
        <select data-sf="${sf('xlide-select')}" data-setting-kind="enum" data-setting-key="${escapeAttr(key)}" aria-label="${escapeAttr(title)}"${key === 'language' ? ' dir="ltr"' : ''}>
            ${values.map((value) => `<option value="${escapeAttr(value)}"${optionLang(value)}${value === current ? ' selected' : ''}>${escapeHtml(optionLabel(value))}</option>`).join('')}
        </select>
    `);
}

function renderVisibleSeveritiesSetting(
    model: XlideGlobalSettingsModel,
    problems: ReadonlyMap<string, XlideGlobalSettingsProblem[]>,
    key: XlideGlobalSettingKey,
    title: string,
): string {
    const selected = new Set(settingValue<AnalysisSeverityFilter[]>(model, key, []));
    return renderSettingCard(model, problems, key, title, `
        <div class="severitySet">
            ${ANALYSIS_SEVERITIES.map((severity) => `<label class="severityRow">
                <input type="checkbox" data-severity-filter value="${escapeAttr(severity)}"${selected.has(severity) ? ' checked' : ''}>
                <span>${escapeHtml(settingOptionLabel(severity))}</span>
            </label>`).join('')}
        </div>
    `);
}

function renderRulePickerSetting(
    model: XlideGlobalSettingsModel,
    problems: ReadonlyMap<string, XlideGlobalSettingsProblem[]>,
    key: XlideGlobalSettingKey,
    title: string,
): string {
    const untrackedRules = new Set(settingValue<string[]>(model, key, []));
    const rows = model.rules.map((rule) => {
        const checked = untrackedRules.has(rule.code) ? ' checked' : '';
        const defaultSeverityLabel = settingOptionLabel(rule.defaultSeverity);
        const categoryLabel = ruleCategoryLabel(rule.category);
        const search = `${rule.title} ${rule.code} ${rule.category} ${categoryLabel} ${rule.defaultSeverity} ${defaultSeverityLabel}`.toLowerCase();
        return `<label class="ruleRow" data-rule-row data-search="${escapeAttr(search)}">
            <input type="checkbox" data-rule-untracked value="${escapeAttr(rule.code)}"${checked}>
            <span>
                <span class="ruleTitle">${escapeHtml(rule.title)}</span>
                <span class="code">${escapeHtml(rule.code)}</span>
            </span>
            <span class="tagSet">
                <span class="tag" data-sf="${sf('xlide-badge')}">${escapeHtml(defaultSeverityLabel)}</span>
                <span class="tag" data-sf="${sf('xlide-badge')}">${escapeHtml(categoryLabel)}</span>
            </span>
        </label>`;
    }).join('');
    return renderSettingCard(model, problems, key, title, `
        <div class="ruleTools">
            <input data-sf="${sf('xlide-input')}" type="search" id="ruleSearch" dir="auto" aria-label="${escapeAttr(uiT('ui.webviews.globalSettings.searchRulesAria'))}" placeholder="${escapeAttr(uiT('ui.webviews.globalSettings.searchRulesPlaceholder'))}">
        </div>
        <div class="ruleList" id="ruleList" aria-label="${escapeAttr(title)}">
            ${rows || `<div data-sf="${sf('xlide-empty', 'compact')}">${escapeHtml(uiT('ui.webviews.globalSettings.noRules'))}</div>`}
        </div>
    `, 'wide');
}

function renderRuleSeverityOverridesSetting(
    model: XlideGlobalSettingsModel,
    problems: ReadonlyMap<string, XlideGlobalSettingsProblem[]>,
    key: XlideGlobalSettingKey,
    title: string,
): string {
    const overrides = settingValue<Record<string, DiagnosticSeverityOverride>>(model, key, {});
    const rules = model.rules
        .filter((rule) => rule.allowedSeverityOverrides.length > 0)
        .sort((left, right) => left.title.localeCompare(right.title) || left.code.localeCompare(right.code));
    const rows = rules.map((rule) => `<div class="overrideRow">
        <div>
            <div class="ruleTitle">${escapeHtml(rule.title)}</div>
            <div class="code">${escapeHtml(rule.code)}</div>
        </div>
        <select data-sf="${sf('xlide-select')}" data-rule-severity data-rule-code="${escapeAttr(rule.code)}" aria-label="${escapeAttr(uiT('ui.webviews.globalSettings.severityOverrideAria', { title: rule.title }))}">
            <option value=""${overrides[rule.code] ? '' : ' selected'}>${escapeHtml(uiT('ui.webviews.globalSettings.defaultSeverity', { severity: settingOptionLabel(rule.defaultSeverity) }))}</option>
            ${rule.allowedSeverityOverrides.map((severity) => `<option value="${escapeAttr(severity)}"${overrides[rule.code] === severity ? ' selected' : ''}>${escapeHtml(settingOptionLabel(severity))}</option>`).join('')}
        </select>
    </div>`).join('');
    return renderSettingCard(model, problems, key, title, `
        <div class="overrideList" id="overrideList">
            ${rows || `<div data-sf="${sf('xlide-empty', 'compact')}">${escapeHtml(uiT('ui.webviews.globalSettings.noSeverityOverrides'))}</div>`}
        </div>
    `, 'wide');
}

function renderSettingCard(
    model: XlideGlobalSettingsModel,
    problems: ReadonlyMap<string, XlideGlobalSettingsProblem[]>,
    key: XlideGlobalSettingKey,
    title: string,
    body: string,
    extraClass = '',
): string {
    const fullKey = `xlide.${key}`;
    const cardProblems = problems.get(fullKey) ?? [];
    const description = xlideGlobalSettingCards().find((c) => c.key === key)?.description;
    const infoBubble = description
        ? `<span class="infoBubble" tabindex="0" role="img" aria-label="${escapeAttr(description)}" title="${escapeAttr(description)}">i</span>`
        : '';
    const extraAttr = extraClass ? ` class="${escapeAttr(extraClass)}"` : '';
    return `<section${extraAttr} data-sf="${sf('xlide-card')}" data-setting-card="${escapeAttr(fullKey)}">
        <div class="cardHeader" data-sf="${sfSlot<'xlide-card'>('@header')}">
            <div class="titleBlock">
                <h3>${escapeHtml(title)}${infoBubble}</h3>
                <div class="source">${escapeHtml(uiT('ui.webviews.globalSettings.sourcePrefix', { source: sourceLabel(settingSource(model, key)) }))}</div>
            </div>
            <button data-sf="${sf('xlide-btn', 'compact')}" type="button" data-reset-setting="${escapeAttr(key)}">${escapeHtml(uiT('ui.webviews.globalSettings.reset'))}</button>
        </div>
        <div class="cardBody" data-sf="${sfSlot<'xlide-card'>('@body')}">
            ${body}
            ${cardProblems.map((problem) => `<div class="problem">${escapeHtml(problem.message)}</div>`).join('')}
        </div>
    </section>`;
}

function ruleOption(rule: DiagnosticRuleMetadata): XlideGlobalSettingsRuleOption {
    return {
        code: rule.code,
        title: rule.title,
        category: rule.category,
        defaultSeverity: rule.defaultSeverity,
        diagnosticKind: rule.diagnosticKind,
        source: rule.source,
        allowedSeverityOverrides: allowedDiagnosticSeverityOverridesForCode(rule.code),
    };
}

function settingValue<T>(
    model: XlideGlobalSettingsModel,
    key: XlideGlobalSettingKey,
    fallback: T,
): T {
    const setting = model.settings.find((entry) => entry.key === `xlide.${key}`);
    return setting ? setting.value as T : fallback;
}

function settingSource(
    model: XlideGlobalSettingsModel,
    key: XlideGlobalSettingKey,
): ResolvedXlideGlobalSetting<unknown>['source'] {
    return model.settings.find((entry) => entry.key === `xlide.${key}`)?.source ?? 'unknown';
}

function settingProblemsByKey(
    problems: readonly XlideGlobalSettingsProblem[],
): ReadonlyMap<string, XlideGlobalSettingsProblem[]> {
    const byKey = new Map<string, XlideGlobalSettingsProblem[]>();
    for (const problem of problems) {
        const existing = byKey.get(problem.key) ?? [];
        existing.push(problem);
        byKey.set(problem.key, existing);
    }
    return byKey;
}

function sourceLabel(source: ResolvedXlideGlobalSetting<unknown>['source']): string {
    switch (source) {
        case 'machine':
            return uiT('ui.webviews.globalSettings.source.machine');
        case 'default':
            return uiT('ui.webviews.globalSettings.source.default');
        default:
            return uiT('ui.webviews.globalSettings.source.unknown');
    }
}

function ruleCategoryLabel(category: string): string {
    switch (category) {
        case 'syntax':
            return uiT('ui.webviews.globalSettings.ruleCategory.syntax');
        case 'lexer':
            return uiT('ui.webviews.globalSettings.ruleCategory.lexer');
        case 'parser':
            return uiT('ui.webviews.globalSettings.ruleCategory.parser');
        case 'realtime-recovery':
            return uiT('ui.webviews.globalSettings.ruleCategory.realtimeRecovery');
        case 'declaration':
            return uiT('ui.webviews.globalSettings.ruleCategory.declaration');
        case 'semantic':
            return uiT('ui.webviews.globalSettings.ruleCategory.semantic');
        case 'project-symbol':
            return uiT('ui.webviews.globalSettings.ruleCategory.projectSymbol');
        case 'module-kind':
            return uiT('ui.webviews.globalSettings.ruleCategory.moduleKind');
        case 'office-host':
            return uiT('ui.webviews.globalSettings.ruleCategory.officeHost');
        case 'style':
            return uiT('ui.webviews.globalSettings.ruleCategory.style');
        default:
            return category;
    }
}

function settingOptionLabel(value: string): string {
    const key = `ui.webviews.globalSettings.option.${value}`;
    return Object.prototype.hasOwnProperty.call(CANONICAL_UI_WEBVIEWS_MESSAGES, key)
        ? uiT(key)
        : titleCase(value);
}

function isXlideGlobalSettingKey(value: unknown): value is XlideGlobalSettingKey {
    return typeof value === 'string' && SETTING_KEY_SET.has(value);
}

function titleCase(value: string): string {
    return value
        // Split camelCase (lastState -> last State) before splitting on separators.
        .replace(/([a-z0-9])([A-Z])/g, '$1 $2')
        .split(/[\s._-]+/)
        .filter((part) => part.length > 0)
        .map((part) => part.charAt(0).toUpperCase() + part.slice(1))
        .join(' ');
}

export {
    applyXlideGlobalSettingsMessage,
    buildXlideGlobalSettingsModel,
    registerXlideGlobalSettingsWebview,
    renderXlideGlobalSettingsHtml,
    
    
};
