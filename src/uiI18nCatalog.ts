// Barrel that registers all canonical English (`en`) UI message catalogs for
// `xlide_vscode`-specific surfaces (`ui.views.*`, `ui.webviews.*`,
// `ui.commands.*`, and `ui.extension.*`).

import './uiI18nViewsCatalog';
import './uiI18nWebviewsCatalog';
import './uiI18nCommandsCatalog';
import './uiI18nPolishBatch1Catalog';
import './uiI18nPolishBatch2Catalog';
import './uiI18nPolishBatch3Catalog';
import { registerCanonicalUiMessages } from './uiI18n';

const CANONICAL_UI_EXTENSION_MESSAGES: Readonly<Record<string, string>> = {
    'ui.extension.agentReviewOne': '1 agent edit awaiting review',
    'ui.extension.agentReviewMany': '{count} agent edits awaiting review',
    'ui.extension.explorerViewPersistWarning': 'XLIDE: the explorer view changed for this window, but could not be saved. Reloading the window restores saving.',
    'ui.extension.reloadWindow': 'Reload Window',
    'ui.extension.sort.asInCode': 'As in Code',
    'ui.extension.sort.asInCodeDescription': 'the order they are written in',
    'ui.extension.sort.byName': 'By Name',
    'ui.extension.sort.byKind': 'By Kind',
    'ui.extension.sort.byKindExplorerDescription': 'Constants, Enums, Types, Subs, Functions, then Properties',
    'ui.extension.sort.byKindOutlineDescription': 'Constants, Variables, Enums, Types, Events, Declares, Subs, Functions, then Properties',
    'ui.extension.sort.byVisibility': 'By Visibility',
    'ui.extension.sort.byVisibilityDescription': 'Public, Friend, then Private',
    'ui.extension.sort.explorerPlaceholder': 'Sort module members',
    'ui.extension.sort.outlinePlaceholder': 'Sort XLIDE Outline symbols',
};

registerCanonicalUiMessages(CANONICAL_UI_EXTENSION_MESSAGES);
