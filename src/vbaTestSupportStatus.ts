import type { ProjectEngine } from './projectEngine';
import {
    normalizeVbaTestSupportModuleSource,
    XLIDE_ASSERT_MODULE_NAME,
    XLIDE_ASSERT_MODULE_SOURCE,
} from './vbaTestSupportModule';
import { errorMessage } from './util/errors';
import { containerAppNameForPath } from './macroContainerUi';
import { uiT } from './uiI18n';
import './uiI18nWebviewsCatalog';

export interface VbaTestSupportStatus {
    state: 'missing' | 'blocked' | 'installed' | 'outdated' | 'unknown';
    title: string;
    description: string;
    actionLabel: string;
    canInstall: boolean;
    canRun: boolean;
}

/** The project's module named like the bundled test support module, whatever its kind. */
export async function findVbaTestSupportModule(
    bridge: ProjectEngine,
    filePath: string,
): Promise<{ name: string; type: string } | undefined> {
    const modules = await bridge.call<Array<{ name: string; type: string }>>(
        'listModules',
        { path: filePath },
    );
    return modules.find(
        (module) => module.name.toLowerCase() === XLIDE_ASSERT_MODULE_NAME.toLowerCase(),
    );
}

export async function getVbaTestSupportStatus(
    bridge: ProjectEngine,
    filePath: string,
): Promise<VbaTestSupportStatus> {
    try {
        const existing = await findVbaTestSupportModule(bridge, filePath);
        if (!existing) {
            return {
                state: 'missing',
                title: uiT('ui.webviews.vbaTestSupport.missing.title'),
                description: uiT('ui.webviews.vbaTestSupport.missing.description'),
                actionLabel: uiT('ui.webviews.vbaTestSupport.missing.action'),
                canInstall: true,
                canRun: false,
            };
        }
        if (existing.type !== 'standard') {
            return {
                state: 'blocked',
                title: uiT('ui.webviews.vbaTestSupport.blocked.title', { moduleName: XLIDE_ASSERT_MODULE_NAME }),
                description: uiT('ui.webviews.vbaTestSupport.blocked.description', {
                    moduleName: XLIDE_ASSERT_MODULE_NAME,
                    moduleType: existing.type,
                }),
                actionLabel: uiT('ui.webviews.vbaTestSupport.blocked.action'),
                canInstall: false,
                canRun: false,
            };
        }

        const current = await bridge.call<{ source?: string } | string>(
            'readModule',
            { path: filePath, module: existing.name },
        );
        const installed = normalizeVbaTestSupportModuleSource(moduleSourceFromReadResult(current)) ===
            normalizeVbaTestSupportModuleSource(XLIDE_ASSERT_MODULE_SOURCE);
        if (installed) {
            return {
                state: 'installed',
                title: uiT('ui.webviews.vbaTestSupport.installed.title'),
                description: uiT('ui.webviews.vbaTestSupport.installed.description', {
                    hostApp: containerAppNameForPath(filePath),
                }),
                actionLabel: uiT('ui.webviews.vbaTestSupport.installed.action'),
                canInstall: false,
                canRun: true,
            };
        }
        return {
            state: 'outdated',
            title: uiT('ui.webviews.vbaTestSupport.outdated.title'),
            description: uiT('ui.webviews.vbaTestSupport.outdated.description'),
            actionLabel: uiT('ui.webviews.vbaTestSupport.outdated.action'),
            canInstall: true,
            canRun: false,
        };
    } catch (err) {
        const message = errorMessage(err);
        return {
            state: 'unknown',
            title: uiT('ui.webviews.vbaTestSupport.unknown.title'),
            description: uiT('ui.webviews.vbaTestSupport.unknown.description', { message }),
            actionLabel: uiT('ui.webviews.vbaTestSupport.unknown.action'),
            canInstall: false,
            canRun: false,
        };
    }
}

function moduleSourceFromReadResult(result: { source?: string } | string): string {
    return typeof result === 'string' ? result : result.source ?? '';
}
