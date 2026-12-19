import { runPowerShell } from './util/powershell';
import { OFFICE_HOST_APPS as PROBE_HOSTS, type OfficeHostApp } from './officeHostApps';
import { uiT } from './uiI18n';
import './uiI18nWebviewsCatalog';

export type OfficeComAvailabilityState = 'installed' | 'missing' | 'blocked' | 'unknown';

/** The Office applications the test host can drive; the probe checks the one
 * the file's container belongs to. */
export type ComProbeHostApp = OfficeHostApp;

export interface OfficeComAvailabilityStatus {
    state: OfficeComAvailabilityState;
    title: string;
    description: string;
    canRun: boolean;
}

const OFFICE_COM_PROBE_TIMEOUT_MS = 4000;

export function officeComProbePowerShellScript(hostApp: ComProbeHostApp = 'excel'): string {
    return [
        '$ErrorActionPreference = "Stop"',
        `$type = [type]::GetTypeFromProgID("${PROBE_HOSTS[hostApp].progId}")`,
        'if ($null -eq $type) { [Console]::Out.WriteLine("XLIDE_OFFICE_COM_MISSING"); exit 2 }',
        '[Console]::Out.WriteLine("XLIDE_OFFICE_COM_OK")',
    ].join('\n');
}

export function officeComAvailabilityFromProbe(
    platform: NodeJS.Platform,
    exitCode: number | null,
    stdout: string,
    stderr: string,
    hostApp: ComProbeHostApp = 'excel',
): OfficeComAvailabilityStatus {
    const noun = PROBE_HOSTS[hostApp].noun;
    if (platform !== 'win32') {
        return {
            state: 'blocked',
            title: uiT('ui.webviews.officeCom.blocked.title', { host: noun }),
            description: uiT('ui.webviews.officeCom.blocked.description', { host: noun }),
            canRun: false,
        };
    }

    if (exitCode === 0 && /XLIDE_OFFICE_COM_OK/.test(stdout)) {
        return {
            state: 'installed',
            title: uiT('ui.webviews.officeCom.installed.title', { host: noun }),
            description: uiT('ui.webviews.officeCom.installed.description', { host: noun }),
            canRun: true,
        };
    }

    if (exitCode === 2 || /XLIDE_OFFICE_COM_MISSING/.test(stdout)) {
        return {
            state: 'missing',
            title: uiT('ui.webviews.officeCom.missing.title', { host: noun }),
            description: uiT('ui.webviews.officeCom.missing.description', { host: noun }),
            canRun: false,
        };
    }

    const detail = stderr.trim() || stdout.trim() || uiT('ui.webviews.officeCom.powerShellExited', {
        code: exitCode ?? uiT('ui.webviews.officeCom.unknownCode'),
    });
    return {
        state: 'unknown',
        title: uiT('ui.webviews.officeCom.failed.title', { host: noun }),
        description: uiT('ui.webviews.officeCom.failed.description', { host: noun, detail }),
        canRun: false,
    };
}

export async function checkOfficeComAvailability(
    platform: NodeJS.Platform = process.platform,
    hostApp: ComProbeHostApp = 'excel',
): Promise<OfficeComAvailabilityStatus> {
    const noun = PROBE_HOSTS[hostApp].noun;
    if (platform !== 'win32') {
        return officeComAvailabilityFromProbe(platform, null, '', '', hostApp);
    }

    const probe = await runPowerShell({
        script: officeComProbePowerShellScript(hostApp),
        timeoutMs: OFFICE_COM_PROBE_TIMEOUT_MS,
    }).result;
    if (probe.timedOut) {
        return {
            state: 'unknown',
            title: uiT('ui.webviews.officeCom.timedOut.title', { host: noun }),
            description: uiT('ui.webviews.officeCom.timedOut.description', { host: noun }),
            canRun: false,
        };
    }
    if (probe.spawnError) {
        return {
            state: 'unknown',
            title: uiT('ui.webviews.officeCom.failed.title', { host: noun }),
            description: uiT('ui.webviews.officeCom.spawnFailed.description', {
                host: noun,
                message: probe.spawnError.message,
            }),
            canRun: false,
        };
    }
    return officeComAvailabilityFromProbe(
        platform,
        probe.code,
        probe.stdoutLines.join('\n'),
        probe.stderrLines.join('\n'),
        hostApp,
    );
}
