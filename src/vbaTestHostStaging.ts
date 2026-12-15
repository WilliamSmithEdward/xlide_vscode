import * as fs from 'fs';
import * as path from 'path';
import type { ProjectEngine } from './projectEngine';
import type { VbaTestCase } from './vbaTestRunner';
import {
    buildOwnedReadOnlyTestHostScript,
    vbaTestHostPlanItems,
    type VbaTestHostApp,
} from './vbaTestOfficeHost';
import {
    buildVbaTestDirectRunnerModule,
    buildVbaTestDispatchModule,
    XLIDE_TEST_DISPATCH_MODULE_NAME,
} from './vbaTestRunnerModuleCodegen';
import { createVbaTestHostTempDir } from './vbaTestTempFiles';
import {
    XLIDE_ASSERT_MODULE_NAME,
    XLIDE_ASSERT_MODULE_SOURCE,
} from './vbaTestSupportModule';
import { errorMessage } from './util/errors';
import { revokeVbaProjectAuthorization } from './vba/projectProtection';

export interface VbaTestHostStagingOptions {
    failFast?: boolean;
    /** Which Office application hosts the run. Defaults to Excel. */
    hostApp?: VbaTestHostApp;
    log: (message: string) => void;
}

export interface VbaTestHostStaging {
    tempFilePath: string;
    hostScriptPath: string;
    /** Best-effort async removal of the staging dir; idempotent, retries once. */
    dispose(): void;
}

/**
 * Stages the owned read-only Excel test host run in a private temp dir: copies
 * the workbook, injects the XlideAssert support module and a uniquely named
 * direct-call dispatcher module via the workbook engine, and writes the
 * generated run-vba-tests.ps1 host script. On staging failure the temp dir is
 * removed before the error propagates.
 */
export async function stageOwnedReadOnlyTestHost(
    bridge: ProjectEngine,
    filePath: string,
    tests: readonly VbaTestCase[],
    options: VbaTestHostStagingOptions,
): Promise<VbaTestHostStaging> {
    const hostScriptDir = await createVbaTestHostTempDir();
    const tempFilePath = path.join(hostScriptDir, path.basename(filePath));
    const hostScriptPath = path.join(hostScriptDir, 'run-vba-tests.ps1');
    const runnerModuleName = `XlideRun${Date.now().toString(36).slice(-8)}`;
    try {
        await fs.promises.copyFile(filePath, tempFilePath);
        // Each run stages a new copy, which would otherwise ask again for a
        // protected project's password.
        await bridge.call('shareProjectAccess', { path: filePath, copy: tempFilePath });
        await bridge.call<{ ok?: boolean; signatureDropped?: boolean }>('writeModule', {
            path: tempFilePath,
            module: XLIDE_ASSERT_MODULE_NAME,
            source: XLIDE_ASSERT_MODULE_SOURCE,
            kind: 'standard',
        });
        await bridge.call<{ ok?: boolean; signatureDropped?: boolean }>('writeModule', {
            path: tempFilePath,
            module: runnerModuleName,
            source: buildVbaTestDirectRunnerModule(tests, runnerModuleName),
            kind: 'standard',
        });
        // The by-name dispatcher lets XlideAssert.Throws/DoesNotThrow run
        // their targets as direct calls, which behaves identically on every
        // host (Word never propagates a Run-target's error to the caller).
        const stagedModules = await bridge.call<Array<{ name: string; type?: string; source?: string }>>(
            'readModules',
            { path: tempFilePath, full: true },
        );
        await bridge.call<{ ok?: boolean; signatureDropped?: boolean }>('writeModule', {
            path: tempFilePath,
            module: XLIDE_TEST_DISPATCH_MODULE_NAME,
            source: buildVbaTestDispatchModule(stagedModules),
            kind: 'standard',
        });
        const script = buildOwnedReadOnlyTestHostScript(
            tempFilePath,
            vbaTestHostPlanItems(tests),
            { failFast: options.failFast, runnerModuleName, hostApp: options.hostApp },
        );
        // BOM required: Windows PowerShell 5.1 reads a BOM-less .ps1 in the
        // system ANSI code page, which mojibakes any non-ASCII byte in the
        // script - the staged workbook path under a non-ASCII Windows user
        // name, or unicode module and test names in the embedded plan.
        await fs.promises.writeFile(hostScriptPath, '\ufeff' + script, 'utf8');
    } catch (err) {
        revokeVbaProjectAuthorization(tempFilePath);
        try {
            await fs.promises.rm(hostScriptDir, { recursive: true, force: true });
        } catch {
            // Best-effort cleanup only.
        }
        throw err;
    }

    let disposed = false;
    const dispose = () => {
        if (disposed) {
            return;
        }
        disposed = true;
        revokeVbaProjectAuthorization(tempFilePath);
        void fs.promises.rm(hostScriptDir, { recursive: true, force: true }).catch((err) => {
            const message = errorMessage(err);
            options.log(`[runVbaTests] Could not delete temporary host script: ${message}`);
            setTimeout(() => {
                void fs.promises.rm(hostScriptDir, { recursive: true, force: true }).catch(() => {
                    // Best-effort cleanup only.
                });
            }, 1000);
        });
    };

    return { tempFilePath, hostScriptPath, dispose };
}
