import * as vscode from 'vscode';
import * as path from 'path';
import { projectIdentityKey } from './projectIdentity';
import { enginePriming } from './enginePriming';
import { hostPlatform } from './vba/hostPlatform';
import { assertProjectAccess, isProjectAccessLocked, unlockProject } from './vba/projectService';
import { uiT } from './uiI18n';
import './uiI18nCommandsCatalog';

// Explorer, editors and agents can arrive together; one user prompt per file.
const pending = new Map<string, Promise<void>>();
const unlocked = new vscode.EventEmitter<string>();
/** Raised only after successful authorization; listeners receive no password. */
export const onDidUnlockVbaProject = unlocked.event;

export async function ensureProjectPassword(filePath: string, allowMissing = false): Promise<void> {
    await enginePriming.prime([filePath]);
    if (allowMissing && !hostPlatform().exists(filePath)) { return; }
    if (!isProjectAccessLocked(filePath)) { return; }
    const key = projectIdentityKey(filePath);
    const existing = pending.get(key);
    if (existing) {
        await existing;
        assertProjectAccess(filePath);
        return;
    }
    const request = promptForPassword(filePath);
    pending.set(key, request);
    try { await request; }
    finally { pending.delete(key); }
    // Recheck current protection after an async prompt/shared wait.
    assertProjectAccess(filePath);
}

async function promptForPassword(filePath: string): Promise<void> {
    let incorrect = false;
    while (isProjectAccessLocked(filePath)) {
        const name = path.basename(filePath);
        let password = await vscode.window.showInputBox({
            title: uiT('ui.commands.password.title'),
            prompt: incorrect
                ? uiT('ui.commands.password.promptRetry', { name })
                : uiT('ui.commands.password.prompt', { name }),
            password: true,
            ignoreFocusOut: true,
        });
        if (password === undefined) { throw new vscode.CancellationError(); }
        try {
            await enginePriming.prime([filePath]);
            if (unlockProject(filePath, password)) { unlocked.fire(filePath); return; }
        // eslint-disable-next-line no-useless-assignment
        } finally { password = undefined; }
        incorrect = true;
    }
}
