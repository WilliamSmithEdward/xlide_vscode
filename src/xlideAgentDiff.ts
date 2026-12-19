// Review surface for AI-agent module writes.
//
// When Copilot (or any agent) writes VBA through xlide_writeModule, the edit
// never passes through the editor's edit pipeline, so Copilot's own
// keep/undo review cannot see it and no diff appears anywhere. VS Code's
// chat review tracks only the built-in file-edit tools, and no public API
// lets an extension tool's edits join it, so XLIDE supplies the same
// contract from its side using native surfaces only - no notifications:
// the write's before-image is kept, a diff opens quietly beside the chat
// (before <-> the live module document), and the XLIDE tree badges the
// module with inline Keep / Revert actions until the user decides. Revert
// restores the before-image through the audited write path - or removes
// the module when the agent's write created it. Later writes through any
// XLIDE path (editor saves included - Copilot's document edits arrive that
// way) keep the pending review tracking the live content, so Revert stays
// offered; only content that drifted outside every XLIDE write path makes
// it refuse.

import * as vscode from 'vscode';
import { decodeModuleUri, encodeModuleUri, moduleIdentityKey, projectIdentityKey } from './xlideFileSystem';
import { decodePowerQueryUri, encodePowerQueryUri } from './powerQuery/pqFileSystem';
import { errorMessage } from './util/errors';
import { evictOldest } from './util/boundedMap';
import { uiT } from './uiI18n';
import './uiI18nCommandsCatalog';

export const XLIDE_AGENT_BEFORE_SCHEME = 'xlide-vba-before';

const PQ_AGENT_REVIEW_PREFIX = 'pq:';

/** Namespaces a Power Query name inside the pending-review store so it never collides with a VBA module name. */
export function pqAgentReviewKey(queryName: string): string {
    return `${PQ_AGENT_REVIEW_PREFIX}${queryName}`;
}

export function isPqAgentReviewKey(moduleName: string): boolean {
    return moduleName.startsWith(PQ_AGENT_REVIEW_PREFIX);
}

export function pqQueryNameFromReviewKey(moduleName: string): string {
    return isPqAgentReviewKey(moduleName) ? moduleName.slice(PQ_AGENT_REVIEW_PREFIX.length) : moduleName;
}

export interface AgentWriteRecord {
    before: string;
    /** False when the agent's write created the module; revert then deletes it. */
    beforeExisted: boolean;
    after: string;
}

const beforeImages = new Map<string, string>();
let writeCounter = 0;

// ---------------------------------------------------------------- pending

/** Agent writes awaiting a Keep/Revert decision, keyed by module identity.
 * The XLIDE tree badges these until the user resolves them. */
const pendingReviews = new Map<string, AgentWriteRecord>();
/** The project and module each pending key names, so the tree can ask per project. */
const pendingIdentities = new Map<string, { filePath: string; moduleName: string }>();
const pendingEmitter = new vscode.EventEmitter<{ filePath: string; moduleName: string }>();

/** Fires when a module gains or loses a pending agent review. */
export const onDidChangePendingAgentReviews = pendingEmitter.event;

function pendingKey(filePath: string, moduleName: string): string {
    return `${projectIdentityKey(filePath)}::${moduleIdentityKey(moduleName)}`;
}

function setPending(filePath: string, moduleName: string, record: AgentWriteRecord): void {
    const key = pendingKey(filePath, moduleName);
    pendingReviews.set(key, record);
    pendingIdentities.set(key, { filePath, moduleName });
}

function deletePending(filePath: string, moduleName: string): boolean {
    const key = pendingKey(filePath, moduleName);
    pendingIdentities.delete(key);
    return pendingReviews.delete(key);
}

export function hasPendingAgentReview(filePath: string, moduleName: string): boolean {
    return pendingReviews.has(pendingKey(filePath, moduleName));
}

/** The modules in one project an agent wrote and nobody has kept or reverted. */
export function pendingAgentReviewModules(filePath: string): string[] {
    const project = projectIdentityKey(filePath);
    const out: string[] = [];
    for (const identity of pendingIdentities.values()) {
        if (projectIdentityKey(identity.filePath) === project) {
            out.push(identity.moduleName);
        }
    }
    return out;
}

/** Agent writes awaiting a Keep or Revert decision, across every project. */
export function pendingAgentReviewCount(): number {
    return pendingReviews.size;
}

/** Every module awaiting a decision, across every project, for Keep All and Revert All. */
export function pendingAgentReviews(): Array<{ filePath: string; moduleName: string }> {
    return [...pendingIdentities.values()].map((identity) => ({ ...identity }));
}

function resolvePendingAgentReview(filePath: string, moduleName: string): void {
    if (deletePending(filePath, moduleName)) {
        pendingEmitter.fire({ filePath, moduleName });
    }
    // A write after this starts a new review, which the diff on screen, if
    // one is left, does not show.
    if (presentedReview === pendingKey(filePath, moduleName)) {
        presentedReview = undefined;
    }
}

/**
 * Closes the review diffs XLIDE opened for a module, once the change they show
 * is gone: the module was deleted, or its text is back to what it was before
 * the agent wrote. That is how an agent's throwaway work ends - a scratch
 * module it creates and deletes, a temporary edit it undoes - and the diff
 * stayed open after, titled for a module that no longer existed or showing no
 * difference at all. A diff with unsaved edits in it is left alone. True when
 * there was a diff to close.
 */
function closeAgentReviewDiffs(filePath: string, moduleName: string): boolean {
    const project = projectIdentityKey(filePath);
    const isPq = isPqAgentReviewKey(moduleName);
    const targetName = moduleIdentityKey(isPq ? pqQueryNameFromReviewKey(moduleName) : moduleName);
    const shows = (uri: vscode.Uri): boolean => {
        try {
            if (isPq) {
                const decoded = decodePowerQueryUri(uri);
                return Boolean(decoded)
                    && projectIdentityKey(decoded!.projectPath) === project
                    && moduleIdentityKey(decoded!.queryName) === targetName;
            }
            const decoded = decodeModuleUri(uri);
            return projectIdentityKey(decoded.projectPath) === project
                && moduleIdentityKey(decoded.moduleName) === targetName;
        } catch {
            return false;
        }
    };
    const tabs = vscode.window.tabGroups.all
        .flatMap((group) => group.tabs)
        .filter((tab) => tab.input instanceof vscode.TabInputTextDiff
            && tab.input.original.scheme === XLIDE_AGENT_BEFORE_SCHEME
            && !tab.isDirty
            && shows(tab.input.modified));
    if (tabs.length === 0) {
        return false;
    }
    // Best-effort, as opening it was: a tab that does not close stays as it
    // always did.
    void Promise.resolve(vscode.window.tabGroups.close(tabs, true)).catch(() => undefined);
    return true;
}

/** Serves the frozen before-images the diff view's left side reads. */
export function registerAgentDiffProvider(): vscode.Disposable {
    const provider = vscode.workspace.registerTextDocumentContentProvider(XLIDE_AGENT_BEFORE_SCHEME, {
        provideTextDocumentContent(uri: vscode.Uri): string {
            return beforeImages.get(uri.toString()) ?? '';
        },
    });
    return {
        dispose(): void {
            if (presenterTimer !== undefined) {
                clearTimeout(presenterTimer);
                presenterTimer = undefined;
            }
            provider.dispose();
        },
    };
}

export function agentWriteDiffsEnabled(): boolean {
    return vscode.workspace
        .getConfiguration('xlide')
        .get<boolean>('agent.showWriteDiffs', true) === true;
}

export interface AgentWriteReviewDeps {
    /** Reads the module's current full source. */
    readModuleSource(filePath: string, moduleName: string): Promise<string>;
    /** Writes module source through the normal audited path. */
    writeModuleSource(filePath: string, moduleName: string, source: string): Promise<void>;
    /** Deletes the module through the normal audited path. */
    deleteModule(filePath: string, moduleName: string): Promise<void>;
    /** Optional Power Query handlers for pending agent reviews on `.pq` queries. */
    readPowerQueryFormula?(filePath: string, queryName: string): Promise<string>;
    writePowerQueryFormula?(filePath: string, queryName: string, formula: string): Promise<void>;
    deletePowerQuery?(filePath: string, queryName: string): Promise<void>;
}

/**
 * Registers an agent write for review and opens its diff. Stacked writes to
 * the same module merge: the review always compares against the state before
 * the agent's FIRST unreviewed write, so a revert restores what the user
 * last had, not the agent's own intermediate version.
 */
export async function presentAgentModuleWrite(
    filePath: string,
    moduleName: string,
    record: AgentWriteRecord,
): Promise<void> {
    const key = pendingKey(filePath, moduleName);
    const existing = pendingReviews.get(key);
    const merged: AgentWriteRecord = existing
        ? { before: existing.before, beforeExisted: existing.beforeExisted, after: record.after }
        : record;
    if (
        merged.beforeExisted &&
        normalizeForCompare(merged.before) === normalizeForCompare(merged.after)
    ) {
        // The write landed back on the pre-agent original - the agent undid
        // itself, or rewrote identical content. Nothing is left to review, and
        // a no-op diff would only mislead.
        resolvePendingAgentReview(filePath, moduleName);
        closeAgentReviewDiffs(filePath, moduleName);
        return;
    }
    setPending(filePath, moduleName, merged);
    pendingEmitter.fire({ filePath, moduleName });
    await presentReview(filePath, moduleName);
}

/**
 * How long agent writes must pause before the next review opens. A burst of
 * writes - one tool call writing several modules, or calls made in parallel
 * across files - opens the first write's review at once and the latest one's
 * when the writes stop, not one per write. Each opening takes the active
 * editor, so one per write sent the editor, the status bar and the tree back
 * and forth between the files being written for as long as the agent kept
 * writing (issue #172). The diff opens as a preview, which keeps only the last
 * one anyway, so a burst still ends on the same review; every write in it
 * stays badged in the tree.
 */
export const AGENT_REVIEW_SETTLE_MS = 750;

let presenterTimer: ReturnType<typeof setTimeout> | undefined;
/** The review this presenter last opened, as its pending key. */
let presentedReview: string | undefined;
/** The latest write held back while a burst is under way. */
let heldReview: { filePath: string; moduleName: string } | undefined;

function presentReview(filePath: string, moduleName: string): Promise<void> {
    if (presenterTimer === undefined) {
        presentedReview = pendingKey(filePath, moduleName);
        presenterTimer = setTimeout(openHeldReview, AGENT_REVIEW_SETTLE_MS);
        return openAgentReviewDiff(filePath, moduleName);
    }
    heldReview = { filePath, moduleName };
    clearTimeout(presenterTimer);
    presenterTimer = setTimeout(openHeldReview, AGENT_REVIEW_SETTLE_MS);
    return Promise.resolve();
}

function openHeldReview(): void {
    presenterTimer = undefined;
    const held = heldReview;
    heldReview = undefined;
    // The review already showing needs no second opening: its live side has
    // followed every write since. A module kept, reverted or deleted since its
    // write has no review left to open.
    if (!held
        || pendingKey(held.filePath, held.moduleName) === presentedReview
        || !hasPendingAgentReview(held.filePath, held.moduleName)) {
        return;
    }
    presentedReview = pendingKey(held.filePath, held.moduleName);
    presenterTimer = setTimeout(openHeldReview, AGENT_REVIEW_SETTLE_MS);
    void openAgentReviewDiff(held.filePath, held.moduleName);
}

/** Forgets any burst under way, so one test's writes cannot hold back the next's. */
export function resetAgentReviewPresenterForTests(): void {
    if (presenterTimer !== undefined) {
        clearTimeout(presenterTimer);
    }
    presenterTimer = undefined;
    presentedReview = undefined;
    heldReview = undefined;
}

/**
 * Records a module write that did not present its own review: an editor save
 * (Copilot's document edits arrive that way too), a module-sync import, any
 * programmatic write. A pending review keeps tracking the live module - its
 * after-image follows the new content, so Revert stays offered and still
 * restores the pre-agent original the diff shows it discarding. Content that
 * lands back on the before-image resolves the review: nothing left to decide.
 */
export function trackModuleWriteForAgentReview(
    filePath: string,
    moduleName: string,
    newSource: string,
): void {
    const key = pendingKey(filePath, moduleName);
    const record = pendingReviews.get(key);
    if (!record) {
        return;
    }
    if (
        record.beforeExisted &&
        normalizeForCompare(newSource) === normalizeForCompare(record.before)
    ) {
        resolvePendingAgentReview(filePath, moduleName);
        closeAgentReviewDiffs(filePath, moduleName);
        return;
    }
    pendingReviews.set(key, { ...record, after: newSource });
}

/**
 * Opens the before/current diff for a module's pending agent write - also
 * the tree's "Review Agent Change" action. No-op when nothing is pending.
 */
export async function openAgentReviewDiff(filePath: string, moduleName: string): Promise<void> {
    const record = pendingReviews.get(pendingKey(filePath, moduleName));
    if (!record) {
        return;
    }
    const isPq = isPqAgentReviewKey(moduleName);
    const displayName = isPq ? `${pqQueryNameFromReviewKey(moduleName)}.pq` : moduleName;
    const liveUri = isPq
        ? encodePowerQueryUri(filePath, pqQueryNameFromReviewKey(moduleName))
        : encodeModuleUri(filePath, moduleName);
    // A fresh URI per view: an older diff tab keeps showing its own frozen
    // before-image instead of silently changing under the reader. The
    // counter rides the query so the path keeps its .bas/.pq extension - the
    // language association reads the path, and a suffixed extension would
    // render the before pane without syntax highlighting.
    writeCounter += 1;
    const beforeUri = vscode.Uri.from({
        scheme: XLIDE_AGENT_BEFORE_SCHEME,
        path: liveUri.path,
        query: `v${writeCounter}`,
    });
    beforeImages.set(beforeUri.toString(), record.before);
    evictOldest(beforeImages, BEFORE_IMAGE_CAP);
    try {
        await vscode.commands.executeCommand(
            'vscode.diff',
            beforeUri,
            liveUri,
            uiT('ui.commands.agentDiff.diffTitle', { displayName }),
            { preview: true, preserveFocus: true },
        );
    } catch {
        // Best-effort: the tree badge still holds the review.
    }
}

/** The tree's Keep action: the change stands, the badge clears. */
export function keepAgentChange(filePath: string, moduleName: string): void {
    resolvePendingAgentReview(filePath, moduleName);
}

const revertingKeys = new Set<string>();

/**
 * The tree's Revert action: restores the pre-agent state - the before-image
 * for an edited module, deletion for a module the agent created - unless the
 * module changed again after the agent's write.
 */
export async function revertAgentChange(
    deps: AgentWriteReviewDeps,
    filePath: string,
    moduleName: string,
): Promise<void> {
    const key = pendingKey(filePath, moduleName);
    if (revertingKeys.has(key)) {
        return;
    }
    const record = pendingReviews.get(key);
    if (!record) {
        return;
    }
    const isPq = isPqAgentReviewKey(moduleName);
    const targetName = isPq ? pqQueryNameFromReviewKey(moduleName) : moduleName;
    revertingKeys.add(key);
    try {
        const current = isPq
            ? await (deps.readPowerQueryFormula
                ? deps.readPowerQueryFormula(filePath, targetName)
                : Promise.reject(new Error(uiT('ui.commands.agentDiff.pqRevertUnavailable'))))
            : await deps.readModuleSource(filePath, moduleName);
        if (pendingReviews.get(key) !== record) {
            return;
        }
        if (normalizeForCompare(current) !== normalizeForCompare(record.after)) {
            void vscode.window.showWarningMessage(
                uiT('ui.commands.agentDiff.changedAfterWriteWarning', { targetName }),
            );
            return;
        }
        if (isPq) {
            if (record.beforeExisted) {
                if (!deps.writePowerQueryFormula) {
                    throw new Error(uiT('ui.commands.agentDiff.pqRevertUnavailable'));
                }
                await deps.writePowerQueryFormula(filePath, targetName, record.before);
            } else {
                if (!deps.deletePowerQuery) {
                    throw new Error(uiT('ui.commands.agentDiff.pqDeleteUnavailable'));
                }
                await deps.deletePowerQuery(filePath, targetName);
            }
        } else if (record.beforeExisted) {
            await deps.writeModuleSource(filePath, moduleName, record.before);
        } else {
            await deps.deleteModule(filePath, moduleName);
        }
        if (pendingReviews.get(key) === record) {
            resolvePendingAgentReview(filePath, moduleName);
            closeAgentReviewDiffs(filePath, moduleName);
        }
    } catch (err) {
        void vscode.window.showErrorMessage(
            uiT('ui.commands.agentDiff.revertFailedError', { targetName, error: errorMessage(err) }),
        );
    } finally {
        revertingKeys.delete(key);
    }
}

/** A deleted module has nothing left to review, and nothing a review diff can show. */
export function discardPendingAgentReview(filePath: string, moduleName: string): void {
    resolvePendingAgentReview(filePath, moduleName);
    closeAgentReviewDiffs(filePath, moduleName);
}

/** A renamed module carries its unreviewed agent change with it. */
export function renamePendingAgentReview(filePath: string, moduleName: string, newName: string): void {
    const record = pendingReviews.get(pendingKey(filePath, moduleName));
    if (!record) {
        return;
    }
    deletePending(filePath, moduleName);
    pendingEmitter.fire({ filePath, moduleName });
    setPending(filePath, newName, record);
    pendingEmitter.fire({ filePath, moduleName: newName });
    // A write held back in a burst, and the review a burst showed, follow
    // the module to its new name.
    const from = pendingKey(filePath, moduleName);
    if (heldReview && pendingKey(heldReview.filePath, heldReview.moduleName) === from) {
        heldReview = { filePath: heldReview.filePath, moduleName: newName };
    }
    if (presentedReview === from) {
        presentedReview = pendingKey(filePath, newName);
    }
    // A diff open on the old name shows a module that no longer exists; the
    // review goes on under the new one.
    if (closeAgentReviewDiffs(filePath, moduleName)) {
        void openAgentReviewDiff(filePath, newName);
    }
}

/** The engine hides attribute headers from the editor surface; compare the
 * bodies the way the write path stores them - exact text, EOL-normalized. */
function normalizeForCompare(source: string): string {
    return source.replace(/\r\n?/g, '\n').trimEnd();
}

const BEFORE_IMAGE_CAP = 16;
