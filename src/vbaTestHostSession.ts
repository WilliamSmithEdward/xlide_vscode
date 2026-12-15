import * as cp from 'child_process';
import { DEFAULT_VBA_TEST_TIMEOUT_MS } from './vbaTestOfficeHost';
import {
    parseVbaTestHostEventLine,
    validateVbaTestHostOracleTrace,
    type VbaTestHostOracleEvent,
} from './vbaTestHostOracle';
import { vbaTestFailureMessage } from './vbaTestFailureMessages';
import { errorMessage } from './util/errors';
import {
    runPowerShell,
    type PowerShellRun,
    type RunPowerShellResult,
} from './util/powershell';

/**
 * The owned read-only Excel test host session: drives one staged
 * run-vba-tests.ps1 child process and aggregates its oracle event stream into
 * per-test results (formerly a 400-line Promise executor with 15 closure
 * variables in vbaTestExecution.ts).
 *
 * Lifecycle phases:
 *  - startup: from spawn until the first macro-started event, guarded by the
 *    startup watchdog.
 *  - macro: one currentMacro at a time, guarded by the per-macro watchdog and
 *    interrupted when the host reports an unsafe modal dialog (modal-blocked).
 *  - cleanup: after file-closed / host-quit, guarded by the cleanup
 *    watchdog while the host script finishes COM release.
 *  - settled: finish() resolved the session promise (exactly once).
 *
 * abort() is the single failure path shared by the startup watchdog, the
 * macro watchdog, the modal-blocked handler, and the host spawn-error / exit
 * handlers: it synthesizes a terminal macro-finished event, kills the owned
 * Excel process, optionally kills the PowerShell host, and settles.
 */

export interface OwnedReadOnlyHostRunResult {
    events: VbaTestHostOracleEvent[];
    resultsByName: Map<string, OwnedReadOnlyHostTestResult>;
    hostError?: string;
    timedOutAfter?: string;
}

export interface OwnedReadOnlyHostTestResult {
    outcome: 'passed' | 'failed' | 'timeout' | 'modal-blocked' | 'runner-error';
    durationMs: number;
    message?: string;
    errorNumber?: number;
    errorSource?: string;
    output?: string[];
}

export interface OwnedTestHostSessionOptions {
    hostScriptPath: string;
    /** The application hosting the run, for messages: "Word". */
    hostNoun: string;
    /** Disposes the staged temp dir once the session settles. */
    disposeStaging: () => void;
    log: (message: string) => void;
}

type OwnedHostKillReason = 'timeout' | 'hung' | 'modal-blocked' | 'runner-error' | 'cleanup-failed';

const DEFAULT_VBA_TEST_CLEANUP_GRACE_MS = 5000;

type MacroStartedEvent = Extract<VbaTestHostOracleEvent, { kind: 'macro-started' }>;
type MacroFinishedEvent = Extract<VbaTestHostOracleEvent, { kind: 'macro-finished' }>;
type ModalBlockedEvent = Extract<VbaTestHostOracleEvent, { kind: 'modal-blocked' }>;

interface CurrentMacro {
    hostId: string;
    qualifiedName: string;
    timeoutMs: number;
    startedMs: number;
}

interface AbortOptions {
    reason: OwnedHostKillReason;
    hostError: string;
    /** Terminal macro-finished event pushed before killing; omitted when no macro is in flight. */
    finishedEvent?: MacroFinishedEvent;
    /** Also kill the PowerShell host process (it already exited in the spawn-error/exit paths). */
    killHostProcess?: boolean;
}

const activeOwnedTestHostSessions = new Set<OwnedTestHostSession>();

/** Kills any in-flight VBA test host PowerShell and hidden Office processes on deactivate. */
export function disposeActiveVbaTestHostSessions(): void {
    for (const session of [...activeOwnedTestHostSessions]) {
        session.disposeOnShutdown();
    }
}

export function runOwnedTestHostSession(
    options: OwnedTestHostSessionOptions,
): Promise<OwnedReadOnlyHostRunResult> {
    return new Promise<OwnedReadOnlyHostRunResult>((resolve) => {
        // The session keeps itself alive through the watchdog timers and
        // child-process callbacks it registers.
        void new OwnedTestHostSession(options, resolve);
    });
}

class OwnedTestHostSession {
    private readonly events: VbaTestHostOracleEvent[] = [];
    private currentMacro: CurrentMacro | undefined;
    private currentModalBlocker: ModalBlockedEvent | undefined;
    private startupWatchdog: ReturnType<typeof setTimeout> | undefined;
    private macroWatchdog: ReturnType<typeof setTimeout> | undefined;
    private cleanupWatchdog: ReturnType<typeof setTimeout> | undefined;
    private ownedHostPid: number | undefined;
    private ownedHostKilled = false;
    private sawHostQuit = false;
    private timedOutAfter: string | undefined;
    private settled = false;

    private readonly log: (message: string) => void;
    private readonly disposeStaging: () => void;
    private readonly hostNoun: string;
    private readonly hostRun: PowerShellRun;

    constructor(
        options: OwnedTestHostSessionOptions,
        private readonly resolve: (result: OwnedReadOnlyHostRunResult) => void,
    ) {
        this.log = options.log;
        this.disposeStaging = options.disposeStaging;
        this.hostNoun = options.hostNoun;
        this.hostRun = runPowerShell({
            args: ['-File', options.hostScriptPath],
            onSpawn: (pid) => {
                this.log(`[runVbaTests] Spawned owned host powershell.exe (pid=${pid ?? 'unknown'})`);
            },
            onStdoutLine: (line) => this.handleStdoutLine(line),
            onStderrLine: (line) => {
                this.log(`[runVbaTests host stderr] ${line}`);
            },
        });
        activeOwnedTestHostSessions.add(this);
        this.armStartupWatchdog();
        void this.hostRun.result.then((result) => this.handleHostExit(result));
    }

    // ----- phase: startup ---------------------------------------------------

    private armStartupWatchdog(): void {
        this.startupWatchdog = setTimeout(() => {
            if (this.settled || this.currentMacro) {
                return;
            }
            this.timedOutAfter = 'test host startup';
            const hostId = this.events.find((event) => event.kind === 'host-created')?.hostId ?? 'unknown';
            const message = `${this.hostNoun} test host timed out before starting tests after ${DEFAULT_VBA_TEST_TIMEOUT_MS} ms.`;
            this.abort({
                reason: 'timeout',
                hostError: message,
                killHostProcess: true,
                finishedEvent: {
                    kind: 'macro-finished',
                    hostId,
                    qualifiedName: 'XLIDE.TestHostStartup',
                    outcome: 'timeout',
                    durationMs: DEFAULT_VBA_TEST_TIMEOUT_MS,
                    message,
                },
            });
        }, DEFAULT_VBA_TEST_TIMEOUT_MS);
    }

    // ----- phase: macro -----------------------------------------------------

    private armMacroWatchdog(event: MacroStartedEvent): void {
        this.clearStartupWatchdog();
        this.clearMacroWatchdog();
        // A new macro means we are no longer in the post-run cleanup window.
        this.clearCleanupWatchdog();
        const timeoutMs = event.timeoutMs ?? DEFAULT_VBA_TEST_TIMEOUT_MS;
        this.currentMacro = {
            hostId: event.hostId,
            qualifiedName: event.qualifiedName,
            timeoutMs,
            startedMs: Date.now(),
        };
        this.macroWatchdog = setTimeout(() => {
            const macro = this.currentMacro;
            if (!macro || this.timedOutAfter) {
                return;
            }
            this.timedOutAfter = macro.qualifiedName;
            const durationMs = Date.now() - macro.startedMs;
            // Note (audit #39): currentModalBlocker is only assigned by the
            // modal-blocked handler, which aborts the session synchronously,
            // so the modal branch below is not reachable in any observed
            // trace; kept verbatim from the pre-decomposition state machine.
            const modalBlocker = this.currentModalBlocker;
            const modalDetail = modalBlocker
                ? [modalBlocker.title, modalBlocker.message].filter(Boolean).join(': ')
                : '';
            const outcome = modalBlocker ? 'modal-blocked' : 'timeout';
            const message = modalBlocker
                ? `Blocked by ${this.hostNoun} modal dialog${modalDetail ? ` (${modalDetail})` : ''}.`
                : `Timed out after ${macro.timeoutMs} ms.`;
            this.abort({
                reason: modalBlocker ? 'modal-blocked' : 'timeout',
                hostError: message,
                killHostProcess: true,
                finishedEvent: {
                    kind: 'macro-finished',
                    hostId: macro.hostId,
                    qualifiedName: macro.qualifiedName,
                    outcome,
                    durationMs,
                    message,
                },
            });
        }, timeoutMs);
    }

    // ----- phase: cleanup ---------------------------------------------------

    private armCleanupWatchdog(stage: 'file-closed' | 'host-quit' | 'post-macro'): void {
        this.clearCleanupWatchdog();
        this.cleanupWatchdog = setTimeout(() => {
            if (this.settled) {
                return;
            }
            const elapsedDescription = `${DEFAULT_VBA_TEST_CLEANUP_GRACE_MS} ms`;
            if (!this.sawHostQuit) {
                this.log(`[runVbaTests] Cleanup watchdog elapsed ${elapsedDescription} (${stage}); owned ${this.hostNoun} did not finish cleanup, killing it.`);
                this.killOwnedHost('cleanup-failed');
            } else {
                this.log(`[runVbaTests] Cleanup watchdog elapsed ${elapsedDescription} after ${this.hostNoun} quit; stopping host script.`);
            }
            this.hostRun.kill();
            this.finish();
        }, DEFAULT_VBA_TEST_CLEANUP_GRACE_MS);
        this.log(`[runVbaTests] Cleanup watchdog armed after ${stage} (${DEFAULT_VBA_TEST_CLEANUP_GRACE_MS} ms).`);
    }

    // ----- event stream -----------------------------------------------------

    private handleStdoutLine(line: string): void {
        if (this.settled) {
            return;
        }
        const trimmed = line.trim();
        if (!trimmed) {
            return;
        }
        try {
            const event = parseVbaTestHostEventLine(trimmed);
            if (event) {
                this.handleEvent(event);
            } else {
                this.log(`[runVbaTests host stdout] ${trimmed}`);
            }
        } catch (err) {
            this.log(`[runVbaTests host stdout] ${trimmed}`);
            this.log(`[runVbaTests host parse] ${errorMessage(err)}`);
        }
    }

    private handleEvent(event: VbaTestHostOracleEvent): void {
        if (this.settled) {
            return;
        }
        this.events.push(event);
        if (event.kind === 'host-created') {
            this.ownedHostPid = event.pid;
            this.log(`[runVbaTests host] host-created pid=${this.ownedHostPid ?? 'unknown'}`);
        } else if (event.kind === 'host-phase') {
            this.log(`[runVbaTests host] phase ${event.phase} ${event.outcome} (${event.durationMs} ms)`);
        } else if (event.kind === 'macro-started') {
            this.log(`[runVbaTests host] macro-started ${event.qualifiedName} timeoutMs=${event.timeoutMs ?? DEFAULT_VBA_TEST_TIMEOUT_MS}`);
            this.currentModalBlocker = undefined;
            this.armMacroWatchdog(event);
        } else if (event.kind === 'modal-detected') {
            this.log(`[runVbaTests host] modal-detected ${event.qualifiedName} classification=${event.classification ?? 'unknown'} safeToDismiss=${event.safeToDismiss ?? false}`);
        } else if (event.kind === 'modal-dismissed') {
            this.log(`[runVbaTests host] modal-dismissed ${event.qualifiedName} button=${event.button ?? 'unknown'} dismissed=${event.dismissed}`);
        } else if (event.kind === 'modal-blocked') {
            if (this.currentMacro &&
                this.currentMacro.hostId === event.hostId &&
                this.currentMacro.qualifiedName === event.qualifiedName) {
                const macro = this.currentMacro;
                this.currentModalBlocker = event;
                const durationMs = Date.now() - macro.startedMs;
                const message = modalBlockedMessage(event, this.hostNoun);
                this.abort({
                    reason: 'modal-blocked',
                    hostError: message,
                    killHostProcess: true,
                    finishedEvent: {
                        kind: 'macro-finished',
                        hostId: macro.hostId,
                        qualifiedName: macro.qualifiedName,
                        outcome: 'modal-blocked',
                        durationMs,
                        message,
                    },
                });
            }
            this.log(`[runVbaTests host] modal-blocked ${event.qualifiedName}: ${event.reason}`);
        } else if (event.kind === 'macro-finished') {
            this.log(`[runVbaTests host] macro-finished ${event.qualifiedName} outcome=${event.outcome}`);
            this.clearMacroWatchdog();
            this.currentMacro = undefined;
            this.currentModalBlocker = undefined;
            // Bound the window between the last macro and file-closed/host-quit:
            // if the host wedges during COM cleanup before emitting either (a modal on
            // $workbook.Close, a stuck COM release), there would otherwise be no armed
            // timer and no process timeout, hanging the run forever. The next
            // macro-started (armMacroWatchdog) or a close/quit event clears/supersedes
            // this watchdog; only a genuine cleanup hang lets it fire.
            this.armCleanupWatchdog('post-macro');
        } else if (event.kind === 'file-closed') {
            this.log(`[runVbaTests host] file-closed durationMs=${event.durationMs ?? 'unknown'}`);
            this.armCleanupWatchdog('file-closed');
        } else if (event.kind === 'host-quit') {
            this.sawHostQuit = true;
            this.log(`[runVbaTests host] host-quit durationMs=${event.durationMs ?? 'unknown'}`);
            // Arm unconditionally. If $workbook.Close($false) threw, the host
            // emits no file-closed event but still proceeds to $excel.Quit(),
            // leaving the COM-release phase (WaitForPendingFinalizers, which can
            // hang on a stuck COM object) with NO active watchdog and the whole
            // run hanging forever. Always guarding cleanup prevents that.
            this.armCleanupWatchdog('host-quit');
        }
    }

    private handleHostExit(result: RunPowerShellResult): void {
        if (result.spawnError) {
            const message = `RUNNER_FAILED|${result.spawnError.message}`;
            this.abort({
                reason: 'runner-error',
                hostError: message,
                finishedEvent: this.currentMacroFinishedEvent('runner-error', message),
            });
            return;
        }
        this.log(`[runVbaTests] owned host powershell exited with code=${result.code} signal=${result.signal ?? 'none'}`);
        if (this.settled) {
            return;
        }
        if (result.code === 0) {
            this.finish();
            return;
        }
        const sentinel = result.stderrLines.find((line) => line.includes('XLIDE_TEST_HOST_ERROR|'));
        const hostError = sentinel
            ? sentinel.slice(sentinel.indexOf('XLIDE_TEST_HOST_ERROR|') + 'XLIDE_TEST_HOST_ERROR|'.length)
            : result.stderrLines.join('\n') || `PowerShell exited with code ${result.code}`;
        this.abort({
            reason: 'runner-error',
            hostError,
            finishedEvent: this.currentMacroFinishedEvent('runner-error', hostError),
        });
    }

    // ----- terminal transitions ----------------------------------------------

    /**
     * Single failure path: push the synthesized terminal event (if any), kill
     * the owned Excel process, optionally kill the PowerShell host, settle.
     */
    private abort(options: AbortOptions): void {
        if (options.finishedEvent) {
            this.events.push(options.finishedEvent);
        }
        this.killOwnedHost(options.reason);
        if (options.killHostProcess) {
            this.hostRun.kill();
        }
        this.finish(options.hostError);
    }

    /** Terminates the owned Office host and PowerShell runner during extension deactivation. */
    disposeOnShutdown(): void {
        if (this.settled) {
            return;
        }
        this.abort({
            reason: 'runner-error',
            hostError: 'XLIDE extension deactivated while VBA tests were running.',
            killHostProcess: true,
        });
    }

    private finish(hostError?: string): void {
        if (this.settled) {
            return;
        }
        this.settled = true;
        activeOwnedTestHostSessions.delete(this);
        this.clearAllWatchdogs();
        this.disposeStaging();
        const resultsByName = new Map<string, OwnedReadOnlyHostTestResult>();
        for (const event of this.events) {
            const result = this.eventResult(event);
            if (result && event.kind === 'macro-finished') {
                resultsByName.set(event.qualifiedName, result);
            }
        }
        const oracleIssues = validateVbaTestHostOracleTrace(this.events);
        for (const issue of oracleIssues) {
            this.log(`[runVbaTests oracle] ${issue.code}: ${issue.message}`);
        }
        this.resolve({
            events: this.events,
            resultsByName,
            hostError: hostError === undefined ? undefined : vbaTestFailureMessage(hostError),
            timedOutAfter: this.timedOutAfter,
        });
    }

    private killOwnedHost(reason: OwnedHostKillReason): void {
        if (!this.ownedHostPid || this.ownedHostKilled) {
            return;
        }
        this.ownedHostKilled = true;
        this.log(`[runVbaTests] Killing owned ${this.hostNoun} process ${this.ownedHostPid} after ${reason}.`);
        // taskkill runs on the abort/cleanup recovery paths; a spawn failure
        // (EMFILE/ENOMEM under load, or a locked-down PATH) must be logged, not
        // left to surface as an uncaught child 'error' that crashes the host.
        const killer = cp.spawn('taskkill.exe', ['/PID', String(this.ownedHostPid), '/T', '/F'], { windowsHide: true });
        killer.on('error', (err) => {
            this.log(`[runVbaTests] taskkill failed for pid ${this.ownedHostPid}: ${errorMessage(err)}`);
        });
        const hostId = this.currentMacro?.hostId ?? this.events.find((event) => event.kind === 'host-created')?.hostId;
        if (hostId) {
            this.events.push({ kind: 'host-killed', hostId, reason });
        }
    }

    // ----- helpers ------------------------------------------------------------

    /** Synthesizes a terminal macro-finished event for the in-flight macro, if any. */
    private currentMacroFinishedEvent(
        outcome: 'runner-error',
        message: string,
    ): MacroFinishedEvent | undefined {
        const macro = this.currentMacro;
        if (!macro) {
            return undefined;
        }
        return {
            kind: 'macro-finished',
            hostId: macro.hostId,
            qualifiedName: macro.qualifiedName,
            outcome,
            durationMs: Date.now() - macro.startedMs,
            message,
        };
    }

    private eventResult(event: VbaTestHostOracleEvent): OwnedReadOnlyHostTestResult | undefined {
        if (event.kind !== 'macro-finished') {
            return undefined;
        }
        if (event.outcome === 'passed' || event.outcome === 'failed') {
            return {
                outcome: event.outcome,
                durationMs: event.durationMs ?? 0,
                message: event.message,
                errorNumber: event.errorNumber,
                errorSource: event.errorSource,
                output: event.output,
            };
        }
        if (event.outcome === 'timeout' || event.outcome === 'hung') {
            return {
                outcome: 'timeout',
                durationMs: event.durationMs ?? this.currentMacro?.timeoutMs ?? DEFAULT_VBA_TEST_TIMEOUT_MS,
                message: event.message,
            };
        }
        if (event.outcome === 'modal-blocked') {
            return {
                outcome: 'modal-blocked',
                durationMs: event.durationMs ?? this.currentMacro?.timeoutMs ?? DEFAULT_VBA_TEST_TIMEOUT_MS,
                message: event.message,
            };
        }
        return {
            outcome: 'runner-error',
            durationMs: event.durationMs ?? 0,
            message: event.message,
        };
    }

    private clearStartupWatchdog(): void {
        if (this.startupWatchdog) {
            clearTimeout(this.startupWatchdog);
            this.startupWatchdog = undefined;
        }
    }

    private clearMacroWatchdog(): void {
        if (this.macroWatchdog) {
            clearTimeout(this.macroWatchdog);
            this.macroWatchdog = undefined;
        }
    }

    private clearCleanupWatchdog(): void {
        if (this.cleanupWatchdog) {
            clearTimeout(this.cleanupWatchdog);
            this.cleanupWatchdog = undefined;
        }
    }

    /** Single watchdog teardown used when the session settles. */
    private clearAllWatchdogs(): void {
        this.clearMacroWatchdog();
        this.clearStartupWatchdog();
        this.clearCleanupWatchdog();
    }
}

function modalBlockedMessage(event: ModalBlockedEvent, hostNoun: string): string {
    const modalDetail = [event.title, event.message].filter(Boolean).join(': ');
    return `Blocked by ${hostNoun} modal dialog${modalDetail ? ` (${modalDetail})` : ''}.`;
}
