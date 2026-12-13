// Windows Excel COM live preview for Power Query queries (with a warm
// idle-timeout Excel COM worker, step-by-step & unsaved draft evaluation,
// non-table scalar/list/record wrapping, column profiling, and cancellation),
// plus instant offline literal `#table(...)` preview on all platforms.

import { osPlatform } from '../util/osPlatform';
import { hostPlatform } from '../vba/hostPlatform';
import { psSingleQuoted, runPowerShell, type PowerShellRun } from '../util/powershell';
import {
	buildLetFormula,
	extractAppliedSteps,
	formatMIdentifier,
} from '../vba/powerQuery/sectionParser';
import { tryExtractLiteralTablePreview } from './mLanguage';

export type PowerQueryInferredColumnType = 'number' | 'text' | 'logical' | 'date' | 'mixed' | 'empty';

export interface PowerQueryColumnProfile {
	name: string;
	inferredType: PowerQueryInferredColumnType;
	nonNullCount: number;
	emptyCount: number;
	errorCount: number;
	distinctCount: number;
	min?: string;
	max?: string;
}

export interface PowerQueryPreviewResult {
	source: 'excel-com' | 'offline-literal' | 'unavailable';
	columns: string[];
	rows: string[][];
	totalRowCount?: number;
	truncated?: boolean;
	stepName?: string;
	elapsedMs?: number;
	sessionReused?: boolean;
	profiles?: PowerQueryColumnProfile[];
	message?: string;
}

export interface PowerQueryPreviewOptions {
	maxRows?: number;
	/** Optional Applied Step name to preview intermediate results at that step. */
	stepName?: string;
	/** When true, evaluate `formula` even if it differs from the saved workbook on disk. */
	useDraftFormula?: boolean;
	/** Timeout in milliseconds for Excel COM evaluation (default 45s). */
	timeoutMs?: number;
}

const WORKER_READY_SENTINEL = 'XLIDE_PQ_WORKER_READY';
const WORKER_RES_SENTINEL = 'XLIDE_PQ_WORKER_RES|';
const WORKER_IDLE_TIMEOUT_MS = 90_000;

const EXCEL_ERROR_CELLS = new Set([
	'#VALUE!', '#REF!', '#NAME?', '#N/A', '#DIV/0!', '#NUM!', '#NULL!', '#SPILL!', '#CALC!', 'Error',
]);

/**
 * Slices a `let ... in ...` formula so it evaluates and returns the specified
 * Applied Step. If `stepName` is omitted, not found, or the formula is not a
 * `let ... in ...` expression, returns `formula` unchanged.
 */
export function sliceFormulaToStep(formula: string, stepName?: string): string {
	if (!stepName) {
		return formula;
	}
	const steps = extractAppliedSteps(formula);
	if (steps.length === 0) {
		return formula;
	}
	const idx = steps.findIndex((s) => s.name.toLowerCase() === stepName.toLowerCase());
	if (idx < 0 || idx === steps.length - 1) {
		return formula;
	}
	const sliced = steps.slice(0, idx + 1).map((s) => ({
		name: s.name,
		expression: s.expression,
	}));
	return buildLetFormula(sliced, formatMIdentifier(steps[idx].name));
}

/**
 * Wraps an arbitrary M expression so that non-table results (scalars,
 * parameters, lists, records) are safely coerced into a 1- or 2-column table
 * that Excel's `QueryTable` can render without failing.
 */
export function wrapFormulaForTablePreview(formula: string): string {
	const trimmed = formula.trim();
	if (!trimmed) {
		return '#table({"Value"}, {{null}})';
	}
	return [
		'let',
		'    __xlide_res = (',
		trimmed,
		'    ),',
		'    __xlide_tbl =',
		'        if Value.Is(__xlide_res, type table) then __xlide_res',
		'        else if Value.Is(__xlide_res, type list) then Table.FromList(__xlide_res, Splitter.SplitByNothing(), {"Value"})',
		'        else if Value.Is(__xlide_res, type record) then Record.ToTable(__xlide_res)',
		'        else #table({"Value"}, {{__xlide_res}})',
		'in',
		'    __xlide_tbl',
	].join('\r\n');
}

function isLikelyNumber(val: string): boolean {
	const cleaned = val.replace(/[$,%\s,]/g, '');
	return cleaned.length > 0 && /^-?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(cleaned);
}

function isLikelyLogical(val: string): boolean {
	const lower = val.toLowerCase();
	return lower === 'true' || lower === 'false';
}

function isLikelyDate(val: string): boolean {
	return /^\d{4}-\d{2}-\d{2}(?:[T ]\d{2}:\d{2}(?::\d{2})?)?$/.test(val)
		|| /^\d{1,2}\/\d{1,2}\/\d{2,4}(?:\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*[AP]M)?)?$/i.test(val);
}

/**
 * Computes lightweight column profiling statistics (inferred type, non-null,
 * empty, error, distinct counts, and min/max) over preview rows.
 */
export function computeColumnProfiles(
	columns: readonly string[],
	rows: readonly (readonly string[])[],
): PowerQueryColumnProfile[] {
	return columns.map((name, colIdx) => {
		let nonNullCount = 0;
		let emptyCount = 0;
		let errorCount = 0;
		const distinct = new Set<string>();
		let numCount = 0;
		let boolCount = 0;
		let dateCount = 0;
		let textCount = 0;
		let minNum: number | undefined;
		let maxNum: number | undefined;
		let minStr: string | undefined;
		let maxStr: string | undefined;

		for (const row of rows) {
			const raw = row[colIdx] ?? '';
			const trimmed = raw.trim();
			if (trimmed === '' || trimmed.toLowerCase() === 'null') {
				emptyCount++;
				continue;
			}
			if (EXCEL_ERROR_CELLS.has(trimmed)) {
				errorCount++;
				continue;
			}
			nonNullCount++;
			distinct.add(trimmed);
			if (isLikelyLogical(trimmed)) {
				boolCount++;
			} else if (isLikelyDate(trimmed)) {
				dateCount++;
			} else if (isLikelyNumber(trimmed)) {
				numCount++;
				const n = Number(trimmed.replace(/[$,%\s,]/g, ''));
				if (!Number.isNaN(n)) {
					if (minNum === undefined || n < minNum) { minNum = n; }
					if (maxNum === undefined || n > maxNum) { maxNum = n; }
				}
			} else {
				textCount++;
			}
			if (minStr === undefined || trimmed.localeCompare(minStr) < 0) { minStr = trimmed; }
			if (maxStr === undefined || trimmed.localeCompare(maxStr) > 0) { maxStr = trimmed; }
		}

		let inferredType: PowerQueryInferredColumnType = 'empty';
		if (nonNullCount > 0) {
			if (numCount === nonNullCount) { inferredType = 'number'; }
			else if (boolCount === nonNullCount) { inferredType = 'logical'; }
			else if (dateCount === nonNullCount) { inferredType = 'date'; }
			else if (textCount === nonNullCount) { inferredType = 'text'; }
			else { inferredType = 'mixed'; }
		}

		const profile: PowerQueryColumnProfile = {
			name,
			inferredType,
			nonNullCount,
			emptyCount,
			errorCount,
			distinctCount: distinct.size,
		};
		if (inferredType === 'number' && minNum !== undefined && maxNum !== undefined) {
			profile.min = String(minNum);
			profile.max = String(maxNum);
		} else if (minStr !== undefined && maxStr !== undefined) {
			profile.min = minStr;
			profile.max = maxStr;
		}
		return profile;
	});
}

/**
 * Translates common raw Excel COM / Power Query Mashup errors into clearer,
 * actionable user guidance.
 */
export function formatExcelComPreviewError(raw: string): string {
	const text = raw.trim();
	if (!text) {
		return 'Excel COM did not return preview rows for this query.';
	}
	if (/Formula\.Firewall/i.test(text)) {
		return 'Power Query Formula.Firewall blocked combining data sources with different privacy levels. Open the workbook in Excel to configure Data Source Privacy Levels.';
	}
	if (/DataSource\.Error|credentials|Access to the resource is forbidden|not authorized/i.test(text)) {
		return `Data source authentication or access error: ${text}. Open the workbook in Excel to sign in or update data source credentials.`;
	}
	if (/80040154|Retrieving the COM class factory|Cannot create ActiveX/i.test(text)) {
		return 'Microsoft Excel desktop does not appear to be installed or registered for COM automation on this machine.';
	}
	if (/Expression\.SyntaxError|Expression\.Error|Token .* expected/i.test(text)) {
		return `M formula evaluation error: ${text}`;
	}
	if (/cannot access the file|being used by another process|0x800A03EC/i.test(text)) {
		return `Excel could not evaluate the workbook (${text}). Ensure no modal dialog is open in Excel and try again.`;
	}
	return text;
}

/**
 * Builds a one-shot PowerShell script that opens a read-only copy of `filePath`
 * in a hidden Excel instance, refreshes a temporary QueryTable bound to
 * `queryName` (optionally overriding its in-memory formula without saving),
 * reads up to `maxRows` rows as JSON, and closes without saving.
 */
export function buildExcelPowerQueryPreviewScript(
	filePath: string,
	queryName: string,
	maxRows = 100,
	overrideFormula?: string,
): string {
	const clampedMax = Math.max(1, Math.min(2000, Math.floor(maxRows)));
	return [
		'$ErrorActionPreference = "Stop"',
		`$targetPath = ${psSingleQuoted(filePath)}`,
		`$queryName = ${psSingleQuoted(queryName)}`,
		`$maxRows = ${clampedMax}`,
		...(overrideFormula !== undefined ? [`$overrideFormula = ${psSingleQuoted(overrideFormula)}`] : ['$overrideFormula = $null']),
		'$excel = $null',
		'$wb = $null',
		'try {',
		'  $excel = New-Object -ComObject Excel.Application',
		'  $excel.Visible = $false',
		'  $excel.DisplayAlerts = $false',
		'  $wb = $excel.Workbooks.Open($targetPath, 0, $true)',
		'  $found = $null',
		'  foreach ($q in $wb.Queries) { if ($q.Name -ieq $queryName) { $found = $q; break } }',
		'  if (-not $found) {',
		'    if ($null -ne $overrideFormula) { $found = $wb.Queries.Add($queryName, $overrideFormula) }',
		'    else { throw "Query not found in workbook: $queryName" }',
		'  } elseif ($null -ne $overrideFormula) {',
		'    $found.Formula = $overrideFormula',
		'  }',
		'  $ws = $wb.Worksheets.Add()',
		'  $oledbLoc = $found.Name -replace \'"\', \'""\'',
		'  $sqlIdent = $found.Name -replace \']\', \']]\'',
		'  $conn = "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=`$Workbook`$;Location=""" + $oledbLoc + """;Extended Properties="""""',
		'  $sql = "SELECT * FROM [" + $sqlIdent + "]"',
		'  $qt = $ws.ListObjects.Add(0, $conn, $null, 1, $ws.Range("A1")).QueryTable',
		'  $qt.CommandType = 2',
		'  $qt.CommandText = @($sql)',
		'  $qt.BackgroundQuery = $false',
		'  [void]$qt.Refresh($false)',
		'  $used = $ws.UsedRange',
		'  $rowCount = [int]$used.Rows.Count',
		'  $colCount = [int]$used.Columns.Count',
		'  $cols = @()',
		'  for ($c = 1; $c -le $colCount; $c++) { $cols += [string]$used.Cells.Item(1, $c).Text }',
		'  $dataRows = @()',
		'  $limit = [Math]::Min($rowCount, $maxRows + 1)',
		'  for ($r = 2; $r -le $limit; $r++) {',
		'    $row = @()',
		'    for ($c = 1; $c -le $colCount; $c++) { $row += [string]$used.Cells.Item($r, $c).Text }',
		'    $dataRows += ,$row',
		'  }',
		'  $payload = @{ columns = $cols; rows = $dataRows; totalRowCount = [Math]::Max(0, $rowCount - 1); truncated = ($rowCount - 1 -gt $maxRows) }',
		'  [Console]::Out.WriteLine("XLIDE_PQ_PREVIEW|" + ($payload | ConvertTo-Json -Depth 6 -Compress))',
		'} finally {',
		'  if ($wb) { try { $wb.Close($false) } catch { } }',
		'  if ($excel) { try { $excel.Quit() } catch { }; try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch { } }',
		'}',
	].join('\n');
}

/**
 * Builds the persistent warm Excel COM worker script. It reads single-line
 * JSON requests from stdin and writes `XLIDE_PQ_WORKER_RES|<json>` responses
 * to stdout, reusing the hidden Excel instance and open read-only workbook
 * across step-by-step and draft previews.
 */
export function buildExcelPreviewWorkerScript(): string {
	return [
		'[Console]::InputEncoding = [System.Text.Encoding]::UTF8',
		'$ErrorActionPreference = "Stop"',
		'$excel = $null',
		'$wb = $null',
		'$wbPath = ""',
		'$wbMtime = -1',
		'try {',
		'  $excel = New-Object -ComObject Excel.Application',
		'  $excel.Visible = $false',
		'  $excel.DisplayAlerts = $false',
		`  [Console]::Out.WriteLine("${WORKER_READY_SENTINEL}")`,
		'  [Console]::Out.Flush()',
		'  while ($true) {',
		'    $line = [Console]::In.ReadLine()',
		'    if ($null -eq $line) { break }',
		'    if (-not $line.Trim()) { continue }',
		'    $req = $null',
		'    try {',
		'      $req = $line | ConvertFrom-Json',
		'      if ($req.cmd -eq "quit") { break }',
		'      $id = [string]$req.id',
		'      $targetPath = [string]$req.filePath',
		'      $mtime = [double]$req.mtimeMs',
		'      $queryName = [string]$req.queryName',
		'      $maxRows = [Math]::Max(1, [Math]::Min(2000, [int]$req.maxRows))',
		'      $overrideFormula = $req.overrideFormula',
		'      $reused = $false',
		'      if ($wb -and ($wbPath -ieq $targetPath) -and ($wbMtime -eq $mtime)) {',
		'        $reused = $true',
		'      } else {',
		'        if ($wb) { try { $wb.Close($false) } catch { }; $wb = $null }',
		'        $wb = $excel.Workbooks.Open($targetPath, 0, $true)',
		'        $wbPath = $targetPath',
		'        $wbMtime = $mtime',
		'      }',
		'      $found = $null',
		'      $createdTemp = $false',
		'      $origFormula = $null',
		'      $ws = $null',
		'      try {',
		'        foreach ($q in $wb.Queries) { if ($q.Name -ieq $queryName) { $found = $q; break } }',
		'        if (-not $found) {',
		'          if ($null -ne $overrideFormula -and [string]$overrideFormula -ne "") {',
		'            $found = $wb.Queries.Add($queryName, [string]$overrideFormula)',
		'            $createdTemp = $true',
		'          } else {',
		'            throw "Query not found in workbook: $queryName"',
		'          }',
		'        } elseif ($null -ne $overrideFormula -and [string]$overrideFormula -ne "") {',
		'          $origFormula = $found.Formula',
		'          $found.Formula = [string]$overrideFormula',
		'        }',
		'        $ws = $wb.Worksheets.Add()',
		'        $oledbLoc = $found.Name -replace \'"\', \'""\'',
		'        $sqlIdent = $found.Name -replace \']\', \']]\'',
		'        $conn = "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=`$Workbook`$;Location=""" + $oledbLoc + """;Extended Properties="""""',
		'        $sql = "SELECT * FROM [" + $sqlIdent + "]"',
		'        $qt = $ws.ListObjects.Add(0, $conn, $null, 1, $ws.Range("A1")).QueryTable',
		'        $qt.CommandType = 2',
		'        $qt.CommandText = @($sql)',
		'        $qt.BackgroundQuery = $false',
		'        [void]$qt.Refresh($false)',
		'        $used = $ws.UsedRange',
		'        $rowCount = [int]$used.Rows.Count',
		'        $colCount = [int]$used.Columns.Count',
		'        $cols = @()',
		'        for ($c = 1; $c -le $colCount; $c++) { $cols += [string]$used.Cells.Item(1, $c).Text }',
		'        $dataRows = @()',
		'        $limit = [Math]::Min($rowCount, $maxRows + 1)',
		'        for ($r = 2; $r -le $limit; $r++) {',
		'          $row = @()',
		'          for ($c = 1; $c -le $colCount; $c++) { $row += [string]$used.Cells.Item($r, $c).Text }',
		'          $dataRows += ,$row',
		'        }',
		'        $resp = @{ id = $id; ok = $true; reused = $reused; columns = $cols; rows = $dataRows; totalRowCount = [Math]::Max(0, $rowCount - 1); truncated = ($rowCount - 1 -gt $maxRows) }',
		`        [Console]::Out.WriteLine("${WORKER_RES_SENTINEL}" + ($resp | ConvertTo-Json -Depth 6 -Compress))`,
		'        [Console]::Out.Flush()',
		'      } finally {',
		'        if ($ws) { try { $ws.Delete() } catch { } }',
		'        if ($createdTemp -and $found) { try { $found.Delete() } catch { } }',
		'        elseif ($null -ne $origFormula -and $found) { try { $found.Formula = $origFormula } catch { } }',
		'      }',
		'    } catch {',
		'      $errId = if ($req -and $req.id) { [string]$req.id } else { "" }',
		'      $errResp = @{ id = $errId; ok = $false; error = $_.Exception.Message }',
		`      [Console]::Out.WriteLine("${WORKER_RES_SENTINEL}" + ($errResp | ConvertTo-Json -Depth 4 -Compress))`,
		'      [Console]::Out.Flush()',
		'    }',
		'  }',
		'} finally {',
		'  if ($wb) { try { $wb.Close($false) } catch { } }',
		'  if ($excel) { try { $excel.Quit() } catch { }; try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch { } }',
		'}',
	].join('\n');
}

interface WorkerResponse {
	id: string;
	ok: boolean;
	reused?: boolean;
	columns?: string[];
	rows?: string[][];
	totalRowCount?: number;
	truncated?: boolean;
	error?: string;
}

class WarmExcelPreviewWorker {
	private _proc: PowerShellRun | undefined;
	private _readyPromise: Promise<void> | undefined;
	private _idleTimer: ReturnType<typeof setTimeout> | undefined;
	private _nextId = 1;
	private _pending: {
		id: string;
		resolve: (res: WorkerResponse) => void;
		reject: (err: Error) => void;
		timer: ReturnType<typeof setTimeout>;
	} | undefined;
	private _queue: Promise<void> = Promise.resolve();

	private _touchIdle(): void {
		if (this._idleTimer !== undefined) {
			clearTimeout(this._idleTimer);
		}
		this._idleTimer = setTimeout(() => {
			this.dispose();
		}, WORKER_IDLE_TIMEOUT_MS);
	}

	private _ensureStarted(): Promise<void> {
		if (this._proc && this._readyPromise) {
			return this._readyPromise;
		}
		this._readyPromise = new Promise<void>((resolve, reject) => {
			let ready = false;
			const startTimer = setTimeout(() => {
				if (!ready) {
					this.dispose();
					reject(new Error('Excel COM preview worker timed out during startup.'));
				}
			}, 30_000);

			const proc = runPowerShell({
				script: buildExcelPreviewWorkerScript(),
				onStdoutLine: (line) => {
					if (!ready && line === WORKER_READY_SENTINEL) {
						ready = true;
						clearTimeout(startTimer);
						resolve();
						return;
					}
					if (line.startsWith(WORKER_RES_SENTINEL)) {
						try {
							const parsed = JSON.parse(line.slice(WORKER_RES_SENTINEL.length)) as WorkerResponse;
							if (this._pending && (!parsed.id || parsed.id === this._pending.id)) {
								const p = this._pending;
								this._pending = undefined;
								clearTimeout(p.timer);
								p.resolve(parsed);
							}
						} catch {
							// Ignore malformed non-protocol lines
						}
					}
				},
			});
			this._proc = proc;
			void proc.result.then((res) => {
				if (this._proc === proc) {
					this._proc = undefined;
					this._readyPromise = undefined;
				}
				clearTimeout(startTimer);
				const reason = res.stderrLines.join(' ').trim() || res.spawnError?.message || 'Excel COM worker exited unexpectedly.';
				if (!ready) {
					reject(new Error(reason));
				}
				if (this._pending) {
					const p = this._pending;
					this._pending = undefined;
					clearTimeout(p.timer);
					p.reject(new Error(reason));
				}
			});
		});
		return this._readyPromise;
	}

	request(payload: {
		filePath: string;
		mtimeMs: number;
		queryName: string;
		overrideFormula: string;
		maxRows: number;
		timeoutMs: number;
	}): Promise<WorkerResponse> {
		const run = async (): Promise<WorkerResponse> => {
			await this._ensureStarted();
			const proc = this._proc;
			if (!proc || !proc.writeLine) {
				throw new Error('Excel COM preview worker stdin is unavailable.');
			}
			const id = String(this._nextId++);
			return new Promise<WorkerResponse>((resolve, reject) => {
				const timer = setTimeout(() => {
					if (this._pending?.id === id) {
						this._pending = undefined;
					}
					this.dispose();
					reject(new Error(`Excel preview timed out after ${Math.round(payload.timeoutMs / 1000)}s.`));
				}, payload.timeoutMs);
				this._pending = { id, resolve, reject, timer };
				const ok = proc.writeLine!(JSON.stringify({ id, ...payload }));
				if (!ok) {
					this._pending = undefined;
					clearTimeout(timer);
					this.dispose();
					reject(new Error('Failed to send request to Excel COM preview worker.'));
				}
			}).finally(() => {
				this._touchIdle();
			});
		};
		const chained = this._queue.then(run, run);
		this._queue = chained.then(() => undefined, () => undefined);
		return chained;
	}

	cancelActive(): void {
		if (this._pending) {
			const p = this._pending;
			this._pending = undefined;
			clearTimeout(p.timer);
			p.reject(new Error('Preview cancelled.'));
		}
		this.dispose();
	}

	dispose(): void {
		if (this._idleTimer !== undefined) {
			clearTimeout(this._idleTimer);
			this._idleTimer = undefined;
		}
		const proc = this._proc;
		this._proc = undefined;
		this._readyPromise = undefined;
		if (proc) {
			try { proc.writeLine?.('{"cmd":"quit"}'); } catch { /* ignore */ }
			try { proc.endInput?.(); } catch { /* ignore */ }
			proc.kill();
		}
	}
}

const warmWorker = new WarmExcelPreviewWorker();

/** Cancels any in-flight Excel COM preview and tears down the worker cleanly. */
export function cancelActivePowerQueryPreview(): void {
	warmWorker.cancelActive();
}

/** Disposes the idle warm Excel COM preview worker (called on extension deactivate). */
export function disposeExcelPreviewSession(): void {
	warmWorker.dispose();
}

function fileMtimeMs(filePath: string): number {
	try {
		return hostPlatform().stat(filePath).mtimeMs;
	} catch {
		return 0;
	}
}

/**
 * Evaluates a Power Query query for live data preview. On Windows, uses a warm
 * hidden Excel COM session against a read-only copy of the workbook (supporting
 * step-by-step slicing, unsaved draft evaluation, and scalar/list/record
 * wrapping); falls back to offline `#table(...)` literal preview when Excel is
 * unavailable or on non-Windows/web platforms.
 */
export async function previewPowerQuery(
	filePath: string,
	queryName: string,
	formula: string,
	maxRowsOrOptions: number | PowerQueryPreviewOptions = 100,
): Promise<PowerQueryPreviewResult> {
	const opts: PowerQueryPreviewOptions = typeof maxRowsOrOptions === 'number'
		? { maxRows: maxRowsOrOptions }
		: maxRowsOrOptions;
	const maxRows = Math.max(1, Math.min(2000, Math.floor(opts.maxRows ?? 100)));
	const timeoutMs = opts.timeoutMs ?? 45_000;
	const sliced = sliceFormulaToStep(formula, opts.stepName);
	const wrapped = wrapFormulaForTablePreview(sliced);
	const startedAt = Date.now();

	if (osPlatform() === 'win32') {
		try {
			const res = await warmWorker.request({
				filePath,
				mtimeMs: fileMtimeMs(filePath),
				queryName,
				overrideFormula: wrapped,
				maxRows,
				timeoutMs,
			});
			const elapsedMs = Date.now() - startedAt;
			if (res.ok) {
				const columns = Array.isArray(res.columns) ? res.columns : [];
				const rows = Array.isArray(res.rows) ? res.rows : [];
				return {
					source: 'excel-com',
					columns,
					rows,
					totalRowCount: res.totalRowCount,
					truncated: res.truncated,
					...(opts.stepName ? { stepName: opts.stepName } : {}),
					elapsedMs,
					sessionReused: res.reused === true,
					profiles: computeColumnProfiles(columns, rows),
				};
			}
			const friendlyErr = formatExcelComPreviewError(res.error ?? '');
			const fallback = tryExtractLiteralTablePreview(sliced);
			if (fallback) {
				return {
					source: 'offline-literal',
					columns: fallback.columns,
					rows: fallback.rows,
					totalRowCount: fallback.rows.length,
					...(opts.stepName ? { stepName: opts.stepName } : {}),
					elapsedMs,
					profiles: computeColumnProfiles(fallback.columns, fallback.rows),
					message: `Excel COM preview failed (${friendlyErr}); showing offline literal preview.`,
				};
			}
			return {
				source: 'unavailable',
				columns: [],
				rows: [],
				...(opts.stepName ? { stepName: opts.stepName } : {}),
				elapsedMs,
				message: friendlyErr,
			};
		} catch (err) {
			const elapsedMs = Date.now() - startedAt;
			const rawMsg = err instanceof Error ? err.message : String(err);
			if (/cancelled/i.test(rawMsg)) {
				return {
					source: 'unavailable',
					columns: [],
					rows: [],
					...(opts.stepName ? { stepName: opts.stepName } : {}),
					elapsedMs,
					message: 'Preview cancelled.',
				};
			}
			const friendlyErr = formatExcelComPreviewError(rawMsg);
			const fallback = tryExtractLiteralTablePreview(sliced);
			if (fallback) {
				return {
					source: 'offline-literal',
					columns: fallback.columns,
					rows: fallback.rows,
					totalRowCount: fallback.rows.length,
					...(opts.stepName ? { stepName: opts.stepName } : {}),
					elapsedMs,
					profiles: computeColumnProfiles(fallback.columns, fallback.rows),
					message: `Excel COM unavailable (${friendlyErr}); showing offline literal preview.`,
				};
			}
			return {
				source: 'unavailable',
				columns: [],
				rows: [],
				...(opts.stepName ? { stepName: opts.stepName } : {}),
				elapsedMs,
				message: `Excel COM preview failed: ${friendlyErr}`,
			};
		}
	}

	const fallback = tryExtractLiteralTablePreview(sliced);
	if (fallback) {
		return {
			source: 'offline-literal',
			columns: fallback.columns,
			rows: fallback.rows,
			totalRowCount: fallback.rows.length,
			...(opts.stepName ? { stepName: opts.stepName } : {}),
			profiles: computeColumnProfiles(fallback.columns, fallback.rows),
			message: 'Offline literal preview (live Excel COM evaluation is Windows-only).',
		};
	}
	return {
		source: 'unavailable',
		columns: [],
		rows: [],
		...(opts.stepName ? { stepName: opts.stepName } : {}),
		message: 'Live query evaluation requires Windows with Excel installed.',
	};
}
