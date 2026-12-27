// Windows Excel COM live preview for Power Query queries (with a warm
// idle-timeout Excel COM worker, step-by-step & unsaved draft evaluation,
// non-table scalar/list/record/function/binary wrapping, single-call bulk
// range reading, column profiling, and clean cancellation), plus instant
// offline literal `#table(...)` preview on all platforms.

import { errorMessage } from '../util/errors';
import { osPlatform } from '../util/osPlatform';
import { hostPlatform } from '../vba/hostPlatform';
import { psSingleQuoted, runPowerShell, type PowerShellRun } from '../util/powershell';
import { uiT } from '../uiI18n';
import '../uiI18nPolishBatch3Catalog';
import {
	buildLetFormula,
	extractAppliedSteps,
} from '../vba/powerQuery/sectionParser';
import { tryExtractLiteralTablePreview } from './mLanguage';

type PowerQueryInferredColumnType = 'number' | 'text' | 'logical' | 'date' | 'mixed' | 'empty';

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
	/**
	 * When false (used by one-shot agent tool calls), immediately tear down the
	 * idle warm Excel COM session once the preview completes instead of keeping
	 * it warm until the idle timeout. Default true for interactive PQ Editor use.
	 */
	keepSessionWarm?: boolean;
}

const WORKER_READY_SENTINEL = 'XLIDE_PQ_WORKER_READY';
const WORKER_RES_SENTINEL = 'XLIDE_PQ_WORKER_RES|';
const WORKER_IDLE_TIMEOUT_MS = 90_000;
const WORKER_GRACEFUL_QUIT_MS = 2_500;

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
	if (idx < 0 || (idx === steps.length - 1 && steps[idx].isResult)) {
		return formula;
	}
	const sliced = steps.slice(0, idx + 1).map((s) => ({
		name: s.name,
		expression: s.expression,
	}));
	return buildLetFormula(sliced, steps[idx].name);
}

/**
 * Wraps an arbitrary M expression so that non-table results (scalars,
 * parameters, lists, records, functions, binaries, types, and 0-column empty
 * tables) are safely coerced into a table that Excel's `QueryTable` can render
 * without failing.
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
		'        if Value.Is(__xlide_res, type table) then',
		'            (if Table.ColumnCount(__xlide_res) = 0 then #table({"(Empty Table)"}, {}) else __xlide_res)',
		'        else if Value.Is(__xlide_res, type list) then Table.FromList(__xlide_res, Splitter.SplitByNothing(), {"Value"})',
		'        else if Value.Is(__xlide_res, type record) then Record.ToTable(__xlide_res)',
		'        else if Value.Is(__xlide_res, type function) then #table({"Function"}, {{"<function>"}})',
		'        else if Value.Is(__xlide_res, type binary) then #table({"Binary", "Bytes"}, {{"<binary>", Binary.Length(__xlide_res)}})',
		'        else if Value.Is(__xlide_res, type type) then #table({"Type"}, {{"<type>"}})',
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
		return uiT('ui.webviews.pqEditor.livePreview.noRowsReturned');
	}
	if (/Formula\.Firewall/i.test(text)) {
		return uiT('ui.webviews.pqEditor.livePreview.firewallBlocked');
	}
	if (/DataSource\.Error|credentials|Access to the resource is forbidden|not authorized/i.test(text)) {
		return uiT('ui.webviews.pqEditor.livePreview.authError', { detail: text });
	}
	if (/80040154|Retrieving the COM class factory|Cannot create ActiveX/i.test(text)) {
		return uiT('ui.webviews.pqEditor.livePreview.excelNotRegistered');
	}
	if (/Expression\.SyntaxError|Expression\.Error|Token .* expected/i.test(text)) {
		return uiT('ui.webviews.pqEditor.livePreview.formulaEvalError', { detail: text });
	}
	if (/cannot access the file|being used by another process|0x800A03EC/i.test(text)) {
		return uiT('ui.webviews.pqEditor.livePreview.workbookAccessError', { detail: text });
	}
	return text;
}

/**
 * Shared PowerShell snippet that reads the preview slice from `$ws.UsedRange`
 * in a SINGLE COM call via `.Resize($limit, $colCount).Value()` (avoiding
 * O(rows * cols) COM round-trips and narrow-column `"###"` truncation).
 */
const PS_READ_USED_RANGE_BULK = [
	'  $used = $ws.UsedRange',
	'  $rowCount = [int]$used.Rows.Count',
	'  $colCount = [int]$used.Columns.Count',
	'  $limit = [Math]::Min($rowCount, $maxRows + 1)',
	'  $cols = New-Object System.Collections.Generic.List[string]',
	'  $dataRows = New-Object System.Collections.Generic.List[object]',
	'  if ($colCount -gt 0 -and $limit -gt 0) {',
	'    $vals = $used.Resize($limit, $colCount).Value()',
	'    if ($limit -eq 1 -and $colCount -eq 1) {',
	'      $cols.Add($(if ($null -eq $vals) { "" } else { [string]$vals }))',
	'    } else {',
	'      for ($c = 1; $c -le $colCount; $c++) {',
	'        $hv = $vals[1, $c]',
	'        $cols.Add($(if ($null -eq $hv) { "" } else { [string]$hv }))',
	'      }',
	'      $cvErrMap = @{ -2146826288 = "#NULL!"; -2146826281 = "#DIV/0!"; -2146826273 = "#VALUE!"; -2146826265 = "#REF!"; -2146826259 = "#NAME?"; -2146826252 = "#NUM!"; -2146826246 = "#N/A" }',
	'      for ($r = 2; $r -le $limit; $r++) {',
	'        $row = [string[]]::new($colCount)',
	'        for ($c = 1; $c -le $colCount; $c++) {',
	'          $cv = $vals[$r, $c]',
	'          if ($null -eq $cv) { $row[$c - 1] = "" }',
	'          elseif ($cv -is [int] -and $cvErrMap.ContainsKey($cv)) { $row[$c - 1] = $cvErrMap[$cv] }',
	'          elseif ($cv -is [DateTime]) { $row[$c - 1] = $cv.ToString("yyyy-MM-dd HH:mm:ss", [System.Globalization.CultureInfo]::InvariantCulture).Replace(" 00:00:00", "") }',
	'          else { $row[$c - 1] = [string]$cv }',
	'        }',
	'        $dataRows.Add($row)',
	'      }',
	'    }',
	'  }',
];

/**
 * Builds a one-shot PowerShell script that opens a read-only copy of `filePath`
 * in a hidden Excel instance, refreshes a temporary QueryTable bound to
 * `queryName` (optionally overriding its in-memory formula without saving),
 * reads up to `maxRows` rows in a single bulk COM call, and closes without saving.
 */
export function buildExcelPowerQueryPreviewScript(
	filePath: string,
	queryName: string,
	maxRows = 100,
	overrideFormula?: string,
): string {
	const clampedMax = Number.isFinite(maxRows) ? Math.max(1, Math.min(2000, Math.floor(maxRows))) : 100;
	return [
		'$ErrorActionPreference = "Stop"',
		`$targetPath = ${psSingleQuoted(filePath)}`,
		`$queryName = ${psSingleQuoted(queryName)}`,
		`$maxRows = ${clampedMax}`,
		...(overrideFormula !== undefined ? [`$overrideFormula = ${psSingleQuoted(overrideFormula)}`] : ['$overrideFormula = $null']),
		'$excel = $null',
		'$wb = $null',
		'$shadowPath = $null',
		'try {',
		'  $ext = [System.IO.Path]::GetExtension($targetPath)',
		'  if (-not $ext) { $ext = ".xlsx" }',
		'  $shadowPath = Join-Path ([System.IO.Path]::GetTempPath()) ("xlide-pq-preview-" + [Guid]::NewGuid().ToString("N") + $ext)',
		'  [System.IO.File]::Copy($targetPath, $shadowPath, $true)',
		'  $excel = New-Object -ComObject Excel.Application',
		'  $excel.AutomationSecurity = 3',
		'  $excel.EnableEvents = $false',
		'  $excel.Visible = $false',
		'  $excel.DisplayAlerts = $false',
		'  $wb = $excel.Workbooks.Open($shadowPath, 0, $true)',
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
		...PS_READ_USED_RANGE_BULK,
		'  $payload = @{ columns = $cols.ToArray(); rows = $dataRows.ToArray(); totalRowCount = [Math]::Max(0, $rowCount - 1); truncated = ($rowCount - 1 -gt $maxRows) }',
		'  [Console]::Out.WriteLine("XLIDE_PQ_PREVIEW|" + ($payload | ConvertTo-Json -Depth 6 -Compress))',
		'} finally {',
		'  if ($wb) { try { $wb.Close($false) } catch { }; try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) } catch { } }',
		'  if ($excel) { try { $excel.Quit() } catch { }; try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch { } }',
		'  try { [GC]::Collect(); [GC]::WaitForPendingFinalizers() } catch { }',
		'  if ($shadowPath -and (Test-Path -LiteralPath $shadowPath)) { try { Remove-Item -LiteralPath $shadowPath -Force -ErrorAction SilentlyContinue } catch { } }',
		'}',
	].join('\n');
}

/**
 * Builds the persistent warm Excel COM worker script. It reads single-line
 * JSON requests from stdin and writes `XLIDE_PQ_WORKER_RES|<json>` responses
 * to stdout, reusing the hidden Excel instance and open read-only workbook
 * across step-by-step and draft previews, cleaning up temporary worksheets and
 * connections after every refresh, and reporting Excel's PID on READY so hard
 * cancel/timeout never leaves an orphaned EXCEL.EXE behind.
 */
export function buildExcelPreviewWorkerScript(): string {
	return [
		'[Console]::InputEncoding = [System.Text.Encoding]::UTF8',
		'$ErrorActionPreference = "Stop"',
		'Add-Type -TypeDefinition \'using System; using System.Runtime.InteropServices; public static class XlideWin32 { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId); [DllImport("kernel32.dll", CharSet = CharSet.Unicode)] public static extern IntPtr CreateJobObject(IntPtr lpJobAttributes, string lpName); [DllImport("kernel32.dll")] public static extern bool SetInformationJobObject(IntPtr hJob, int infoType, ref JOBOBJECT_EXTENDED_LIMIT_INFORMATION lpJobObjectInfo, uint cbJobObjectInfoLength); [DllImport("kernel32.dll")] public static extern IntPtr OpenProcess(uint dwDesiredAccess, bool bInheritHandle, uint dwProcessId); [DllImport("kernel32.dll")] public static extern bool AssignProcessToJobObject(IntPtr hJob, IntPtr hProcess); [DllImport("kernel32.dll")] public static extern bool CloseHandle(IntPtr hObject); [StructLayout(LayoutKind.Sequential)] public struct JOBOBJECT_BASIC_LIMIT_INFORMATION { public long PerProcessUserTimeLimit; public long PerJobUserTimeLimit; public uint LimitFlags; public UIntPtr MinimumWorkingSetSize; public UIntPtr MaximumWorkingSetSize; public uint ActiveProcessLimit; public UIntPtr Affinity; public uint PriorityClass; public uint SchedulingClass; } [StructLayout(LayoutKind.Sequential)] public struct IO_COUNTERS { public ulong ReadOperationCount; public ulong WriteOperationCount; public ulong OtherOperationCount; public ulong ReadTransferCount; public ulong WriteTransferCount; public ulong OtherTransferCount; } [StructLayout(LayoutKind.Sequential)] public struct JOBOBJECT_EXTENDED_LIMIT_INFORMATION { public JOBOBJECT_BASIC_LIMIT_INFORMATION BasicLimitInformation; public IO_COUNTERS IoInfo; public UIntPtr ProcessMemoryLimit; public UIntPtr JobMemoryLimit; public UIntPtr PeakProcessMemoryUsed; public UIntPtr PeakJobMemoryUsed; } public static IntPtr BindKillOnClose(uint pid) { IntPtr job = CreateJobObject(IntPtr.Zero, null); if (job == IntPtr.Zero) return IntPtr.Zero; var info = new JOBOBJECT_EXTENDED_LIMIT_INFORMATION(); info.BasicLimitInformation.LimitFlags = 0x2000; SetInformationJobObject(job, 9, ref info, (uint)Marshal.SizeOf(info)); IntPtr proc = OpenProcess(0x101, false, pid); if (proc != IntPtr.Zero) { AssignProcessToJobObject(job, proc); CloseHandle(proc); } return job; } }\' -ErrorAction SilentlyContinue',
		'$excel = $null',
		'$wb = $null',
		'$jobHandle = [IntPtr]::Zero',
		'$wbPath = ""',
		'$wbStamp = ""',
		'$shadowPath = $null',
		'try {',
		'  $excel = New-Object -ComObject Excel.Application',
		'  $excel.AutomationSecurity = 3',
		'  $excel.EnableEvents = $false',
		'  $excel.Visible = $false',
		'  $excel.DisplayAlerts = $false',
		'  $excelPid = 0',
		'  try { [uint32]$p = 0; [void][XlideWin32]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$p); $excelPid = [int]$p; if ($p -gt 0) { $jobHandle = [XlideWin32]::BindKillOnClose($p) } } catch { }',
		`  [Console]::Out.WriteLine("${WORKER_READY_SENTINEL}|" + $excelPid)`,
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
		'      $stamp = [string]$req.fileStamp',
		'      $queryName = [string]$req.queryName',
		'      $maxRows = [Math]::Max(1, [Math]::Min(2000, [int]$req.maxRows))',
		'      $overrideFormula = $req.overrideFormula',
		'      $reused = $false',
		'      if ($wb -and $stamp -ne "" -and ($wbPath -ieq $targetPath) -and ($wbStamp -eq $stamp)) {',
		'        try { [void]$wb.Name; $reused = $true } catch { $wb = $null; $wbPath = ""; $wbStamp = "" }',
		'      }',
		'      if (-not $reused) {',
		'        if ($wb) { try { $wb.Close($false) } catch { }; try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) } catch { }; $wb = $null }',
		'        if ($shadowPath -and (Test-Path -LiteralPath $shadowPath)) { try { Remove-Item -LiteralPath $shadowPath -Force -ErrorAction SilentlyContinue } catch { } }',
		'        $ext = [System.IO.Path]::GetExtension($targetPath)',
		'        if (-not $ext) { $ext = ".xlsx" }',
		'        $shadowPath = Join-Path ([System.IO.Path]::GetTempPath()) ("xlide-pq-preview-" + [Guid]::NewGuid().ToString("N") + $ext)',
		'        [System.IO.File]::Copy($targetPath, $shadowPath, $true)',
		'        $wb = $excel.Workbooks.Open($shadowPath, 0, $true)',
		'        $wbPath = $targetPath',
		'        $wbStamp = $stamp',
		'      }',
		'      $found = $null',
		'      $createdTemp = $false',
		'      $origFormula = $null',
		'      $ws = $null',
		'      $qt = $null',
		'      $wbConn = $null',
		'      $used = $null',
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
		'        try { $wbConn = $qt.WorkbookConnection } catch { }',
		'        $qt.CommandType = 2',
		'        $qt.CommandText = @($sql)',
		'        $qt.BackgroundQuery = $false',
		'        [void]$qt.Refresh($false)',
		...PS_READ_USED_RANGE_BULK.map((l) => '      ' + l),
		'        $resp = @{ id = $id; ok = $true; reused = $reused; columns = $cols.ToArray(); rows = $dataRows.ToArray(); totalRowCount = [Math]::Max(0, $rowCount - 1); truncated = ($rowCount - 1 -gt $maxRows) }',
		`        [Console]::Out.WriteLine("${WORKER_RES_SENTINEL}" + ($resp | ConvertTo-Json -Depth 6 -Compress))`,
		'        [Console]::Out.Flush()',
		'      } finally {',
		'        if ($ws) { try { $ws.Delete() } catch { } }',
		'        if ($wbConn) { try { $wbConn.Delete() } catch { } }',
		'        if ($createdTemp -and $found) { try { $found.Delete() } catch { } }',
		'        elseif ($null -ne $origFormula -and $found) { try { $found.Formula = $origFormula } catch { } }',
		'        foreach ($comObj in @($used, $qt, $wbConn, $ws, $found)) {',
		'          if ($null -ne $comObj) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($comObj) } catch { } }',
		'        }',
		'      }',
		'    } catch {',
		'      $errId = if ($req -and $req.id) { [string]$req.id } else { "" }',
		'      $errMsg = $_.Exception.Message',
		'      $errResp = @{ id = $errId; ok = $false; error = $errMsg }',
		`      [Console]::Out.WriteLine("${WORKER_RES_SENTINEL}" + ($errResp | ConvertTo-Json -Depth 4 -Compress))`,
		'      [Console]::Out.Flush()',
		'      # Invalidate workbook handle on unexpected COM disconnect so next request reopens cleanly',
		'      $excelAlive = $false',
		'      try { [void]$excel.Version; $excelAlive = $true } catch { }',
		'      if (-not $excelAlive) { $wb = $null; break }',
		'      try { if ($wb) { [void]$wb.Name } } catch { $wb = $null; $wbPath = ""; $wbStamp = "" }',
		'    }',
		'  }',
		'} finally {',
		'  if ($wb) { try { $wb.Close($false) } catch { }; try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) } catch { } }',
		'  if ($excel) { try { $excel.Quit() } catch { }; try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch { } }',
		'  try { [GC]::Collect(); [GC]::WaitForPendingFinalizers() } catch { }',
		'  if ($shadowPath -and (Test-Path -LiteralPath $shadowPath)) { try { Remove-Item -LiteralPath $shadowPath -Force -ErrorAction SilentlyContinue } catch { } }',
		'  if ($jobHandle -ne [IntPtr]::Zero) { try { [void][XlideWin32]::CloseHandle($jobHandle) } catch { } }',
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

class PreviewCancelledError extends Error {
	constructor() {
		super(uiT('ui.webviews.pqEditor.livePreview.cancelled'));
		this.name = 'PreviewCancelledError';
	}
}

class WarmExcelPreviewWorker {
	private _proc: PowerShellRun | undefined;
	private _excelPid: number | undefined;
	private _readyPromise: Promise<void> | undefined;
	private _idleTimer: ReturnType<typeof setTimeout> | undefined;
	private _nextId = 1;
	private _activeCount = 0;
	private _pending: {
		id: string;
		resolve: (res: WorkerResponse) => void;
		reject: (err: Error) => void;
		timer: ReturnType<typeof setTimeout>;
	} | undefined;
	private _queue: Promise<void> = Promise.resolve();

	private _clearIdle(): void {
		if (this._idleTimer !== undefined) {
			clearTimeout(this._idleTimer);
			this._idleTimer = undefined;
		}
	}

	private _touchIdle(): void {
		this._clearIdle();
		if (this._activeCount > 0 || !this._proc) {
			return;
		}
		this._idleTimer = setTimeout(() => {
			this.dispose(/* force */ false);
		}, WORKER_IDLE_TIMEOUT_MS);
	}

	private _ensureStarted(): Promise<void> {
		if (this._proc && this._readyPromise) {
			return this._readyPromise;
		}
		this._readyPromise = new Promise<void>((resolve, reject) => {
			let ready = false;
			let proc: PowerShellRun | undefined;
			const startTimer = setTimeout(() => {
				if (!ready && this._proc === proc) {
					this.dispose(/* force */ true);
					reject(new Error(uiT('ui.webviews.pqEditor.livePreview.workerStartupTimeout')));
				}
			}, 30_000);

			proc = runPowerShell({
				script: buildExcelPreviewWorkerScript(),
				retainStdoutLines: false,
				onStdoutLine: (line) => {
					if (this._proc !== proc) {
						// Worker was cancelled/disposed while Excel was starting; kill any late-reported PID.
						if (line.startsWith(`${WORKER_READY_SENTINEL}|`) && osPlatform() === 'win32') {
							const latePid = Number(line.split('|')[1]);
							if (Number.isInteger(latePid) && latePid > 0) {
								try {
									runPowerShell({
										script: `Stop-Process -Id ${latePid} -Force -ErrorAction SilentlyContinue`,
										timeoutMs: 5_000,
									});
								} catch {
									// Best-effort cleanup
								}
							}
						}
						return;
					}
					if (!ready && (line === WORKER_READY_SENTINEL || line.startsWith(`${WORKER_READY_SENTINEL}|`))) {
						ready = true;
						const parts = line.split('|');
						const parsedPid = parts.length > 1 ? Number(parts[1]) : 0;
						if (Number.isInteger(parsedPid) && parsedPid > 0) {
							this._excelPid = parsedPid;
						}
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
			this._excelPid = undefined;
			void proc.result.then((res) => {
				const isCurrent = this._proc === proc;
				clearTimeout(startTimer);
				const reason = res.stderrLines.join(' ').trim()
					|| res.spawnError?.message
					|| uiT('ui.webviews.pqEditor.livePreview.workerExitedUnexpectedly');
				if (!ready) {
					reject(new Error(reason));
				}
				if (!isCurrent) {
					return;
				}
				this._proc = undefined;
				this._excelPid = undefined;
				this._readyPromise = undefined;
				this._clearIdle();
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

	private _cancelGen = 0;

	request(payload: {
		filePath: string;
		fileStamp: string;
		queryName: string;
		overrideFormula: string;
		maxRows: number;
		timeoutMs: number;
	}): Promise<WorkerResponse> {
		const gen = this._cancelGen;
		this._activeCount++;
		this._clearIdle();
		const run = async (): Promise<WorkerResponse> => {
			if (gen !== this._cancelGen) {
				throw new PreviewCancelledError();
			}
			this._clearIdle();
			await this._ensureStarted();
			if (gen !== this._cancelGen) {
				throw new PreviewCancelledError();
			}
			const proc = this._proc;
			if (!proc || !proc.writeLine) {
				throw new Error(uiT('ui.webviews.pqEditor.livePreview.workerStdinUnavailable'));
			}
			const id = String(this._nextId++);
			return new Promise<WorkerResponse>((resolve, reject) => {
				const timer = setTimeout(() => {
					if (this._pending?.id === id) {
						this._pending = undefined;
					}
					this.dispose(/* force */ true);
					reject(new Error(uiT('ui.webviews.pqEditor.livePreview.timedOut', {
						seconds: Math.round(payload.timeoutMs / 1000),
					})));
				}, payload.timeoutMs);
				this._pending = { id, resolve, reject, timer };
				const ok = proc.writeLine!(JSON.stringify({ id, ...payload }));
				if (!ok) {
					this._pending = undefined;
					clearTimeout(timer);
					this.dispose(/* force */ true);
					reject(new Error(uiT('ui.webviews.pqEditor.livePreview.workerSendFailed')));
				}
			});
		};
		const chained = this._queue.then(run, run).finally(() => {
			this._activeCount = Math.max(0, this._activeCount - 1);
			this._touchIdle();
		});
		this._queue = chained.then(() => undefined, () => undefined);
		return chained;
	}

	cancelActive(): void {
		if (!this._pending && this._activeCount === 0) {
			// Keep an idle warm Excel session alive across query switches.
			return;
		}
		this._cancelGen++;
		if (this._pending) {
			const p = this._pending;
			this._pending = undefined;
			clearTimeout(p.timer);
			p.reject(new PreviewCancelledError());
		}
		this.dispose(/* force */ true);
	}

	hasPendingRequest(): boolean {
		return this._pending !== undefined;
	}

	isIdle(): boolean {
		return this._pending === undefined && this._activeCount === 0;
	}

	dispose(force = false): Promise<void> {
		this._clearIdle();
		if (this._pending) {
			const p = this._pending;
			this._pending = undefined;
			clearTimeout(p.timer);
			p.reject(new Error(uiT('ui.webviews.pqEditor.livePreview.workerDisposed')));
		}
		const proc = this._proc;
		const excelPid = this._excelPid;
		this._proc = undefined;
		this._excelPid = undefined;
		this._readyPromise = undefined;
		if (!proc) {
			return Promise.resolve();
		}
		const forceKill = (): void => {
			proc.kill();
			if (excelPid && osPlatform() === 'win32') {
				try {
					runPowerShell({
						script: `Stop-Process -Id ${excelPid} -Force -ErrorAction SilentlyContinue`,
						timeoutMs: 5_000,
					});
				} catch {
					// Best-effort cleanup of orphaned DCOM Excel instance
				}
			}
		};
		if (force) {
			forceKill();
			return Promise.resolve();
		}
		// Graceful shutdown: let PowerShell execute finally { $wb.Close($false); $excel.Quit() }
		try { proc.writeLine?.('{"cmd":"quit"}'); } catch { /* ignore */ }
		try { proc.endInput?.(); } catch { /* ignore */ }
		return new Promise<void>((resolve) => {
			let settled = false;
			const finish = (): void => {
				if (settled) {
					return;
				}
				settled = true;
				clearTimeout(fallbackTimer);
				resolve();
			};
			const fallbackTimer = setTimeout(() => {
				forceKill();
				finish();
			}, WORKER_GRACEFUL_QUIT_MS);
			void proc.result.finally(finish);
		});
	}
}

const warmWorker = new WarmExcelPreviewWorker();

/** Cancels any in-flight Excel COM preview and tears down the worker cleanly. */
export function cancelActivePowerQueryPreview(): void {
	warmWorker.cancelActive();
}

/** Disposes the idle warm Excel COM preview worker (called on extension deactivate). */
export function disposeExcelPreviewSession(): Promise<void> {
	return warmWorker.dispose(/* force */ warmWorker.hasPendingRequest());
}

function fileCacheStamp(filePath: string): string {
	try {
		const st = hostPlatform().stat(filePath);
		return `${st.mtimeMs}:${st.size}`;
	} catch {
		return '';
	}
}

/**
 * Evaluates a Power Query query for live data preview. On Windows, uses a warm
 * hidden Excel COM session against a read-only copy of the workbook (supporting
 * step-by-step slicing, unsaved draft evaluation, and non-table wrapping);
 * falls back to offline `#table(...)` literal preview when Excel is unavailable
 * or on non-Windows/web platforms.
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
	const rawMax = opts.maxRows ?? 100;
	const maxRows = Number.isFinite(rawMax) ? Math.max(1, Math.min(2000, Math.floor(rawMax))) : 100;
	const rawTimeout = opts.timeoutMs ?? 45_000;
	const timeoutMs = Number.isFinite(rawTimeout) && rawTimeout > 0
		? Math.min(Math.floor(rawTimeout), 2_147_483_647)
		: 45_000;
	const sliced = sliceFormulaToStep(formula, opts.stepName);
	const wrapped = wrapFormulaForTablePreview(sliced);
	const startedAt = Date.now();

	if (osPlatform() === 'win32') {
		try {
			const res = await warmWorker.request({
				filePath,
				fileStamp: fileCacheStamp(filePath),
				queryName,
				overrideFormula: wrapped,
				maxRows,
				timeoutMs,
			});
			if (opts.keepSessionWarm === false && warmWorker.isIdle()) {
				await warmWorker.dispose(/* force */ false);
			}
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
					message: uiT('ui.webviews.pqEditor.livePreview.comFailedOfflineFallback', { error: friendlyErr }),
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
			const rawMsg = errorMessage(err);
			if (err instanceof PreviewCancelledError || /cancelled/i.test(rawMsg)) {
				return {
					source: 'unavailable',
					columns: [],
					rows: [],
					...(opts.stepName ? { stepName: opts.stepName } : {}),
					elapsedMs,
					message: uiT('ui.webviews.pqEditor.livePreview.cancelled'),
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
					message: uiT('ui.webviews.pqEditor.livePreview.comUnavailableOfflineFallback', { error: friendlyErr }),
				};
			}
			return {
				source: 'unavailable',
				columns: [],
				rows: [],
				...(opts.stepName ? { stepName: opts.stepName } : {}),
				elapsedMs,
				message: uiT('ui.webviews.pqEditor.livePreview.comFailed', { error: friendlyErr }),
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
			message: uiT('ui.webviews.pqEditor.livePreview.offlineWindowsOnly'),
		};
	}
	return {
		source: 'unavailable',
		columns: [],
		rows: [],
		...(opts.stepName ? { stepName: opts.stepName } : {}),
		message: uiT('ui.webviews.pqEditor.livePreview.requiresWindowsExcel'),
	};
}
