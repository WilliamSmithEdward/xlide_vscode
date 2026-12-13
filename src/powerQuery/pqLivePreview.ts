// Optional Windows Excel COM live preview for Power Query queries, plus
// instant offline literal `#table(...)` preview on all platforms.

import { osPlatform } from '../util/osPlatform';
import { psSingleQuoted, runPowerShell } from '../util/powershell';
import { tryExtractLiteralTablePreview } from './mLanguage';

export interface PowerQueryPreviewResult {
	source: 'excel-com' | 'offline-literal' | 'unavailable';
	columns: string[];
	rows: string[][];
	totalRowCount?: number;
	truncated?: boolean;
	message?: string;
}

const PREVIEW_SENTINEL = 'XLIDE_PQ_PREVIEW|';

/**
 * Builds the PowerShell script that opens a read-only copy of `filePath` in a
 * hidden Excel instance, refreshes a temporary QueryTable bound to `queryName`,
 * reads up to `maxRows` rows as JSON, and closes without saving.
 */
export function buildExcelPowerQueryPreviewScript(
	filePath: string,
	queryName: string,
	maxRows = 100,
): string {
	return [
		'$ErrorActionPreference = "Stop"',
		`$targetPath = ${psSingleQuoted(filePath)}`,
		`$queryName = ${psSingleQuoted(queryName)}`,
		`$maxRows = ${Math.max(1, Math.min(500, Math.floor(maxRows)))}`,
		'$excel = $null',
		'$wb = $null',
		'try {',
		'  $excel = New-Object -ComObject Excel.Application',
		'  $excel.Visible = $false',
		'  $excel.DisplayAlerts = $false',
		'  $wb = $excel.Workbooks.Open($targetPath, 0, $true)',
		'  $found = $null',
		'  foreach ($q in $wb.Queries) { if ($q.Name -ieq $queryName) { $found = $q; break } }',
		'  if (-not $found) { throw "Query not found in workbook: $queryName" }',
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
 * Evaluates a Power Query query for live data preview. On Windows, runs Excel
 * COM against a read-only copy of the workbook; if unavailable or on other
 * platforms, falls back to offline `#table(...)` literal preview when possible.
 */
export async function previewPowerQuery(
	filePath: string,
	queryName: string,
	formula: string,
	maxRows = 100,
): Promise<PowerQueryPreviewResult> {
	if (osPlatform() === 'win32') {
		try {
			const script = buildExcelPowerQueryPreviewScript(filePath, queryName, maxRows);
			const res = await runPowerShell({ script, timeoutMs: 45_000 }).result;
			const line = res.stdoutLines.find((l) => l.startsWith(PREVIEW_SENTINEL));
			if (line) {
				const parsed = JSON.parse(line.slice(PREVIEW_SENTINEL.length)) as {
					columns?: string[];
					rows?: string[][];
					totalRowCount?: number;
					truncated?: boolean;
				};
				return {
					source: 'excel-com',
					columns: Array.isArray(parsed.columns) ? parsed.columns : [],
					rows: Array.isArray(parsed.rows) ? parsed.rows : [],
					totalRowCount: parsed.totalRowCount,
					truncated: parsed.truncated,
				};
			}
			const errText = res.stderrLines.join(' ').trim();
			const fallback = tryExtractLiteralTablePreview(formula);
			if (fallback) {
				return {
					source: 'offline-literal',
					columns: fallback.columns,
					rows: fallback.rows,
					totalRowCount: fallback.rows.length,
					message: errText ? `Excel COM preview failed (${errText}); showing offline literal preview.` : undefined,
				};
			}
			return {
				source: 'unavailable',
				columns: [],
				rows: [],
				message: errText || 'Excel COM did not return preview rows for this query.',
			};
		} catch (err) {
			const fallback = tryExtractLiteralTablePreview(formula);
			if (fallback) {
				return {
					source: 'offline-literal',
					columns: fallback.columns,
					rows: fallback.rows,
					totalRowCount: fallback.rows.length,
					message: `Excel COM unavailable (${err instanceof Error ? err.message : String(err)}); showing offline literal preview.`,
				};
			}
			return {
				source: 'unavailable',
				columns: [],
				rows: [],
				message: `Excel COM preview failed: ${err instanceof Error ? err.message : String(err)}`,
			};
		}
	}

	const fallback = tryExtractLiteralTablePreview(formula);
	if (fallback) {
		return {
			source: 'offline-literal',
			columns: fallback.columns,
			rows: fallback.rows,
			totalRowCount: fallback.rows.length,
			message: 'Offline literal preview (live Excel COM evaluation is Windows-only).',
		};
	}
	return {
		source: 'unavailable',
		columns: [],
		rows: [],
		message: 'Live query evaluation requires Windows with Excel installed.',
	};
}
