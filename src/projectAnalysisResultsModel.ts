import * as path from 'path';
import type {
    AnalysisSuppressionScope,
    ProjectAnalysisProblem,
    ProjectAnalysisResult,
    ProjectAnalysisSeverity,
    ProjectAnalysisSummaryCategory,
    ProjectAnalysisSummaryKind,
} from './vbaProjectWideAnalysis';
import { compareVbaModulesForTreeOrder, moduleTypeBadge, moduleTypeLabel } from './moduleDisplay';
import { uiT } from './uiI18n';
import './uiI18nWebviewsCatalog';

export interface ProjectAnalysisResultRow {
    index: number;
    suppressed: boolean;
    moduleName: string;
    moduleType: string;
    moduleIcon: string;
    moduleTypeLabel: string;
    location: string;
    line: number;
    column: number;
    endColumn: number;
    severity: ProjectAnalysisSeverity;
    code: string;
    ruleTitle: string;
    category: ProjectAnalysisSummaryCategory;
    diagnosticKind: ProjectAnalysisSummaryKind;
    vbeCompileEquivalent: boolean;
    quickFixAvailable: boolean;
    quickFixTitles: string[];
    suppressionScopes: AnalysisSuppressionScope[];
    message: string;
    specReference: string;
}

export interface ProjectAnalysisModuleGroup {
    moduleName: string;
    moduleType: string;
    moduleIcon: string;
    moduleTypeLabel: string;
    total: number;
    errorCount: number;
    warningCount: number;
    informationCount: number;
    rows: ProjectAnalysisResultRow[];
}

export interface ProjectAnalysisResultsModel {
    filePath: string;
    projectName: string;
    moduleCount: number;
    totalProblems: number;
    errorCount: number;
    warningCount: number;
    suppressedCount: number;
    vbeCompileEquivalentCount: number;
    nonVbeCompileEquivalentCount: number;
    byCategory: Array<{ name: ProjectAnalysisSummaryCategory; count: number }>;
    byDiagnosticKind: Array<{ name: ProjectAnalysisSummaryKind; count: number }>;
    rows: ProjectAnalysisResultRow[];
    suppressedRows: ProjectAnalysisResultRow[];
    groups: ProjectAnalysisModuleGroup[];
}

export function buildProjectAnalysisResultsModel(result: ProjectAnalysisResult): ProjectAnalysisResultsModel {
    const rows = result.problems.map((problem, index) => problemToRow(problem, index, false));
    const suppressedRows = (result.suppressedProblems ?? [])
        .map((problem, index) => problemToRow(problem, index, true));
    const groupsByModule = new Map<string, ProjectAnalysisModuleGroup>();

    for (const row of rows) {
        const key = row.moduleName.toLowerCase();
        let group = groupsByModule.get(key);
        if (!group) {
            group = {
                moduleName: row.moduleName,
                moduleType: row.moduleType,
                moduleIcon: row.moduleIcon,
                moduleTypeLabel: row.moduleTypeLabel,
                total: 0,
                errorCount: 0,
                warningCount: 0,
                informationCount: 0,
                rows: [],
            };
            groupsByModule.set(key, group);
        }
        group.total += 1;
        group.rows.push(row);
        switch (row.severity) {
            case 'error':
                group.errorCount += 1;
                break;
            case 'warning':
                group.warningCount += 1;
                break;
            case 'information':
                group.informationCount += 1;
                break;
        }
    }

    const groups = [...groupsByModule.values()].sort((left, right) =>
        compareVbaModulesForTreeOrder(left, right),
    );

    return {
        filePath: result.filePath,
        projectName: path.basename(result.filePath),
        moduleCount: result.moduleCount,
        totalProblems: rows.length,
        errorCount: result.errorCount,
        warningCount: result.warningCount,
        suppressedCount: result.summary.suppressedCount,
        vbeCompileEquivalentCount: result.summary.vbeCompileEquivalentCount,
        nonVbeCompileEquivalentCount: result.summary.nonVbeCompileEquivalentCount,
        byCategory: countEntries(result.summary.byCategory),
        byDiagnosticKind: countEntries(result.summary.byDiagnosticKind),
        rows,
        suppressedRows,
        groups,
    };
}

export function buildProjectAnalysisPlainText(model: ProjectAnalysisResultsModel): string {
    const lines = [
        uiT('ui.webviews.projectAnalysis.reportHeading', { projectName: model.projectName }),
        uiT('ui.webviews.projectAnalysis.reportCounts', {
            totalProblems: model.totalProblems,
            errorCount: model.errorCount,
            warningCount: model.warningCount,
            moduleCount: model.moduleCount,
        }),
        uiT('ui.webviews.projectAnalysis.reportEquivalence', {
            vbeCount: model.vbeCompileEquivalentCount,
            nonVbeCount: model.nonVbeCompileEquivalentCount,
        }),
    ];

    if (model.suppressedCount > 0) {
        lines.push(uiT('ui.webviews.projectAnalysis.reportSuppressed', { count: model.suppressedCount }));
    }
    lines.push(uiT('ui.webviews.projectAnalysis.reportCategories', { entries: formatCountEntries(model.byCategory) }));
    lines.push(uiT('ui.webviews.projectAnalysis.reportEvidence', { entries: formatCountEntries(model.byDiagnosticKind) }));
    lines.push('');

    for (const group of model.groups) {
        lines.push(`${group.moduleName} (${group.moduleType})`);
        for (const row of group.rows) {
            const code = row.code ? ` [${row.code}]` : '';
            lines.push(`  ${row.severity.toUpperCase()} ${row.location} ${row.message}${code}`);
        }
    }

    return lines.join('\n');
}

function problemToRow(
    problem: ProjectAnalysisProblem,
    index: number,
    suppressed: boolean,
): ProjectAnalysisResultRow {
    return {
        index,
        suppressed,
        moduleName: problem.moduleName,
        moduleType: problem.moduleType,
        moduleIcon: moduleTypeBadge(problem.moduleType),
        moduleTypeLabel: moduleTypeLabel(problem.moduleType),
        location: `${problem.moduleName}:${problem.line}:${problem.column}`,
        line: problem.line,
        column: problem.column,
        endColumn: problem.endColumn,
        severity: problem.severity,
        code: problem.code ?? '',
        ruleTitle: problem.ruleTitle ?? problem.code ?? uiT('ui.webviews.projectAnalysis.defaultRuleTitle'),
        category: problem.category ?? 'uncategorized',
        diagnosticKind: problem.diagnosticKind ?? 'unknown',
        vbeCompileEquivalent: problem.vbeCompileEquivalent === true,
        quickFixAvailable: problem.quickFixAvailable === true,
        quickFixTitles: problem.quickFixTitles ?? [],
        suppressionScopes: problem.suppressionScopes ?? ['module'],
        message: problem.message,
        specReference: problem.specReference ?? '',
    };
}

function countEntries<K extends string>(counts: Partial<Record<K, number>>): Array<{ name: K; count: number }> {
    return Object.entries(counts)
        .filter((entry): entry is [K, number] => typeof entry[1] === 'number' && entry[1] > 0)
        .sort(([left], [right]) => left.localeCompare(right))
        .map(([name, count]) => ({ name, count }));
}

function formatCountEntries<K extends string>(entries: readonly { name: K; count: number }[]): string {
    return entries.length === 0
        ? uiT('ui.webviews.projectAnalysis.none')
        : entries.map((entry) => `${entry.name} ${entry.count}`).join(', ');
}
