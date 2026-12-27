// Pure, VS Code-independent CodeLens planner for VBA modules.
//
// Plans lenses directly from the active module's text (fast local AST parse +
// test directive scan) without waiting for full-project indexing. Reference
// counts are resolved lazily by the VS Code provider only for visible lenses.

import { parseModule } from './analyzer/parser/parseModule';
import type { ProcedureNode } from './analyzer/parser/nodes';
import { lineStartOffsets, offsetToLineColumn } from './vbaSourceScan';
import { discoverVbaTestsFromModule } from './vbaTestRunner';

type VbaCodeLensKind = 'runTest' | 'references';

export interface PlannedVbaCodeLens {
    readonly kind: VbaCodeLensKind;
    /** 0-based line of the procedure header. */
    readonly line: number;
    /** 0-based inclusive end line of the procedure body. */
    readonly endLine: number;
    /** 0-based start column of the procedure name identifier. */
    readonly character: number;
    /** 0-based end column of the procedure name identifier. */
    readonly endCharacter: number;
    /** 0-based start character offset of the procedure name in `source`. */
    readonly nameStartOffset: number;
    /** 0-based end character offset of the procedure name in `source`. */
    readonly nameEndOffset: number;
    readonly procedureName: string;
    readonly procedureKind: ProcedureNode['procKind'];
    /** Test identifier when `kind === 'runTest'`. */
    readonly testId?: string;
}

/**
 * Plans CodeLenses for a single VBA module in source order:
 * - For discovered `@xlide-test` / `@TestMethod` procedures: a `runTest` lens
 *   followed by a `references` lens.
 * - For all other `Sub`, `Function`, and `Property` declarations: a `references` lens.
 */
export function planVbaCodeLenses(
    moduleName: string,
    moduleType: string,
    source: string,
    options: { includeTestLenses?: boolean } = {},
): PlannedVbaCodeLens[] {
    if (!source || source.trim().length === 0) {
        return [];
    }

    const parsed = parseModule(source);
    const procedures = parsed.members.filter(
        (member): member is ProcedureNode => member.kind === 'Procedure',
    );
    if (procedures.length === 0) {
        return [];
    }

    const includeTestLenses = options.includeTestLenses !== false;
    const testsByProcLower = new Map<string, string>();
    if (includeTestLenses) {
        for (const test of discoverVbaTestsFromModule({ name: moduleName, type: moduleType, source })) {
            testsByProcLower.set(test.procedureName.toLowerCase(), test.id);
        }
    }

    const lineStarts = lineStartOffsets(source);
    const planned: PlannedVbaCodeLens[] = [];

    for (const proc of procedures) {
        const nameSpan = proc.nameSpan ?? proc.span;
        const nameStart = offsetToLineColumn(lineStarts, nameSpan.start);
        const nameEnd = offsetToLineColumn(lineStarts, nameSpan.end);
        const procEnd = offsetToLineColumn(lineStarts, proc.span.end);
        const startLine = nameStart.line - 1;
        const startCharacter = nameStart.column - 1;
        const endCharacter = nameEnd.line === nameStart.line
            ? nameEnd.column - 1
            : startCharacter + proc.name.length;
        const base = {
            line: startLine,
            endLine: Math.max(startLine, procEnd.line - 1),
            character: startCharacter,
            endCharacter,
            nameStartOffset: nameSpan.start,
            nameEndOffset: nameSpan.end,
            procedureName: proc.name,
            procedureKind: proc.procKind,
        };

        if (proc.procKind === 'Sub') {
            const testId = testsByProcLower.get(proc.name.toLowerCase());
            if (testId !== undefined) {
                planned.push({ ...base, kind: 'runTest', testId });
            }
        }

        planned.push({ ...base, kind: 'references' });
    }

    return planned;
}
