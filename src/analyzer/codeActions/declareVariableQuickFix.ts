// Undeclared-variable quick-fix synthesis and declaration-site positioning (#539, #540, #542).
//
// Pure analyzer module (zero vscode or Node imports) used by `diagnosticCodeActions.ts`
// to synthesize `Dim` quick fixes for loop control variables and general procedure-body
// expressions, and to position declarations either at the top of the procedure or directly
// above the variable's first usage.

import { parseModule } from '../parser/parseModule';
import { tokenize } from '../lexer/tokenize';
import type {
    BodyNode,
    ExprNode,
    ForBlockNode,
    ModuleNode,
    ProcedureNode,
    SelectBlockNode,
    Span,
} from '../parser/nodes';
import type { VbaToken } from '../lexer/tokenKinds';
import {
    aboveUsageSiteFor,
    declarationSiteFor,
    findInnermostBlockOfKind,
    findTokenIndexAt,
    firstStatementTokenIndex,
    logicalStatementSpanAt,
    procedureBodyStartOffset,
    subStatementEndIndex,
    subStatementStartIndex,
    type DeclarationSite,
} from './declareVariablePlacement';

export type DeclareVariablePosition = 'top' | 'aboveUsage';

export interface DeclareVariableQuickFixData {
    variableName: string;
    declaredType: string;
    edit: {
        span: Span;
        newText: string;
    };
}

const PLAIN_IDENTIFIER_RE = /^\p{L}[\p{L}\p{M}\p{N}_]*$/u;

const SUFFIX_TYPES: Readonly<Record<string, string>> = {
    '%': 'Integer',
    '&': 'Long',
    '!': 'Single',
    '#': 'Double',
    '@': 'Currency',
    $: 'String',
    '^': 'LongLong',
};

const LOOP_SUFFIX_TYPES: Readonly<Record<string, string>> = {
    '%': 'Integer',
    '&': 'Long',
    '!': 'Single',
    '#': 'Double',
    '@': 'Currency',
    '^': 'LongLong',
};

const RESERVED_NON_DECLARABLE = new Set([
    'and',
    'as',
    'byref',
    'byval',
    'call',
    'case',
    'const',
    'dim',
    'do',
    'each',
    'else',
    'elseif',
    'empty',
    'end',
    'enum',
    'eqv',
    'exit',
    'false',
    'for',
    'function',
    'goto',
    'if',
    'imp',
    'in',
    'is',
    'let',
    'like',
    'loop',
    'me',
    'mod',
    'new',
    'next',
    'not',
    'nothing',
    'null',
    'on',
    'option',
    'or',
    'private',
    'property',
    'public',
    'redim',
    'resume',
    'select',
    'set',
    'static',
    'step',
    'sub',
    'then',
    'to',
    'true',
    'type',
    'until',
    'wend',
    'while',
    'with',
    'xor',
    // Host library qualifiers must never be offered as local variables when used bare without `.`.
    'vba',
    'excel',
    'word',
    'office',
    'access',
    'powerpoint',
    'outlook',
    'visio',
    'publisher',
    'msforms',
    'stdole',
    'scripting',
    'adodb',
    'dao',
]);

const ROW_COL_INDEX_CALLS = new Set(['cells', 'rows', 'columns', 'offset', 'resize']);
const COMPARISON_OPS = new Set(['=', '<>', '<', '>', '<=', '>=']);
const NUMERIC_INT_OPS = new Set(['+', '-', '*', '\\', 'mod']);
const NUMERIC_FLOAT_OPS = new Set(['/', '^']);
const LOGICAL_OPS = new Set(['and', 'or', 'xor']);
const BOOLEAN_PREFIX_KEYWORDS = new Set(['if', 'elseif', 'while', 'until', 'and', 'or', 'xor', '(']);

/**
 * Synthesizes `declareVariable` quick-fix metadata for undeclared `For` and `For Each`
 * loop variables when upstream did not attach one (#502).
 */
export function declareLoopVariableData(
    source: string,
    diagnosticSpan: Span,
    getParsed: () => ModuleNode,
    position: DeclareVariablePosition = 'top',
): DeclareVariableQuickFixData | undefined {
    const parsed = getParsed();
    const member = findEnclosingProcedure(parsed, diagnosticSpan);
    if (!member) {
        return undefined;
    }

    const forBlock = findMatchingForBlock(member.body, diagnosticSpan);
    if (
        !forBlock ||
        !forBlock.controlVariable ||
        !PLAIN_IDENTIFIER_RE.test(forBlock.controlVariable)
    ) {
        return undefined;
    }

    const variableName = forBlock.controlVariable;
    const suffix = forBlock.controlVariableSpan
        ? source[forBlock.controlVariableSpan.end]
        : undefined;
    const declaredType = inferLoopVariableType(forBlock, suffix);
    if (!declaredType) {
        return undefined;
    }

    const site = resolveDeclarationSite(source, member, variableName, diagnosticSpan, position);
    if (!site) {
        return undefined;
    }

    return buildDeclaration(variableName, declaredType, site);
}

/**
 * Synthesizes `declareVariable` quick-fix metadata for undeclared variables in any
 * statement or expression inside a procedure body when upstream did not attach one (#539):
 * comparisons (`If x = 1 Then`, `Do While x < 5`), `Select Case x`, call arguments
 * (`MsgBox x`, `Cells(x, 1).Value = 1`), arithmetic (`a = x + 1`), single-line `If`
 * assignments (`If True Then x = 1`), member receivers (`x.Value = 1`), `With x`,
 * indexed targets (`x(1) = 5`), file I/O (`Line Input #1, x`), and type-declaration
 * suffixes (`x$ = "a"`).
 */
export function declareUndeclaredVariableData(
    source: string,
    diagnosticSpan: Span,
    getParsed: () => ModuleNode,
    position: DeclareVariablePosition = 'top',
): DeclareVariableQuickFixData | undefined {
    const parsed = getParsed();
    const member = findEnclosingProcedure(parsed, diagnosticSpan);
    if (!member) {
        return undefined;
    }

    // Never synthesize a Dim for an undeclared identifier on the procedure header line
    // (such as an Optional parameter's default value) unless the procedure is single-line
    // and the span sits inside its body.
    const bodyStart = procedureBodyStartOffset(source, member);
    if (bodyStart === undefined || diagnosticSpan.start < bodyStart) {
        return undefined;
    }

    // Defer `For` / `For Each` control variables exclusively to the loop rules so illegal
    // combinations like `For s$ = 1 To 5` or `For Each x% In coll` stay rejected.
    if (findMatchingForBlock(member.body, diagnosticSpan)) {
        return undefined;
    }

    const extracted = extractVariableNameAndSuffix(source, diagnosticSpan);
    if (!extracted) {
        return undefined;
    }
    const { variableName, suffix } = extracted;

    const stmtSpan = logicalStatementSpanAt(source, diagnosticSpan.start);
    const stmtText = source.slice(stmtSpan.start, stmtSpan.end);
    const toks = tokenize(stmtText).filter(
        (tok) => tok.kind !== 'newline' && tok.kind !== 'comment',
    );
    const tokIdx = findTokenIndexAt(toks, stmtSpan.start, diagnosticSpan.start);
    if (tokIdx < 0) {
        return undefined;
    }

    if (isNonDeclarableTokenPosition(toks, tokIdx)) {
        return undefined;
    }

    const declaredType = inferGeneralVariableType(
        source,
        member,
        toks,
        tokIdx,
        stmtSpan.start,
        suffix,
    );
    const site = resolveDeclarationSite(source, member, variableName, diagnosticSpan, position);
    if (!site) {
        return undefined;
    }

    return buildDeclaration(variableName, declaredType, site);
}

/**
 * Recomputes an existing `declareVariable` edit (from either upstream or local synthesis)
 * to place the `Dim` statement directly above the variable's first usage in the procedure (#540).
 */
export function repositionDeclareVariableEdit(
    source: string,
    diagnosticSpan: Span,
    declaration: DeclareVariableQuickFixData,
    getParsed: () => ModuleNode,
    position: DeclareVariablePosition,
): DeclareVariableQuickFixData {
    if (position !== 'aboveUsage') {
        return declaration;
    }
    const parsed = getParsed();
    const member = findEnclosingProcedure(parsed, diagnosticSpan);
    if (!member) {
        return declaration;
    }
    const baseName = declaration.variableName.replace(/\(\s*\)$/, '');
    const site = aboveUsageSiteFor(source, member, baseName, diagnosticSpan);
    if (!site) {
        return declaration;
    }
    return buildDeclaration(declaration.variableName, declaration.declaredType, site);
}

/** Lazy module parser shared across diagnostics in a single code-action pass. */
export function createLazyModuleParser(source: string): () => ModuleNode {
    let cached: ModuleNode | undefined;
    return () => {
        if (!cached) {
            cached = parseModule(source);
        }
        return cached;
    };
}

function extractVariableNameAndSuffix(
    source: string,
    diagnosticSpan: Span,
): { variableName: string; suffix: string | undefined } | undefined {
    const rawSlice = source.slice(diagnosticSpan.start, diagnosticSpan.end).trim();
    if (!rawSlice) {
        return undefined;
    }

    // Strip a trailing VBA type-declaration character if included in the span, or read it
    // immediately after the span (the lexer emits `$` as a separate token right after the name).
    let variableName = rawSlice;
    let suffix: string | undefined;
    const lastChar = rawSlice[rawSlice.length - 1];
    if (lastChar && Object.hasOwn(SUFFIX_TYPES, lastChar)) {
        variableName = rawSlice.slice(0, -1);
        suffix = lastChar;
    } else {
        const afterChar = source[diagnosticSpan.end];
        if (afterChar && Object.hasOwn(SUFFIX_TYPES, afterChar)) {
            // `!` followed immediately by an identifier or `[` is dictionary/bang access (`rs!Field`),
            // not the `Single` type-declaration character (`x! = 1.5`).
            const afterSuffix = source[diagnosticSpan.end + 1];
            const isBangAccess =
                afterChar === '!' &&
                afterSuffix !== undefined &&
                (afterSuffix === '[' || /[\p{L}_]/u.test(afterSuffix));
            if (!isBangAccess) {
                suffix = afterChar;
            }
        }
    }

    if (!PLAIN_IDENTIFIER_RE.test(variableName)) {
        return undefined;
    }
    if (RESERVED_NON_DECLARABLE.has(variableName.toLowerCase())) {
        return undefined;
    }
    return { variableName, suffix };
}

function isNonDeclarableTokenPosition(toks: readonly VbaToken[], tokIdx: number): boolean {
    // Never offer Dim for a member name after `.` or `!`, or for a local `Const` value
    // (a Const initializer requires a compile-time constant, not a Dim variable).
    const prevTok = toks[tokIdx - 1];
    if (prevTok && (prevTok.rawText === '.' || prevTok.rawText === '!')) {
        return true;
    }
    const firstExec = firstStatementTokenIndex(toks);
    if (firstExec >= 0 && toks[firstExec].rawText.toLowerCase() === 'const') {
        return true;
    }
    const subStart = subStatementStartIndex(toks, tokIdx);
    if (subStart < toks.length && toks[subStart].rawText.toLowerCase() === 'const') {
        return true;
    }
    return false;
}

function resolveDeclarationSite(
    source: string,
    member: ProcedureNode,
    variableName: string,
    diagnosticSpan: Span,
    position: DeclareVariablePosition,
): DeclarationSite | undefined {
    return position === 'aboveUsage'
        ? aboveUsageSiteFor(source, member, variableName, diagnosticSpan)
        : declarationSiteFor(source, member);
}

function buildDeclaration(
    variableName: string,
    declaredType: string,
    site: DeclarationSite,
): DeclareVariableQuickFixData {
    return {
        variableName,
        declaredType,
        edit: {
            span: { start: site.insertAt, end: site.insertAt },
            newText: site.inline
                ? `Dim ${variableName} As ${declaredType}: `
                : `${site.indent}Dim ${variableName} As ${declaredType}${site.eol}`,
        },
    };
}

function findEnclosingProcedure(parsed: ModuleNode, span: Span): ProcedureNode | undefined {
    for (const member of parsed.members) {
        if (
            member.kind === 'Procedure' &&
            span.start >= member.span.start &&
            span.end <= member.span.end
        ) {
            return member;
        }
    }
    return undefined;
}

function spansOverlap(a: Span, b: Span): boolean {
    return a.start <= b.end && b.start <= a.end;
}

function findMatchingForBlock(body: readonly BodyNode[], span: Span): ForBlockNode | undefined {
    for (const stmt of body) {
        if (stmt.kind === 'ForBlock') {
            if (stmt.controlVariableSpan && spansOverlap(stmt.controlVariableSpan, span)) {
                return stmt;
            }
            if (
                stmt.nextVariableSpan &&
                stmt.controlVariable &&
                stmt.nextVariable &&
                stmt.nextVariable.toLowerCase() === stmt.controlVariable.toLowerCase() &&
                spansOverlap(stmt.nextVariableSpan, span)
            ) {
                return stmt;
            }
            const inner = findMatchingForBlock(stmt.body, span);
            if (inner) {
                return inner;
            }
            continue;
        }
        if ('body' in stmt && Array.isArray(stmt.body)) {
            const nested = findMatchingForBlock(stmt.body, span);
            if (nested) {
                return nested;
            }
        }
    }
    return undefined;
}

function inferLoopVariableType(
    forBlock: ForBlockNode,
    suffix: string | undefined,
): string | undefined {
    if (forBlock.each) {
        // For Each variables must be Variant or Object; a type-declaration suffix is invalid.
        if (suffix && (Object.hasOwn(LOOP_SUFFIX_TYPES, suffix) || suffix === '$')) {
            return undefined;
        }
        return 'Variant';
    }
    if (suffix === '$') {
        // String is not a legal counted For loop counter.
        return undefined;
    }
    if (suffix && Object.hasOwn(LOOP_SUFFIX_TYPES, suffix)) {
        return LOOP_SUFFIX_TYPES[suffix];
    }
    return hasFloatingBound(forBlock.boundExpressions) ? 'Double' : 'Long';
}

function hasFloatingBound(bounds: readonly ExprNode[] | undefined): boolean {
    if (!bounds) {
        return false;
    }
    return bounds.some(isFloatingExpr);
}

function isFloatingExpr(expr: ExprNode): boolean {
    if (expr.exprKind === 'LiteralExpr') {
        return (
            expr.literalKind === 'float' ||
            (expr.literalKind === 'integer' && /[!#]$/.test(expr.raw))
        );
    }
    if (expr.exprKind === 'UnaryExpr') {
        return isFloatingExpr(expr.operand);
    }
    if (expr.exprKind === 'ParenExpr') {
        return isFloatingExpr(expr.inner);
    }
    if (expr.exprKind === 'BinaryExpr') {
        return expr.operator === '/' || isFloatingExpr(expr.left) || isFloatingExpr(expr.right);
    }
    return false;
}

function inferGeneralVariableType(
    source: string,
    member: ProcedureNode,
    toks: readonly VbaToken[],
    tokIdx: number,
    stmtStartOffset: number,
    suffix: string | undefined,
): string {
    // 1. Explicit VBA type-declaration character (`x$ = "a"`, `x% = 1`, etc.) is unambiguous.
    if (suffix && Object.hasOwn(SUFFIX_TYPES, suffix)) {
        return SUFFIX_TYPES[suffix];
    }

    // Locate the sub-statement slice bounded by `:`, `Then`, or `Else` so single-line `If`
    // (`If True Then x = 1`) and colon-chained statements are analysed accurately.
    const subStart = subStatementStartIndex(toks, tokIdx);
    const subEnd = subStatementEndIndex(toks, tokIdx);
    const relIdx = tokIdx - subStart;
    const sub = toks.slice(subStart, subEnd);

    const directType = inferFromDirectStatementContext(
        source,
        member,
        sub,
        relIdx,
        stmtStartOffset + toks[tokIdx].start,
    );
    if (directType) {
        return directType;
    }

    return inferFromExpressionContext(sub, relIdx) ?? 'Variant';
}

function inferFromDirectStatementContext(
    source: string,
    member: ProcedureNode,
    sub: readonly VbaToken[],
    relIdx: number,
    tokenAbsoluteStart: number,
): string | undefined {
    const firstLower = sub[0]?.rawText.toLowerCase();
    const next = sub[relIdx + 1];

    // Member-access receiver (`x.Value = 1`, `rs!Field = 1`) or `With x` -> Object.
    if (next?.rawText === '.' || next?.rawText === '!') {
        return 'Object';
    }
    if (relIdx === 1 && firstLower === 'with') {
        return 'Object';
    }

    // `Line Input #n, x`, `LSet x = ...`, `RSet x = ...`, `Mid(x, ...) = ...` -> String.
    if (isStringTargetStatement(sub, relIdx, firstLower)) {
        return 'String';
    }

    // `Set x = ...` inside a single-line `If` or colon statement -> Object.
    if (relIdx === 1 && firstLower === 'set' && next?.rawText === '=') {
        return 'Object';
    }

    // Assignment target (`x = <expr>` or `Let x = <expr>`, including after `Then`/`Else`/`:`).
    if (next?.rawText === '=' && (relIdx === 0 || (relIdx === 1 && firstLower === 'let'))) {
        return inferTypeFromTokens(sub.slice(relIdx + 2)) ?? 'Variant';
    }

    // `Select Case x`: infer from uniform literal `Case` clauses if clear, else Variant.
    if (relIdx === 2 && firstLower === 'select' && sub[1]?.rawText.toLowerCase() === 'case') {
        const selectBlock = findInnermostBlockOfKind<SelectBlockNode>(
            member.body,
            tokenAbsoluteStart,
            'SelectBlock',
        );
        return (selectBlock && inferSelectCaseType(source, selectBlock)) || 'Variant';
    }

    // Indexed assignment target (`x(1) = 5`): Variant works safely for Variant arrays,
    // Collections, Dictionaries, and Range default members.
    if (relIdx === 0 && next?.rawText === '(') {
        return 'Variant';
    }

    return undefined;
}

function isStringTargetStatement(
    sub: readonly VbaToken[],
    relIdx: number,
    firstLower: string | undefined,
): boolean {
    if (sub.length >= 4 && firstLower === 'line' && sub[1]?.rawText.toLowerCase() === 'input') {
        return true;
    }
    if (relIdx === 1 && (firstLower === 'lset' || firstLower === 'rset')) {
        return true;
    }
    return (
        relIdx === 2 &&
        sub[1]?.rawText === '(' &&
        /^midb?\$?$/i.test(sub[0]?.rawText ?? '') &&
        sub.some((tok) => tok.rawText === '=')
    );
}

function inferFromExpressionContext(sub: readonly VbaToken[], relIdx: number): string | undefined {
    const prev = sub[relIdx - 1];
    const next = sub[relIdx + 1];

    // Row/column numeric argument in `Cells(x, 1)`, `Offset(x, ...)`, `Resize(x, ...)`.
    const enclosingCall = enclosingCallNameAndArgIndex(sub, relIdx);
    if (
        enclosingCall &&
        ROW_COL_INDEX_CALLS.has(enclosingCall.callee) &&
        isSoleArgToken(sub, relIdx)
    ) {
        if (enclosingCall.callee === 'cells' && enclosingCall.argIndex === 0) {
            return 'Long';
        }
        if (enclosingCall.callee === 'offset' || enclosingCall.callee === 'resize') {
            return 'Long';
        }
    }

    // Comparison or binary expression peer (`If x = 1 Then`, `Do While x < 5`, `a = x + 1`).
    const peerType = inferTypeFromBinaryNeighbor(sub, relIdx, prev, next);
    if (peerType) {
        return peerType;
    }

    // Counted `For` loop bound/step expression (`For i = start To limit Step inc`) -> Long.
    if (isCountedForBoundPosition(sub, prev, next)) {
        return 'Long';
    }

    // Standalone boolean condition (`If flag Then`, `Do While flag`, `Not flag`, etc.).
    if (isStandaloneBooleanContext(sub, relIdx, prev, next)) {
        return 'Boolean';
    }

    return undefined;
}

function isCountedForBoundPosition(
    sub: readonly VbaToken[],
    prev: VbaToken | undefined,
    next: VbaToken | undefined,
): boolean {
    if (sub[0]?.rawText.toLowerCase() !== 'for' || sub[1]?.rawText.toLowerCase() === 'each') {
        return false;
    }
    const prevKw = prev?.rawText.toLowerCase();
    const nextKw = next?.rawText.toLowerCase();
    if ((prevKw === 'to' || prevKw === 'step') && (next === undefined || nextKw === 'step')) {
        return true;
    }
    return prevKw === '=' && nextKw === 'to';
}

function isStandaloneBooleanContext(
    sub: readonly VbaToken[],
    relIdx: number,
    prev: VbaToken | undefined,
    next: VbaToken | undefined,
): boolean {
    const prevLower = prev?.rawText.toLowerCase();
    const nextLower = next?.rawText.toLowerCase();
    const isConditionHead =
        (relIdx === 1 &&
            sub.length === 2 &&
            (prevLower === 'if' || prevLower === 'elseif' || prevLower === 'while')) ||
        (relIdx === 2 &&
            sub.length === 3 &&
            (sub[0]?.rawText.toLowerCase() === 'do' || sub[0]?.rawText.toLowerCase() === 'loop') &&
            (prevLower === 'while' || prevLower === 'until'));

    if (isConditionHead || prevLower === 'not') {
        return true;
    }
    if (
        prevLower !== undefined &&
        LOGICAL_OPS.has(prevLower) &&
        (nextLower === undefined || LOGICAL_OPS.has(nextLower))
    ) {
        return true;
    }
    return (
        nextLower !== undefined &&
        LOGICAL_OPS.has(nextLower) &&
        (prevLower === undefined || BOOLEAN_PREFIX_KEYWORDS.has(prevLower))
    );
}

function inferSelectCaseType(source: string, selectBlock: SelectBlockNode): string | undefined {
    const text = source.slice(selectBlock.span.start, selectBlock.span.end);
    const lines = text.split(/\r?\n/);
    let inferred: string | undefined;
    for (let i = 1; i < lines.length; i++) {
        const trimmed = lines[i].trim();
        if (!/^Case\b/i.test(trimmed) || /^Case\s+Else\b/i.test(trimmed)) {
            continue;
        }
        const arm = trimmed.replace(/^Case\s+/i, '');
        const armToks = tokenize(arm).filter((t) => t.kind !== 'newline' && t.kind !== 'comment');
        if (armToks.length === 0) {
            continue;
        }
        // Check first literal in `Case 1`, `Case 1 To 5`, `Case Is > 1`, `Case "a", "b"`.
        const idx = armToks[0].rawText.toLowerCase() === 'is' && armToks.length >= 3 ? 2 : 0;
        const sample = inferLiteralTokenType(armToks, idx);
        if (!sample) {
            return undefined;
        }
        if (!inferred) {
            inferred = sample;
        } else if (inferred !== sample) {
            if (
                (inferred === 'Long' && sample === 'Double') ||
                (inferred === 'Double' && sample === 'Long')
            ) {
                inferred = 'Double';
            } else {
                return undefined;
            }
        }
    }
    return inferred;
}

function inferTypeFromBinaryNeighbor(
    sub: readonly VbaToken[],
    relIdx: number,
    prev: VbaToken | undefined,
    next: VbaToken | undefined,
): string | undefined {
    const nextOp = next?.rawText.toLowerCase();
    const prevOp = prev?.rawText.toLowerCase();

    if (nextOp === '&' || prevOp === '&') {
        return 'String';
    }
    if (nextOp && COMPARISON_OPS.has(nextOp)) {
        const peer = inferLiteralTokenType(sub, relIdx + 2);
        if (peer) {
            return peer;
        }
    }
    if (prevOp && COMPARISON_OPS.has(prevOp)) {
        const peer = inferLiteralTokenTypeEndingAt(sub, relIdx - 2);
        if (peer) {
            return peer;
        }
    }
    if ((nextOp && NUMERIC_FLOAT_OPS.has(nextOp)) || (prevOp && NUMERIC_FLOAT_OPS.has(prevOp))) {
        return 'Double';
    }
    if (nextOp && NUMERIC_INT_OPS.has(nextOp)) {
        const peer = inferLiteralTokenType(sub, relIdx + 2);
        return numericPeerType(peer);
    }
    if (prevOp && NUMERIC_INT_OPS.has(prevOp)) {
        const peer = inferLiteralTokenTypeEndingAt(sub, relIdx - 2);
        return numericPeerType(peer);
    }
    return undefined;
}

function numericPeerType(peer: string | undefined): string | undefined {
    if (peer === 'Double' || peer === 'Single') {
        return 'Double';
    }
    if (peer === 'Long' || peer === 'Integer') {
        return 'Long';
    }
    return undefined;
}

function inferTypeFromTokens(rhs: readonly VbaToken[]): string | undefined {
    if (rhs.length === 0) {
        return undefined;
    }
    if (rhs[0].rawText.toLowerCase() === 'new') {
        return 'Object';
    }
    // Single literal (with optional unary +/-).
    const direct = inferLiteralTokenType(rhs, 0);
    if (
        direct &&
        (rhs.length === 1 ||
            (rhs.length === 2 && (rhs[0].rawText === '-' || rhs[0].rawText === '+')))
    ) {
        return direct;
    }
    // Simple string concatenation.
    if (rhs.some((t) => t.rawText === '&')) {
        return 'String';
    }
    return undefined;
}

function inferLiteralTokenType(toks: readonly VbaToken[], idx: number): string | undefined {
    let i = idx;
    if (i < toks.length && (toks[i].rawText === '-' || toks[i].rawText === '+')) {
        i++;
    }
    const tok = toks[i];
    if (!tok) {
        return undefined;
    }
    if (tok.kind === 'integerLiteral') {
        return /[!#]$/.test(tok.rawText) ? 'Double' : 'Long';
    }
    if (tok.kind === 'floatLiteral') {
        return 'Double';
    }
    if (tok.kind === 'stringLiteral') {
        return 'String';
    }
    if (tok.kind === 'dateLiteral') {
        return 'Date';
    }
    const lower = tok.rawText.toLowerCase();
    if (lower === 'true' || lower === 'false') {
        return 'Boolean';
    }
    return undefined;
}

function inferLiteralTokenTypeEndingAt(toks: readonly VbaToken[], idx: number): string | undefined {
    if (idx < 0 || idx >= toks.length) {
        return undefined;
    }
    return inferLiteralTokenType(toks, idx);
}

function enclosingCallNameAndArgIndex(
    sub: readonly VbaToken[],
    relIdx: number,
): { callee: string; argIndex: number } | undefined {
    let depth = 0;
    let commas = 0;
    for (let i = relIdx - 1; i >= 0; i--) {
        const raw = sub[i].rawText;
        if (raw === ')') {
            depth++;
        } else if (raw === '(') {
            if (depth === 0) {
                const calleeTok = sub[i - 1];
                if (
                    calleeTok &&
                    (calleeTok.kind === 'identifier' || calleeTok.kind === 'keyword')
                ) {
                    return { callee: calleeTok.rawText.toLowerCase(), argIndex: commas };
                }
                return undefined;
            }
            depth--;
        } else if (raw === ',' && depth === 0) {
            commas++;
        }
    }
    return undefined;
}

function isSoleArgToken(sub: readonly VbaToken[], relIdx: number): boolean {
    const prev = sub[relIdx - 1]?.rawText;
    const next = sub[relIdx + 1]?.rawText;
    return (prev === '(' || prev === ',') && (next === ',' || next === ')');
}
