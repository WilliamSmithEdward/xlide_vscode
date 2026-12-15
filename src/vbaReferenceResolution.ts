// Pure, vscode-free reference/rename resolution shared by the VBA reference and
// rename providers. Returns offset-based reference spans; the provider layer
// converts them to vscode.Location / WorkspaceEdit.
//
// A reference to a symbol is the union of:
//   - bare-identifier occurrences that bind to it (scope- and shadow-aware,
//     narrowed to the home module for object-module members whose bare calls
//     only bind in-module), and
//   - member-access / module-qualified occurrences (`Module.Proc`, `obj.Member`,
//     `Me.Member`) that semantically resolve to its declaration.
//
// Member definitions are derived from BOTH the invocation site and the
// bare-resolution result, so the same complete set is returned whether the user
// invoked from the declaration, a qualified reference, or a bare call site.

import {
    classifyReferenceKinds,
    docParamNameSpans,
    EventHandlerDocumentType,
    eventHandlerDocumentTypeForContext,
    precededByMemberAccessDot,
    ProjectIndex,
    ReferenceScope,
    resolveMemberDefinitionsAt,
    tokenizeCached,
    type MemberCompletionContext,
    type ReferenceKind,
    type VbaProjectClassMember,
    type VbaProjectClassMemberDefinition,
    type VbaSymbol as AstSymbol,
} from './analyzer';
import { moduleKindFromType } from './vbaProjectAnalysis';
import { findIdentifierOccurrences, lineIndexOf, lineStartOffsets } from './vbaSourceScan';
import type { VbaModuleSymbols } from './vbaSymbolIndex';

/** An offset-based reference location within one project module. */
export interface ReferenceSpan {
    /** Original-cased owning module name. */
    moduleName: string;
    /** Zero-based start line. */
    line: number;
    /** Zero-based start column. */
    column: number;
    /** Length of the matched identifier. */
    length: number;
    /**
     * What this occurrence DOES (issue #55): the assignment family and the
     * declarations write, Mid and ReDim Preserve read and write in place,
     * everything else - argument positions included - reads.
     */
    kind?: ReferenceKind;
}

export type { ReferenceKind } from './analyzer';

export interface SymbolReferenceResult {
    references: ReferenceSpan[];
    /** True when a renameable/findable member or scope symbol resolved. */
    hasSymbol: boolean;
    /**
     * Bare occurrences left untouched because they resolve to the target AND to
     * an unrelated same-named export, so nothing can prove which was meant. A
     * rename must SAY it skipped these - the developer is the only one who can
     * decide about a call they were never told about.
     *
     * Occurrences that resolve cleanly to a DIFFERENT symbol (a local shadow, a
     * same-named member elsewhere) are not listed: those are simply not this
     * symbol, and reporting them would be noise.
     */
    ambiguous: ReferenceSpan[];
}

function documentHostTypeForModule(
    moduleName: string,
    type?: string,
    documentType?: EventHandlerDocumentType,
): string | undefined {
    switch (eventHandlerDocumentTypeForContext({
        moduleName,
        moduleKind: moduleKindFromType(type),
        documentType,
    })) {
        case 'workbook':
            return 'Excel.Workbook';
        case 'chart':
            return 'Excel.Chart';
        case 'worksheet':
            return 'Excel.Worksheet';
        case 'document':
            // Only Word document modules classify as 'document' (issue #25).
            return 'Word.Document';
        default:
            return undefined;
    }
}

function codeNamesForModules(modules: VbaModuleSymbols[]): Record<string, string> {
    const out: Record<string, string> = {};
    for (const mod of modules) {
        const hostType = documentHostTypeForModule(mod.moduleName, mod.type, mod.documentType);
        if (!hostType) { continue; }
        out[mod.moduleName.toLowerCase()] = hostType;
    }
    return out;
}

function meProjectTypeForModule(moduleName: string, type?: string): string | undefined {
    const kind = moduleKindFromType(type);
    return kind === 'class' || kind === 'document' || kind === 'userform'
        ? moduleName
        : undefined;
}

function meHostTypeForModule(
    moduleName: string,
    type?: string,
    documentType?: EventHandlerDocumentType,
): string | undefined {
    return documentHostTypeForModule(moduleName, type, documentType);
}

/**
 * Source-backed member definitions at `memberEndOffset` (a `recv.Member`
 * reference or a member declaration), or empty when the cursor is not on a
 * member.
 */
export function sourceMemberDefinitionsAt(
    source: string,
    memberName: string,
    memberEndOffset: number,
    project: ProjectIndex,
    modules: VbaModuleSymbols[],
    currentModuleName: string,
    currentModuleType?: string,
    currentDocumentType?: EventHandlerDocumentType,
): readonly VbaProjectClassMemberDefinition[] {
    return resolveMemberDefinitionsAt(source, memberEndOffset, memberName, {
        codeNames: codeNamesForModules(modules),
        meType: meHostTypeForModule(currentModuleName, currentModuleType, currentDocumentType),
        meProjectType: meProjectTypeForModule(currentModuleName, currentModuleType),
        // Bare names return before the resolver needs project member surfaces.
        get projectClassMembers() {
            return project.projectMemberSurfaces(currentModuleName, { includeClassValueFacts: false });
        },
        get projectSymbols() {
            return project.visibleIdentifierSymbols(currentModuleName, { excludeCurrentModule: true });
        },
    });
}

/** The member whose declaration nameSpan covers `offset`, if any. */
export function projectClassMemberAtDefinition(
    project: ProjectIndex,
    moduleName: string,
    memberName: string,
    offset: number,
    options: { includeClassValueFacts?: boolean } = {},
): VbaProjectClassMember | undefined {
    for (const type of project.projectMemberSurfaces(moduleName, options)) {
        if (type.moduleName.toLowerCase() !== moduleName.toLowerCase()) {
            continue;
        }
        const member = type.members.find((candidate) =>
            candidate.name.toLowerCase() === memberName.toLowerCase() &&
            (candidate.definitions ?? []).some((definition) =>
                offset >= definition.nameSpan.start && offset <= definition.nameSpan.end,
            ),
        );
        if (member) { return member; }
    }
    return undefined;
}

function offsetToLineColumn(source: string, offset: number): { line: number; column: number } {
    const starts = lineStartOffsets(source);
    const line = lineIndexOf(starts, offset);
    return { line, column: offset - starts[line] };
}

function memberDefinitionKey(definition: VbaProjectClassMemberDefinition): string {
    return `${definition.moduleName.toLowerCase()}:${definition.nameSpan.start}`;
}

function mergeMemberDefinitions(
    a: readonly VbaProjectClassMemberDefinition[],
    b: readonly VbaProjectClassMemberDefinition[],
): VbaProjectClassMemberDefinition[] {
    const out: VbaProjectClassMemberDefinition[] = [];
    const seen = new Set<string>();
    for (const def of [...a, ...b]) {
        const key = memberDefinitionKey(def);
        if (!seen.has(key)) {
            seen.add(key);
            out.push(def);
        }
    }
    return out;
}

/**
 * Member-surface definitions for a bare-resolved symbol. Lets a rename/find
 * invoked at a bare call site still locate the symbol's module-qualified or
 * member-access references, by matching each resolved declaration span against
 * the project member surfaces.
 */
function projectMemberDefinitionsForSymbols(
    project: ProjectIndex,
    moduleName: string,
    name: string,
    scopeDefinitions: readonly AstSymbol[],
): VbaProjectClassMemberDefinition[] {
    if (scopeDefinitions.length === 0) { return []; }
    const wanted = new Set(
        scopeDefinitions.map((d) => `${d.moduleName.toLowerCase()}:${d.nameSpan.start}`),
    );
    const lower = name.toLowerCase();
    const out: VbaProjectClassMemberDefinition[] = [];
    const seen = new Set<string>();
    for (const surface of project.projectMemberSurfaces(moduleName, { includeClassValueFacts: false })) {
        for (const member of surface.members) {
            if (member.name.toLowerCase() !== lower) { continue; }
            for (const def of member.definitions ?? []) {
                const key = memberDefinitionKey(def);
                if (wanted.has(key) && !seen.has(key)) {
                    seen.add(key);
                    out.push(def);
                }
            }
        }
    }
    return out;
}

/**
 * Member-access / module-qualified references that semantically resolve to one
 * of `definitions`, plus (when `includeDeclaration`) the declarations
 * themselves. Bare occurrences fall through to {@link bareReferences}.
 */
function memberAccessReferences(
    byModule: Map<string, VbaModuleSymbols>,
    project: ProjectIndex,
    modules: VbaModuleSymbols[],
    memberName: string,
    definitions: readonly VbaProjectClassMemberDefinition[],
    includeDeclaration: boolean,
): ReferenceSpan[] {
    const targetKeys = new Set(definitions.map(memberDefinitionKey));
    const seen = new Set<string>();
    const out: ReferenceSpan[] = [];
    const push = (span: ReferenceSpan): void => {
        const key = referenceKey(span);
        if (!seen.has(key)) {
            seen.add(key);
            out.push(span);
        }
    };

    if (includeDeclaration) {
        for (const definition of definitions) {
            const mod = byModule.get(definition.moduleName.toLowerCase());
            if (!mod) { continue; }
            const pos = offsetToLineColumn(mod.source, definition.nameSpan.start);
            push({
                moduleName: mod.moduleName,
                line: pos.line,
                column: pos.column,
                length: definition.nameSpan.end - definition.nameSpan.start,
            });
        }
    }

    const codeNames = codeNamesForModules(modules);
    for (const mod of byModule.values()) {
        const occurrences = findIdentifierOccurrences(mod.source, memberName);
        if (occurrences.length === 0) { continue; }
        const ctx: MemberCompletionContext = {
            codeNames,
            withScanCache: new Map(),
            memberSurfaceCache: new Map(),
            meType: meHostTypeForModule(mod.moduleName, mod.type, mod.documentType),
            meProjectType: meProjectTypeForModule(mod.moduleName, mod.type),
            projectClassMembers: project.projectMemberSurfaces(mod.moduleName, { includeClassValueFacts: false }),
            projectSymbols: project.visibleIdentifierSymbols(mod.moduleName, { excludeCurrentModule: true }),
            // Let the resolver copy only the current logical statement's tokens.
            sourceTokens: tokenizeCached(mod.source).filter((t) => t.kind !== 'comment'),
        };
        for (const occ of occurrences) {
            const occEnd = occ.offset + memberName.length;
            const resolved = resolveMemberDefinitionsAt(
                mod.source,
                occEnd,
                memberName,
                ctx,
            );
            if (!resolved.some((definition) => targetKeys.has(memberDefinitionKey(definition)))) {
                continue;
            }
            push({ moduleName: mod.moduleName, line: occ.line, column: occ.column, length: memberName.length });
        }
    }
    return out;
}

function symbolKey(symbol: AstSymbol): string {
    return `${symbol.moduleName.toLowerCase()}:${symbol.nameSpan.start}`;
}

/**
 * Bare-identifier references that bind to one of `targetDefinitions`. Each
 * textual occurrence is resolved in its own module context and kept only when it
 * binds *solely* to the target declarations, which makes the bare pass as
 * precise as the member pass: local/parameter shadows resolve to the shadowing
 * symbol and are dropped, a same-named member or procedure in another module
 * resolves to that other symbol and is dropped, and an ambiguous bare call
 * (resolving to the target *and* an unrelated same-named export) is left alone
 * rather than guessed. Occurrences preceded by a member-access dot (`recv.word`)
 * are owned by {@link memberAccessReferences}.
 */
function bareReferences(
    byModule: Map<string, VbaModuleSymbols>,
    project: ProjectIndex,
    scope: ReferenceScope,
    word: string,
    targetDefinitions: readonly AstSymbol[],
    ambiguousOut?: ReferenceSpan[],
): ReferenceSpan[] {
    const targetKeys = new Set(targetDefinitions.map(symbolKey));
    if (targetKeys.size === 0) { return []; }
    const out: ReferenceSpan[] = [];
    for (const moduleName of scope.searchModules) {
        const mod = byModule.get(moduleName.toLowerCase());
        if (!mod) { continue; }
        for (const occ of findIdentifierOccurrences(mod.source, word)) {
            if (precededByMemberAccessDot(mod.source, occ.offset) || mod.source[occ.offset - 1] === '!') {
                continue;
            }
            const resolved = project.resolveBareIdentifier(mod.moduleName, word, occ.offset, 'expression');
            if (
                resolved.definitions.length === 0 ||
                !resolved.definitions.every((d) => targetKeys.has(symbolKey(d)))
            ) {
                // Ambiguous means it binds to the target AS WELL AS something
                // else. Binding only to something else is a different symbol,
                // not a decision the developer needs to make.
                if (
                    ambiguousOut &&
                    resolved.definitions.some((d) => targetKeys.has(symbolKey(d)))
                ) {
                    ambiguousOut.push({
                        moduleName: mod.moduleName,
                        line: occ.line,
                        column: occ.column,
                        length: word.length,
                    });
                }
                continue;
            }
            out.push({ moduleName: mod.moduleName, line: occ.line, column: occ.column, length: word.length });
        }
    }
    return out;
}

/** Where a reference is, the way two reports of one occurrence compare equal. */
function referenceKey(span: ReferenceSpan): string {
    return `${span.moduleName.toLowerCase()}:${span.line}:${span.column}`;
}

function dedupeReferences(spans: readonly ReferenceSpan[]): ReferenceSpan[] {
    const seen = new Set<string>();
    const out: ReferenceSpan[] = [];
    for (const span of spans) {
        const key = referenceKey(span);
        if (!seen.has(key)) {
            seen.add(key);
            out.push(span);
        }
    }
    return out;
}

/** A procedure-local target never has source-backed member-access definitions. */
function collectProcedureLocalReferences(
    byModule: Map<string, VbaModuleSymbols>,
    project: ProjectIndex,
    source: string,
    scope: ReferenceScope,
    word: string,
    includeDeclaration: boolean,
): SymbolReferenceResult | undefined {
    const span = scope.procedureSpan;
    const mod = byModule.get(scope.searchModules[0]?.toLowerCase() ?? '');
    if (!span || !mod || mod.source !== source
        || span.start < 0 || span.end > source.length || span.start >= span.end) {
        return undefined;
    }
    // A cached short substring may retain the entire module behind it. Keep
    // its stripping ephemeral; the lexer cache already has a fixed entry cap.
    const localSource = source.slice(span.start, span.end);
    const starts = lineStartOffsets(source);
    const baseLine = lineIndexOf(starts, span.start);
    const baseColumn = span.start - starts[baseLine];
    const wanted = new Set(scope.definitions.map(symbolKey));
    const references: ReferenceSpan[] = [];
    const offsets: number[] = [];
    const ambiguous: ReferenceSpan[] = [];
    const declarationOffsets = new Set(scope.definitions.map((definition) => definition.nameSpan.start));
    for (const occurrence of findIdentifierOccurrences(localSource, word, undefined, { cacheStrippedSource: false })) {
        const offset = span.start + occurrence.offset;
        if (precededByMemberAccessDot(source, offset) || source[offset - 1] === '!') { continue; }
        const resolved = project.resolveBareIdentifier(mod.moduleName, word, offset, 'expression');
        const reference: ReferenceSpan = {
            moduleName: mod.moduleName,
            line: baseLine + occurrence.line,
            column: occurrence.column + (occurrence.line === 0 ? baseColumn : 0),
            length: word.length,
        };
        if (resolved.definitions.length === 0
            || !resolved.definitions.every((definition) => wanted.has(symbolKey(definition)))) {
            if (resolved.definitions.some((definition) => wanted.has(symbolKey(definition)))) {
                ambiguous.push(reference);
            }
            continue;
        }
        if (!includeDeclaration && declarationOffsets.has(offset)) { continue; }
        references.push(reference);
        offsets.push(occurrence.offset);
    }
    const kinds = classifyReferenceKinds(localSource, offsets);
    references.forEach((reference, index) => { reference.kind = kinds.get(offsets[index]) ?? 'read'; });
    return { references, hasSymbol: scope.definitions.length > 0, ambiguous: dedupeReferences(ambiguous) };
}

/**
 * Unified reference/rename resolution. See the file header for the model.
 */
export function collectSymbolReferences(
    byModule: Map<string, VbaModuleSymbols>,
    project: ProjectIndex,
    modules: VbaModuleSymbols[],
    source: string,
    moduleName: string,
    current: VbaModuleSymbols | undefined,
    word: string,
    wordEndOffset: number,
    positionOffset: number,
    includeDeclaration: boolean,
): SymbolReferenceResult {
    const wordStartOffset = Math.max(0, wordEndOffset - word.length);
    const isMemberOrBang = precededByMemberAccessDot(source, wordStartOffset)
        || source[wordStartOffset - 1] === '!';
    const entryMemberDefinitions = sourceMemberDefinitionsAt(
        source,
        word,
        wordEndOffset,
        project,
        modules,
        moduleName,
        current?.type,
        current?.documentType,
    );
    if (isMemberOrBang && entryMemberDefinitions.length === 0) {
        return { references: [], hasSymbol: false, ambiguous: [] };
    }
    const scope = isMemberOrBang && entryMemberDefinitions.length > 0
        ? project.referenceScope(
            entryMemberDefinitions[0].moduleName,
            word,
            entryMemberDefinitions[0].nameSpan.start,
        )
        : project.referenceScope(moduleName, word, positionOffset);
    // Function/Property result variables share the callable's declaration;
    // they must also collect member-access references to that callable.
    if (entryMemberDefinitions.length === 0 && scope.kind === 'local'
        && scope.definitions.length > 0
        && scope.definitions.every((definition) => definition.kind === 'parameter'
            || (definition.kind === 'localVariable'
                && definition.name.toLowerCase() !== definition.containerName?.toLowerCase())
            || definition.kind === 'constant')) {
        const local = collectProcedureLocalReferences(byModule, project, source, scope, word, includeDeclaration);
        if (local) { return local; }
    }
    const memberAtDefinition = entryMemberDefinitions.length > 0
        ? undefined
        : projectClassMemberAtDefinition(project, moduleName, word, positionOffset, { includeClassValueFacts: false });
    const invocationMemberDefinitions = entryMemberDefinitions.length > 0
        ? entryMemberDefinitions
        : memberAtDefinition?.definitions ?? [];

    const targetMemberDefinitions = mergeMemberDefinitions(
        invocationMemberDefinitions,
        projectMemberDefinitionsForSymbols(project, moduleName, word, scope.definitions),
    );

    if (targetMemberDefinitions.length === 0 && scope.definitions.length === 0) {
        return { references: [], hasSymbol: false, ambiguous: [] };
    }

    const memberSpans = targetMemberDefinitions.length > 0
        ? memberAccessReferences(byModule, project, modules, word, targetMemberDefinitions, includeDeclaration)
        : [];

    const ambiguous: ReferenceSpan[] = [];
    const bareSpans = bareReferences(byModule, project, scope, word, scope.definitions, ambiguous);

    let references = dedupeReferences([...memberSpans, ...bareSpans]);

    const lineStartsByModule = new Map<string, number[]>();
    const lineStartsFor = (modKey: string, source: string): number[] => {
        let starts = lineStartsByModule.get(modKey);
        if (!starts) {
            starts = lineStartOffsets(source);
            lineStartsByModule.set(modKey, starts);
        }
        return starts;
    };

    if (!includeDeclaration) {
        const declKeys = new Set<string>([
            ...scope.definitions.map((d) => `${d.moduleName.toLowerCase()}:${d.nameSpan.start}`),
            ...targetMemberDefinitions.map(memberDefinitionKey),
        ]);
        references = references.filter((span) => {
            const modKey = span.moduleName.toLowerCase();
            const mod = byModule.get(modKey);
            if (!mod) { return true; }
            const offset = (lineStartsFor(modKey, mod.source)[span.line] ?? 0) + span.column;
            return !declKeys.has(`${modKey}:${offset}`);
        });
    }

    // Each reference says what it DOES: kinds classify per module against
    // the same indexed source the spans were found in.
    const byModuleSpans = new Map<string, ReferenceSpan[]>();
    for (const span of references) {
        const key = span.moduleName.toLowerCase();
        const list = byModuleSpans.get(key);
        if (list) { list.push(span); } else { byModuleSpans.set(key, [span]); }
    }
    for (const [key, spans] of byModuleSpans) {
        const mod = byModule.get(key);
        if (!mod) { continue; }
        const starts = lineStartsFor(key, mod.source);
        const offsets = spans.map((span) => (starts[span.line] ?? 0) + span.column);
        const kinds = classifyReferenceKinds(mod.source, offsets);
        spans.forEach((span, i) => { span.kind = kinds.get(offsets[i]) ?? 'read'; });
    }

    return { references, hasSymbol: true, ambiguous: dedupeReferences(ambiguous) };
}

/**
 * Where the procedure's doc comment names the parameter `word` resolves to at
 * `positionOffset`: the `name` of each `<param>` for it. A rename of the
 * parameter renames these too; left alone, the comment described a parameter
 * the procedure no longer had. Empty for anything but a parameter.
 */
export function parameterDocNameSpans(
    project: ProjectIndex,
    source: string,
    moduleName: string,
    word: string,
    positionOffset: number,
): { start: number; end: number }[] {
    const scope = project.referenceScope(moduleName, word, positionOffset);
    if (
        scope.kind !== 'local'
        || !scope.procedureSpan
        || !scope.definitions.some((definition) => definition.kind === 'parameter')
    ) {
        return [];
    }
    return docParamNameSpans(source, scope.procedureSpan.start, word);
}
