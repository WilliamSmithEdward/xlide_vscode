// Pure, browser-compatible VBA project reference map builder and exporter.
// Computes module-to-module dependencies and renders Markdown, Mermaid, JSON,
// and CSV representations without any vscode or Node-builtin dependencies.

import { lexerStrippedLines } from './analyzer/lexer/strippedLines';
import {
    buildVbaProjectIndex,
    effectiveModuleKind,
    type VbaProjectModuleInput,
} from './vbaProjectAnalysis';

export type ReferenceMapFormat = 'markdown' | 'mermaid' | 'json' | 'csv';

interface ModuleReferenceEdge {
    from: string;
    to: string;
    symbols: string[];
}

interface ProjectReferenceMapModule {
    name: string;
    type: string;
    outgoingCount: number;
    incomingCount: number;
}

export interface ProjectReferenceMap {
    projectName: string;
    modules: ProjectReferenceMapModule[];
    edges: ModuleReferenceEdge[];
}

// Unicode-safe identifier boundaries: JS `\b` is ASCII-only ([A-Za-z0-9_]),
// which misses non-Latin module and procedure names (Japanese, Arabic,
// Cyrillic, accented Latin, or combining marks).
const QUALIFIED_ACCESS_RE =
    /(?<![\p{L}\p{M}\p{N}_])([\p{L}_][\p{L}\p{M}\p{N}_]*)\s*\.\s*([\p{L}_][\p{L}\p{M}\p{N}_]*)(?![\p{L}\p{M}\p{N}_])/gu;
const IDENTIFIER_RE = /(?<![\p{L}\p{M}\p{N}_])([\p{L}_][\p{L}\p{M}\p{N}_]*)(?![\p{L}\p{M}\p{N}_])/gu;
const DECLARATION_LINE_RE = /^\s*(?:(?:Public|Private|Friend|Global|Static|Dim|Const)\s+)*(?:Sub|Function|Property\s+(?:Get|Let|Set)|Type|Enum|Event|Declare\s+(?:PtrSafe\s+)?(?:Sub|Function))\s+([\p{L}_][\p{L}\p{M}\p{N}_]*)/iu;

function addEdgeSymbol(
    edgesByPair: Map<string, { from: string; to: string; symbols: Map<string, string> }>,
    from: string,
    to: string,
    symbol: string,
): void {
    const fromKey = from.toLowerCase();
    const toKey = to.toLowerCase();
    if (fromKey === toKey) {
        return;
    }
    const pairKey = `${fromKey}\0${toKey}`;
    let entry = edgesByPair.get(pairKey);
    if (!entry) {
        entry = { from, to, symbols: new Map<string, string>() };
        edgesByPair.set(pairKey, entry);
    }
    const symKey = symbol.toLowerCase();
    if (!entry.symbols.has(symKey)) {
        entry.symbols.set(symKey, symbol);
    }
}

/**
 * Builds a deterministic module-to-module reference map for a VBA project.
 */
export function buildProjectReferenceMap(
    projectName: string,
    modules: readonly VbaProjectModuleInput[],
): ProjectReferenceMap {
    const project = buildVbaProjectIndex(modules, undefined, { ignoreInvalidModules: true });
    const moduleByLower = new Map<string, VbaProjectModuleInput>();
    for (const mod of modules) {
        moduleByLower.set(mod.moduleName.toLowerCase(), mod);
    }

    // Collect public/project-visible procedure and identifier names declared by
    // standard modules so unqualified cross-module calls are mapped cleanly.
    const exportedBySymbol = new Map<string, { moduleName: string; symbolName: string }[]>();
    const registerExport = (moduleName: string, symbolName: string): void => {
        const key = symbolName.toLowerCase();
        const list = exportedBySymbol.get(key) ?? [];
        if (!list.some((item) => item.moduleName.toLowerCase() === moduleName.toLowerCase())) {
            list.push({ moduleName, symbolName });
            exportedBySymbol.set(key, list);
        }
    };

    for (const sigs of project.procedureSignatures().values()) {
        for (const sig of sigs) {
            const owner = moduleByLower.get(sig.moduleName.toLowerCase());
            if (!owner || effectiveModuleKind(owner) !== 'standard') {
                continue;
            }
            if (sig.visibility === 'Private') {
                continue;
            }
            registerExport(owner.moduleName, sig.name);
        }
    }

    const edgesByPair = new Map<string, { from: string; to: string; symbols: Map<string, string> }>();

    for (const mod of modules) {
        const modLower = mod.moduleName.toLowerCase();
        const localDeclared = new Set<string>();
        const strippedLines = lexerStrippedLines(mod.source);

        for (const line of strippedLines) {
            const decl = DECLARATION_LINE_RE.exec(line);
            if (decl) {
                localDeclared.add(decl[1].toLowerCase());
            }
        }

        const modRecord = project.getModule(mod.moduleName);
        if (modRecord) {
            for (const sym of modRecord.all) {
                localDeclared.add(sym.name.toLowerCase());
            }
        }

        for (const line of strippedLines) {
            if (!line.trim()) {
                continue;
            }

            // 1. Qualified module access: `OtherModule.SomeMember`
            QUALIFIED_ACCESS_RE.lastIndex = 0;
            let qm: RegExpExecArray | null;
            while ((qm = QUALIFIED_ACCESS_RE.exec(line)) !== null) {
                const qualifier = qm[1];
                const member = qm[2];
                const target = moduleByLower.get(qualifier.toLowerCase());
                if (target && target.moduleName.toLowerCase() !== modLower) {
                    addEdgeSymbol(edgesByPair, mod.moduleName, target.moduleName, member);
                }
            }

            // 2. Direct module name mentions (e.g. `As MyClass`, `New MyClass`,
            //    `Implements IService`) and unqualified calls to standard module exports.
            const declOnLine = DECLARATION_LINE_RE.exec(line);
            const declNameLower = declOnLine ? declOnLine[1].toLowerCase() : undefined;

            IDENTIFIER_RE.lastIndex = 0;
            let im: RegExpExecArray | null;
            while ((im = IDENTIFIER_RE.exec(line)) !== null) {
                const ident = im[1];
                const identLower = ident.toLowerCase();
                if (identLower === modLower || identLower === declNameLower) {
                    continue;
                }

                // Skip member names immediately after a dot (handled by qualified pass).
                let beforeIdx = im.index - 1;
                while (beforeIdx >= 0 && (line[beforeIdx] === ' ' || line[beforeIdx] === '\t')) {
                    beforeIdx -= 1;
                }
                if (beforeIdx >= 0 && line[beforeIdx] === '.') {
                    continue;
                }

                const targetModule = moduleByLower.get(identLower);
                if (targetModule) {
                    addEdgeSymbol(edgesByPair, mod.moduleName, targetModule.moduleName, targetModule.moduleName);
                    continue;
                }

                if (localDeclared.has(identLower)) {
                    continue;
                }

                const providers = exportedBySymbol.get(identLower);
                if (providers && providers.length === 1) {
                    const provider = providers[0];
                    if (provider.moduleName.toLowerCase() !== modLower) {
                        addEdgeSymbol(edgesByPair, mod.moduleName, provider.moduleName, provider.symbolName);
                    }
                }
            }
        }
    }

    const edges: ModuleReferenceEdge[] = [...edgesByPair.values()]
        .map((entry) => ({
            from: entry.from,
            to: entry.to,
            symbols: [...entry.symbols.values()].sort(
                (a, b) => a.localeCompare(b, undefined, { sensitivity: 'base' }) || a.localeCompare(b),
            ),
        }))
        .sort((a, b) => (
            a.from.localeCompare(b.from, undefined, { sensitivity: 'base' })
            || a.from.localeCompare(b.from)
            || a.to.localeCompare(b.to, undefined, { sensitivity: 'base' })
            || a.to.localeCompare(b.to)
        ));

    const outgoing = new Map<string, number>();
    const incoming = new Map<string, number>();
    for (const edge of edges) {
        const fromKey = edge.from.toLowerCase();
        const toKey = edge.to.toLowerCase();
        outgoing.set(fromKey, (outgoing.get(fromKey) ?? 0) + 1);
        incoming.set(toKey, (incoming.get(toKey) ?? 0) + 1);
    }

    const summaryModules: ProjectReferenceMapModule[] = [...modules]
        .sort(
            (a, b) =>
                a.moduleName.localeCompare(b.moduleName, undefined, { sensitivity: 'base' })
                || a.moduleName.localeCompare(b.moduleName),
        )
        .map((mod) => {
            const key = mod.moduleName.toLowerCase();
            return {
                name: mod.moduleName,
                type: mod.type ?? effectiveModuleKind(mod),
                outgoingCount: outgoing.get(key) ?? 0,
                incomingCount: incoming.get(key) ?? 0,
            };
        });

    return {
        projectName,
        modules: summaryModules,
        edges,
    };
}

function escapeMarkdownCell(value: string): string {
    return value.replace(/\\/g, '\\\\').replace(/\|/g, '\\|').replace(/\r?\n/g, ' ');
}

function escapeMermaidLabel(value: string): string {
    return value.replace(/\\/g, '\\\\').replace(/"/g, '&quot;').replace(/\r?\n/g, ' ');
}

function escapeCsvCell(value: string): string {
    if (/[",\r\n]/.test(value)) {
        return `"${value.replace(/"/g, '""')}"`;
    }
    return value;
}

/**
 * Formats a ProjectReferenceMap into Markdown, Mermaid, JSON, or CSV.
 */
export function formatProjectReferenceMap(
    map: ProjectReferenceMap,
    format: ReferenceMapFormat,
): string {
    switch (format) {
        case 'json':
            return `${JSON.stringify(map, null, 2)}\n`;

        case 'csv': {
            const lines = ['from,to,symbols'];
            for (const edge of map.edges) {
                lines.push([
                    escapeCsvCell(edge.from),
                    escapeCsvCell(edge.to),
                    escapeCsvCell(edge.symbols.join('; ')),
                ].join(','));
            }
            return `${lines.join('\n')}\n`;
        }

        case 'mermaid': {
            const lines: string[] = ['graph LR'];
            const nodeIds = new Map<string, string>();
            map.modules.forEach((mod, index) => {
                const id = `M${index}`;
                nodeIds.set(mod.name.toLowerCase(), id);
                lines.push(`    ${id}["${escapeMermaidLabel(mod.name)}"]`);
            });
            for (const edge of map.edges) {
                const fromId = nodeIds.get(edge.from.toLowerCase());
                const toId = nodeIds.get(edge.to.toLowerCase());
                if (!fromId || !toId) {
                    continue;
                }
                const label = escapeMermaidLabel(edge.symbols.join(', '));
                lines.push(`    ${fromId} -->|"${label}"| ${toId}`);
            }
            return `${lines.join('\n')}\n`;
        }

        case 'markdown': {
            const lines: string[] = [
                `# Reference Map: ${map.projectName}`,
                '',
                `- Modules: ${map.modules.length}`,
                `- Cross-module references: ${map.edges.length}`,
                '',
                '## Modules',
                '',
                '| Module | Type | Outgoing | Incoming |',
                '| --- | --- | ---: | ---: |',
            ];
            for (const mod of map.modules) {
                lines.push(
                    `| ${escapeMarkdownCell(mod.name)} | ${escapeMarkdownCell(mod.type)} | ${mod.outgoingCount} | ${mod.incomingCount} |`,
                );
            }
            lines.push('', '## References', '');
            if (map.edges.length === 0) {
                lines.push('_No cross-module references found._');
            } else {
                lines.push('| From | To | Symbols |', '| --- | --- | --- |');
                for (const edge of map.edges) {
                    lines.push(
                        `| ${escapeMarkdownCell(edge.from)} | ${escapeMarkdownCell(edge.to)} | ${escapeMarkdownCell(edge.symbols.join(', '))} |`,
                    );
                }
            }
            return `${lines.join('\n')}\n`;
        }
    }
}

/**
 * Returns the VS Code document language ID for an exported reference map format.
 */
export function languageIdForReferenceMapFormat(format: ReferenceMapFormat): string {
    switch (format) {
        case 'markdown': return 'markdown';
        case 'mermaid': return 'mermaid';
        case 'json': return 'json';
        case 'csv': return 'csv';
    }
}
