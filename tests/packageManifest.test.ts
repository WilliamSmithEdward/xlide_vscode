import { existsSync, readFileSync, readdirSync } from 'fs';
import * as path from 'path';
import { describe, expect, it } from 'vitest';
import { XLIDE_LANGUAGE_VALUES } from '../src/localizationCore';
import { loadPatchedPackageJson } from './helpers/packageManifestNls';

// Cross-consistency between package.json contributions and the source that
// must back them. Each failure mode ships silently without this: a declared
// command with no registration is a dead menu item, a menu entry naming an
// undeclared command never renders at all, and a language-model tool whose
// declaration and registration drift breaks the agent surface with no error.

interface Manifest {
    contributes: {
        commands: Array<{ command: string; title: string }>;
        menus: Record<string, Array<{ command?: string }>>;
        languages?: Array<{ id: string; configuration?: string }>;
        languageModelTools: Array<{ name: string }>;
        mcpServerDefinitionProviders?: Array<{ id: string; label: string }>;
        viewsWelcome?: Array<{ contents: string }>;
        keybindings?: Array<{ command: string; key: string; mac?: string; when?: string; args?: { commands?: Array<string | { command: string; args?: Record<string, unknown> }> } }>;
    };
}

const rawManifest = JSON.parse(readFileSync('package.json', 'utf8')) as unknown;
const manifest = loadPatchedPackageJson<Manifest>();

function allSource(): string {
    const parts: string[] = [];
    const walk = (dir: string): void => {
        for (const entry of readdirSync(dir, { withFileTypes: true })) {
            const p = path.join(dir, entry.name);
            if (entry.isDirectory()) {
                walk(p);
            } else if (entry.name.endsWith('.ts')) {
                parts.push(readFileSync(p, 'utf8'));
            }
        }
    };
    walk('src');
    return parts.join('\n');
}

const source = allSource();

function matches(pattern: RegExp): Set<string> {
    const found = new Set<string>();
    for (const m of source.matchAll(pattern)) {
        found.add(m[1]);
    }
    return found;
}

const registeredCommands = matches(/register(?:Xlide)?Command\(\s*['"]([^'"]+)['"]/g);
const registeredTools = matches(/registerTool[^(]*\(\s*['"]([^'"]+)['"]/g);
const declaredCommands = new Set(manifest.contributes.commands.map((c) => c.command));
const declaredTools = new Set(manifest.contributes.languageModelTools.map((t) => t.name));

/** Registered on purpose without a declaration: keybinding handlers and
 * commands attached directly to tree items, none of which render in menus
 * or the palette. Adding a command here is a deliberate decision. */
const INTERNAL_COMMANDS = new Set([
    // The ids the two Open commands had while they only opened Excel; kept
    // registered so a keybinding made against them still works.
    'xlide.openWorkbook',
    'xlide.openWorkbookReadOnly',
    'xlide.retryExplorerLoad',
    'xlide.vba.smartBackspace',
    'xlide.vba.finishBackspaceCleanup',
    'xlide.vba.smartTab',
    'xlide.vba.leaveSnippetAndCursorMove',
    // What the explorer view shows, and a row focused for the keyboard to
    // fold, for the integration tests; registered only outside a production
    // install.
    'xlide.dev.explorerViewState',
    'xlide.dev.focusExplorerRow',
]);

describe('package manifest consistency', () => {
    it('every menu entry names a declared command', () => {
        const missing: string[] = [];
        for (const [menu, entries] of Object.entries(manifest.contributes.menus)) {
            for (const entry of entries) {
                if (entry.command && !declaredCommands.has(entry.command)) {
                    missing.push(`${menu}: ${entry.command}`);
                }
            }
        }
        expect(missing).toEqual([]);
    });

    it('every declared command is registered in source', () => {
        const dead = [...declaredCommands].filter((c) => !registeredCommands.has(c));
        expect(dead).toEqual([]);
    });

    it('every registered xlide command is declared or deliberately internal', () => {
        const undeclared = [...registeredCommands]
            .filter((c) => c.startsWith('xlide.'))
            .filter((c) => !declaredCommands.has(c) && !INTERNAL_COMMANDS.has(c));
        expect(undeclared).toEqual([]);
    });

    it('welcome-view command links name declared commands', () => {
        const missing: string[] = [];
        for (const view of manifest.contributes.viewsWelcome ?? []) {
            for (const m of view.contents.matchAll(/command:([A-Za-z0-9_.]+)/g)) {
                if (!declaredCommands.has(m[1])) {
                    missing.push(m[1]);
                }
            }
        }
        expect(missing).toEqual([]);
    });

    it('declared language-model tools and registrations match exactly', () => {
        expect([...declaredTools].filter((t) => !registeredTools.has(t))).toEqual([]);
        expect([...registeredTools].filter((t) => !declaredTools.has(t))).toEqual([]);
    });

    it('declared MCP server definition provider matches source', () => {
        const providers = manifest.contributes.mcpServerDefinitionProviders ?? [];
        expect(providers).toEqual([{ id: 'xlide.agentTools', label: 'XLIDE VBA Tools' }]);
        expect(source).toContain("XLIDE_MCP_PROVIDER_ID = 'xlide.agentTools'");
    });

    it('every keybinding names a command that exists', () => {
        const bindings = manifest.contributes.keybindings ?? [];
        expect(bindings.length).toBeGreaterThan(0);
        const dead = bindings
            .flatMap((binding) => [binding.command, ...(binding.args?.commands ?? [])
                .map(command => typeof command === 'string' ? command : command.command)])
            .filter((command) => !registeredCommands.has(command)
                && !['runCommands', 'deleteLeft', 'leaveSnippet', 'cursorMove'].includes(command));
        expect(dead).toEqual([]);
    });

    it('opening the file in its application is bound, and read-only with shift', () => {
        const bindings = manifest.contributes.keybindings ?? [];
        const bindingFor = (command: string): { key: string; mac?: string; when?: string } | undefined =>
            bindings.find((binding) => binding.command === command);

        const open = bindingFor('xlide.openInOfficeApp');
        const readOnly = bindingFor('xlide.openInOfficeAppReadOnly');
        expect(open).toMatchObject({ key: 'ctrl+alt+o', mac: 'cmd+alt+o' });
        // The read-only pair is the same chord with shift, which is the whole
        // reason it is guessable without looking it up.
        expect(readOnly).toMatchObject({ key: 'ctrl+alt+shift+o', mac: 'cmd+alt+shift+o' });

        // There is no Office to launch in a browser, and the commands are not
        // even registered there, so the keys stay free in a web window.
        for (const binding of [open, readOnly]) {
            expect(binding?.when).toBe('!xlide.isWeb');
        }
    });

    it('validates package.nls.json, all 23 locales/nls/<lang>.json manifest bundles, and language configuration paths', () => {
        for (const langEntry of manifest.contributes.languages ?? []) {
            if (langEntry.configuration) {
                expect(existsSync(langEntry.configuration), `missing language configuration ${langEntry.configuration}`).toBe(true);
            }
        }

        const enNls = JSON.parse(readFileSync('package.nls.json', 'utf8')) as Record<string, string>;
        const enKeys = Object.keys(enNls);
        expect(enKeys.length).toBeGreaterThan(140);

        // No loose package.nls.<lang>.json files should remain tracked at the repository root
        const looseRootNls = readdirSync('.').filter((name) => /^package\.nls\..+\.json$/i.test(name));
        expect(looseRootNls).toEqual([]);

        // Every %...% string in raw package.json must satisfy @vscode/vsce's /^%([\w\d.]+)%$/i regex and resolve in package.nls.json
        const badTokens: string[] = [];
        const walk = (node: unknown, jsonPath: string): void => {
            if (typeof node === 'string') {
                if (node.startsWith('%') && node.endsWith('%') && node.length > 2) {
                    const key = node.slice(1, -1);
                    if (!/^[A-Za-z0-9_.]+$/.test(key) || !(key in enNls)) {
                        badTokens.push(`${jsonPath}: ${node}`);
                    }
                }
                return;
            }
            if (Array.isArray(node)) {
                node.forEach((item, idx) => walk(item, `${jsonPath}[${idx}]`));
                return;
            }
            if (node && typeof node === 'object') {
                for (const [k, v] of Object.entries(node as Record<string, unknown>)) {
                    walk(v, `${jsonPath}.${k}`);
                }
            }
        };
        walk(rawManifest, 'package');
        expect(badTokens).toEqual([]);

        // User-facing strings inside package.json `contributes` (excluding LLM-only `languageModelTools` schemas)
        // must use `%key%` NLS placeholders rather than raw English prose.
        const unlocalizedContributes: string[] = [];
        const walkContributes = (node: unknown, jsonPath: string): void => {
            if (!node || typeof node !== 'object') {
                return;
            }
            if (Array.isArray(node)) {
                node.forEach((item, idx) => walkContributes(item, `${jsonPath}[${idx}]`));
                return;
            }
            for (const [k, v] of Object.entries(node as Record<string, unknown>)) {
                if (k === 'languageModelTools') {
                    continue;
                }
                if (
                    typeof v === 'string' &&
                    /^(?:title|description|label|deprecationMessage|displayName|markdownDescription)$/.test(k) &&
                    !/^%[^%]+%$/.test(v) &&
                    /[A-Za-z]{2,}\s+[a-z]{2,}/.test(v)
                ) {
                    unlocalizedContributes.push(`${jsonPath}.${k}: ${v}`);
                } else {
                    walkContributes(v, `${jsonPath}.${k}`);
                }
            }
        };
        walkContributes((rawManifest as { contributes?: unknown }).contributes, 'contributes');
        expect(unlocalizedContributes).toEqual([]);

        const cmdLinkRe = /command:[A-Za-z0-9_.]+/g;
        const strayControlOrEmDashRe = /[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFD\u2014]/;
        const invariantBrands = ['XLIDE', 'Excel', 'PowerPoint', 'Power Query', 'VBA', 'VB6', 'VS Code'];

        for (const lang of XLIDE_LANGUAGE_VALUES) {
            if (lang === 'en') {
                continue;
            }
            const fileName = path.join('locales', 'nls', `${lang}.json`);
            expect(existsSync(fileName), `missing ${fileName}`).toBe(true);
            const rawText = readFileSync(fileName, 'utf8');
            expect(strayControlOrEmDashRe.test(rawText), `${fileName} contains control chars or em dashes`).toBe(false);
            const bundle = JSON.parse(rawText) as Record<string, string>;
            expect(Object.keys(bundle).sort(), `${fileName} key parity`).toEqual([...enKeys].sort());

            for (const [key, enVal] of Object.entries(enNls)) {
                const trVal = bundle[key];
                expect(typeof trVal === 'string' && trVal.trim().length > 0, `${fileName} empty ${key}`).toBe(true);
                const expCmds = (enVal.match(cmdLinkRe) ?? []).sort();
                const actCmds = (trVal.match(cmdLinkRe) ?? []).sort();
                expect(actCmds, `${fileName} command links in ${key}`).toEqual(expCmds);
                for (const brand of invariantBrands) {
                    const re = new RegExp(`(?<![A-Za-z0-9_])${brand.replace(/[.*+?^${}()|[\\]\\\\]/g, '\\\\$&')}(?![A-Za-z0-9_])`);
                    if (re.test(enVal)) {
                        expect(trVal.includes(brand), `${fileName} [${key}] missing brand "${brand}"`).toBe(true);
                    }
                }
            }
        }
    });
});

describe('native snippet arrow routing', () => {
    it.each(['up', 'down', 'left', 'right'])('keeps %s movement in the renderer', direction => {
        const binding = manifest.contributes.keybindings?.find(item =>
            item.key === direction && item.when?.includes('inSnippetMode'));
        expect(binding?.command).toBe('runCommands');
        expect(binding?.args).toEqual({ commands: ['leaveSnippet', {
            command: 'cursorMove', args: { to: direction, by: ['up', 'down'].includes(direction) ? 'line' : 'character', value: 1 },
        }] });
        expect(binding?.when).toContain('!suggestWidgetVisible');
    });
});
