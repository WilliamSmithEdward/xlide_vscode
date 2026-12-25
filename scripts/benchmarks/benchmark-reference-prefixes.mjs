import { performance } from 'node:perf_hooks';
import { createHash } from 'node:crypto';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';

const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({
    contents: "export {collectSymbolReferences} from './src/vbaReferenceResolution'; export {buildVbaProjectIndex} from './src/vbaProjectAnalysis'; export {tokenizeCached} from './src/analyzer/lexer/tokenize';",
    baselineOverrides: 'src/vbaReferenceResolution.ts',
    prefix: 'xlide-reference-prefix-',
});
    const rows = [];
    for (const count of [1, 10, 100, 1000]) {
        for (const style of ['qualified', 'bare', 'continued', 'with', 'typed-with']) {
            const statement = { qualified: '    Library.Greet', bare: '    Greet', continued: '    Library. _\n        Greet', with: '    .Greet', 'typed-with': '    .Greet' }[style];
            const caller = 'Sub UseIt()\n' + (style === 'with' ? '    With Library\n' : style === 'typed-with' ? '    Dim receiver As Library\n    Set receiver = New Library\n    With receiver\n' : '') + Array(count).fill(statement).join('\n') + '\n' + (style.endsWith('with') ? '    End With\n' : '') + 'End Sub\n';
            const modules = [{ moduleName: 'Library', type: style === 'typed-with' ? 'class' : undefined, source: 'Public Sub Greet()\nEnd Sub\n' }, { moduleName: 'Caller', source: caller }];
            const project = api.buildVbaProjectIndex(modules);
            const byModule = new Map(modules.map(mod => [mod.moduleName.toLowerCase(), mod]));
            const at = modules[0].source.indexOf('Greet');
            const times = [];
            let expected;
            for (let i = -3; i < 15; i++) {
                const start = performance.now();
                const result = api.collectSymbolReferences(byModule, project, modules, modules[0].source, 'Library', modules[0], 'Greet', at + 5, at, true);
                const elapsed = performance.now() - start;
                assert.equal(result.hasSymbol, true);
                assert.equal(result.references.length, count + 1);
                assert.equal(result.ambiguous.length, 0);
                if (i === -3) { expected = result; } else { assert.deepEqual(result, expected); }
                if (i >= 0) { times.push(elapsed); }
            }
            times.sort((a, b) => a - b);
            rows.push({ count, style, medianMs: times[7], p95Ms: times[14], resultSha256: createHash('sha256').update(JSON.stringify(expected)).digest('hex') });
        }
    }
    console.log(JSON.stringify({ baseline: baseline ?? 'working-tree', node: process.version, rounds: 15, warmups: 3, scope: 'Complete actual reference collection with warm project and source caches; project/source preparation and complete output assertions outside timer; no Office/UI execution', rows }, null, 2));
