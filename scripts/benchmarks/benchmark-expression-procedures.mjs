import { performance } from 'node:perf_hooks';
import { createHash } from 'node:crypto';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({
    contents: "export {resolveExpressionType} from './src/analyzer/expression/resolveExpressionType';",
    baselineOverrides: 'src/analyzer/expression/resolveExpressionType.ts',
    prefix: 'xlide-expression-procedures-',
});
const rows = [];
    for (const procedures of [1, 100, 1000]) for (const target of ['first', 'last', 'spread']) for (const queries of [1, 100]) for (const scope of ['warm-binding', 'fresh-binding']) {
        const parts = [], spans = [];
        let offset = 0;
        for (let i = 0; i < procedures; i++) {
            const prefix = 'Function F' + i + '() As Long\nF' + i + ' = ';
            const part = prefix + '1\nEnd Function\n';
            spans.push({ start: offset + prefix.length, end: offset + prefix.length + 1 });
            parts.push(part); offset += part.length;
        }
        const source = parts.join('');
        const selections = Array.from({ length: queries }, (_, i) => spans[target === 'first' ? 0 : target === 'last' ? procedures - 1 : i % procedures]);
        const expected = selections.map(() => ({ type: 'Long', isObject: false, complete: true }));
        const ctx = { moduleName: 'Bench' + procedures + target + queries + scope };
        const times = [];
        for (let round = -3; round < 15; round++) {
            const text = scope === 'fresh-binding' ? source + "' fresh " + round + '\n' : source;
            const start = performance.now();
            const result = selections.map(span => api.resolveExpressionType(text, span, ctx));
            const elapsed = performance.now() - start;
            assert.deepEqual(result, expected);
            if (round >= 0) times.push(elapsed);
        }
        times.sort((a, b) => a - b);
        rows.push({ procedures, target, queries, scope, medianMs: times[7], p95Ms: times[14], resultSha256: createHash('sha256').update(JSON.stringify(expected)).digest('hex') });
    }
    console.log(JSON.stringify({ baseline: baseline ?? 'working-tree', node: process.version, rounds: 15, warmups: 3, scope: 'actual public scalar literal resolver; source/context/span setup and independent output assertions outside timer; fresh-binding changes source identity and includes parsing/binding/index construction; no IO or UI', rows }, null, 2));

