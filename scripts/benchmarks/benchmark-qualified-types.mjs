// Run in the target checkout: node scripts/benchmark-qualified-types.mjs [--rounds=15]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: `
        export { resolveTypeName, resolveTypeCompletions } from './src/analyzer/completion/typeCompletion';
        export { resolveTypeSemanticTokens } from './src/analyzer/semantic/typeSemanticTokens';
        export { getExcelObjectModel } from './src/analyzer/host/excelObjectModel';
        `, prefix: 'xlide-qualified-types-' });
const model = api.getExcelObjectModel();
const rows = [];
function measure(name, run) {
    for (let i = 0; i < 3; i++) run();
    const samples = [];
    for (let i = 0; i < rounds; i++) {
        const start = performance.now(); run(); samples.push(performance.now() - start);
    }
    samples.sort((a, b) => a - b);
    rows.push({ name, medianMs: +samples[Math.floor(samples.length / 2)].toFixed(3),
        p95Ms: +samples[Math.ceil(samples.length * .95) - 1].toFixed(3) });
}
measure('qualified-lookups/1000', () => {
    for (let i = 0; i < 1000; i++) {
        if (api.resolveTypeName('Excel.Range', { model })?.kind !== 'host') throw new Error('Missing Range');
    }
});
measure('qualified-completions/100', () => {
    for (let i = 0; i < 100; i++) {
        if (!api.resolveTypeCompletions('Dim x As Excel.R', 16, { model }).some(c => c.name === 'Range')) throw new Error('Missing Range');
    }
});
for (const count of [100, 500, 2000]) {
    const source = 'Option Explicit\n' + Array.from({ length: count }, (_, i) =>
        'Public Sub P' + i + '()\nDim r As Excel.Range\nEnd Sub\n').join('\n');
    measure('semantic-types/' + count, () => {
        if (api.resolveTypeSemanticTokens(source, { model }).length !== count) throw new Error('Missing semantic types');
    });
}
console.log(JSON.stringify({ node: process.version, cpu: cpus()[0]?.model, rounds, rows }, null, 2));
