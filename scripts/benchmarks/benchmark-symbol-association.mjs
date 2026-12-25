// Reproducible pure-analyzer timings; no VS Code or Office application required.
// Run: node scripts/benchmark-symbol-association.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: `
        export { parseModule } from './src/analyzer/parser/parseModule';
        export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';
        `, prefix: 'xlide-analyzer-benchmark-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for (const count of [500, 2000, 5000]) {
    const defSource = 'DefLng A-Z\n' + Array.from({ length: count }, (_, i) =>
        'Public Sub P' + i + '(ByVal x As Long)\nDim declared As Long\ndeclared = x\nimplicit = x\nEnd Sub\n').join('\n');
    const attrSource = 'Option Explicit\n' + Array.from({ length: count }, (_, i) =>
        'Attribute P' + i + '.VB_Description = "Work"\n').join('')
        + Array.from({ length: count }, (_, i) => 'Public Sub P' + i + '()\nEnd Sub\n').join('\n');
    const defModule = api.parseModule(defSource), attrModule = api.parseModule(attrSource);
    measure('implicit-symbols/' + count, () => {
        const result = api.buildModuleSymbols('M', 'standard', defSource, { parsedModule: defModule });
        if (result.implicitLocals?.size !== count) throw new Error('Missing implicit locals');
    });
    measure('attributed-symbols/' + count, () => {
        const result = api.buildModuleSymbols('M', 'standard', attrSource, { parsedModule: attrModule });
        if (!result.root.children?.every(s => s.attributes?.length === 1)) throw new Error('Missing attributes');
    });
}
console.log(JSON.stringify({ node: process.version, cpu: cpus()[0]?.model, rounds, rows }, null, 2));
