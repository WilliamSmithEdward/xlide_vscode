// Reproducible pure-analyzer timings; no VS Code or Office application required.
// Run: node scripts/benchmark-assignment-enums.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: `
        export { parseModule } from './src/analyzer/parser/parseModule';
        export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';
        export { checkAssignmentTypes } from './src/analyzer/diagnostics/rules/assignments';
        `, prefix: 'xlide-analyzer-benchmark-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for (const [members, assignments] of [[100, 1000], [1000, 1000], [1000, 5000]]) {
    const source = 'Option Explicit\n'+Array.from({length: members}, (_,i) => 'Private v'+i+' As Long\n').join('')
        +'Public Sub Main(ByVal x As Long)\nDim total As Long\n'
        +Array.from({length:assignments},(_,i) => 'total = x + '+(i%10)+'\n').join('')+'Debug.Print total\nEnd Sub';
    const module = api.parseModule(source);
    const symbols = api.buildModuleSymbols('M', 'standard', source, { parsedModule: module });
    measure('assignment-types/' + members + '-members/' + assignments + '-assignments', () => {
        const diagnostics=[];
        api.checkAssignmentTypes(source,module,symbols,undefined,{},undefined,(...args)=>diagnostics.push(args));
        if(diagnostics.length) throw new Error(JSON.stringify(diagnostics));
    });
}
console.log(JSON.stringify({ node: process.version, cpu: cpus()[0]?.model, rounds, rows }, null, 2));
