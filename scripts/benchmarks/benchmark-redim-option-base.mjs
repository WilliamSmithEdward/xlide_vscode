// Run in the target checkout: node scripts/benchmark-redim-option-base.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { checkRedimPreserveDimensions } from './src/analyzer/diagnostics/rules/arrays'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/arrays.ts', prefix: 'xlide-redim-option-base-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,3000]) {
 for(const option of ['', 'Option Base 1\n']) {
  const source=option+Array.from({length:count},(_,i)=>'Sub P'+i+'()\nDim a() As Long\nReDim a(1 To 3)\nReDim Preserve a(4)\nEnd Sub').join('\n');
  const mod=api.parseModule(source);
  measure(count+'-'+(option?'base1':'default'),()=>{let hits=0;api.checkRedimPreserveDimensions(source,mod,undefined,()=>hits++);if(hits!==(option?0:count))throw new Error('Wrong findings: '+hits);});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
