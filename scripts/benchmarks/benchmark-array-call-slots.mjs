// Run in the target checkout: node scripts/benchmark-array-call-slots.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { checkFixedArraySubscriptBounds } from './src/analyzer/diagnostics/rules/arrays'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/arrays.ts', prefix: 'xlide-array-call-slots-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const depth of [10,100,1000]) {
 for(const mode of ['unrelated','inner-array','no-array-control']) {
  const inner=mode==='inner-array'?'a(5)':'1';
  const source='Sub P()\n'+(mode==='no-array-control'?'':'Dim a(3) As Long\n')+'x = '+'F('.repeat(depth)+inner+')'.repeat(depth)+'\nEnd Sub';
  const mod=api.parseModule(source),symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod});
  measure(depth+'-'+mode,()=>{let hits=0;api.checkFixedArraySubscriptBounds(source,mod,symbols,undefined,()=>hits++);if(hits!==(mode==='inner-array'?1:0))throw new Error('Wrong findings: '+hits);});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
