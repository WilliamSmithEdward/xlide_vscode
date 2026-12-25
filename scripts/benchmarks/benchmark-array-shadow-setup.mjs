// Run in the target checkout: node scripts/benchmark-array-shadow-setup.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { checkFixedArraySubscriptBounds } from './src/analyzer/diagnostics/rules/arrays'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/arrays.ts', prefix: 'xlide-array-shadow-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,3000]) {
 for(const mode of ['module-arrays','no-module-arrays']) {
  const source=(mode==='module-arrays'?Array.from({length:count},(_,i)=>'Dim A'+i+'(0 To 1) As Long').join('\n')+'\n':'')+'Sub P()\n'+Array.from({length:count},(_,i)=>'Dim L'+i+' As Long').join('\n')+'\n'+(mode==='module-arrays'?'A0(5) = 1':'L0 = 1')+'\nEnd Sub';
  const mod=api.parseModule(source),symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod});
  measure(count+'-'+mode,()=>{let hits=0;api.checkFixedArraySubscriptBounds(source,mod,symbols,undefined,()=>hits++);if(hits!==(mode==='module-arrays'?1:0))throw new Error('Wrong findings: '+hits);});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
