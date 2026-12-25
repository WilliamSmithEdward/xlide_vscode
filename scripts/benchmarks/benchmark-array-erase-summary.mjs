// Run in the target checkout: node scripts/benchmark-array-erase-summary.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { checkUnallocatedDynamicArrayAccess } from './src/analyzer/diagnostics/rules/arrays'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/arrays.ts', prefix: 'xlide-array-erase-summary-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,10000]) {
 for(const mode of ['ordinary','array-params']) {
  const params=mode==='array-params'?Array.from({length:100},(_,i)=>'ByRef p'+i+'() As Long').join(','):'';
  const tail=mode==='array-params'?Array.from({length:100},(_,i)=>'Erase p'+i).join('\n'):'';
  const caller=mode==='array-params'?'\nSub Caller()\nDim a() As Long\nReDim a(1)\nFree '+Array(100).fill('a').join(',')+'\nx = UBound(a)\nEnd Sub':'';
  const source='Sub Free('+params+')\n'+'x = 1\n'.repeat(count)+tail+'\nEnd Sub'+caller;
  const mod=api.parseModule(source),symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod});
  measure(count+'-'+mode,()=>{let hits=0;api.checkUnallocatedDynamicArrayAccess(source,mod,symbols,undefined,()=>hits++);if(hits!==(mode==='array-params'?1:0))throw new Error('Wrong findings: '+hits);});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
