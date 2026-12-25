// Run in the target checkout: node scripts/benchmark-array-exclusions.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { checkFixedArraySubscriptBounds } from './src/analyzer/diagnostics/rules/arrays'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/arrays.ts', prefix: 'xlide-array-exclusions-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,3000]) {
 for(const mode of ['redimmed','fixed-control']) {
  const arrays=100;
  const declarations=Array.from({length:arrays},(_,i)=>'Dim a'+i+(mode==='redimmed'?'()':'(3)')+' As Long').join('\n');
  const setup=mode==='redimmed'?Array.from({length:arrays},(_,i)=>'ReDim a'+i+'(3)').join('\n'):' ';
  const source='Sub P()\n'+declarations+'\n'+setup+'\n'+'x = a0(0)\n'.repeat(count)+'x = a0(7)\nEnd Sub';
  const mod=api.parseModule(source),symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod});
  measure(count+'-'+mode,()=>{let hits=0;api.checkFixedArraySubscriptBounds(source,mod,symbols,undefined,()=>hits++);if(hits!==1)throw new Error('Wrong findings: '+hits);});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
