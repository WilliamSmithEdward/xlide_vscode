// Run in the target checkout: node scripts/benchmark-array-shape-snapshots.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { redimShapesAt } from './src/analyzer/diagnostics/rules/arrays'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/arrays.ts', prefix: 'xlide-array-shape-snapshots-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,3000]) {
 for(const mode of ['label','control']) {
  const source='Sub P()\n'+Array.from({length:count},(_,i)=>'Dim a'+i+'() As Long\nReDim a'+i+'(3)').join('\n')+'\nx = 1\n'+(mode==='label'?'GoTo checkpoint\ncheckpoint:\nx = 2\n':'')+'x = 3\nEnd Sub';
  const mod=api.parseModule(source),symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod}),proc=mod.members.find(m=>m.kind==='Procedure');
  measure(count+'-'+mode,()=>{const result=api.redimShapesAt(source,symbols,proc,undefined,0);const maps=[...result.values()];if(maps[0]?.size!==count||maps.at(-1)?.size!==count)throw Error('Wrong snapshot');if(mode==='label'&&maps.length!==2)throw Error('Label did not clear shapes');});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
