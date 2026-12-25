// Run in the target checkout: node scripts/benchmark-module-state-reuse.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { untouchedModuleVariablesIn } from './src/analyzer/diagnostics/moduleState'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/moduleState.ts', prefix: 'xlide-module-state-reuse-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,3000]) {
 for(const mode of ['unshadowed','shadowed']) {
  const source=Array.from({length:count},(_,i)=>'Private A'+i+' As Long').join('\n')+'\n'+Array.from({length:100},(_,i)=>'Sub P'+i+'('+(mode==='shadowed'?'ByVal A0 As Long':'')+')\nx = 1\nEnd Sub').join('\n');
  const mod=api.parseModule(source),original=api.buildModuleSymbols('M','standard',source,{parsedModule:mod}),procs=mod.members.filter(m=>m.kind==='Procedure');
  measure(count+'-'+mode,()=>{const symbols={...original};for(let repeat=0;repeat<3;repeat++)for(const proc of procs){const state=api.untouchedModuleVariablesIn(source,symbols,proc);if(state.size!==count-(mode==='shadowed'?1:0))throw new Error('Wrong module state');}});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
