// Run in the target checkout: node scripts/benchmark-loop-zero-facts.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { loopCountersAt } from './src/analyzer/diagnostics/loopCounters'; export { parseModule } from './src/analyzer/parser/parseModule';", baselineOverrides: 'src/analyzer/diagnostics/loopCounters.ts', prefix: 'xlide-loop-zero-declarations-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,500,1000]) {
 for(const mode of ['implicit-zero','explicit-init']) {
  const source='Sub P()\n'+Array.from({length:count},(_,i)=>'Dim c'+i+' As Long').join('\n')+'\n'+Array.from({length:count},(_,i)=>(mode==='explicit-init'?'c'+i+' = 0\n':'')+'Do While c'+i+' < 3\nx = c'+i+' * 1\nc'+i+' = c'+i+' + 1\nLoop').join('\n')+'\nEnd Sub';
  const proc=api.parseModule(source).members.find(m=>m.kind==='Procedure');
  measure(count+'-'+mode,()=>{const counters=api.loopCountersAt(source,[...proc.body]);if(counters.size!==count)throw new Error('Wrong counter facts: '+counters.size);});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
