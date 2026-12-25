// Run in the target checkout: node scripts/benchmark-module-write-callees.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { writtenNamesIn } from './src/analyzer/diagnostics/moduleState'; export { tokenizeCached } from './src/analyzer/lexer/tokenize';", baselineOverrides: 'src/analyzer/diagnostics/moduleState.ts', prefix: 'xlide-module-write-callees-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,10000]) {
 for(const mode of ['unknown-call','runtime-call','bare-call']) {
  const args=Array.from({length:count},(_,i)=>'v'+i).join(',');
  const source=mode==='bare-call'?'Fill '+args:(mode==='runtime-call'?'Choose(0,':'Fill(')+args+')';
  api.tokenizeCached(source);
  measure(count+'-'+mode,()=>{const names=api.writtenNamesIn(source);if(names.size!==(mode==='runtime-call'?0:count))throw new Error('Wrong written count: '+names.size);});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
