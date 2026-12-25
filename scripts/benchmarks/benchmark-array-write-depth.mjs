// Run in the target checkout: node scripts/benchmark-array-write-depth.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { elementsWrittenIn } from './src/analyzer/diagnostics/rules/arrays'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/arrays.ts', prefix: 'xlide-array-write-depth-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,3000]) {
 for(const mode of ['comparison-call','early-assignment']) {
  const expression=Array(count).fill('(a = a)').join(' And ');
  const source='Sub P()\n'+(mode==='early-assignment'?'sink = ':'')+'Fill('+expression+', target(0))\nEnd Sub';
  const proc=api.parseModule(source).members.find(m=>m.kind==='Procedure');
  measure(count+'-'+mode,()=>{const names=api.elementsWrittenIn(source,proc);if(names.size!==1||!names.has('target'))throw new Error('Wrong element write set');});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
