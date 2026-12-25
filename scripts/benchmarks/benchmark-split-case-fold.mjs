// Run in the target checkout: node scripts/benchmark-split-case-fold.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { arrayValueShape } from './src/analyzer/diagnostics/rules/arrays'; export { tokenizeCached } from './src/analyzer/lexer/tokenize';", baselineOverrides: 'src/analyzer/diagnostics/rules/arrays.ts', prefix: 'xlide-split-case-fold-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [1000,10000,30000]) {
 for(const mode of ['text','binary','text-limit-one']) {
  const text='AaX'.repeat(count),limit=mode==='text-limit-one'?1:-1;
  const tokens=api.tokenizeCached('Split("'+text+'", "'+(mode==='binary'?'X':'x')+'", '+limit+', '+(mode==='binary'?'vbBinaryCompare':'vbTextCompare')+')');
  measure(count+'-'+mode,()=>{const shape=api.arrayValueShape(tokens,'v',0);if(shape?.values?.length!==(limit===1?1:count+1))throw new Error('Wrong shape');});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
