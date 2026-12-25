// Run in the target checkout: node scripts/benchmark-array-shape-depth.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { arrayValueShape } from './src/analyzer/diagnostics/rules/arrays'; export { rawExpressionTokens } from './src/analyzer/diagnostics/walker';", baselineOverrides: 'src/analyzer/diagnostics/rules/arrays.ts', prefix: 'xlide-array-shape-depth-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const depth of [10,100,1000,5000]) {
 for(const kind of ['Array','Filter']) {
  const source=kind==='Array'?'Array('.repeat(depth)+'1'+')'.repeat(depth):'Filter('.repeat(depth)+'Array("a", "b")'+', "a")'.repeat(depth);
  const tokens=api.rawExpressionTokens(source);let errors=0,levels=0;
  measure(depth+'-'+kind,()=>{try{let shape=api.arrayValueShape(tokens,'a',0,undefined,'binary');levels=0;while(shape){levels++;shape=shape.elements?.[0];}}catch(error){if(!(error instanceof RangeError))throw error;errors++;}});
  rows.at(-1).stackErrors=errors;rows.at(-1).returnedLevels=levels;
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
