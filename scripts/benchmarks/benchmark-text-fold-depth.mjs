// Run: node scripts/benchmark-text-fold-depth.mjs [--baseline=<commit>]
// Exposes the private fold only inside a temporary benchmark bundle.
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');

const api = await loadBenchmarkApi({ contents: "export { benchmarkSpelledText } from './src/analyzer/diagnostics/rules/assignments'; export { rawExpressionTokens } from './src/analyzer/diagnostics/walker'; export { numberValue } from './src/analyzer/diagnostics/conditionValue'; export { analyzeModule } from './src/analyzer/diagnostics/analyzeModule';", plugins, prefix: 'xlide-text-fold-depth-' });
const rows = [];
for (const depth of [10,100,255,5000]) for (const fn of ['CStr','StrConv','Abs']) {
 const text = fn === 'StrConv' ? 'StrConv('.repeat(depth) + '"bad"' + ', 1)'.repeat(depth) : (fn + '(').repeat(depth) + (fn === 'Abs' ? '1' : '"bad"') + ')'.repeat(depth);
 const toks = api.rawExpressionTokens(text), facts = { value: () => undefined };
 const scope = { callableShadows: new Set(), runtimeShadows: new Set() };
 const run = () => {
  try {
   const value = fn === 'Abs' ? api.numberValue(toks, facts) : api.benchmarkSpelledText(toks, () => undefined, new Map(), scope);
   if (depth < 256 && value === undefined) throw Error('Unexpected unknown fold');
   return value === undefined ? 'unknown' : 'folded';
  } catch (e) { if (e instanceof RangeError) return 'stack-overflow'; throw e; }
 };
 for (let i = 0; i < 3; i++) run();
 const samples = [], outcomes = new Set();
 for (let i = 0; i < 15; i++) { const start = performance.now(); outcomes.add(run()); samples.push(performance.now() - start); }
 samples.sort((a,b) => a-b);
 rows.push({ depth, fn, outcomes: [...outcomes], medianMs: +samples[7].toFixed(3), p95Ms: +samples[14].toFixed(3) });
}
console.log(JSON.stringify({ node: process.version, cpu: cpus()[0]?.model, warmups:3, rounds:15, baseline, rows }, null, 2));
