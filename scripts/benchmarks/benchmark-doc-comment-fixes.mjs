// Run in the target checkout: node scripts/benchmark-doc-comment-fixes.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { checkDocComments } from './src/analyzer/diagnostics/rules/docComments'; export { parseModule } from './src/analyzer/parser/parseModule';", baselineOverrides: 'src/analyzer/diagnostics/rules/docComments.ts', prefix: 'xlide-doc-comment-fixes-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,10000]) {
 const source="''' <summary/>\n".repeat(count)+'Sub P()\nEnd Sub';
 const mod=api.parseModule(source);
 measure(count+'-duplicate-summary-fixes',()=>{let emitted=0;api.checkDocComments(source,mod,undefined,()=>{emitted++;});if(emitted!==count-1)throw new Error('Wrong diagnostics');});
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
