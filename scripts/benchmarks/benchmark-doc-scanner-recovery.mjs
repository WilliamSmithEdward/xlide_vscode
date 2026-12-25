// Run in the target checkout: node scripts/benchmark-doc-scanner-recovery.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { parseDocBody, scanDocTags } from './src/analyzer/docs/docComment';", baselineOverrides: 'src/analyzer/docs/docComment.ts', prefix: 'xlide-doc-scanner-recovery-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,10000]) {
 const body='<param name="Good" '+'x'.repeat(count)+' />';
 measure(count+'-unrecognized-attribute-word',()=>{const doc=api.parseDocBody(body,'inline');if(doc.params.length!==1)throw new Error('Wrong attribute recovery');});
 const lines=Array.from({length:count},(_,i)=>({start:i*16,directivesStart:i*16,textStart:i*16+4,text:'<param'}));
 measure(count+'-incomplete-diagnostic-openings',()=>{const tags=api.scanDocTags(lines);if(!tags||tags.length)throw new Error('Wrong opening recovery');});
}
const ordinary='<summary>Compute tax.</summary><param name="A" type="Long" unit="N">First.</param><param name="B">Second.</param><returns type="Long">Total.</returns>';
const lines=[{start:0,directivesStart:0,textStart:4,text:ordinary}];
measure('1000-ordinary-models-and-tag-scans',()=>{for(let i=0;i<1000;i++){const doc=api.parseDocBody(ordinary,'inline'),tags=api.scanDocTags(lines);if(doc.params.length!==2||tags.length!==4)throw new Error('Wrong ordinary result');}});
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
