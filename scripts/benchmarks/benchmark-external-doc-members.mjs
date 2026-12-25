// Run in the target checkout: node scripts/benchmark-external-doc-members.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { parseMetadataFile } from './src/analyzer/docs/externalDoc';", baselineOverrides: 'src/analyzer/docs/externalDoc.ts', prefix: 'xlide-external-doc-members-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for (const count of [100,1000,10000]) {
    for (const mode of ['unclosed','paired','empty-name']) {
        const xml=Array.from({length:count},(_,i)=>'<member name="'+(mode==='empty-name'?' ':('M.P'+i))+'">text'+(mode==='unclosed'?'':'</member>')).join('\n');
        measure(count+'-'+mode,()=>{const entries=api.parseMetadataFile(xml);if(entries.length!==(mode==='paired'?count:0))throw new Error('Wrong metadata recovery');});
    }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
