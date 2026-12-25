// Run in the target checkout: node scripts/benchmark-doc-tag-closing.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { scanDocTags } from './src/analyzer/docs/docComment';", baselineOverrides: 'src/analyzer/docs/docComment.ts', prefix: 'xlide-doc-tag-closing-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for (const count of [100,1000,10000]) {
    for (const mode of ['unclosed','final-close','paired']) {
        const lines=Array.from({length:count},(_,i)=>({start:i*100,directivesStart:i*100,textStart:i*100+4,text:'<param name="P'+i+'">'+(mode==='paired'||mode==='final-close'&&i===count-1?'text</param>':'text')}));
        measure(count+'-'+mode,()=>{
            const tags=api.scanDocTags(lines);
            if(tags.length!==count || tags.at(-1).name!=='P'+(count-1))throw new Error('Wrong tags');
            if((tags.at(-1).end!==undefined)!==(mode!=='unclosed'))throw new Error('Wrong closing span');
        });
    }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
