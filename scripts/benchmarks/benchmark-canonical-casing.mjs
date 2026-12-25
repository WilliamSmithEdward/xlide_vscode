// Run in the target checkout: node scripts/benchmark-canonical-casing.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: `
        export { resolveCanonicalCaseEdit, resolveCanonicalCaseEdits } from './src/analyzer/completion/canonicalCasing';
        
        `, prefix: 'xlide-canonical-casing-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for (const [procedures, statements] of [[10,10],[100,10],[1,1000]]) {
    const source = Array.from({length:procedures},(_,p)=>'Sub Main'+p+'()\nDim Value As Long\n'+Array.from({length:statements},()=> 'value = value + 1\n').join('')+'End Sub\n').join('\n');
    const ctx = {identifier:{includeGlobals:false,includeRuntime:false}};
    measure(procedures+'-procedures/'+statements+'-statements',()=>{
        const result=api.resolveCanonicalCaseEdits(source,{start:0,end:source.length},ctx);
        if(result.length!==procedures*statements*2)throw new Error('Unexpected edits: '+result.length);
    });
}
const singleSource = Array.from({length:100},(_,p)=>'Sub Main'+p+'()\nDim Value As Long\nvalue = value + 1\nEnd Sub\n').join('\n');
const singleOffset = singleSource.lastIndexOf('value') + 5;
measure('single-position/100-procedures',()=>{
    const result=api.resolveCanonicalCaseEdit(singleSource,singleOffset,{identifier:{includeGlobals:false,includeRuntime:false}});
    if(result?.text!=='Value')throw new Error('Unexpected single edit');
});
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
