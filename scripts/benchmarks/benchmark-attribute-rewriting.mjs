// Run in the target checkout: node scripts/benchmark-attribute-rewriting.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: `
        export { applyAttributeAnnotations } from './src/analyzer/annotations/attributeRewriter';
        export { readAttributeAnnotations } from './src/analyzer/annotations/attributeAnnotations';
        `, prefix: 'xlide-attribute-rewriting-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,3000]) {
 const source='Attribute VB_Name = "Module"\n'+Array.from({length:count},(_,i)=> "'@Description(\"Doc "+i+"\")\n'@ExcelHotkey(\"A\")\nSub P"+i+'()\n'+Array.from({length:10},()=> 'Debug.Print 1').join('\n')+'\nEnd Sub\n').join('');
 const annotations=api.readAttributeAnnotations(source);
 if(annotations.annotations.length!==count*2||annotations.problems.length)throw new Error('Invalid annotation fixture');
 measure(count+'-procedures/insert',()=>{const out=api.applyAttributeAnnotations(source,annotations);if(out.changes.length!==count*2||out.skipped.length)throw new Error('Wrong rewrite result');});
 const rewritten=api.applyAttributeAnnotations(source,annotations).text;
 measure(count+'-procedures/unchanged',()=>{const out=api.applyAttributeAnnotations(rewritten,annotations);if(out.changes.length||out.skipped.length||out.text!==rewritten)throw new Error('Wrong no-op result');});
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
