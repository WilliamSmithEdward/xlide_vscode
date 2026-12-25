// Run in the target checkout: node scripts/benchmark-doc-body-parsing.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { parseDocBody } from './src/analyzer/docs/docComment';", baselineOverrides: 'src/analyzer/docs/docComment.ts', prefix: 'xlide-doc-body-parsing-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for (const count of [100,1000,10000]) {
    const cases=[
        ['unclosed-params',Array.from({length:count},(_,i)=>'<param name="P'+i+'">text').join('\n'),0],
        ['incomplete-params','<param name="A" '.repeat(count),0],
        ['unclosed-summaries','<summary>text\n'.repeat(count),0],
        ['paired-params',Array.from({length:count},(_,i)=>'<param name="P'+i+'">text</param>').join('\n'),count],
    ];
    for (const [name,body,expected] of cases) measure(count+'-'+name,()=>{
        const doc=api.parseDocBody(body,'inline');
        if(doc.params.length!==expected)throw new Error('Wrong parsing result');
    });
}
const ordinary='<summary>Computes tax.</summary><param name="Amount" type="Currency">The subtotal.</param><param name="Rate">Tax rate.</param><returns type="Currency">Tax owed.</returns><remarks>Rounds to cents.</remarks><example>Dim x As Long\nx = Tax(100, .2)</example>';
measure('1000-ordinary-docs',()=>{for(let i=0;i<1000;i++){const doc=api.parseDocBody(ordinary,'inline');if(doc.params.length!==2||doc.summary!=='Computes tax.')throw new Error('Wrong ordinary doc');}});
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
