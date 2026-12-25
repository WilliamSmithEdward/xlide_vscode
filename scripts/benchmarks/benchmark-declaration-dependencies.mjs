// Run in the target checkout: node scripts/benchmark-declaration-dependencies.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: `
        export { checkDeclarationOrder } from './src/analyzer/diagnostics/rules/declarationOrder';
        export { parseModule } from './src/analyzer/parser/parseModule';
        
        `, prefix: 'xlide-declaration-dependencies-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const [roots,length] of [[1,100],[100,100],[200,500]]) {
    const source=Array.from({length:roots},(_,i)=>'Public Const A'+i+' = Other.B0\n').join('');
    const module=api.parseModule(source), external=new Map();
    for(let i=0;i<length;i++)external.set('other.b'+i,i===length-1?'1':'B'+(i+1));
    measure(roots+'-roots/'+length+'-external-chain',()=>{let found=0;api.checkDeclarationOrder(source,module,'Module',external,undefined,undefined,()=>{found++;});if(found!==0)throw new Error('Unexpected diagnostic');});
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
