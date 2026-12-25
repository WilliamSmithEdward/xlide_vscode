// Run in the target checkout: node scripts/benchmark-type-dependency-queue.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: `
        export { checkDeclarationOrder } from './src/analyzer/diagnostics/rules/declarationOrder';
        export { parseModule } from './src/analyzer/parser/parseModule';
        `, prefix: 'xlide-type-dependency-queue-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
const source = 'Public Type Root\n    a As Entry\nEnd Type';
const module = api.parseModule(source);
function surface(name, references) {
    return { name, moduleName: 'Other', kind: 'userType', members: references.map((returns,i)=>({ name:'field'+i, kind:'property', moduleName:'Other', returns })) };
}
for (const [width,cycle] of [[25,false],[100,false],[300,false],[300,true]]) {
    const leaves=Array.from({length:width},(_,i)=>'Leaf'+i);
    const branches=Array.from({length:width},(_,i)=>'Branch'+i);
    const project=[surface('Entry',branches), ...branches.map(name=>surface(name,leaves)), ...leaves.map((name,i)=>surface(name,cycle&&i===width-1?['Root']:['Long']))];
    measure(width+'-wide-shared-graph/'+(cycle?'cyclic':'acyclic'),()=>{
        let found=0;
        api.checkDeclarationOrder(source,module,'Module',undefined,project,undefined,()=>{found++;});
        if(found!==Number(cycle))throw new Error('Wrong diagnostics: '+found);
    });
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
