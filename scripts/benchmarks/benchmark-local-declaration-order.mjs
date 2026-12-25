// Run in the target checkout: node scripts/benchmark-local-declaration-order.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: `
        export { checkLocalDeclarationOrder } from './src/analyzer/diagnostics/rules/localDeclarationOrder';
        export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';
        export { parseModule } from './src/analyzer/parser/parseModule';
        
        `, prefix: 'xlide-local-declaration-order-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const [count,explicit,constants] of [[100,true,false],[1000,true,false],[5000,true,false],[1000,false,true]]) {
    const body=constants?Array.from({length:count},(_,i)=>'Const A'+i+' = B'+i+'\n').join(''):Array.from({length:count},(_,i)=>'Debug.Print B'+i+'\n').join('');
    const source=(explicit?'Option Explicit\n':'')+'Sub Main()\n'+body+Array.from({length:count},(_,i)=>'Dim B'+i+' As Long\n').join('')+'End Sub';
    const module=api.parseModule(source), symbols=api.buildModuleSymbols('Module','standard',source,{parsedModule:module});
    measure(count+'-forward-uses/'+(explicit?'explicit':'implicit')+'/'+(constants?'const':'statement'),()=>{let found=0;api.checkLocalDeclarationOrder(source,module,symbols,undefined,undefined,undefined,()=>{found++;});if(found!==count)throw new Error('Wrong diagnostics: '+found);});
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
