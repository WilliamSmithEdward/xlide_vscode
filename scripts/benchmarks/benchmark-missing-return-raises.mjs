import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { checkMissingReturnAssignments } from './src/analyzer/diagnostics/rules/assignments'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/assignments.ts', prefix: 'xlide-return-raises-' });
const rows=[];
for(const count of [10,100,1000,10000])for(const mode of ['early-raise','late-raise','no-raise','early-error','early-return']){
 const work='Beep\n'.repeat(count),head=mode==='early-raise'?'Err.Raise 5\n':mode==='early-error'?'Error 5\n':mode==='early-return'?'P = 1\n':'',last=mode==='late-raise'?'Err.Raise 5\n':'';
 const source='Function P() As Long\n'+head+work+last+'End Function';const mod=api.parseModule(source);let previous;
 function prepare(){const symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod});if(symbols.root===previous)throw Error('Reused root');previous=symbols.root;return()=>{let hits=0;api.checkMissingReturnAssignments(source,mod,symbols,undefined,undefined,undefined,undefined,()=>hits++);if(hits!==(mode==='no-raise'?1:0))throw Error('Wrong hits '+mode+': '+hits);};}
 for(let i=0;i<3;i++)prepare()();const samples=[];for(let i=0;i<rounds;i++){const run=prepare(),start=performance.now();run();samples.push(performance.now()-start);}samples.sort((a,b)=>a-b);
 rows.push({name:count+'-'+mode,medianMs:+samples[Math.floor(rounds/2)].toFixed(3),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(3)});
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
