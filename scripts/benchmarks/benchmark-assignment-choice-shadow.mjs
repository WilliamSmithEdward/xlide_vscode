import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { checkAssignmentTypes } from './src/analyzer/diagnostics/rules/assignments'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/assignments.ts', prefix: 'xlide-choice-shadow-' });
const rows=[];
for(const count of [10,100,1000,3000])for(const mode of ['choose','switch','iif','qualified','scalar']){
 const expr={choose:'Choose(0, 1)',switch:'Switch(False, 1)',iif:'IIf(False, 1, Null)',qualified:'VBA.Choose(0, 1)',scalar:'1'}[mode];
 const source=Array.from({length:count},(_,i)=>'Dim k'+i+' As Long\n').join('')+'Sub P()\nDim n As Long\n'+('n = '+expr+'\n').repeat(1000)+'End Sub';
 const mod=api.parseModule(source);let previous;
 function prepare(){const symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod});if(symbols.root===previous)throw Error('Reused root');previous=symbols.root;return()=>{let hits=0;api.checkAssignmentTypes(source,mod,symbols,undefined,{},undefined,()=>hits++);if(hits!==(mode==='scalar'?0:1000))throw Error('Wrong hits '+mode+': '+hits);};}
 for(let i=0;i<3;i++)prepare()();const samples=[];
 for(let i=0;i<rounds;i++){const run=prepare(),start=performance.now();run();samples.push(performance.now()-start);}samples.sort((a,b)=>a-b);
 rows.push({name:count+'-'+mode,medianMs:+samples[Math.floor(rounds/2)].toFixed(3),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(3)});
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
