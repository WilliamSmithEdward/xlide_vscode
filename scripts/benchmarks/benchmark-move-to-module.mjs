// Run: node scripts/benchmark-move-to-module.mjs [--baseline=COMMIT] [--rounds=9]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseArgValue, parseRounds } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const rounds = parseRounds(9);
const api = await loadBenchmarkApi({ contents: "export {moveToModule} from './src/analyzer/refactor/moveToModule';export {applyVbaTextEdits} from './src/analyzer/refactor/refactorTypes';", baselineOverrides: 'src/analyzer/refactor/moveToModule.ts', prefix: 'xlide-move-module-' });
const rows=[];
let salt=0;
for(const count of [1,100,1000])for(const layout of ['colon','multiline','comments'])for(const mode of ['cached','fresh']){
 const call='Reports.Build';
 const calls=layout==='comments'?Array(count).fill(call+" ' Reports.Build").join('\n'):Array(count).fill(call).join(layout==='colon'?': ':'\n');
 const expectedCalls=layout==='comments'?Array(count).fill('Helpers.Build'+" ' Reports.Build").join('\n'):Array(count).fill('Helpers.Build').join(layout==='colon'?': ':'\n');
 const source='Public Sub Build()\nEnd Sub\n';
 const body='Sub Caller()\n'+calls+'\nEnd Sub\n';
 const expectedBody='Sub Caller()\n'+expectedCalls+'\nEnd Sub\n';
 const samples=[];let result,caller;
 for(let round=-3;round<rounds;round++){
  caller=(mode==='fresh'?"' run "+(++salt)+'\n':'')+body;
  const start=performance.now();result=api.moveToModule({source,offset:source.indexOf('Build'),moduleName:'Reports',targetModuleName:'Helpers',otherModuleSources:{Helpers:'',Caller:caller}});const elapsed=performance.now()-start;
  if(!result.ok)throw Error(result.reason);if(round>=0)samples.push(elapsed);
 }
 const changes=result.otherModules.find(module=>module.moduleName==='Caller');
 const rendered=api.applyVbaTextEdits(caller,changes.edits).slice(caller.indexOf('Sub Caller()'));
 const target=result.otherModules.find(module=>module.moduleName==='Helpers');
 const correctRender=rendered===expectedBody&&api.applyVbaTextEdits(source,result.edits)===''&&api.applyVbaTextEdits('',target.edits)==='\n'+source;
 if(!correctRender)throw Error('Incorrect complete move '+layout);
 samples.sort((a,b)=>a-b);rows.push({name:[count,layout,mode].join('/'),count,layout,mode,correctRender,medianMs:+samples[Math.floor(rounds/2)].toFixed(5),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(5)});
}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
