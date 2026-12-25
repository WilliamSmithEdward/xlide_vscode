import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({ contents: "export {createConditionalActivityTracker,indexConditionalCompilation} from './src/analyzer/conditional/conditionalCompilation';export {parseModule} from './src/analyzer/parser/parseModule';export {analyzeModule} from './src/analyzer/diagnostics/analyzeModule';", baselineOverrides: 'src/analyzer/conditional/conditionalCompilation.ts', prefix: 'xlide-conditional-compiler-' });
const rows=[];
for(const count of [1,1000])for(const additionalCompilerFlags of [0,1000]){
 const source='Option Explicit\n'+Array.from({length:count},(_,i)=>'#Const LOCAL'+i+' = '+(i===0?'VBA7':'LOCAL'+(i-1)+' + 1')+'\n').join('')+'#If LOCAL'+(count-1)+' = '+count+' Then\nPublic TakenValue As Long\n#End If\n';
 const module=api.parseModule(source),start=source.indexOf('Public Taken'),span={start,end:start+6},env={compilerConstants:Object.fromEntries(Array.from({length:additionalCompilerFlags},(_,i)=>['HOSTFLAG'+i,i+1]))};
 for(const scope of ['tracker-construction','constant-index','complete-module-diagnostics']){const samples=[];for(let round=-3;round<9;round++){
  const failures=[],begin=performance.now(),actual=scope==='tracker-construction'?api.createConditionalActivityTracker(module,env):scope==='constant-index'?api.indexConditionalCompilation(module,env):api.analyzeModule(source,{conditionalCompilation:env,onInternalError:e=>failures.push(String(e))}),elapsed=performance.now()-begin;
  assert.deepEqual(failures,[]);if(scope==='tracker-construction')assert.equal(actual.activityForSpan(span),'active');else if(scope==='constant-index')assert.deepEqual(actual.constants.map(c=>[c.name,c.value]),Array.from({length:count},(_,i)=>['LOCAL'+i,i+1]));else assert.deepEqual(actual,[]);
  if(round>=0)samples.push(elapsed);
 }samples.sort((a,b)=>a-b);rows.push({count,additionalCompilerFlags,scope,medianMs:+samples[4].toFixed(5),completeOutputsChecked:true});}
}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds:9,warmups:3,rows,scope:'Source/environment creation and AST warming outside clock. Complete tracker construction, constant indexing or analyzeModule diagnostics inside. Independent expected constant sequences, activity and complete diagnostics/failures checked every call. Zero additional flags uses the normal default compiler constants; 1000 extra compiler flags is a custom-environment stress workload, not a typical VBA project-constant count. No cold-parser, retained-heap or renderer claim.'},null,2));
