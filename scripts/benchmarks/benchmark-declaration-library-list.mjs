// Run: node scripts/benchmark-declaration-library-list.mjs [--baseline=COMMIT]
import assert from 'node:assert/strict';
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({ contents: "export {checkInvalidAsTypeNames} from './src/analyzer/diagnostics/rules/declarations';export {parseModule} from './src/analyzer/parser/parseModule';", baselineOverrides: 'src/analyzer/diagnostics/rules/declarations.ts' });
const standard=['VBA','Excel','stdole','Office'],rows=[];
for(const count of [1,100,10000])for(const mode of ['known','unmodelled','empty','absent','resolved-builtin']){
 const lines=[],expected=[];let offset=0;
 for(let i=0;i<count;i++){const name=mode==='resolved-builtin'?'Long':'NotKnownType_'+i,prefix=`Dim value${i} As `,line=prefix+name+'\n';lines.push(line);if(mode==='known')expected.push({rule:'invalidAsTypeName',message:`No type of this project and none of the libraries it references is named '${name}'. This is a VBE compile error: User-defined type not defined.`,span:{start:offset+prefix.length,end:offset+prefix.length+name.length}});offset+=line.length;}
 const source=lines.join(''),mod=api.parseModule(source),opts={referencedLibraries:mode==='absent'?undefined:mode==='empty'?[]:mode==='unmodelled'?[...standard,'ADODB']:standard},samples=[],batch=count===10000?1:count===100?10:100;
 for(let round=-3;round<9;round++){const start=performance.now();let results;
  for(let n=0;n<batch;n++){results=[];api.checkInvalidAsTypeNames(source,mod,undefined,opts,(rule,message,span)=>results.push({rule,message,span}));}
  const elapsed=(performance.now()-start)/batch;assert.deepEqual(results,expected);if(round>=0)samples.push(elapsed);
 }samples.sort((a,b)=>a-b);rows.push({count,mode,sourceCharacters:source.length,batchSize:batch,medianMs:samples[4],maxBatchAverageMs:samples[8]});
}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,warmups:3,rounds:9,scope:'Complete checkInvalidAsTypeNames invocation including fact queries, type resolution, library lookups and diagnostic collection. Parsing outside timer; source facts and host metadata primed in warmups. Construction and independent complete result assertions excluded. No complete-analyzer/editor latency claim.',rows},null,2));
