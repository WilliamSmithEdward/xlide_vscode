// Run: node scripts/benchmark-host-member-name-reuse.mjs [--baseline=COMMIT]
import assert from 'node:assert/strict';
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({ contents: "export {isHostMemberName,isHostMemberNameAnywhere} from './src/analyzer/host/hostModel';export {getExcelObjectModel} from './src/analyzer/host/excelObjectModel';export {hostObjectModelForToken,hostObjectModelForTokens} from './src/analyzer/host/hostRegistry';", baselineOverrides: 'src/analyzer/host/hostModel.ts' });
const models=[['excel',api.getExcelObjectModel()],...['word','access','vb6'].map(t=>[t,api.hostObjectModelForToken(t)]),['excel+word',api.hostObjectModelForTokens(['excel','word'])]],rows=[];
for(const [host,base] of models){const names=new Set(Object.values(base.types).flatMap(t=>(t.members??[]).map(m=>m.name.toLowerCase()))),positive=names.values().next().value,expected=[true,false];
 for(const mode of ['cold-index','after-shared-index','warm']){const samples=[],warm={...base};if(mode==='warm'){api.isHostMemberName(positive,warm);}
  for(let round=-3;round<9;round++){const model=mode==='warm'?warm:{...base};if(mode==='after-shared-index')api.isHostMemberNameAnywhere(positive,model);const batch=mode==='warm'?10000:1,start=performance.now();let results;
   for(let i=0;i<batch;i++)results=[api.isHostMemberName(positive,model),api.isHostMemberName('__MissingMember__',model)];
   const elapsed=(performance.now()-start)/batch;assert.deepEqual(results,expected);if(round>=0)samples.push(elapsed);
  }samples.sort((a,b)=>a-b);rows.push({host,mode,types:Object.keys(base.types).length,uniqueNames:names.size,queriesPerBatch:2,medianPairMs:samples[4],maxPairMs:samples[8]});
 }
}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,warmups:3,rounds:9,scope:'Actual host metadata loaded before timing. Fresh shallow model identity for cold/after-shared-index pairs; shared index primed outside timer only in after-shared-index. Warm pairs averaged across 10,000 batches. Fixture creation and independent result checks excluded. Model loading/editor latency not measured.',rows},null,2));
