// Run: node scripts/benchmark-project-sheet-facts.mjs [--baseline=COMMIT] [--rounds=9]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({ contents: "export {ProjectIndex} from './src/analyzer/symbols/projectIndex';", baselineOverrides: 'src/analyzer/symbols/projectIndex.ts', prefix: 'xlide-project-sheet-facts-' });
const rows=[];
for(const modules of [1,20,100]){const index=new api.ProjectIndex(),body='x = 1\n'.repeat(1000);for(let i=0;i<modules;i++)index.setModule({moduleName:'M'+i,moduleKind:'standard',source:'Sub P'+i+'()\nws.Name = "N'+i+'"\n'+body+'End Sub\n'});assert.deepEqual(index.sheetChanges(),{addsSheets:false,namesAssigned:new Set(Array.from({length:modules},(_,i)=>'n'+i)),assignsComputedName:false});const samples=[];
for(let round=-3;round<rounds;round++){const name='changed'+(round+20);index.setModule({moduleName:'m0',moduleKind:'standard',source:'Sub Changed()\nws.Name = "'+name+'"\n'+body+'End Sub\n'});const start=performance.now(),facts=index.sheetChanges(),elapsed=performance.now()-start;if(round>=0)samples.push(elapsed);const expectedNames=[name,...Array.from({length:modules-1},(_,i)=>'n'+(i+1))];assert.deepEqual(facts,{addsSheets:false,namesAssigned:new Set(expectedNames),assignsComputedName:false});assert.deepEqual([...facts.namesAssigned],expectedNames);}
samples.sort((a,b)=>a-b);rows.push({modules,unchangedModules:modules-1,statementsPerModule:1000,allCompleteFactsAndNameOrderCorrect:true,medianMs:+samples[Math.floor(rounds/2)].toFixed(5),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(5)});}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds,scope:'worksheet-change query after changing one module; setModule/parse excluded; initial query warmed both versions',rows},null,2));
