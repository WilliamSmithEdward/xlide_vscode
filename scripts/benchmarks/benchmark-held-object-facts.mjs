// Run: node scripts/benchmark-held-object-facts.mjs [--baseline=COMMIT] [--rounds=9]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue, parseRounds } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const rounds = parseRounds(9);
const api = await loadBenchmarkApi({ contents: "export {heldObjectsAt} from './src/analyzer/diagnostics/heldObjects';export {parseModule} from './src/analyzer/parser/parseModule';export {buildModuleSymbols} from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/heldObjects.ts', prefix: 'xlide-held-facts-' });
const rows=[];
for(const count of [100,1000,10000]){
 const source='Sub Work()\nDim c As New Collection\nc.Add 1\n'+'x = c.Count\n'.repeat(count)+'End Sub\n';
 const module=api.parseModule(source),proc=module.members.find(member=>member.kind==='Procedure');assert(proc);assert.equal(proc.body.length,count+2);
 const samples=[];
 for(let round=-3;round<rounds;round++){
  // A fresh symbol identity makes every round a cold facts-cache query; lexer,
  // parsing and symbol construction are outside the measured component.
  const symbols={...api.buildModuleSymbols('M','standard',source,{parsedModule:module})};
  const start=performance.now();const facts=Array.from({length:3},()=>api.heldObjectsAt(source,proc,symbols,undefined));const elapsed=performance.now()-start;
  if(round>=0)samples.push(elapsed);
  for(const at of facts)for(let i=0;i<proc.body.length;i++){
   assert.deepEqual([...at(proc.body[i]).classes],i===0?[]:[['c','Collection']]);
   assert.deepEqual([...at(proc.body[i]).items],i===0?[]:[['c',i===1?[]:['(value)']]]);
  }
 }
 samples.sort((a,b)=>a-b);rows.push({statements:count,consumers:3,allStatementFactsCorrect:true,medianMs:+samples[Math.floor(rounds/2)].toFixed(5),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(5)});
}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds,scope:'three default fact consumers, fresh symbol snapshot; all statement facts checked outside timing',rows},null,2));
