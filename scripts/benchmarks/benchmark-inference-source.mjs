// Run: node scripts/benchmark-inference-source.mjs [--baseline=COMMIT] [--rounds=9]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({ contents: "export {knownLocalLiteralValuesAt,unreachableStatementsIn,functionResultFor} from './src/analyzer/diagnostics/typeInference';export {parseModule} from './src/analyzer/parser/parseModule';export {buildModuleSymbols} from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/typeInference.ts', prefix: 'xlide-inference-source-' });
const rows=[];
for(const bytes of [1000,100000,1000000])for(const mode of ['same','copied'])for(const consumer of ['localValues','unreachable','functionCall']) {
 const samples=[];
 for(let round=-3;round<rounds;round++) {
  const source='Sub Run()\nDim n As Long\nn = 3\nDebug.Print n\nGoTo Done\nDebug.Print 0\nDone:\nEnd Sub\nFunction Work() As Long\nWork = 3\nEnd Function\n'+"' unique round "+round+'\n'+"' filler\n".repeat(Math.ceil(bytes/9));
  const caller=mode==='same'?source:('x'+source).slice(1),mod=api.parseModule(source),symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod});
  const proc=mod.members.find(m=>m.kind==='Procedure'&&m.name==='Run'),fn=mod.members.find(m=>m.kind==='Procedure'&&m.name==='Work');
  const query=s=>consumer==='localValues'?api.knownLocalLiteralValuesAt(s,proc,symbols,undefined):consumer==='unreachable'?api.unreachableStatementsIn(s,proc,symbols,undefined):api.functionResultFor(s,fn,symbols,undefined,[]);
  const expected=query(source);
  if(consumer==='localValues') {const stmt=proc.body.find(n=>source.slice(n.span.start,n.span.end).trim()==='Debug.Print n');assert.ok(stmt);assert.deepEqual([...expected(stmt)],[['n',{kind:'number',value:3,origin:'literal'}]]);}
  else if(consumer==='unreachable')assert.deepEqual([...expected].map(n=>source.slice(n.span.start,n.span.end).trim()),['Debug.Print 0']);
  else assert.deepEqual(expected.map(t=>t.rawText),['3']);
  const start=performance.now();for(let i=0;i<1000;i++)assert.equal(query(caller),expected);const elapsed=performance.now()-start;
  if(round>=0)samples.push(elapsed);
 }
 samples.sort((a,b)=>a-b);rows.push({bytes,mode,consumer,calls:1000,allAnswersCorrect:true,medianMs:+samples[Math.floor(rounds/2)].toFixed(5),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(5)});
}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds,scope:'1000 warm inference cache hits; construction, parse, symbols and priming excluded; independently expected values/dead statements/call result and identity checks',rows},null,2));
