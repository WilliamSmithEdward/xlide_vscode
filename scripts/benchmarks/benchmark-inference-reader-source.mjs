// Run: node scripts/benchmark-inference-reader-source.mjs [--baseline=COMMIT] [--rounds=9]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({ contents: "export {callEffectsFor,declaredFactsFor} from './src/analyzer/diagnostics/typeInference';export {parseModule} from './src/analyzer/parser/parseModule';export {buildModuleSymbols} from './src/analyzer/symbols/buildModuleSymbols';export {tokenizeCached} from './src/analyzer/lexer/tokenize';", baselineOverrides: 'src/analyzer/diagnostics/typeInference.ts', prefix: 'xlide-inference-reader-source-' });
const rows=[];
for(const bytes of [1000,100000,1000000])for(const mode of ['same','copied'])for(const consumer of ['effects','declarations']) {
 const samples=[];
 for(let round=-3;round<rounds;round++) {
  const source='Const Limit As Long = 3\nSub Zero(ByRef value As Long)\nvalue = 0\nEnd Sub\nSub Main()\nDim n As Long\nDim fixed(3) As Long\nZero n\nEnd Sub\n'+"' unique round "+round+'\n'+"' filler\n".repeat(Math.ceil(bytes/9));
  const caller=mode==='same'?source:('x'+source).slice(1),mod=api.parseModule(source),symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod}),proc=mod.members.find(m=>m.kind==='Procedure'&&m.name==='Main');
  const query=s=>consumer==='effects'?api.callEffectsFor(s,symbols,undefined):api.declaredFactsFor(s,symbols,proc),expected=query(source);
  if(consumer==='effects')assert.deepEqual([...expected(api.tokenizeCached('Zero n').filter(t=>t.kind!=='eof'))].map(([name,toks])=>[name,toks.map(t=>t.rawText)]),[['n',['0']]]);
  else {assert.equal(expected.type('n'),'long');assert.equal(expected.type('fixed'),'long()');assert.deepEqual(expected.bounds('fixed'),[0,3]);assert.equal(expected.constant('limit'),3);assert.equal(expected.constant('n'),undefined);}
  const start=performance.now();for(let i=0;i<1000;i++)assert.equal(query(caller),expected);const elapsed=performance.now()-start;if(round>=0)samples.push(elapsed);
 }
 samples.sort((a,b)=>a-b);rows.push({bytes,mode,consumer,calls:1000,allAnswersCorrect:true,medianMs:+samples[Math.floor(rounds/2)].toFixed(5),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(5)});
}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds,scope:'1000 warm private inference reader lookups; independent effects/declaration assertions and identity checks; construction/parse/binding/priming/callback evaluation excluded; temporary benchmark exports only',rows},null,2));
