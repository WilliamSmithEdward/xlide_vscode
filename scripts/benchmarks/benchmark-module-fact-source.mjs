// Run: node scripts/benchmark-module-fact-source.mjs [--baseline=COMMIT] [--rounds=9]
import { execFileSync } from 'node:child_process';
import { cpus } from 'node:os';
import { dirname } from 'node:path';
import { performance } from 'node:perf_hooks';
import assert from 'node:assert/strict';
import { REPO_ROOT, loadBenchmarkApi, parseArgValue } from './harness.mjs';
const root = REPO_ROOT;
const baseline = parseArgValue('--baseline');
const plugins=baseline?[{name:'baseline',setup(builder){builder.onLoad({filter:/(functionResults|typeFields)\.ts$/},args=>({contents:execFileSync('git',['show',baseline+':src/analyzer/diagnostics/'+args.path.split(/[\\/]/).pop()],{cwd:root,encoding:'utf8'}),loader:'ts',resolveDir:dirname(args.path)}));}}]:[];
const api = await loadBenchmarkApi({ contents: "export {knownFunctionResults} from './src/analyzer/diagnostics/functionResults';export {moduleTypes} from './src/analyzer/diagnostics/typeFields';export {parseModule} from './src/analyzer/parser/parseModule';", plugins, prefix: 'xlide-module-fact-source-' });
const rows=[];
for(const bytes of [1000,100000,1000000])for(const mode of ['same','copied'])for(const consumer of ['functionResults','typeFields']) {
 const samples=[];
 for(let round=-3;round<rounds;round++) {
  const source='Type Record\nValue As Long\nEnd Type\nFunction Zero() As Long\nEnd Function\n'+"' unique round "+round+'\n'+"' filler\n".repeat(Math.ceil(bytes/9));
  const caller=mode==='same'?source:('x'+source).slice(1),mod=api.parseModule(source);
  const query=s=>consumer==='functionResults'?api.knownFunctionResults(s,mod,undefined):api.moduleTypes(s,mod,undefined);
  const expected=query(source);
  if(consumer==='functionResults')assert.deepEqual([...expected],[['zero',{kind:'number',value:0,type:'long'}]]);
  else assert.deepEqual([...expected].map(([k,v])=>[k,[...v]]),[['record',[['value',{name:'Value',type:'long',typeName:'Long',isArray:false}]]]]);
  const start=performance.now();for(let i=0;i<1000;i++)assert.equal(query(caller),expected);const elapsed=performance.now()-start;
  if(round>=0)samples.push(elapsed);
 }
 samples.sort((a,b)=>a-b);rows.push({bytes,mode,consumer,calls:1000,allAnswersCorrect:true,medianMs:+samples[Math.floor(rounds/2)].toFixed(5),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(5)});
}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds,scope:'1000 warm fact-cache hits; source construction, parsing and priming excluded; independently expected full facts and identity checks',rows},null,2));
