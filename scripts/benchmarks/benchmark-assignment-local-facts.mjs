// Run: node scripts/benchmark-assignment-local-facts.mjs [--baseline=<commit>] [--rounds=15]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { hostObjectModelForToken } from './src/analyzer/host/hostRegistry'; export { checkAssignmentTypes } from './src/analyzer/diagnostics/rules/assignments'; export { forEachStatementWithHeaders } from './src/analyzer/diagnostics/walker'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/assignments.ts', prefix: 'xlide-assignment-local-facts-' });
const rows=[];
for(const count of [10,100,1000,3000])for(const mode of ['variant-null','variant-empty','fixed-string','known-string','literal-control']) {
 const locals=Array.from({length:count},(_,i)=>'Dim k'+i+' As Long\n').join('');
 const declaration=mode==='fixed-string'?'Dim v As String * 3\n':mode==='known-string'?'Dim v As String\n':'Dim v As Variant\n';
 const initial=mode==='variant-null'?'v = Null\n':mode==='known-string'?'v = "bad"\n':'';
 const source='Sub P()\n'+locals+declaration+'Dim n As Long\n'+initial+(mode==='literal-control'?'n = 1\n':'n = v\n').repeat(1000)+'End Sub';const mod=api.parseModule(source);let previousRoot;
 function prepare(){const symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod});if(symbols.root===previousRoot)throw Error('Reused root');previousRoot=symbols.root;return ()=>{let hits=0;api.checkAssignmentTypes(source,mod,symbols,undefined,{},undefined,()=>hits++);if(hits!==(mode==='variant-null'||mode==='known-string'?1000:0))throw Error('Wrong '+mode+' hits '+hits);};}
 for(let i=0;i<3;i++)prepare()();const samples=[];for(let i=0;i<rounds;i++){const run=prepare(),start=performance.now();run();samples.push(performance.now()-start);}samples.sort((a,b)=>a-b);
 rows.push({name:count+'-'+mode,medianMs:+samples[Math.floor(rounds/2)].toFixed(3),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(3)});
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
