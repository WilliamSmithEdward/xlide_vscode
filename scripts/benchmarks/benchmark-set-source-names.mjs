// Run: node scripts/benchmark-set-source-names.mjs [--baseline=<commit>] [--rounds=15]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { hostObjectModelForToken } from './src/analyzer/host/hostRegistry'; export { checkSetAssignments } from './src/analyzer/diagnostics/rules/assignments'; export { forEachStatementWithHeaders } from './src/analyzer/diagnostics/walker'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/assignments.ts', prefix: 'xlide-set-source-names-' });
const rows=[];
for(const count of [10,100,1000,3000])for(const mode of ['late-local','early-local','form-local','no-set-control']) {
 const locals=Array.from({length:count},(_,i)=>'Dim k'+i+' As Long\n').join('');
 const declaration='Dim target As Long\n';
 const source='Sub P()\n'+(mode==='early-local'?declaration+locals:locals+declaration)+(mode==='no-set-control'?'target = 1\n':'Set target = Nothing\n').repeat(1000)+'End Sub';
 const mod=api.parseModule(source);let previousRoot;
 function prepare(){const symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod});if(symbols.root===previousRoot)throw Error('Reused root');previousRoot=symbols.root;
  const ctx=mode==='form-local'?{meProjectType:'Form1',projectClassMembers:[{name:'Form1',kind:'userform',moduleName:'Form1',members:[]}]}:{};
  return ()=>{let hits=0;const visitor=api.checkSetAssignments(source,symbols,undefined,ctx,()=>hits++);for(const proc of mod.members)if(proc.kind==='Procedure'){const visit=visitor(proc);if(visit)api.forEachStatementWithHeaders(source,proc.body,visit);}if(hits!==(mode==='no-set-control'?0:1000))throw Error('Wrong hits '+hits);};
 }
 for(let i=0;i<3;i++)prepare()();const samples=[];
 for(let i=0;i<rounds;i++){const run=prepare(),start=performance.now();run();samples.push(performance.now()-start);}samples.sort((a,b)=>a-b);
 rows.push({name:count+'-'+mode,medianMs:+samples[Math.floor(rounds/2)].toFixed(3),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(3)});
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
