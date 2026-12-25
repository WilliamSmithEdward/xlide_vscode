// Run in the target checkout: node scripts/benchmark-argument-literal-facts.mjs [--rounds=15]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { checkArgumentTypes } from './src/analyzer/diagnostics/rules/argumentTypes'; export { forEachStatementWithHeaders } from './src/analyzer/diagnostics/walker'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/argumentTypes.ts', prefix: 'xlide-argument-literal-facts-' });
const rows=[];
function measure(name,prepare){
 for(let i=0;i<3;i++)prepare()();
 const samples=[];
 for(let i=0;i<rounds;i++){const run=prepare(),start=performance.now();run();samples.push(performance.now()-start);}
 samples.sort((a,b)=>a-b);rows.push({name,medianMs:+samples[Math.floor(samples.length/2)].toFixed(3),p95Ms:+samples[Math.ceil(samples.length*.95)-1].toFixed(3)});
}
for(const count of [100,1000,3000]) {
 for(const mode of ['no-calls','named-argument','literal-argument']) {
  const source='Sub TakeLong(ByVal n As Long)\nEnd Sub\nSub P()\n'+Array.from({length:25},(_,i)=>'Dim v'+i+' As Long').join('\n')+'\nDim value As Variant\nvalue = 300\n'+Array.from({length:count},(_,i)=>'v'+(i%25)+' = '+(i%10)).join('\n')+'\n'+(mode==='named-argument'?'TakeLong value\n':mode==='literal-argument'?'TakeLong "bad"\n':'')+'End Sub';
  const mod=api.parseModule(source);let previousRoot;
  measure(count+'-'+mode,()=>{const symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod});if(symbols.root===previousRoot)throw Error('Reused binding context');previousRoot=symbols.root;return ()=>{let hits=0;const factory=api.checkArgumentTypes(source,symbols,undefined,undefined,{},()=>hits++);for(const proc of mod.members){if(proc.kind==='Procedure'){const visit=factory(proc);if(visit)api.forEachStatementWithHeaders(source,proc.body,visit);}}if(hits!==(mode==='literal-argument'?1:0))throw Error('Wrong findings: '+hits);};});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
