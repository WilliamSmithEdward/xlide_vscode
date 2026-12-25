// Run: node scripts/benchmark-array-return-rejection.mjs [--baseline=<commit>] [--rounds=15]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { hostObjectModelForToken } from './src/analyzer/host/hostRegistry'; export { arrayOnlyVariantFunctions, checkAssignmentTypes } from './src/analyzer/diagnostics/rules/assignments'; export { forEachStatementWithHeaders } from './src/analyzer/diagnostics/walker'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/assignments.ts', prefix: 'xlide-array-return-rejection-' });
const rows=[];
for(const count of [100,1000,10000])for(const mode of ['early-scalar','early-self-read','late-scalar','only-arrays']) {
 const middle='Debug.Print n\n'.repeat(count);
 const first=mode==='early-scalar'?'F = 1\n':mode==='early-self-read'?'Debug.Print F\n':'F = Array(1)\n';
 const source='Function F() As Variant\nDim n As Long\n'+first+middle+(mode==='late-scalar'?'F = 1\n':'')+'End Function\nSub P()\nDim a() As Long\na = F()\nEnd Sub';
 const mod=api.parseModule(source);
 for(const surface of ['summary','rule']) {
  let previousRoot;
  function prepare(){const symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod});if(symbols.root===previousRoot)throw Error('Reused binding root');previousRoot=symbols.root;return ()=>{if(surface==='summary'){const result=api.arrayOnlyVariantFunctions(source,mod);if(result.has('f')!==(mode==='only-arrays'))throw Error('Wrong summary');}else{let hits=0;api.checkAssignmentTypes(source,mod,symbols,undefined,{},undefined,()=>hits++);if(hits!==(mode==='only-arrays'?1:0))throw Error('Wrong findings '+hits+' '+mode);}};}
  for(let i=0;i<3;i++)prepare()();const samples=[];
  for(let i=0;i<rounds;i++){const run=prepare(),start=performance.now();run();samples.push(performance.now()-start);}samples.sort((a,b)=>a-b);
  rows.push({name:count+'-'+mode+'-'+surface,medianMs:+samples[Math.floor(rounds/2)].toFixed(3),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(3)});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
