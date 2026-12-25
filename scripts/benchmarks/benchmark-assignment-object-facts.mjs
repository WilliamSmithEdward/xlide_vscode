// Run: node scripts/benchmark-assignment-object-facts.mjs [--baseline=<commit>] [--rounds=15]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { hostObjectModelForToken } from './src/analyzer/host/hostRegistry'; export { checkAssignmentTypes } from './src/analyzer/diagnostics/rules/assignments'; export { forEachStatementWithHeaders } from './src/analyzer/diagnostics/walker'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/assignments.ts', prefix: 'xlide-assignment-object-facts-' });
const rows=[];
for(const count of [10,100,1000,3000])for(const mode of ['required','readonly','writable','missing','element-required','scalar-control']) {
 const classes=Array.from({length:count},(_,i)=>({name:'K'+i,kind:'class',moduleName:'K'+i,exhaustive:true,members:[]}));
 if(mode!=='missing')classes.push({name:'Target',kind:'class',moduleName:'Target',exhaustive:true,members:[{name:'Item',kind:'property',moduleName:'Target',defaultMember:true,returns:'Long',signature:mode==='required'||mode==='element-required'?'Item(i As Long)':'Item()',writable:mode==='writable',letAccessor:mode==='writable'}]});
 const declaration=mode==='scalar-control'?'Dim n As Long':mode==='element-required'?'Dim c(0) As Target':'Dim c As Target';
 const line=mode==='scalar-control'?'n = 1\n':mode==='element-required'?'c(0) = 5\n':'c = 5\n';
 const source='Sub P()\n'+declaration+'\n'+line.repeat(1000)+'End Sub';
 const mod=api.parseModule(source);let previousRoot;
 function prepare(){const symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod});if(symbols.root===previousRoot)throw Error('Reused binding root');previousRoot=symbols.root;return ()=>{let hits=0;api.checkAssignmentTypes(source,mod,symbols,undefined,{projectClassMembers:classes},undefined,()=>hits++);const expected=['required','readonly','element-required'].includes(mode)?1000:0;if(hits!==expected)throw Error('Wrong findings '+mode+' '+hits);};}
 for(let i=0;i<3;i++)prepare()();const samples=[];
 for(let i=0;i<rounds;i++){const run=prepare(),start=performance.now();run();samples.push(performance.now()-start);}samples.sort((a,b)=>a-b);
 rows.push({name:count+'-'+mode,medianMs:+samples[Math.floor(rounds/2)].toFixed(3),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(3)});
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
