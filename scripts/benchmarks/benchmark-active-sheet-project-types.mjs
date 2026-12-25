import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { checkSetAssignments } from './src/analyzer/diagnostics/rules/assignments'; export { tokenizeCached } from './src/analyzer/lexer/tokenize'; export { forEachStatementWithHeaders } from './src/analyzer/diagnostics/walker'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/assignments.ts', prefix: 'xlide-activesheet-' });
const rows=[];
for(const count of [10,100,1000,3000])for(const mode of ['object','worksheet','class','collection','shadow','other-value']){
 const surfaces=Array.from({length:count},(_,i)=>({name:'K'+i,kind:'class',moduleName:'K'+i,members:[],exhaustive:true}));surfaces.push({name:'Box',kind:'class',moduleName:'Box',members:[],exhaustive:true});
 const type=mode==='worksheet'?'Worksheet':mode==='class'?'Box':mode==='collection'?'Collection':'Object';
 const source='Sub P()\nDim c As '+type+'\n'+(mode==='shadow'?'Dim ActiveSheet As Object\n':'')+('Set c = '+(mode==='other-value'?'Nothing':'ActiveSheet')+'\n').repeat(1000)+'End Sub';const mod=api.parseModule(source),tokens=api.tokenizeCached(source).filter(t=>t.kind!=='comment');let previous;
 function prepare(){const symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod});if(symbols.root===previous)throw Error('Reused root');previous=symbols.root;const ctx={projectClassMembers:surfaces,parsedModule:mod,sourceTokens:tokens,withScanCache:new Map(),receiverTypeCache:new Map(),receiverChainCache:new Map(),memberSurfaceCache:new Map(),allowSetAssignmentRefinement:false};return()=>{let hits=0;const visitor=api.checkSetAssignments(source,symbols,undefined,ctx,()=>hits++);for(const proc of mod.members)if(proc.kind==='Procedure'){const visit=visitor(proc);if(visit)api.forEachStatementWithHeaders(source,proc.body,visit);}if(hits!==((mode==='class'||mode==='collection')?1000:0))throw Error('Wrong hits '+mode+': '+hits);return hits;};}
 for(let i=0;i<3;i++)prepare()();const samples=[];for(let i=0;i<rounds;i++){const run=prepare(),start=performance.now();run();samples.push(performance.now()-start);}samples.sort((a,b)=>a-b);
 rows.push({name:count+'-'+mode,medianMs:+samples[Math.floor(rounds/2)].toFixed(3),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(3)});
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
