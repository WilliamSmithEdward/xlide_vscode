import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { checkAssignmentTypes, checkSetAssignments } from './src/analyzer/diagnostics/rules/assignments'; export { forEachStatementWithHeaders } from './src/analyzer/diagnostics/walker'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/assignments.ts', prefix: 'xlide-document-names-' });
const rows=[];
for(const count of [10,100,1000,3000])for(const mode of ['let-document','set-document','let-missing','set-missing','let-distinct','set-distinct','let-declared','set-declared','let-first','set-first']){
 const set=mode.startsWith('set-'),kind=mode.slice(4),first=kind==='first';
 const surfaces=Array.from({length:count},(_,i)=>({name:'K'+i,kind:i%2===0?'class':'document',moduleName:'K'+i,members:[]}));
 surfaces[first?'unshift':'push']({name:'Sheet1',kind:'document',moduleName:'Sheet1',members:[]});
 const target=kind==='missing'?'Missing':kind==='declared'?'n':'Sheet1';
 const assignments=Array.from({length:1000},(_,i)=>(set?'Set ':'')+(kind==='distinct'?'Missing'+i:target)+(set?' = Nothing\n':' = 1\n')).join('');
 const source='Sub P()\n'+(kind==='declared'?'Dim n As '+(set?'Object':'Long')+'\n':'')+assignments+'End Sub';
 const mod=api.parseModule(source),ctx={projectClassMembers:surfaces};let previous;
 function prepare(){const symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod});if(symbols.root===previous)throw Error('Reused root');previous=symbols.root;return()=>{let hits=0;const push=()=>hits++;if(set){const visitor=api.checkSetAssignments(source,symbols,undefined,ctx,push);for(const proc of mod.members)if(proc.kind==='Procedure'){const visit=visitor(proc);if(visit)api.forEachStatementWithHeaders(source,proc.body,visit);}}else api.checkAssignmentTypes(source,mod,symbols,undefined,ctx,undefined,push);if(hits!==((kind==='document'||first)?1000:0))throw Error('Wrong hits '+mode+': '+hits);return hits;};}
 for(let i=0;i<3;i++)prepare()();const samples=[];for(let i=0;i<rounds;i++){const run=prepare(),start=performance.now();run();samples.push(performance.now()-start);}samples.sort((a,b)=>a-b);
 rows.push({name:count+'-'+mode,medianMs:+samples[Math.floor(rounds/2)].toFixed(3),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(3)});
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
