import { execFileSync } from 'node:child_process';
import { cpus } from 'node:os';
import { dirname, relative } from 'node:path';
import { performance } from 'node:perf_hooks';
import { REPO_ROOT, loadBenchmarkApi, parseArgValue, parseRounds } from './harness.mjs';
const root = REPO_ROOT;
const baseline = parseArgValue('--baseline');
const rounds = parseRounds(15);
const plugins=baseline?[{name:'baseline',setup(b){b.onLoad({filter:/rules[\\/]assignments\.ts$|diagnostics[\\/]typeInference\.ts$/},args=>({contents:execFileSync('git',['show',baseline+':'+relative(root,args.path).replaceAll('\\','/')],{encoding:'utf8'}),loader:'ts',resolveDir:dirname(args.path)}));}}]:[];
const api = await loadBenchmarkApi({ contents: "export { checkSetAssignments } from './src/analyzer/diagnostics/rules/assignments'; export { tokenizeCached } from './src/analyzer/lexer/tokenize'; export { forEachStatementWithHeaders } from './src/analyzer/diagnostics/walker'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", plugins, prefix: 'xlide-interface-sharing-' });
const rows=[];
for(const count of [10,100,1000,3000])for(const mode of ['same','different','shared-first','shared-last','distinct','direct-cast','object','nothing']){
 const surfaces=Array.from({length:count},(_,i)=>({name:'K'+i,kind:'class',moduleName:'K'+i,members:[],exhaustive:true}));surfaces.push({name:'Box',kind:'class',moduleName:'Box',members:[],exhaustive:true});
 if(mode.startsWith('shared-')) surfaces[mode==='shared-first'?'unshift':'push']({name:'Shared',kind:'class',moduleName:'Shared',members:[],exhaustive:true,implements:['Box','K0']});
 if(mode==='direct-cast') surfaces[surfaces.length-1].implements=['K0'];
 const type=mode==='object'?'Object':'Box';
 const declarations=mode==='distinct'?Array.from({length:1000},(_,i)=>'Dim c'+i+' As K'+(i%count)+'\n').join(''):'Dim c As '+type+'\n';
 const rhs=mode==='same'?'New Box':mode==='nothing'?'Nothing':mode==='distinct'?'New Box':'New K0';
 const writes=Array.from({length:1000},(_,i)=>'Set '+(mode==='distinct'?'c'+i:'c')+' = '+rhs+'\n').join('');
 const source='Sub P()\n'+declarations+writes+'End Sub';const mod=api.parseModule(source),tokens=api.tokenizeCached(source).filter(t=>t.kind!=='comment');let previous;
 function prepare(){const symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod});if(symbols.root===previous)throw Error('Reused root');previous=symbols.root;const ctx={projectClassMembers:surfaces,parsedModule:mod,sourceTokens:tokens,withScanCache:new Map(),receiverTypeCache:new Map(),receiverChainCache:new Map(),memberSurfaceCache:new Map(),allowSetAssignmentRefinement:false};return()=>{let hits=0;const visitor=api.checkSetAssignments(source,symbols,undefined,ctx,()=>hits++);for(const proc of mod.members)if(proc.kind==='Procedure'){const visit=visitor(proc);if(visit)api.forEachStatementWithHeaders(source,proc.body,visit);}if(hits!==((mode==='different'||mode==='distinct')?1000:0))throw Error('Wrong hits '+mode+': '+hits);return hits;};}
 for(let i=0;i<3;i++)prepare()();const samples=[];for(let i=0;i<rounds;i++){const run=prepare(),start=performance.now();run();samples.push(performance.now()-start);}samples.sort((a,b)=>a-b);
 rows.push({name:count+'-'+mode,medianMs:+samples[Math.floor(rounds/2)].toFixed(3),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(3)});
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
