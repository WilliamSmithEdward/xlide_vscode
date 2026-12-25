// Run: node scripts/benchmark-assignment-option-base.mjs [--baseline=<commit>] [--rounds=15]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { hostObjectModelForToken } from './src/analyzer/host/hostRegistry'; export { createConditionalActivityTracker } from './src/analyzer/conditional/conditionalCompilation'; export { checkAssignmentTypes } from './src/analyzer/diagnostics/rules/assignments'; export { forEachStatementWithHeaders } from './src/analyzer/diagnostics/walker'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/assignments.ts', prefix: 'xlide-assignment-option-base-' });
const rows=[];
for(const count of [10,100,1000,3000])for(const mode of ['default','conditional','explicit','literal-control']){
 const options=mode==='conditional'?'#If VBA7 Then\nOption Base 1\n#Else\nOption Base 0\n#End If\n':mode==='explicit'?'Option Base 1\n':'';
 const constants=Array.from({length:count},(_,i)=>'Const K'+i+' = 1\n').join('');
 const source=options+constants+'Sub P()\nDim v As Variant\nDim n As Long\nv = Array("bad", "1")\n'+(mode==='literal-control'?'n = 1\n':'n = v('+((mode==='conditional'||mode==='explicit')?1:0)+')\n').repeat(1000)+'End Sub';
 const mod=api.parseModule(source),environment=mode==='conditional'?{compilerConstants:{VBA7:true}}:undefined;let previousRoot;
 function prepare(){const symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod,conditionalCompilation:environment});if(symbols.root===previousRoot)throw Error('Reused root');previousRoot=symbols.root;const activity=environment?api.createConditionalActivityTracker(mod,environment):undefined;return()=>{let hits=0;api.checkAssignmentTypes(source,mod,symbols,undefined,{},activity,()=>hits++);if(hits!==(mode==='literal-control'?0:1000))throw Error('Wrong '+mode+' hits '+hits);};}
 for(let i=0;i<3;i++)prepare()();const samples=[];for(let i=0;i<rounds;i++){const run=prepare(),start=performance.now();run();samples.push(performance.now()-start);}samples.sort((a,b)=>a-b);
 rows.push({name:count+'-'+mode,medianMs:+samples[Math.floor(rounds/2)].toFixed(3),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(3)});
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
