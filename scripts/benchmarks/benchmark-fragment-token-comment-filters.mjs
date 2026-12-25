import { execFileSync } from 'node:child_process';
import { dirname, relative } from 'node:path';
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { createHash } from 'node:crypto';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const paths=new Set(['src/analyzer/diagnostics/typeInference.ts',...['arrays','collectionState','lateBoundMembers','omittedArguments','overflow','shared','typeFieldArrays'].map(s=>'src/analyzer/diagnostics/rules/'+s+'.ts')]);
const plugins=baseline?[{name:'baseline',setup(b){b.onLoad({filter:/\.ts$/},p=>{const name=relative(process.cwd(),p.path).replaceAll('\\','/');if(paths.has(name))return {contents:execFileSync('git',['show',baseline+':'+name],{encoding:'utf8'}),loader:'ts',resolveDir:dirname(p.path)}});}}]:[];
const api = await loadBenchmarkApi({ contents: "export {sourceExpressionSyntaxProblem} from './src/analyzer/diagnostics/rules/shared';export {constantStringValue} from './src/analyzer/diagnostics/typeInference';export {buildModuleSymbols} from './src/analyzer/symbols/buildModuleSymbols';export {analyzeModule} from './src/analyzer/diagnostics/analyzeModule';", plugins });
const rows=[],workCounts=[];
for(const n of [1,100,1000]){
 const chunked=(text,separator)=>Array.from({length:Math.ceil(n/100)},(_,i)=>Array(Math.min(100,n-i*100)).fill(text).join(separator)).join(separator+' _\n');
 const expression=chunked('"x"',' & '),symbol=api.buildModuleSymbols('M','standard','Const k As String = '+expression).root.children.find(s=>s.kind==='constant'),body='Array('+chunked('1',', ')+')';
 for(const [fixture,run,want,target] of [['source-expression',()=>api.sourceExpressionSyntaxProblem(body),undefined,'sourceExpressionSyntaxProblem'],['constant-string',()=>api.constantStringValue(symbol),n===1?'x':undefined,'constantStringValue']]){
  const original=Array.prototype.filter;let redundantElements=0;try{Array.prototype.filter=function(callback,thisArg){const stack=new Error().stack??'';if(/\.kind\s*!==\s*['"]comment/.test(String(callback))&&!/\bstatementTokens(?:Cached)?\b/.test(stack)&&stack.includes(target))redundantElements+=this.length;return original.call(this,callback,thisArg)};assert.equal(run(),want)}finally{Array.prototype.filter=original}workCounts.push({fixture,n,redundantElements});if(!baseline)assert.equal(redundantElements,0);
  const samples=[];for(let round=-3;round<9;round++){const start=performance.now(),actual=run(),elapsed=performance.now()-start;assert.equal(actual,want);if(round>=0)samples.push(elapsed)}samples.sort((a,b)=>a-b);rows.push({fixture,n,scope:'public-query',medianMs:+samples[4].toFixed(5)});
 }
 const fullExpression=expression;
 const source=['Option Explicit','Const k As String = '+fullExpression,'Sub Go()','Debug.Print k','End Sub',''].join('\n'),full=()=>{const errors=[],diagnostics=api.analyzeModule(source,{onInternalError:e=>errors.push(String(e))});return {diagnostics,errors}};const expected=full();assert.deepEqual(expected,{diagnostics:[],errors:[]});const digest=createHash('sha256').update(JSON.stringify(expected)).digest('hex');const samples=[];for(let round=-3;round<9;round++){const start=performance.now(),actual=full(),elapsed=performance.now()-start;assert.deepEqual(actual,expected);if(round>=0)samples.push(elapsed)}samples.sort((a,b)=>a-b);rows.push({fixture:'constant-module',n,scope:'complete-module-diagnostics',medianMs:+samples[4].toFixed(5),fullOutputDigest:digest});
}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,warmups:3,rounds:9,workCounts,rows,scope:'Public Array source syntax and constant-string queries; full constant modules with at most 100 literals per physical line. Filter counters only outside timing; normal Array.filter restored before timing. Independent query results and empty complete diagnostics asserted outside clock. No heap/editor/cold-start or universal speedup claim.'},null,2));
