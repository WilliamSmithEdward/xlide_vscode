import { execFileSync } from 'node:child_process';
import { dirname, relative } from 'node:path';
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { createHash } from 'node:crypto';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const paths=new Set(['src/analyzer/diagnostics/conditionValue.ts','src/analyzer/flow/procedureLabels.ts']);
const plugins=baseline?[{name:'baseline',setup(b){b.onLoad({filter:/\.ts$/},p=>{const name=relative(process.cwd(),p.path).replaceAll('\\','/');if(paths.has(name))return {contents:execFileSync('git',['show',baseline+':'+name],{encoding:'utf8'}),loader:'ts',resolveDir:dirname(p.path)}});}}]:[];
const api = await loadBenchmarkApi({ contents: "export {numberValue} from './src/analyzer/diagnostics/conditionValue';export {statementLabelReferences,resolveProcedureLabelCompletions} from './src/analyzer/flow/procedureLabels';export {tokenize} from './src/analyzer/lexer/tokenize';export {analyzeModule} from './src/analyzer/diagnostics/analyzeModule';", plugins });
const rows=[],workCounts=[],facts={value:()=>undefined};
for(const n of [1,100,1000]){
 const chunked=(value,separator)=>Array.from({length:Math.ceil(n/100)},(_,i)=>Array.from({length:Math.min(100,n-i*100)},(_,j)=>value(i*100+j)).join(separator)).join(separator+' _\n');
 const expression=chunked(()=> 'Abs(1)',' + '),tokens=api.tokenize(expression),statement='On index GoTo '+chunked(i=>'L'+(i+1),', ');let from=statement.indexOf('GoTo')+4;const refs=Array.from({length:n},(_,i)=>{const text='L'+(i+1),start=statement.indexOf(text,from);from=start+text.length;return {key:'name:'+text.toLowerCase(),text,span:{start,end:from},kind:'name',statementKind:'on-goto'}});
 const prefix='Sub Go()\nOn '+chunked(()=> '1',' + ')+' GoTo ',source=prefix+'\nDone:\nEnd Sub\n';
 for(const [fixture,run,want,target] of [['numeric-builtins',()=>api.numberValue(tokens,facts),n,'ConditionParser'],['label-references',()=>api.statementLabelReferences(statement,{start:0,end:statement.length}),refs,'labelReferenceGroup'],['completion-prefix',()=>api.resolveProcedureLabelCompletions(source,prefix.length),[{label:'Done',kind:'name',detail:'Procedure label'}],'isLabelTargetPrefix']]){
  const original=Array.prototype.filter;let redundantElements=0;try{Array.prototype.filter=function(callback,thisArg){const stack=new Error().stack??'';if(/\.kind\s*!==\s*['"]comment/.test(String(callback))&&!/\bstatementTokens(?:Cached)?\b/.test(stack)&&stack.includes(target))redundantElements+=this.length;return original.call(this,callback,thisArg)};assert.deepEqual(run(),want)}finally{Array.prototype.filter=original}workCounts.push({fixture,n,redundantElements});if(!baseline)assert.equal(redundantElements,0);
  const samples=[];for(let round=-3;round<9;round++){const start=performance.now(),actual=run(),elapsed=performance.now()-start;assert.deepEqual(actual,want);if(round>=0)samples.push(elapsed)}samples.sort((a,b)=>a-b);rows.push({fixture,n,scope:'public-query',medianMs:+samples[4].toFixed(5)});
 }
 const module=['Option Explicit','Sub Go()','If '+expression+' = '+n+' Then','Debug.Print 1','End If','End Sub',''].join('\n'),full=()=>{const errors=[],diagnostics=api.analyzeModule(module,{onInternalError:e=>errors.push(String(e))});return {diagnostics,errors}};const expected=full();assert.deepEqual(expected,{diagnostics:[],errors:[]});const digest=createHash('sha256').update(JSON.stringify(expected)).digest('hex');const samples=[];for(let round=-3;round<9;round++){const start=performance.now(),actual=full(),elapsed=performance.now()-start;assert.deepEqual(actual,expected);if(round>=0)samples.push(elapsed)}samples.sort((a,b)=>a-b);rows.push({fixture:'condition-module',n,scope:'complete-module-diagnostics',medianMs:+samples[4].toFixed(5),fullOutputDigest:digest});
}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,warmups:3,rounds:9,workCounts,rows,scope:'Public numberValue, label references and label completion prefix; complete condition modules. Bounded lines and continuations. Counters only outside timing; original filter restored. Exact public outputs and empty full diagnostics/internal errors asserted outside clock. No heap/editor/cold-start or universal speedup claim.'},null,2));
