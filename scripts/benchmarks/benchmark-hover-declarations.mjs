// Run: node scripts/benchmark-hover-declarations.mjs [--baseline=COMMIT] [--rounds=9]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({ contents: "export {resolveHover} from './src/analyzer/hover/resolveHover';export {editorModuleSymbols} from './src/analyzer/symbols/editorModuleSymbols';", baselineOverrides: 'src/analyzer/hover/resolveHover.ts', prefix: 'xlide-hover-declarations-' });
const rows=[];
for(const count of [1,100,1000])for(const kind of ['procedures','locals']) {
 const samples=[];
 for(let round=-3;round<rounds;round++) {
  const prefix=kind==='procedures'?Array.from({length:count},(_,i)=>'Sub P'+i+'()\nEnd Sub\n').join(''):'',locals=kind==='locals'?Array.from({length:count},(_,i)=>'Dim Local'+i+' As Long\n').join(''):'';
  const source=prefix+'Sub Target()\n'+locals+'Dim HoverValue As Long\nDebug.Print hovervalue\nEnd Sub\n'+"' round "+round,start=source.lastIndexOf('hovervalue'),offset=start+2,expected={signature:'HoverValue As Long',details:['Local in Target'],span:{start,end:start+10}};
  assert.deepEqual(api.resolveHover(source,offset),expected);
  const startTime=performance.now(),results=Array.from({length:100},()=>api.resolveHover(source,offset));const elapsed=performance.now()-startTime;
  if(round>=0)samples.push(elapsed);for(const result of results)assert.deepEqual(result,expected);
 }
 samples.sort((a,b)=>a-b);rows.push({count,kind,requests:100,completeResultsCorrect:true,medianMs:+samples[Math.floor(rounds/2)].toFixed(5),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(5)});
}
for(const count of [1,100,1000]) {
 const samples=[];
 for(let round=-3;round<rounds;round++) {
  const source='Sub Target()\nDim HoverValue As Long\nDebug.Print hovervalue\nEnd Sub\n'+Array.from({length:count},(_,i)=>'Sub P'+i+'()\nEnd Sub\n').join('')+"' cold round "+round;
  const start=source.indexOf('hovervalue'),offset=start+2,expected={signature:'HoverValue As Long',details:['Local in Target'],span:{start,end:start+10}};
  api.editorModuleSymbols('Module','standard',source);
  const startTime=performance.now(),result=api.resolveHover(source,offset),elapsed=performance.now()-startTime;
  if(round>=0)samples.push(elapsed);assert.deepEqual(result,expected);
 }
 samples.sort((a,b)=>a-b);rows.push({count,kind:'firstScopeColdIndex',requests:1,completeResultsCorrect:true,medianMs:+samples[Math.floor(rounds/2)].toFixed(5),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(5)});
}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds,scope:'Warm rows: 100 complete hovers with parse/symbol/index warmed. Cold-index rows: one first-scope hover after symbols warmed, index build included. Construction excluded.',rows},null,2));
