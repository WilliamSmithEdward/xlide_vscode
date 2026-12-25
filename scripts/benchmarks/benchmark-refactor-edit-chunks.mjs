import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({ contents: "export {extractMethod} from './src/analyzer/refactor/extractMethod'; export {parseModule} from './src/analyzer/parser/parseModule'; export {applyVbaTextEdits} from './src/analyzer/refactor/refactorTypes';", baselineOverrides: 'src/analyzer/refactor/refactorTypes.ts', prefix: 'xlide-edit-chunks-' });
const rows=[];
for(const count of [1,1000,10000]){
 const source='x'.repeat(count*64),edits=Array.from({length:count},(_,i)=>({span:{start:i*64,end:i*64+1},newText:'Y'})),expected=('Y'+'x'.repeat(63)).repeat(count),samples=[];
 for(let round=-3;round<9;round++){const begin=performance.now();const actual=api.applyVbaTextEdits(source,edits),elapsed=performance.now()-begin;assert.equal(actual,expected);if(round>=0)samples.push(elapsed);}
 samples.sort((a,b)=>a-b);rows.push({kind:'applyEdits',count,sourceChars:source.length,medianMs:+samples[4].toFixed(5),maxMs:+samples[8].toFixed(5),completeOutputChecked:true});
}
for(const count of [1,100,1000]){
 const samples=[];
 for(let round=-3;round<9;round++){
  const prefix='Option Explicit\nSub Go()\n',selection=Array.from({length:count},(_,i)=>'Dim local'+i+' As Long, unused'+i+' As Long\nlocal'+i+' = '+i).join('\n');
  const source=prefix+selection+'\nDebug.Print "after"\nEnd Sub\n',input={source,span:{start:prefix.length,end:prefix.length+selection.length},name:'Work'};
  api.parseModule(source);
  const begin=performance.now();const result=api.extractMethod(input),elapsed=performance.now()-begin;assert.equal(result.ok,true);assert.equal(result.title,"Extract 'Work'");
  const expected=prefix+Array.from({length:count},(_,i)=>'Dim unused'+i+' As Long').join('\n')+'\nWork\nDebug.Print "after"\nEnd Sub\n\nPrivate Sub Work()\n'+Array.from({length:count},(_,i)=>'Dim local'+i+' As Long\nlocal'+i+' = '+i).join('\n')+'\nEnd Sub\n\n';
  assert.equal(api.applyVbaTextEdits(source,result.edits),expected);
  if(round>=0)samples.push(elapsed);
 }
 samples.sort((a,b)=>a-b);rows.push({kind:'extractMethod',count,medianMs:+samples[4].toFixed(5),maxMs:+samples[8].toFixed(5),completeOutputChecked:true});
}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds:9,warmups:3,scope:'Direct complete edit application and complete warmed Extract Method with grouped local declarations. All outputs independently checked after timing. Source/AST construction outside refactor clock. No cold-parser, heap-byte or editor-latency claim.',rows},null,2));
