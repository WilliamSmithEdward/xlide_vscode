// Run: node scripts/benchmark-event-open-procedures.mjs [--baseline=COMMIT]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({ contents: "export {resolveEventHandlerCompletions} from './src/analyzer/completion/eventHandlers';export {parseModule} from './src/analyzer/parser/parseModule';", baselineOverrides: 'src/analyzer/completion/eventHandlers.ts' });
const ctx={moduleKind:'document',documentType:'workbook'},stub={name:'Workbook_Open',signature:'Workbook_Open()',detail:'Workbook event handler',documentation:'Occurs when the workbook is opened.',insertText:'Private Sub Workbook_Open()\n    $0\nEnd Sub'},rows=[];
for(const count of [1,100,1000])for(const shape of ['many-open','one-open','closed','inside-first-open']){
 const source=shape==='inside-first-open'?'Sub First()\nWorkbook_Open\n'+Array.from({length:count},(_,i)=>'Sub P'+i+'()\n').join(''):Array.from({length:count},(_,i)=>'Sub P'+i+'()\n'+(shape==='closed'||shape==='one-open'&&i>0?'End Sub\n':'')).join('')+'Sub Closed()\nEnd Sub\nWorkbook_Open';
 const offset=shape==='inside-first-open'?source.indexOf('Workbook_Open')+13:source.length,expected=shape==='inside-first-open'?[]:[stub],samples=[];
 api.parseModule(source);
 for(let round=-3;round<9;round++){const start=performance.now(),results=Array.from({length:20},()=>api.resolveEventHandlerCompletions(source,offset,ctx)),elapsed=(performance.now()-start)/20;for(const result of results)assert.deepEqual(result,expected);if(round>=0)samples.push(elapsed);}
 samples.sort((a,b)=>a-b);rows.push({count,shape,medianMs:samples[4],p95Ms:samples[8],completeExpectedOutput:true});
}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds:9,warmups:3,requestsPerSample:20,scope:'Actual event completion query, parser primed; boundary detection, name/definition filtering and stub construction timed; malformed and closed/one-open controls; no editor latency claim',rows},null,2));
