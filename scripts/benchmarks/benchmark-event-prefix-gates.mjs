// Run: node scripts/benchmark-event-prefix-gates.mjs [--baseline=COMMIT]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({ contents: "export {resolveEventHandlerCompletions} from './src/analyzer/completion/eventHandlers';export {parseModule} from './src/analyzer/parser/parseModule';", baselineOverrides: 'src/analyzer/completion/eventHandlers.ts' });
const rows=[],workbookStub={name:'Workbook_Open',signature:'Workbook_Open()',detail:'Workbook event handler',documentation:'Occurs when the workbook is opened.',insertText:'Private Sub Workbook_Open()\n    $0\nEnd Sub'};
for(const count of [1,1000])for(const prefix of ['UnrelatedPrefix','Workbook_Open'])for(const scope of ['cold','warm']){
 const samples=[],body=Array.from({length:count},(_,i)=>'Sub P'+i+'()\nDim item As Collection\nSet item = New Collection\nEnd Sub\n').join(''),ctx={moduleKind:'document',documentType:'workbook'};
 for(let round=-3;round<9;round++){
  const source="' snapshot "+round+'\n'+body+prefix;if(scope==='warm')api.parseModule(source);
  const start=performance.now(),result=api.resolveEventHandlerCompletions(source,source.length,ctx),elapsed=performance.now()-start;assert.deepEqual(result,prefix==='UnrelatedPrefix'?[]:[workbookStub]);if(round>=0)samples.push(elapsed);
 }
 samples.sort((a,b)=>a-b);rows.push({kind:'static-document',count,prefix,scope,medianMs:samples[4],p95Ms:samples[8]});
}
const model={source:'Synthetic event timing fixture',types:{'VB.Form':{displayName:'Form',members:[{name:'Load',kind:'event',signature:'Load()',doc:{summary:'Form loads.'}}]},'Access.Form':{displayName:'Form',members:[{name:'Load',kind:'event',signature:'Load()',doc:{summary:'Form loads.'}}]},'VB.Button':{displayName:'Button',members:[{name:'Click',kind:'event',signature:'Click()',doc:{summary:'Control clicks.'}}]}},aliases:{},globals:{}};
for(const count of [1,1000])for(const host of ['vb6','access'])for(const shape of ['unmatched','last-control','form','blank']){
 const prefix=shape==='blank'?'':shape==='unmatched'?'UnrelatedPrefix':shape==='form'?'Form_L':'Button'+(count-1)+'_C',name=shape==='form'?'Form_Load':'Button'+(count-1)+'_Click',ctx={moduleKind:'userform',host,meType:host==='vb6'?'VB.Form':'Access.Form',model,implicitMembers:Array.from({length:count},(_,i)=>({name:'Button'+i,type:'VB.Button'}))},samples=[],expected=shape==='unmatched'?[]:[{name,signature:name+'()',detail:(shape==='form'?'Form':'Button')+' event handler',documentation:shape==='form'?'Form loads.':'Control clicks.',insertText:'Private Sub '+name+'()\n    $0\nEnd Sub'}];
 api.parseModule(prefix);
 for(let round=-3;round<9;round++){const start=performance.now(),results=Array.from({length:20},()=>api.resolveEventHandlerCompletions(prefix,prefix.length,ctx)),elapsed=(performance.now()-start)/20;for(const result of results)assert.deepEqual(result,shape==='blank'?[{name:'Form_Load',signature:'Form_Load()',detail:'Form event handler',documentation:'Form loads.',insertText:'Private Sub Form_Load()\n    $0\nEnd Sub'},...ctx.implicitMembers.map(control=>({name:control.name+'_Click',signature:control.name+'_Click()',detail:'Button event handler',documentation:'Control clicks.',insertText:'Private Sub '+control.name+'_Click()\n    $0\nEnd Sub'}))]:expected);if(round>=0)samples.push(elapsed);}
 samples.sort((a,b)=>a-b);rows.push({kind:'dynamic-form',host,count,shape,scope:'warm',medianMs:samples[4],p95Ms:samples[8]});
}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds:9,warmups:3,scope:'Actual event completion. Static cold rows include full parser/lexer; warm rows prime parsing. Dynamic rows use 20-query batch averages. Construction and independent full-output assertions excluded; no whole-provider/editor claim.',rows},null,2));
