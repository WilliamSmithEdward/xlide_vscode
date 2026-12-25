// Run: node scripts/benchmark-formatter-procedure-position.mjs [--baseline=COMMIT]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({ contents: "export {formatVbaModule} from './src/analyzer/format/formatModule';", baselineOverrides: 'src/analyzer/format/formatModule.ts' });
const rows=[];
for(const depth of [1,10,100,500])for(const inProcedure of [false,true])for(const insertSpaces of [false,true]){
 const source=(inProcedure?'Sub Main()\n':'')+'#If FLAG Then\n'.repeat(depth)+'Debug.Print 1\n'+'#End If\n'.repeat(depth)+(inProcedure?'End Sub\n':''),base=inProcedure?1:0,indent=level=>(insertSpaces?'    ':'\t').repeat(level);
 const lines=[...(inProcedure?['Sub Main()']:[]),...Array.from({length:depth},(_,i)=>indent(i+base)+'#If FLAG Then'),indent(depth+base)+'Debug.Print 1',...Array.from({length:depth},(_,i)=>indent(depth-i-1+base)+'#End If'),...(inProcedure?['End Sub']:[])],expected={text:lines.join('\n')+'\n'},samples=[];
 for(let round=-3;round<9;round++){const start=performance.now(),result=api.formatVbaModule(source,{tabSize:4,insertSpaces}),elapsed=performance.now()-start;assert.deepEqual(result,expected);if(round>=0)samples.push(elapsed);}
 samples.sort((a,b)=>a-b);rows.push({depth,inProcedure,insertSpaces,outputCharacters:expected.text.length,medianMs:samples[4],p95Ms:samples[8]});
}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds:9,warmups:3,scope:'Actual whole formatter including input/output lexing and safety check. Construction and independent complete output assertions excluded. Output indentation grows with depth; no whole-editor latency claim.',rows},null,2));
