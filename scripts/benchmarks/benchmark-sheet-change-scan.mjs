// Run: node scripts/benchmark-sheet-change-scan.mjs [--baseline=COMMIT] [--rounds=9]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({ contents: "export {sheetChangesIn} from './src/analyzer/symbols/sheetChanges';", baselineOverrides: 'src/analyzer/symbols/sheetChanges.ts', prefix: 'xlide-sheet-scan-' });
const rows=[];
let salt=0;
for(const count of [1,100,1000])for(const form of ['copy','copyRange','name'])for(const mode of ['cached','fresh']){const expression=form==='name'?'If '+Array.from({length:count},(_,i)=>'o'+i+'.Name = value'+i).join(' And ')+' Then Debug.Print 1':'Take '+(form==='copyRange'?'Range("A1"), ':'')+Array.from({length:count},(_,i)=>'o'+i+'.Copy(1)').join(', ');const expected={addsSheets:form==='copy',namesAssigned:new Set(),assignsComputedName:false},samples=[];for(let round=-3;round<rounds;round++){const source=(mode==='fresh'?"' run "+(++salt)+'\n':'')+expression;const start=performance.now(),result=api.sheetChangesIn(source),elapsed=performance.now()-start;if(round>=0)samples.push(elapsed);assert.deepEqual(result,expected);}samples.sort((a,b)=>a-b);rows.push({count,form,mode,completeFactsCorrect:true,medianMs:+samples[Math.floor(rounds/2)].toFixed(5),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(5)});}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
