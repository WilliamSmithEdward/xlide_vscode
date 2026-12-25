// Run: node scripts/benchmark-signature-declarations.mjs [--baseline=COMMIT] [--rounds=9]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({ contents: "export {resolveSignatureHelp} from './src/analyzer/signature/signatureHelp';", baselineOverrides: 'src/analyzer/signature/signatureHelp.ts', prefix: 'xlide-signature-declarations-' });
const rows=[],caller='Sub Caller()\ntArGeT(\nEnd Sub',offset=caller.indexOf('tArGeT(')+'tArGeT('.length,expected={label:'Target(value As Long)',parameters:[{label:'value As Long',documentation:undefined}],activeParameter:0,documentation:undefined,details:undefined};
for(const procedures of [1,100,1000]){const samples=[];for(let round=-3;round<rounds;round++){const moduleSource=Array.from({length:procedures},(_,i)=>'Sub P'+i+'()\nEnd Sub\n').join('')+'Sub Target(ByVal value As Long)\nEnd Sub\n'+"' round "+round;const ctx={moduleSource};assert.deepEqual(api.resolveSignatureHelp(caller,offset,ctx),expected);const start=performance.now();const results=Array.from({length:100},()=>api.resolveSignatureHelp(caller,offset,ctx));const elapsed=performance.now()-start;if(round>=0)samples.push(elapsed);for(const result of results)assert.deepEqual(result,expected);}samples.sort((a,b)=>a-b);rows.push({procedures,requests:100,completeResultsCorrect:true,medianMs:+samples[Math.floor(rounds/2)].toFixed(5),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(5)});}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds,scope:'100 repeated local signature requests; initial parse/index warmed both versions; construction excluded',rows},null,2));
