// Run: node scripts/benchmark-module-compare.mjs [--baseline=COMMIT] [--rounds=9]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({ contents: "export {moduleCompare} from './src/analyzer/diagnostics/knownStringCalls';", baselineOverrides: 'src/analyzer/diagnostics/knownStringCalls.ts', prefix: 'xlide-module-compare-' });
const rows=[];
for(const bytes of [1000,100000,1000000])for(const mode of ['same','copied'])for(const compare of ['Binary','Text','Database']){const samples=[];for(let round=-3;round<rounds;round++){const source='Option Compare '+compare+'\n'+"' unique round "+round+'\n'+"' filler\n".repeat(Math.ceil(bytes/9));const caller=mode==='same'?source:('x'+source).slice(1);assert.equal(api.moduleCompare(source),compare.toLowerCase());const start=performance.now();for(let i=0;i<1000;i++)assert.equal(api.moduleCompare(caller),compare.toLowerCase());const elapsed=performance.now()-start;if(round>=0)samples.push(elapsed);}samples.sort((a,b)=>a-b);rows.push({bytes,mode,compare,calls:1000,allAnswersCorrect:true,medianMs:+samples[Math.floor(rounds/2)].toFixed(5),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(5)});}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds,scope:'1000 moduleCompare cache hits, same-source/equal-copy controls; construction and priming excluded; unique round forces prior miss',rows},null,2));
