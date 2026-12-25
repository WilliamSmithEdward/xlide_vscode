// Run: node scripts/benchmark-call-site-bounds.mjs [--baseline=COMMIT] [--rounds=9]
import { createHash } from 'node:crypto';
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseArgValue, parseRounds } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const rounds = parseRounds(9);
const api = await loadBenchmarkApi({ contents: "export {callSitesOf} from './src/analyzer/refactor/callSites';", baselineOverrides: 'src/analyzer/refactor/callSites.ts', prefix: 'xlide-call-site-bounds-' });
const rows=[];
let salt=0;
for(const count of [1,100,1000]) for(const [ending,eol] of [['lf','\n'],['crlf','\r\n'],['cr','\r']]) for(const form of ['bare','bracketed']) for(const mode of ['cached','fresh']) {
 const body=['Sub Caller()',...Array(count).fill(form==='bare'?'Go 1':'Call Go(1)'), 'End Sub',''].join(eol);
 const cached='Option Explicit'+eol+body;
 const samples=[];
 let resultSignature;
 for(let round=-3;round<rounds;round++) {
  const source=mode==='cached'?cached:'Option Explicit'+eol+"' run "+(++salt)+eol+body;
  const start=performance.now();
  const sites=api.callSitesOf(source,'Go');
  const elapsed=performance.now()-start;
  if(sites.length!==count) throw new Error('Unexpected call count');
  // Offsets differ in fresh mode; compare complete relative insertion metadata and text.
  const serialized=sites.map(site=>({relativeStart:site.argumentInsert.start-site.offset,relativeEnd:site.argumentInsert.end-site.offset,newText:site.argumentText('3'),bracketed:site.bracketed,empty:site.empty}));
  const hash=createHash('sha256').update(JSON.stringify(serialized)).digest('hex');
  if(resultSignature && resultSignature!==hash)throw new Error('Unstable results');
  resultSignature=hash;
  if(round>=0)samples.push(elapsed);
 }
 samples.sort((a,b)=>a-b);
 rows.push({name:[count,ending,form,mode].join('/'),count,ending,form,mode,medianMs:+samples[Math.floor(rounds/2)].toFixed(5),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(5),resultSignature});
}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
