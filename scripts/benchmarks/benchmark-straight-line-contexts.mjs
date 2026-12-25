// Run: node --expose-gc scripts/benchmark-straight-line-contexts.mjs [--baseline=COMMIT]
import { cpus } from 'node:os';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({ contents: "export {straightLineAssignments,keptStrongStarts} from './src/analyzer/diagnostics/straightLineValues';export {parseModule} from './src/analyzer/parser/parseModule';export {rawExpressionTokens} from './src/analyzer/diagnostics/walker';", baselineOverrides: 'src/analyzer/diagnostics/straightLineValues.ts', prefix: 'xlide-straight-line-contexts-' });
if(typeof globalThis.gc!=='function')throw Error('run with --expose-gc');
const rows=[];
for(const contexts of [100,1000]){const source='Sub P'+contexts+'()\nDebug.Print n\nEnd Sub\n',proc=api.parseModule(source).members[0];const populate=()=>{const refs=[];for(let i=0;i<contexts;i++){const initial=new Map([['n',api.rawExpressionTokens(String(i))]]);const result=api.straightLineAssignments(source,proc.body,undefined,initial);assert.equal(result.get(proc.body[0]).get('n')[0].rawText,String(i));assert.strictEqual(api.straightLineAssignments(source,proc.body,undefined,initial),result);refs.push(new WeakRef(initial));}return refs;};const refs=populate();for(let i=0;i<5;i++){await new Promise(resolve=>setImmediate(resolve));globalThis.gc();}const survivingStarts=refs.filter(ref=>ref.deref()!==undefined).length;const keptStrongStarts=api.keptStrongStarts(proc.body)??0;assert.equal(keptStrongStarts,baseline?contexts:0);assert.equal(survivingStarts,baseline?contexts:0);rows.push({contexts,allInitialValuesCorrect:true,stableContextMemoIdentity:true,keptStrongStarts,survivingStarts});}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,scope:'released initial argument contexts with parsed procedure/body held live; five explicit GCs across event-loop turns',rows},null,2));
