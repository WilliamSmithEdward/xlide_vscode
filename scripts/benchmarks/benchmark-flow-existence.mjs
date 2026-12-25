// Run in the target checkout: node scripts/benchmark-flow-existence.mjs [--rounds=15]
import { cpus } from 'node:os';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';
import { REPO_ROOT, createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const root = REPO_ROOT;
const rounds = parseRounds(15);
const baseline=process.argv.find(arg=>arg.startsWith('--baseline='))?.slice(11);
const plugins=baseline?[{name:'baseline',setup(builder){builder.onLoad({filter:/(procedureUnstructured|procedureLabels)\.ts$/},args=>({contents:execFileSync('git',['show',baseline+':src/analyzer/flow/'+args.path.split(/[\\/]/).pop()],{encoding:'utf8'}),loader:'ts',resolveDir:join(root,'src/analyzer/flow')}));}}]:[];
const api = await loadBenchmarkApi({ contents: "export { procedureHasUnstructuredFlow } from './src/analyzer/flow/procedureUnstructured'; export { parseModule } from './src/analyzer/parser/parseModule';", plugins, prefix: 'xlide-flow-existence-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,10000]) {
 for(const mode of ['none','early-reference','early-label','early-error','late-reference']) {
  const first=mode==='early-reference'?'GoTo Done\n':mode==='early-label'?'Entry:\n':mode==='early-error'?'On Error Resume Next\n':'';
  const source='Sub P()\n'+first+'x = x + 1\n'.repeat(count)+(mode==='late-reference'?'GoTo Done\n':'')+'End Sub';
  const proc=api.parseModule(source).members.find(member=>member.kind==='Procedure');
  measure(count+'-'+mode,()=>{const result=api.procedureHasUnstructuredFlow(source,{...proc});if(result!==(mode!=='none'))throw new Error('Wrong flow fact');});
  api.procedureHasUnstructuredFlow(source,proc);
  measure(count+'-'+mode+'-1000-cached-calls',()=>{for(let i=0;i<1000;i++)if(api.procedureHasUnstructuredFlow(source,proc)!==(mode!=='none'))throw new Error('Wrong cached fact');});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
