// Run in the target checkout: node scripts/benchmark-argument-held-facts.mjs [--rounds=15]
import { cpus } from 'node:os';
import { join } from 'node:path';
import { execFileSync } from 'node:child_process';
import { REPO_ROOT, createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const root = REPO_ROOT;
const rounds = parseRounds(15);
const baseline=process.argv.find(arg=>arg.startsWith('--baseline='))?.slice(11);
const plugins=baseline?[{name:'baseline',setup(builder){builder.onLoad({filter:/rules[\\/]argumentTypes\.ts$/},()=>({contents:execFileSync('git',['show',baseline+':src/analyzer/diagnostics/rules/argumentTypes.ts'],{encoding:'utf8'}),loader:'ts',resolveDir:join(root,'src/analyzer/diagnostics/rules')}));}}]:[];
const heldBaseline=process.argv.find(arg=>arg.startsWith('--held-snapshots='))?.split('=')[1];
if(heldBaseline) plugins.push({name:'held-snapshots',setup(builder){builder.onLoad({filter:/diagnostics[\\/]heldObjects\.ts$/},()=>({contents:execFileSync('git',['show',heldBaseline+':src/analyzer/diagnostics/heldObjects.ts'],{encoding:'utf8'}),loader:'ts',resolveDir:join(root,'src/analyzer/diagnostics')}));}});
const api = await loadBenchmarkApi({ contents: "export { checkArgumentTypes } from './src/analyzer/diagnostics/rules/argumentTypes'; export { forEachStatementWithHeaders } from './src/analyzer/diagnostics/walker'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", plugins, prefix: 'xlide-argument-held-facts-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,3000]) {
 for(const mode of ['no-calls','held-argument','empty-control']) {
  const declarations=mode==='empty-control'?'':Array.from({length:100},(_,i)=>'Dim o'+i+' As New Collection').join('\n');
  const source='Sub TakeCollection(ByVal o As Collection)\nEnd Sub\nSub P()\n'+declarations+'\n'+'total = 1\n'.repeat(count)+(mode==='held-argument'?'TakeCollection o0\n':'')+'End Sub';
  const mod=api.parseModule(source),symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod});
  measure(count+'-'+mode,()=>{let hits=0;const factory=api.checkArgumentTypes(source,symbols,undefined,undefined,{},()=>hits++);for(const proc of mod.members){if(proc.kind==='Procedure'){const visit=factory(proc);if(visit)api.forEachStatementWithHeaders(source,proc.body,visit);}}if(hits!==0)throw new Error('Wrong findings: '+hits);});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
