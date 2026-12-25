// Run in the target checkout: node scripts/benchmark-held-object-snapshots.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { heldObjectsAt } from './src/analyzer/diagnostics/heldObjects'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/heldObjects.ts', prefix: 'xlide-held-object-snapshots-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,3000]) {
 for(const mode of ['objects','collection','empty-control']) {
  const setup=mode==='objects'?Array.from({length:100},(_,i)=>'Dim o'+i+' As New C').join('\n'):mode==='collection'?'Dim c As New Collection\n'+'c.Add New C\n'.repeat(100):'';
  const source='Sub P()\n'+setup+'\n'+(mode==='collection'?'x = c.Count\n':'x = 1\n').repeat(count)+'End Sub';
  const mod=api.parseModule(source),symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod}),proc=mod.members.find(m=>m.kind==='Procedure');
  measure(count+'-'+mode,()=>{const at=api.heldObjectsAt(source,proc,symbols,undefined),last=at(proc.body.at(-1));if(last.classes.size!==(mode==='objects'?100:mode==='collection'?1:0))throw Error('Wrong classes');if(mode==='collection'&&last.items.get('c')?.length!==100)throw Error('Wrong collection');});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
