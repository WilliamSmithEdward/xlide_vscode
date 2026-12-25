// Run in the target checkout: node scripts/benchmark-undeclared-fix-sites.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { checkUndeclaredVariables } from './src/analyzer/diagnostics/rules/undeclared'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/undeclared.ts', prefix: 'xlide-undeclared-sites-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,3000]) {
 for(const mode of ['missing','declared']) {
  const source='Option Explicit\nSub P()\n'+Array.from({length:count},(_,i)=>'Dim D'+i+' As Object').join('\n')+'\n'+Array.from({length:count},(_,i)=>'Set '+(mode==='missing'?'Missing':'D')+i+' = Nothing').join('\n')+'\nEnd Sub';
  const mod=api.parseModule(source), symbols=api.buildModuleSymbols('M','standard',source,{parsedModule:mod}), known=new Set();
  measure(count+'-'+mode,()=>{let fixes=0;api.checkUndeclaredVariables(source,mod,symbols,undefined,known,undefined,undefined,undefined,undefined,'standard',undefined,undefined,undefined,(_key,_message,_span,data)=>{if(data?.declareVariable)fixes++;});if(fixes!==(mode==='missing'?count:0))throw new Error('Wrong fix count: '+fixes);});
 }
}
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
