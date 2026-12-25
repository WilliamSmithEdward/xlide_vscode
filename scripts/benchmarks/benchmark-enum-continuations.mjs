// Run in the target checkout: node scripts/benchmark-enum-continuations.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: `
        export { checkLineContinuationLimits } from './src/analyzer/diagnostics/rules/lineContinuations';
        export { parseModule } from './src/analyzer/parser/parseModule';
        
        `, prefix: 'xlide-enum-continuations-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,5000]) {
    const source=Array.from({length:count},(_,i)=>'Public Enum E'+i+'\nV'+i+' = _\n 1\nEnd Enum\n').join('');
    const module=api.parseModule(source);
    measure(count+'-enums/one-continuation',()=>{let found=0;api.checkLineContinuationLimits(source,module,()=>{found++;});if(found!==count)throw new Error('Wrong diagnostic count: '+found);});
}
const source=Array.from({length:1000},(_,i)=>'Public Enum E'+i+'\nV'+i+' = 1\nEnd Enum\n').join('')+'Sub Main()\nDim value As Long\nvalue = _\n 1\nEnd Sub';
const module=api.parseModule(source);
measure('1000-enums/continuation-outside-enums',()=>{let found=0;api.checkLineContinuationLimits(source,module,()=>{found++;});if(found!==0)throw new Error('Unexpected diagnostic');});
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
