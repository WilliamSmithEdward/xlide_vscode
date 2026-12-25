// Run in the target checkout: node scripts/benchmark-parenthesis-validation.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: `
        export { checkParentheses } from './src/analyzer/diagnostics/rules/parentheses';
        export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';
        export { parseModule } from './src/analyzer/parser/parseModule';
        
        `, prefix: 'xlide-parenthesis-validation-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const depth of [20,200,2000]) {
    const source='Sub Main()\nDim value As Long\nvalue = '+ '('.repeat(depth)+'1'+')'.repeat(depth)+'\nEnd Sub';
    const module=api.parseModule(source), symbols=api.buildModuleSymbols('Module','standard',source,{parsedModule:module});
    measure(depth+'-nested-parentheses',()=>{let found=0;api.checkParentheses(source,module,symbols,{},undefined,()=>{found++;});if(found!==0)throw new Error('Unexpected diagnostic');});
}
const source='Sub Main()\nDim value As Long\n'+'value = (1 + 2)\n'.repeat(1000)+'End Sub';
const module=api.parseModule(source), symbols=api.buildModuleSymbols('Module','standard',source,{parsedModule:module});
measure('1000-simple-groups',()=>{let found=0;api.checkParentheses(source,module,symbols,{},undefined,()=>{found++;});if(found!==0)throw new Error('Unexpected diagnostic');});
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
