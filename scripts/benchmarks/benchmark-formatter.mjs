// Run in the target checkout: node scripts/benchmark-formatter.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: `
        export { formatVbaModule, tokenStreamDifference } from './src/analyzer/format/formatModule';
        `, prefix: 'xlide-formatter-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
const body = (n, continuation=false) => Array.from({length:n},(_,i)=>'total= x + '+i+(continuation?' + _\n  1':'')+'\n').join('');
const proc = (i,n,continuation=false) => 'public sub P'+i+'(byval x as long)\ndim total as long\n'+body(n,continuation)+'debug.print total\nend sub\n';
for(const [name,source] of [
    ['many-100',Array.from({length:100},(_,i)=>proc(i,12)).join('\n')],
    ['many-2000',Array.from({length:2000},(_,i)=>proc(i,2)).join('\n')],
    ['body-10000',proc(0,10000)],
    ['continuations-2000',proc(0,2000,true)],
]) {
    measure(name+'/format',()=>{const result=api.formatVbaModule(source,{tabSize:4,insertSpaces:true});if(result.text===undefined)throw new Error(result.refusal);});
    measure(name+'/validate',()=>{const difference=api.tokenStreamDifference(source,source);if(difference)throw new Error(difference);});
}
console.log(JSON.stringify({ node: process.version, cpu: cpus()[0]?.model, rounds, rows }, null, 2));
