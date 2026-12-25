// Run in the target checkout: node scripts/benchmark-directive-forms.mjs [--rounds=15]
import { cpus } from 'node:os';
import { createBenchmarkMeasurer, loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: `
        export { checkDirectiveForms } from './src/analyzer/diagnostics/rules/directiveForms';
        export { parseModule } from './src/analyzer/parser/parseModule';
        export { indexConditionalCompilation, createConditionalActivityTracker } from './src/analyzer/conditional/conditionalCompilation';
        
        `, prefix: 'xlide-directive-forms-' });
const { rows, measure } = createBenchmarkMeasurer(rounds);
for(const count of [100,1000,5000]) {
    const source=Array.from({length:count},(_,i)=>'#Const FEATURE'+i+' = 1\n').join('');
    const module=api.parseModule(source);
    measure(count+'-const-directives',()=>{let found=0;api.checkDirectiveForms(source,module,undefined,()=>{found++;});if(found!==0)throw new Error('Unexpected diagnostic');});
}
const source=Array.from({length:1000},(_,i)=>'#Const FEATURE'+i+' = 1: Debug.Print 1\n').join('');
const module=api.parseModule(source);
measure('1000-trailing-statements',()=>{let found=0;api.checkDirectiveForms(source,module,undefined,kind=>{if(kind==='directiveTrailingStatement')found++;});if(found!==1000)throw new Error('Missing diagnostics: '+found);});
const constantsSource=Array.from({length:1000},(_,i)=>'#Const FLAG'+i+' = '+(i===0?'1':'FLAG'+(i-1)+' + 1')+'\n').join('')+'#If FLAG999 = 1000 Then\nDebug.Print 1\n#End If\n';
const constantsModule=api.parseModule(constantsSource);
measure('1000-dependent-constant-index',()=>{if(api.indexConditionalCompilation(constantsModule).constants[999].value!==1000)throw new Error('Wrong constant value');});
measure('1000-dependent-constant-tracker',()=>{const tracker=api.createConditionalActivityTracker(constantsModule);const offset=constantsSource.indexOf('Debug.Print');if(tracker.activityForSpan({start:offset,end:offset+1})!=='active')throw new Error('Wrong branch activity');});
console.log(JSON.stringify({node:process.version,cpu:cpus()[0]?.model,rounds,rows},null,2));
