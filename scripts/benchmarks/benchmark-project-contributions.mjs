// Run: node scripts/benchmark-project-contributions.mjs [--baseline=COMMIT] [--rounds=9]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const api = await loadBenchmarkApi({ contents: "export {ProjectIndex} from './src/analyzer/symbols/projectIndex';", baselineOverrides: 'src/analyzer/symbols/projectIndex.ts', prefix: 'xlide-project-contributions-' });
const source=(prefix)=>Array.from({length:100},(_,i)=>'Public Sub '+prefix+i+'(ByVal value As Long)\nEnd Sub\n').join('');
const queries=index=>({procedures:[...index.visibleProcedureNames('outside')],signatures:index.visibleProcedureSignatures('outside'),identifiers:[...index.visibleIdentifierNames('outside')],symbols:index.visibleIdentifierSymbols('outside'),nonTypes:[...index.visibleNonTypeNames('outside')],types:index.visibleTypeNames('outside'),constants:[...index.visibleExternalIntegerConstantExpressions('outside')],standard:index.projectStandardModuleMembers('outside'),surfaces:index.projectMemberSurfaces('outside')});
const rows=[];
for(const modules of [1,20,100]){const index=new api.ProjectIndex();for(let i=0;i<modules;i++)index.setModule({moduleName:'M'+i,moduleKind:'standard',source:source('P'+i+'_')});queries(index);const samples=[];
for(let round=-3;round<rounds;round++){const edited=source('Changed'+(round+20)+'_');index.setModule({moduleName:'m0',moduleKind:'standard',source:edited});const start=performance.now(),facts=queries(index),elapsed=performance.now()-start;if(round>=0)samples.push(elapsed);const fresh=new api.ProjectIndex();fresh.setModule({moduleName:'m0',moduleKind:'standard',source:edited});for(let i=1;i<modules;i++)fresh.setModule({moduleName:'M'+i,moduleKind:'standard',source:source('P'+i+'_')});assert.deepEqual(facts,queries(fresh));assert.equal(facts.procedures.length,modules*100);assert.equal(facts.signatures.length,modules*100);assert.equal(facts.standard.length,modules);assert.ok(facts.procedures.includes('changed'+(round+20)+'_0'));assert.ok(!facts.procedures.includes('p0_0'));}
samples.sort((a,b)=>a-b);rows.push({modules,proceduresPerModule:100,allCompleteQueriesMatchFreshIndex:true,medianMs:+samples[Math.floor(rounds/2)].toFixed(5),p95Ms:+samples[Math.ceil(rounds*.95)-1].toFixed(5)});}
console.log(JSON.stringify({baseline:baseline??null,node:process.version,cpu:cpus()[0]?.model,rounds,scope:'nine visibility queries after one module edit; replacement/parsing excluded; initial queries warmed',rows},null,2));
