// Run: node scripts/benchmark-object-class-facts.mjs [--baseline=<commit>] [--rounds=15]
import { cpus } from 'node:os';
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi, parseRounds } from './harness.mjs';
const rounds = parseRounds(15);
const api = await loadBenchmarkApi({ contents: "export { hostObjectModelForToken } from './src/analyzer/host/hostRegistry'; export { checkObjectDefaultValues } from './src/analyzer/diagnostics/rules/objectValues'; export { forEachStatementWithHeaders } from './src/analyzer/diagnostics/walker'; export { parseModule } from './src/analyzer/parser/parseModule'; export { buildModuleSymbols } from './src/analyzer/symbols/buildModuleSymbols';", baselineOverrides: 'src/analyzer/diagnostics/rules/objectValues.ts', prefix: 'xlide-object-class-facts-' });
const rows = [];
for (const count of [10, 100, 1000, 3000]) {
 for (const mode of ['class-lookup', 'missing-class', 'default-member', 'indexed-member', 'enumerator', 'scalar-control']) {
  const members = Array.from({ length: count }, (_, i) => ({ name: 'M' + i, kind: 'property', moduleName: 'Target', returns: 'Long' }));
  if (mode === 'default-member') members.push({ name: 'Item', kind: 'property', moduleName: 'Target', defaultMember: true, signature: 'Item(i As Long)', returns: 'Long' });
  if (mode === 'enumerator') members.push({ name: '_NewEnum', kind: 'property', moduleName: 'Target', returns: 'Collection', attributes: [{ name: 'VB_UserMemId', valueRaw: '-4' }] });
  const classes = (mode === 'class-lookup' || mode === 'missing-class' || mode === 'scalar-control') ? Array.from({ length: count }, (_, i) => ({ name: 'K' + i, kind: 'class', moduleName: 'K' + i, exhaustive: true, members: [] })) : [];
  if (mode !== 'missing-class') classes.push({ name: 'Target', kind: 'class', moduleName: 'Target', exhaustive: true, members: mode === 'class-lookup' || mode === 'missing-class' || mode === 'scalar-control' ? [] : members });
  const body = (mode === 'class-lookup' || mode === 'missing-class') ? 'Debug.Print c + 1\n' : mode === 'default-member' ? 'v = c\n' : mode === 'indexed-member' ? 'v = c(1)\n' : mode === 'enumerator' ? 'For Each v In c\nNext\n' : 'n = 1\n';
  const source = 'Sub P()\nDim c As Target\nDim v As Variant\nDim n As Long\n' + body.repeat(1000) + 'End Sub';
  const mod = api.parseModule(source);
  let previousRoot;
  function prepare() {
   const symbols = api.buildModuleSymbols('M', 'standard', source, { parsedModule: mod });
   if (symbols.root === previousRoot) throw Error('Reused binding root');
   previousRoot = symbols.root;
   return () => {
    let hits = 0;
    const factory = api.checkObjectDefaultValues(source, symbols, { projectClassMembers: classes }, () => hits++);
    for (const proc of mod.members) { if (proc.kind === 'Procedure') { const visit = factory(proc); if (visit) api.forEachStatementWithHeaders(source, proc.body, visit); } }
    if (hits !== (mode === 'scalar-control' || mode === 'missing-class' ? 0 : 1000)) throw Error('Unexpected findings: ' + hits + ' ' + mode);
   };
  }
  for (let i = 0; i < 3; i++) prepare()();
  const samples = [];
  for (let i = 0; i < rounds; i++) { const run = prepare(), start = performance.now(); run(); samples.push(performance.now() - start); }
  samples.sort((a, b) => a - b);
  rows.push({ name: count + '-' + mode, medianMs: +samples[Math.floor(rounds / 2)].toFixed(3), p95Ms: +samples[Math.ceil(rounds * .95) - 1].toFixed(3) });
 }
}
console.log(JSON.stringify({ node: process.version, cpu: cpus()[0]?.model, rounds, rows }, null, 2));
