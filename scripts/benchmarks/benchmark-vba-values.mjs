// Run with node scripts/benchmarks/benchmark-vba-values.mjs; uses the pinned esbuild dependency.
import { performance } from 'node:perf_hooks';
import { loadBenchmarkApi } from './harness.mjs';

const { collectVbaColors, resolveEnumValues } = await loadBenchmarkApi({
  contents: `export { collectVbaColors } from './src/vbaColors';
    export { resolveEnumValues } from './src/analyzer/completion/assignmentValueCompletion';`,
  prefix: 'xlide-vba-values-',
});
resolveEnumValues('', 'XlHAlign', {}); // exclude first host-model initialization
for (const count of [200, 800, 2000]) {
  const source = `Sub T()\n${'Me.BackColor = 255\n'.repeat(count)}End Sub`;
  const start = performance.now();
  const colors = collectVbaColors(source);
  const cold = performance.now() - start;
  const warmSamples = [];
  for (let i = 0; i < 7; i++) {
    const warmStart = performance.now();
    if (collectVbaColors(source).length !== count) throw new Error('Missing color decorations');
    warmSamples.push(performance.now() - warmStart);
  }
  warmSamples.sort((a, b) => a - b);
  const enumStart = performance.now();
  for (let i = 0; i < 30; i++) resolveEnumValues(source, 'XlHAlign', {});
  console.log(JSON.stringify({ statements: count, colors: colors.length, coldMs: +cold.toFixed(2), warmMedianMs: +warmSamples[3].toFixed(2), warmMinMs: +warmSamples[0].toFixed(2), enumLookup30Ms: +(performance.now() - enumStart).toFixed(2) }));
}
