// Run baseline and fixed in separate processes; --baseline=<commit> replaces only the writer.
import { writeFileSync } from 'node:fs';
import { performance } from 'node:perf_hooks';
import { createHash } from 'node:crypto';
import assert from 'node:assert/strict';
import { loadBenchmarkApi, parseArgValue } from './harness.mjs';
const baseline = parseArgValue('--baseline');
const output = parseArgValue('--output');
const api = await loadBenchmarkApi({
    contents: "export {readAttributeAnnotations} from './src/analyzer/annotations/attributeAnnotations'; export {applyAttributeAnnotations} from './src/analyzer/annotations/attributeRewriter';",
    baselineOverrides: 'src/analyzer/annotations/attributeRewriter.ts',
    prefix: 'xlide-attribute-ending-',
});
const rows = [];
for (const count of [1, 100, 1000]) for (const eol of ['\n', '\r\n']) for (const shape of ['aligned', 'changed', 'inserted', 'module-only']) {
    const lines = ['Attribute VB_Name = "M"'];
    if (shape === 'module-only') lines.push('Attribute VB_Description = "doc"', "'@ModuleDescription(\"doc\")");
    for (let i = 0; i < count; i++) {
        if (shape !== 'module-only') lines.push("'@Description(\"doc\")");
        lines.push('Sub P' + i + '()');
        if (shape === 'aligned' || shape === 'changed') lines.push('Attribute P' + i + '.VB_Description = "' + (shape === 'aligned' ? 'doc' : 'old') + '"');
        lines.push('End Sub');
    }
    const source = lines.join(eol) + eol;
    const run = () => api.applyAttributeAnnotations(source, api.readAttributeAnnotations(source));
    const expected = run();
    assert.equal(expected.changes.length, shape === 'changed' || shape === 'inserted' ? count : 0);
    assert.deepEqual(expected.skipped, []);
    if (shape === 'aligned' || shape === 'module-only') assert.equal(expected.text, source);
    if (shape === 'changed') assert.equal(expected.text, source.replaceAll('= "old"', '= "doc"'));
    if (shape === 'inserted') assert.equal(expected.text, source.replace(/Sub (P\d+)\(\)/g, (_, name) => 'Sub ' + name + '()' + eol + 'Attribute ' + name + '.VB_Description = "doc"'));
    const times = [];
    const batch = count === 1 ? 200 : count === 100 ? 20 : 2;
    for (let round = 0; round < 18; round++) {
        const start = performance.now();
        let result;
        for (let iteration = 0; iteration < batch; iteration++) result = run();
        const elapsed = (performance.now() - start) / batch;
        assert.deepEqual(result, expected);
        if (round >= 3) times.push(elapsed);
    }
    times.sort((a, b) => a - b);
    rows.push({ count, eol: eol === '\n' ? 'LF' : 'CRLF', shape, medianMs: times[7], p95Ms: times[14], hash: createHash('sha256').update(JSON.stringify(expected)).digest('hex') });
}
const result = { baseline: baseline ?? null, node: process.version, rounds: 15, warmups: 3, scope: 'actual reader plus writer, source prepared outside timer; no IO or Office', rows };
if (output) writeFileSync(output, JSON.stringify(result, null, 2));
else console.log(JSON.stringify(result, null, 2));
