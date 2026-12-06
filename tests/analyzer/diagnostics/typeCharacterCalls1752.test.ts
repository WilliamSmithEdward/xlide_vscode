// Issue #1752, run through the VBE oracle in Excel, Word, PowerPoint and
// Access 16.0: a type-declaration character between a name and an adjacent
// `(` is the name's, whichever character it is. `n = F#(1, 2)` calls F with
// two arguments; `F&` on a Function As Double, `V$` on one As Variant and
// `W$` on one with no As clause are "Type-declaration character does not
// match declared data type"; `F#(1)` is "Argument not optional"; and
// `a&(b)` and `x^(2)` are a typed name too, never a concatenation or a
// power. The cases are the issue1752_* fixtures in
// syntax_corpus/oracle/vbe_oracle_cases.json.

import * as fs from 'node:fs';
import * as path from 'node:path';
import { describe, expect, it } from 'vitest';
import { analyzeVbaModuleSource } from '../../../src/vbaModuleAnalysis';
import { buildVbaProjectIndex, effectiveModuleKind, projectAnalysisOptionsForModule, projectProcedureSignatures } from '../../../src/vbaProjectAnalysis';
import { oracleModuleInput, type OracleFixtureModule } from '../../helpers/oracleModuleInput';

interface OracleCase { id: string; expected: 'accepted' | 'rejected'; host?: string; modules: OracleFixtureModule[] }

const corpus: { cases: OracleCase[] } = JSON.parse(
	fs.readFileSync(path.join(process.cwd(), 'syntax_corpus', 'oracle', 'vbe_oracle_cases.json'), 'utf8'),
);
const measured = corpus.cases.filter((oracleCase) => oracleCase.id.startsWith('issue1752_'));

function errors(oracleCase: OracleCase): string[] {
	const modules = oracleCase.modules.map(oracleModuleInput);
	const project = buildVbaProjectIndex(modules, undefined, { conditionalCompilation: { projectConstants: {} } });
	const procedures = projectProcedureSignatures(project);
	return modules.flatMap((mod) => analyzeVbaModuleSource({
		source: mod.source, moduleName: mod.moduleName, moduleKind: effectiveModuleKind(mod), host: oracleCase.host,
		...projectAnalysisOptionsForModule(project, mod.moduleName, procedures),
	}).diagnostics.filter((diagnostic) => diagnostic.severity === 'error').map((diagnostic) => `${mod.moduleName}: ${diagnostic.code}: ${diagnostic.message}`));
}

describe('a call with a type-declaration character (issue #1752)', () => {
	it('has every measured case', () => {
		expect(measured).toHaveLength(84);
	});

	it.each(measured.map((oracleCase) => [oracleCase.id, oracleCase] as const))('%s agrees with the VBE', (_id, oracleCase) => {
		const found = errors(oracleCase);
		if (oracleCase.expected === 'accepted') {
			expect(found).toEqual([]);
		} else {
			expect(found, found.join('\n')).toHaveLength(1);
		}
	});

	it('names the error the VBE gives', () => {
		const message = (id: string): string => errors(measured.find((oracleCase) => oracleCase.id === id)!)[0];
		expect(message('issue1752_excel_call_long_on_double')).toMatch(/Type-declaration character does not match declared data type/);
		expect(message('issue1752_excel_call_string_on_untyped')).toMatch(/Type-declaration character does not match declared data type/);
		expect(message('issue1752_excel_read_double_no_args')).toMatch(/Argument not optional/);
		expect(message('issue1752_excel_call_double_too_few')).toMatch(/Argument not optional/);
		expect(message('issue1752_excel_call_double_too_many')).toMatch(/Wrong number of arguments/);
		expect(message('issue1752_excel_string_local_indexed_with_character')).toMatch(/Expected array/);
	});
});
