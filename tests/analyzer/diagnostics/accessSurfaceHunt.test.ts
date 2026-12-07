// What a hunt over the Access surfaces turned up, each verdict measured in the
// host through the VBE oracle (Access, Excel, Word and PowerPoint 16.0):
//
// - A report's drawing methods take VBA's special forms, through `Me.` as
//   bare: `Me.Line (0, 0)-(100, 100), vbRed, B`, `Me.Line Step(1, 1)-(2, 2)`,
//   `Me.Circle (1, 1), 5`, `Me.PSet (1, 1)`, `Me.Scale (0, 0)-(1, 1)`, and a
//   Print list ending in `;`. A form has no Line method, and `.Line` in a
//   With block is a Syntax error.
// - A form's default member takes a control's name: `Me("txtName").Value`.
// - A property that holds a number may take arguments: ListBox.Selected(0),
//   Module.ProcStartLine("x", 0), LanguageSettings.LanguageID(id) and Word's
//   IsObjectValid(obj), in every host that has them. Leaving one out is
//   Argument not optional.
// - A new Access database references no Office library: msoTrue,
//   MsoTriState and Dim fd As FileDialog do not compile there, while
//   Application.FileDialog(3).Title does.
// - The drawing forms are syntax in every host. Through a late-bound Object
//   in Excel, Word and PowerPoint, `o.Circle 1, 2` and `o.Line (0, 0)` are
//   Syntax errors while `o.Line (0, 0)-(1, 1), , B` compiles. A Circle needs
//   its radius, and Scale takes two points or none.
//
// The cases are syntax_corpus/oracle/vbe_oracle_cases.json's access_report_*,
// access_form_*, access_module_*, access_no_office_reference_*,
// <host>_object_drawing_* and <host>_property_arguments_*.

import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { oracleDefaultDocumentModules, oracleModuleInput, oracleProjectReferences, type OracleFixtureModule } from '../../helpers/oracleModuleInput';
import { diagnosticMetadataForCode } from '../../../src/analyzer';
import { analyzeVbaModuleSource } from '../../../src/vbaModuleAnalysis';
import { buildVbaProjectIndex, effectiveModuleKind, projectAnalysisOptionsForModule, projectProcedureSignatures } from '../../../src/vbaProjectAnalysis';

interface OracleCase {
	id: string;
	expected: 'accepted' | 'rejected';
	host?: string;
	description: string;
	modules: OracleFixtureModule[];
}

const corpus: { cases: OracleCase[] } = JSON.parse(
	readFileSync(join(process.cwd(), 'syntax_corpus', 'oracle', 'vbe_oracle_cases.json'), 'utf8'),
);
const MEASURED = corpus.cases.filter((one) => /^(access_report_drawing_|access_report_event_|access_form_|access_module_|access_no_office_reference_|\w+_object_drawing_|\w+_property_arguments_)/.test(one.id));

/** The compile errors the analyzer finds in the case's project, as the extension would. */
function errors(one: OracleCase): string[] {
	const modules = one.modules.map(oracleModuleInput);
	const project = buildVbaProjectIndex([...modules, ...oracleDefaultDocumentModules(one, one.modules).map(oracleModuleInput)], undefined, { conditionalCompilation: { projectConstants: {} } });
	const procedures = projectProcedureSignatures(project);
	return modules.flatMap((mod) => analyzeVbaModuleSource({
		source: mod.source,
		moduleName: mod.moduleName,
		moduleKind: effectiveModuleKind(mod),
		designerClass: mod.designerClass,
		...projectAnalysisOptionsForModule(project, mod.moduleName, procedures),
		...(one.host && one.host !== 'excel' ? { host: one.host as never } : {}),
		...oracleProjectReferences(one),
	}).diagnostics.filter((d) => diagnosticMetadataForCode(d.code ?? '')?.diagnosticKind === 'compile-error').map((d) => `${d.code}: ${d.message}`));
}

describe('the Access surfaces, measured', () => {
	it('has every measured case', () => {
		expect(MEASURED.length).toBe(159);
	});

	it.each(MEASURED.map((one) => [one.id, one] as const))('%s: an error exactly where the host refuses the module', (_id, one) => {
		const found = errors(one);
		expect(found.length > 0, found.join('\n')).toBe(one.expected === 'rejected');
	});
});
