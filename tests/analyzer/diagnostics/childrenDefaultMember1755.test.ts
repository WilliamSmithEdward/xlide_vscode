// Issue #1755: a control's Controls property returns Children, whose
// default member Item takes an index and returns the control as an Object.
// So `c.Controls(0).Caption` reads Caption on an Object, which Access
// compiles, the way `Me.Controls(0).Caption` reads it through Controls.

import { describe, expect, it } from 'vitest';
import { analyzeVbaModuleSource } from '../../../src/vbaModuleAnalysis';
import { buildVbaProjectIndex, effectiveModuleKind, projectAnalysisOptionsForModule, projectProcedureSignatures } from '../../../src/vbaProjectAnalysis';
import { oracleModuleInput } from '../../helpers/oracleModuleInput';

function errors(parameter: string, body: string[]): string[] {
	const source = ['Option Explicit', `Public Sub Main(${parameter})`, ...body.map((line) => `    ${line}`), 'End Sub', ''].join('\r\n');
	const modules = [oracleModuleInput({ name: 'Module1', type: 'standard', source })];
	const project = buildVbaProjectIndex(modules, undefined, { conditionalCompilation: { projectConstants: {} } });
	const procedures = projectProcedureSignatures(project);
	return modules.flatMap((mod) => analyzeVbaModuleSource({
		source: mod.source, moduleName: mod.moduleName, moduleKind: effectiveModuleKind(mod), host: 'access',
		...projectAnalysisOptionsForModule(project, mod.moduleName, procedures),
	}).diagnostics.filter((d) => d.severity === 'error').map((d) => `${d.code}: ${d.message}`));
}

describe("a control's Controls, indexed (issue #1755)", () => {
	it.each([
		['c As Control', 'Debug.Print c.Controls(0).Caption'],
		['c As Control', 'Debug.Print c.Controls.Item(0).Caption'],
		['c As Control', 'MsgBox c.Controls(0).Caption & " cannot be empty!", vbOKOnly + vbExclamation'],
		['t As TextBox', 'Debug.Print t.Controls(0).Caption'],
		['o As OptionGroup', 'o.Controls(1).Enabled = False'],
		['f As Form', 'Debug.Print f.Controls(0).Caption'],
	])('reads a member of the item: %s, %s', (declaration, line) => {
		expect(errors(declaration, [line])).toEqual([]);
	});

	it('still reports a member Children itself lacks', () => {
		expect(errors('c As Control', ['Debug.Print c.Controls.Caption']).join('\n')).toMatch(/Caption/);
	});
});
