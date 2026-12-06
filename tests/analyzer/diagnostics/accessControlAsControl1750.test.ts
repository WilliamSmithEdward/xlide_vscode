// Issue #1750: in Access every control on a form or a report is a Control.
// Measured on Access 16.0 by QueryInterface, the call VBA's Set makes: a
// control Access created of each type answered for Control's interface, only
// a ListBox answered for ListBox's, and a form, a report and a section did
// not answer for Control. So a
// TextBox, a CheckBox or a Page goes into `c As Control`, and a Control goes
// back into `t As TextBox` when it holds one, which is known only at run
// time.

import { describe, expect, it } from 'vitest';
import { analyzeVbaModuleSource } from '../../../src/vbaModuleAnalysis';
import { buildVbaProjectIndex, effectiveModuleKind, projectAnalysisOptionsForModule, projectProcedureSignatures } from '../../../src/vbaProjectAnalysis';
import { oracleModuleInput } from '../../helpers/oracleModuleInput';

function errors(host: string, body: string[], declarations: string[] = []): string[] {
	const source = [
		'Option Explicit',
		'',
		'Private Sub Take(ByVal c As Control)',
		'End Sub',
		'',
		...declarations,
		'Public Sub Main()',
		...body.map((line) => `    ${line}`),
		'End Sub',
		'',
	].join('\r\n');
	const modules = [oracleModuleInput({ name: 'Module1', type: 'standard', source })];
	const project = buildVbaProjectIndex(modules, undefined, { conditionalCompilation: { projectConstants: {} } });
	const procedures = projectProcedureSignatures(project);
	return modules.flatMap((mod) => analyzeVbaModuleSource({
		source: mod.source, moduleName: mod.moduleName, moduleKind: effectiveModuleKind(mod), host,
		...projectAnalysisOptionsForModule(project, mod.moduleName, procedures),
	}).diagnostics.filter((diagnostic) => diagnostic.severity === 'error').map((diagnostic) => `${diagnostic.code}: ${diagnostic.message}`));
}

/** Every control class Access created and measured, as its library spells it. */
const CONTROL_CLASSES = [
	'Label', 'Rectangle', 'Line', 'Image', 'CommandButton', 'OptionButton', 'CheckBox',
	'OptionGroup', 'BoundObjectFrame', 'TextBox', 'ListBox', 'ComboBox', 'SubForm',
	'SubReport', 'ObjectFrame', 'PageBreak', 'CustomControl', 'ToggleButton', 'TabControl', 'Attachment',
	'WebBrowserControl', 'NavigationControl', 'NavigationButton', 'Chart', 'Edge', 'Page',
];

describe('an Access control is a Control (issue #1750)', () => {
	it.each(CONTROL_CLASSES)('passes a %s to a Control parameter', (cls) => {
		expect(errors('access', [`Take Make${cls}`], [`Private Function Make${cls}() As ${cls}`, 'End Function', ''])).toEqual([]);
	});

	it.each(CONTROL_CLASSES)('sets a %s into a Control and back', (cls) => {
		expect(errors('access', [`Dim x As ${cls}`, 'Dim c As Control', 'Set c = x', 'Set x = c'])).toEqual([]);
	});

	it('takes the library-qualified Control the same way', () => {
		expect(errors('access', ['Dim t As TextBox', 'Dim c As Access.Control', 'Set c = t'])).toEqual([]);
	});

	it('still refuses one control class for another', () => {
		const found = errors('access', ['Dim t As TextBox', 'Dim l As ListBox', 'Set l = t']);
		expect(found).toHaveLength(1);
		expect(found[0]).toMatch(/^assignment-object-type-mismatch: .*Run-time error '13'/);
	});

	it.each(['Form', 'Report', 'Section'])('still refuses a %s, which is no control', (cls) => {
		const found = errors('access', [`Take Make${cls}`], [`Private Function Make${cls}() As ${cls}`, 'End Function', '']);
		expect(found).toHaveLength(1);
		expect(found[0]).toMatch(/^argument-type-mismatch: /);
	});
});
