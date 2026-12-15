import { describe, expect, it } from 'vitest';
import { analyzeModule } from '../../../src/analyzer/diagnostics/analyzeModule';
import { ProjectIndex } from '../../../src/analyzer/symbols/projectIndex';

describe('issue #1842: checkForEachLoopTypes deduplicates module Types/Enums against projectTypes', () => {
	it('reports for-each-control-variable-type on a module Public Type when ProjectIndex.visibleTypeNames is supplied', () => {
		const source = [
			'Option Explicit',
			'Public Type TItem',
			'    Value As Long',
			'End Type',
			'Public Sub S()',
			'    Dim item As TItem',
			'    For Each item In Array(1, 2, 3)',
			'    Next item',
			'End Sub',
		].join('\n');

		const index = new ProjectIndex();
		index.setModule({ moduleName: 'Module1', moduleKind: 'standard', source });
		const diags = analyzeModule(source, {
			moduleName: 'Module1',
			moduleKind: 'standard',
			projectTypes: index.visibleTypeNames('Module1'),
		});
		expect(diags.map((d) => d.code)).toContain('for-each-control-variable-type');
	});

	it('reports for-each-control-variable-type and for-each-source-type on a module Public Enum with project context', () => {
		const source = [
			'Option Explicit',
			'Public Enum EKind',
			'    ekOne = 1',
			'End Enum',
			'Public Sub S()',
			'    Dim k As EKind',
			'    Dim v As Variant',
			'    For Each k In Array(1, 2, 3)',
			'    Next k',
			'    For Each v In k',
			'    Next v',
			'End Sub',
		].join('\n');

		const index = new ProjectIndex();
		index.setModule({ moduleName: 'Module1', moduleKind: 'standard', source });
		const diags = analyzeModule(source, {
			moduleName: 'Module1',
			moduleKind: 'standard',
			projectTypes: index.visibleTypeNames('Module1'),
		});
		const codes = diags.map((d) => d.code);
		expect(codes).toContain('for-each-control-variable-type');
		expect(codes).toContain('for-each-source-type');
	});

	it('reports for-each-source-type on a module Public Type with project context', () => {
		const source = [
			'Option Explicit',
			'Public Type TItem',
			'    Value As Long',
			'End Type',
			'Public Sub S()',
			'    Dim item As TItem',
			'    Dim v As Variant',
			'    For Each v In item',
			'    Next v',
			'End Sub',
		].join('\n');

		const index = new ProjectIndex();
		index.setModule({ moduleName: 'Module1', moduleKind: 'standard', source });
		const diags = analyzeModule(source, {
			moduleName: 'Module1',
			moduleKind: 'standard',
			projectTypes: index.visibleTypeNames('Module1'),
		});
		expect(diags.map((d) => d.code)).toContain('for-each-source-type');
	});
});
