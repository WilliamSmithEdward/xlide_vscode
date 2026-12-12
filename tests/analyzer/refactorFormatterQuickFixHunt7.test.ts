// Regression tests: round-7 formatter, refactoring, and quick-fix correctness hunt.

import { describe, expect, it } from 'vitest';
import { formatVbaModule } from '../../src/analyzer/format/formatModule';
import { inlineVariable } from '../../src/analyzer/refactor/inlineVariable';
import { encapsulateField } from '../../src/analyzer/refactor/encapsulateField';
import { implementInterface } from '../../src/analyzer/refactor/implementInterface';
import { extractMethod } from '../../src/analyzer/refactor/extractMethod';
import { extractVariable } from '../../src/analyzer/refactor/extractVariable';
import { moveToModule } from '../../src/analyzer/refactor/moveToModule';
import { introduceParameter } from '../../src/analyzer/refactor/introduceParameter';
import { resolveDiagnosticCodeActions } from '../../src/analyzer/codeActions/diagnosticCodeActions';
import { analyzeVbaModuleSource } from '../../src/vbaModuleAnalysis';
import type { VbaTextEdit } from '../../src/analyzer/refactor/types';

function applyEdits(source: string, edits: readonly VbaTextEdit[]): string {
	const sorted = [...edits].sort((a, b) => b.span.start - a.span.start);
	let out = source;
	for (const edit of sorted) {
		out = out.slice(0, edit.span.start) + edit.newText + out.slice(edit.span.end);
	}
	return out;
}

describe('Round 7 formatter, refactoring, and quick-fix correctness', () => {
	it('formatter preserves glued ^ LongLong type-declaration suffix while still spacing binary ^', () => {
		const source = [
			'#If Win64 Then',
			'Sub Test()',
			'    Dim x^',
			'    x^ = 1^',
			'    Dim y As LongLong',
			'    y = x^ + 1^',
			'    Dim p As Double',
			'    p = 2 ^ 3',
			'End Sub',
			'#End If',
			'',
		].join('\n');
		const formatted = formatVbaModule(source, { tabSize: 4, insertSpaces: true }).text;
		expect(formatted).toContain('Dim x^');
		expect(formatted).toContain('x^ = 1^');
		expect(formatted).toContain('y = x^ + 1^');
		expect(formatted).toContain('p = 2 ^ 3');
	});

	it('inlineVariable ignores .Name, !Name, Name:= and parenthesizes negative literals before ^', () => {
		const memberSrc = [
			'Sub Test(obj As Object)',
			'    Dim Value As Long',
			'    Value = 42',
			'    Debug.Print Value',
			'    Debug.Print obj.Value',
			'    Debug.Print obj!Value',
			'    Foo Value:=10',
			'End Sub',
			'',
		].join('\n');
		const offset = memberSrc.indexOf('Value As Long');
		const res = inlineVariable({ source: memberSrc, offset });
		expect(res.ok).toBe(true);
		if (res.ok) {
			const next = applyEdits(memberSrc, res.edits);
			expect(next).toContain('Debug.Print 42');
			expect(next).toContain('Debug.Print obj.Value');
			expect(next).toContain('Debug.Print obj!Value');
			expect(next).toContain('Foo Value:=10');
		}

		const powSrc = [
			'Sub Test()',
			'    Dim x As Long',
			'    x = -1',
			'    Debug.Print x ^ 2',
			'End Sub',
			'',
		].join('\n');
		const powRes = inlineVariable({ source: powSrc, offset: powSrc.indexOf('x As Long') });
		expect(powRes.ok).toBe(true);
		if (powRes.ok) {
			expect(applyEdits(powSrc, powRes.edits)).toContain('Debug.Print (-1) ^ 2');
		}
	});

	it('encapsulateField places generated Property procedures after later declarations and uses Property Let for Enum/Type', () => {
		const src = [
			'Option Explicit',
			'Public Enum Color',
			'    Red = 1',
			'End Enum',
			'Public CurrentColor As Color',
			'Private m_Other As Long',
			'',
		].join('\n');
		const res = encapsulateField({ source: src, offset: src.indexOf('CurrentColor') });
		expect(res.ok).toBe(true);
		if (res.ok) {
			const next = applyEdits(src, res.edits);
			expect(next).toContain('Public Property Let CurrentColor');
			expect(next).not.toContain('Property Set');
			expect(next).not.toContain('Set m_CurrentColor');
			expect(next.indexOf('Private m_Other As Long')).toBeLessThan(next.indexOf('Public Property Get CurrentColor'));
		}
	});

	it('implementInterface emits Get+Let+Set for Variant fields, Let for Enum fields, and cleans Static Public / inline End Sub headers', () => {
		const iface = [
			'Option Explicit',
			'Public Enum Mode',
			'    Fast = 1',
			'End Enum',
			'Public Value As Variant',
			'Public CurrentMode As Mode',
			'Static Public Sub DoWork(): End Sub',
			'',
		].join('\n');
		const impl = [
			'Option Explicit',
			'Implements IFoo',
			'',
		].join('\n');
		const res = implementInterface({
			source: impl,
			offset: impl.indexOf('IFoo'),
			moduleSources: { IFoo: iface },
		});
		expect(res.ok).toBe(true);
		if (res.ok) {
			const next = applyEdits(impl, res.edits);
			expect(next).toContain('Private Property Get IFoo_Value() As Variant');
			expect(next).toContain('Private Property Let IFoo_Value(ByVal RHS As Variant)');
			expect(next).toContain('Private Property Set IFoo_Value(ByVal RHS As Variant)');
			expect(next).toContain('Private Property Let IFoo_CurrentMode(ByVal RHS As Mode)');
			expect(next).not.toContain('Property Set IFoo_CurrentMode');
			expect(next).toContain('Private Static Sub IFoo_DoWork()');
			expect(next).not.toContain('Static Public');
			expect(next).not.toContain(': End Sub');
		}
	});

	it('extractMethod refuses Exit Sub/Function/Property and tracks line-continued self-assignments', () => {
		const exitSrc = [
			'Option Explicit',
			'Public Function Foo(ByVal x As Long) As Long',
			'    If x < 0 Then Exit Function',
			'    Foo = x',
			'End Function',
			'',
		].join('\n');
		const exitStart = exitSrc.indexOf('    If x < 0');
		const exitEnd = exitSrc.indexOf('\n    Foo = x');
		const exitRes = extractMethod({ source: exitSrc, span: { start: exitStart, end: exitEnd } });
		expect(exitRes.ok).toBe(false);

		const contSrc = [
			'Option Explicit',
			'Public Sub Test()',
			'    Dim y As Long',
			'    y = 10',
			'    y = _',
			'        y + 1',
			'    Debug.Print y',
			'End Sub',
			'',
		].join('\n');
		const contStart = contSrc.indexOf('    y = _');
		const contEnd = contSrc.indexOf('\n    Debug.Print y');
		const contRes = extractMethod({ source: contSrc, span: { start: contStart, end: contEnd } });
		expect(contRes.ok).toBe(true);
		if (contRes.ok) {
			const next = applyEdits(contSrc, contRes.edits);
			expect(next).toContain('ByRef y As Long');
		}
	});

	it('extractVariable refuses Case and ElseIf headers, moveToModule flags Private Enum members, introduceParameter refuses UDT locals, and Add Option Explicit skips VERSION/BEGIN headers', () => {
		const caseSrc = [
			'Sub Test(x As Long)',
			'    Select Case x',
			'        Case 1 + 2',
			'            Debug.Print "three"',
			'    End Select',
			'End Sub',
			'',
		].join('\n');
		const exprStart = caseSrc.indexOf('1 + 2');
		expect(extractVariable({ source: caseSrc, span: { start: exprStart, end: exprStart + 5 } }).ok).toBe(false);

		const elseIfSrc = [
			'Sub Test(x As Long)',
			'    If x > 0 Then',
			'        Debug.Print "pos"',
			'    ElseIf x + 1 < 0 Then',
			'        Debug.Print "neg"',
			'    End If',
			'End Sub',
			'',
		].join('\n');
		const eiStart = elseIfSrc.indexOf('x + 1');
		expect(extractVariable({ source: elseIfSrc, span: { start: eiStart, end: eiStart + 5 } }).ok).toBe(false);

		const moveSrc = [
			'Option Explicit',
			'Private Enum Status',
			'    StatusOk = 1',
			'End Enum',
			'Public Function Check() As Long',
			'    Check = StatusOk',
			'End Function',
			'',
		].join('\n');
		const moveRes = moveToModule({
			source: moveSrc,
			offset: moveSrc.indexOf('Check'),
			moduleName: 'M1',
			targetModuleName: 'M2',
			otherModuleSources: { M2: 'Option Explicit\n' },
		});
		expect(moveRes.ok).toBe(false);

		const udtSrc = [
			'Option Explicit',
			'Public Type Point',
			'    X As Long',
			'End Type',
			'Public Sub Draw()',
			'    Dim pt As Point',
			'    pt = GetOrigin()',
			'    Debug.Print pt.X',
			'End Sub',
			'',
		].join('\n');
		expect(introduceParameter({ source: udtSrc, offset: udtSrc.indexOf('pt As Point') }).ok).toBe(false);

		const clsSrc = [
			'VERSION 1.0 CLASS',
			'BEGIN',
			'  MultiUse = -1  \'True',
			'END',
			'Attribute VB_Name = "Class1"',
			'Sub Foo()',
			'End Sub',
			'',
		].join('\n');
		const analysis = analyzeVbaModuleSource({ source: clsSrc, moduleName: 'Class1', moduleKind: 'class' });
		const optDiag = analysis.diagnostics.find((d) => d.code === 'option-explicit-missing');
		expect(optDiag).toBeDefined();
		if (optDiag) {
			const actions = resolveDiagnosticCodeActions(clsSrc, optDiag);
			const addOpt = actions.find((a) => /Option Explicit/i.test(a.title));
			expect(addOpt).toBeDefined();
			if (addOpt) {
				const fixed = applyEdits(clsSrc, addOpt.edits);
				expect(fixed.startsWith('VERSION 1.0 CLASS')).toBe(true);
				expect(fixed.indexOf('Option Explicit')).toBeGreaterThan(fixed.indexOf('Attribute VB_Name = "Class1"'));
			}
		}
	});
});
