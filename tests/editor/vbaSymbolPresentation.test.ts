import { describe, expect, it } from 'vitest';
import { ProjectIndex } from '../../src/analyzer';
import {
	documentOutlineSymbols,
	documentOutlineSymbolsForSource,
	workspaceSymbols,
} from '../../src/vbaSymbolPresentation';

describe('VBA symbol presentation', () => {
	it('builds hierarchical document symbols from the AST project graph', () => {
		const source = [
			'Private mState As Long',
			'Public Const MaxItems As Long = 10',
			'',
			'Public Type TPoint',
			'    X As Long',
			'    Y As Long',
			'End Type',
			'',
			'Public Sub DoWork(ByVal count As Long)',
			'    Dim total As Long',
			'End Sub',
		].join('\n');

		const symbols = documentOutlineSymbolsForSource('Module1', 'standard', source);
		expect(symbols.map((symbol) => `${symbol.name}:${symbol.kind}:${symbol.detail}`)).toEqual([
			'mState:moduleVariable:Private Variable As Long',
			'MaxItems:constant:Public Const As Long',
			'TPoint:type:Public Type',
			'DoWork:sub:Public Sub',
		]);

		expect(symbols.find((symbol) => symbol.name === 'TPoint')?.children
			.map((child) => `${child.name}:${child.kind}:${child.detail}`))
			.toEqual(['X:typeField:Field As Long', 'Y:typeField:Field As Long']);
		expect(symbols.find((symbol) => symbol.name === 'DoWork')?.children
			.map((child) => `${child.name}:${child.kind}:${child.detail}`))
			.toEqual(['count:parameter:ByVal As Long', 'total:localVariable:Local As Long']);
	});

	it('uses the project workspace symbol filter without module roots', () => {
		const index = new ProjectIndex();
		index.setModule({
			moduleName: 'Invoices',
			moduleKind: 'standard',
			source: 'Public Sub InvoiceTotal()\nEnd Sub\n',
		});
		index.setModule({
			moduleName: 'Customers',
			moduleKind: 'class',
			source: 'Public Function InvoiceCaption() As String\nEnd Function\n',
		});

		const symbols = workspaceSymbols(index, 'invoice')
			.map((symbol) => `${symbol.name}:${symbol.kind}:${symbol.containerName}`);

		expect(symbols).toEqual([
			'InvoiceTotal:sub:Invoices',
			'InvoiceCaption:function:Customers',
		]);
		expect(workspaceSymbols(index, 'module')).toEqual([]);
	});

	it('keeps enum members and UDT fields nested for document outlines', () => {
		const index = new ProjectIndex();
		index.setModule({
			moduleName: 'Types',
			moduleKind: 'standard',
			source: [
				'Public Enum Status',
				'    Draft',
				'    Posted',
				'End Enum',
				'Public Type InvoiceLine',
				'    Amount As Currency',
				'End Type',
			].join('\n'),
		});

		const symbols = documentOutlineSymbols(index, 'Types');
		expect(symbols.find((symbol) => symbol.name === 'Status')?.children
			.map((child) => `${child.name}:${child.kind}:${child.containerName}`))
			.toEqual(['Draft:enumMember:Status', 'Posted:enumMember:Status']);
		expect(symbols.find((symbol) => symbol.name === 'InvoiceLine')?.children
			.map((child) => `${child.name}:${child.kind}:${child.containerName}`))
			.toEqual(['Amount:typeField:InvoiceLine']);
	});

	it('includes effective Public, Friend, and Private visibility in outline details', () => {
		const source = [
			'Const ImplicitPrivate = 1',
			'Public Const ExplicitPublic As Long = 2',
			'Sub DefaultPublic()',
			'End Sub',
			'Friend Function InternalCalc() As Long',
			'End Function',
			'Private Property Get SecretValue() As String',
			'End Property',
		].join('\n');

		const symbols = documentOutlineSymbolsForSource('Class1', 'class', source);
		expect(symbols.map((symbol) => `${symbol.name}:${symbol.visibility}:${symbol.detail}`)).toEqual([
			'ImplicitPrivate:Private:Private Const',
			'ExplicitPublic:Public:Public Const As Long',
			'DefaultPublic:Public:Public Sub',
			'InternalCalc:Friend:Friend Function As Long',
			'SecretValue:Private:Private Property Get As String',
		]);
	});

	it('includes ByVal, ByRef, Optional, default values, ParamArray, and array suffixes on parameters', () => {
		const source = [
			'Public Sub Sample(ByVal actual As Object, Optional ByVal message As String = "", ByRef total As Long, implicitRef As Document, names() As String, ParamArray rest() As Variant)',
			'    Dim buffer() As Byte',
			'End Sub',
		].join('\n');

		const symbols = documentOutlineSymbolsForSource('Module1', 'standard', source);
		expect(symbols[0].children.map((child) => `${child.name}:${child.detail}`)).toEqual([
			'actual:ByVal As Object',
			'message:Optional ByVal As String = ""',
			'total:ByRef As Long',
			'implicitRef:ByRef As Document',
			'names:ByRef As String()',
			'rest:ParamArray As Variant()',
			'buffer:Local As Byte()',
		]);
	});
});
