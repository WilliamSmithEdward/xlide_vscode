import { describe, expect, it, vi } from 'vitest';

vi.mock('vscode', async () => {
	const base = (await import('../helpers/vscodeMock')).vscodeMock();
	class CodeActionKind {
		constructor(public readonly value: string) {}
		append(part: string): CodeActionKind {
			return new CodeActionKind(this.value ? `${this.value}.${part}` : part);
		}
		contains(other: CodeActionKind): boolean {
			return this.value === other.value || other.value.startsWith(`${this.value}.`);
		}
		static readonly Empty = new CodeActionKind('');
		static readonly QuickFix = new CodeActionKind('quickfix');
		static readonly Refactor = new CodeActionKind('refactor');
		static readonly RefactorExtract = new CodeActionKind('refactor.extract');
		static readonly RefactorInline = new CodeActionKind('refactor.inline');
		static readonly RefactorRewrite = new CodeActionKind('refactor.rewrite');
		static readonly RefactorMove = new CodeActionKind('refactor.move');
		static readonly Source = new CodeActionKind('source');
	}
	class CodeAction {
		edit?: unknown;
		command?: unknown;
		constructor(public title: string, public kind?: CodeActionKind) {}
	}
	return { ...base, CodeActionKind, CodeAction };
});

import * as vscode from 'vscode';
import { VbaCodeActionProvider } from '../../src/vbaCodeActions';
import { shiftWithAutoDot } from '../../src/vbaWithAutoDot';
import { buildAgentMcpToolAnnotations } from '../../src/agentMcpServer';
import { AnalysisWorkerState } from '../../src/analysisWorkerLogic';
import { ProjectEngine, ProjectEngineError } from '../../src/projectEngine';

describe('round 6 hunt regressions', () => {
	describe('VbaCodeActionProvider refactor menu & cancellation', () => {
		const fakeDoc = {
			languageId: 'vba',
			uri: vscode.Uri.parse('xlide-vba:/book.xlsm/Module1.bas'),
			getText: () => 'Sub Foo()\n    Dim x As Long\n    x = 1 + 2\nEnd Sub\n',
			offsetAt: (pos: vscode.Position) => pos.line * 16 + pos.character,
			positionAt: (offset: number) => new vscode.Position(Math.floor(offset / 16), offset % 16),
		} as unknown as vscode.TextDocument;

		it('returns refactor actions when context.only is CodeActionKind.Refactor', () => {
			const provider = new VbaCodeActionProvider();
			const actions = provider.provideCodeActions(
				fakeDoc,
				new vscode.Range(2, 8, 2, 13),
				{ diagnostics: [], only: vscode.CodeActionKind.Refactor, triggerKind: 1 },
				{ isCancellationRequested: false } as vscode.CancellationToken,
			) as vscode.CodeAction[];

			expect(actions.length).toBeGreaterThan(0);
			expect(actions.some((a) => a.kind?.value?.startsWith('refactor'))).toBe(true);
		});

		it('returns empty immediately when token is cancelled', () => {
			const provider = new VbaCodeActionProvider();
			const actions = provider.provideCodeActions(
				fakeDoc,
				new vscode.Range(2, 8, 2, 13),
				{ diagnostics: [], only: vscode.CodeActionKind.Refactor, triggerKind: 1 },
				{ isCancellationRequested: true } as vscode.CancellationToken,
			) as vscode.CodeAction[];

			expect(actions).toEqual([]);
		});

		it('suppresses non-contextual lightbulb actions on Automatic caret moves on plain body lines', () => {
			const lines = [
				'Sub Foo()',
				'    Dim x As Long',
				'    Dim longName As String',
				'    If x > 0 Then',
				'        x = 1',
				'    Else',
				'        x = 2',
				'    End If',
				'End Sub',
			];
			const text = lines.join('\n') + '\n';
			const offsets: number[] = [];
			let acc = 0;
			for (const line of lines) {
				offsets.push(acc);
				acc += line.length + 1;
			}
			const bodyDoc = {
				languageId: 'vba',
				uri: vscode.Uri.parse('xlide-vba:/book.xlsm/Module1.bas'),
				lineCount: lines.length,
				lineAt: (i: number) => ({ text: lines[i] ?? '' }),
				getText: () => text,
				offsetAt: (pos: vscode.Position) => (offsets[pos.line] ?? 0) + pos.character,
				positionAt: (offset: number) => {
					for (let i = lines.length - 1; i >= 0; i--) {
						if (offset >= offsets[i]) { return new vscode.Position(i, offset - offsets[i]); }
					}
					return new vscode.Position(0, 0);
				},
			} as unknown as vscode.TextDocument;

			const provider = new VbaCodeActionProvider();

			// Automatic caret poll on `    Else` with no diagnostic and no selection -> no lightbulb
			const onElseAuto = provider.provideCodeActions(
				bodyDoc,
				new vscode.Range(5, 4, 5, 4),
				{ diagnostics: [], only: undefined, triggerKind: 2 },
				{ isCancellationRequested: false } as vscode.CancellationToken,
			) as vscode.CodeAction[];
			expect(onElseAuto).toEqual([]);

			// Automatic caret poll on `Sub Foo()` header -> procedure generators offered
			const onHeaderAuto = provider.provideCodeActions(
				bodyDoc,
				new vscode.Range(0, 4, 0, 4),
				{ diagnostics: [], only: undefined, triggerKind: 2 },
				{ isCancellationRequested: false } as vscode.CancellationToken,
			) as vscode.CodeAction[];
			expect(onHeaderAuto.some((a) => a.command?.command === 'xlide.generateDocComment')).toBe(true);
			expect(onHeaderAuto.some((a) => a.command?.command === 'xlide.analyzeCurrentModule')).toBe(false);
			expect(onHeaderAuto.some((a) => a.command?.command === 'xlide.refactor.moveToModule')).toBe(false);

			// Explicit Invoke (Ctrl+.) on `    Else` -> full source & refactor menu still available
			const onElseInvoke = provider.provideCodeActions(
				bodyDoc,
				new vscode.Range(5, 4, 5, 4),
				{ diagnostics: [], only: undefined, triggerKind: 1 },
				{ isCancellationRequested: false } as vscode.CancellationToken,
			) as vscode.CodeAction[];
			expect(onElseInvoke.some((a) => a.command?.command === 'xlide.analyzeCurrentModule')).toBe(true);
			expect(onElseInvoke.some((a) => a.command?.command === 'xlide.refactor.moveToModule')).toBe(true);
			expect(onElseInvoke.some((a) => a.command?.command === 'xlide.alignAsClauses')).toBe(true);
		});
	});

	describe('shiftWithAutoDot Enter at column 0', () => {
		it('shifts dot.line down when a newline is inserted at column 0 of dot.line', () => {
			const shifted = shiftWithAutoDot(
				{ line: 2, text: '    .', first: 1, last: 3, armed: true },
				{ startLine: 2, endLine: 2, startCharacter: 0, text: '\n' },
			);
			expect(shifted).toBeDefined();
			expect(shifted!.line).toBe(3);
			expect(shifted!.last).toBe(4);
		});
	});

	describe('AgentMcpServer annotations for xlide_runVbaTests', () => {
		it('marks xlide_runVbaTests as destructive and open-world', () => {
			const annotations = buildAgentMcpToolAnnotations('xlide_runVbaTests', 'Run VBA Tests');
			expect(annotations.readOnlyHint).toBe(false);
			expect(annotations.destructiveHint).toBe(true);
			expect(annotations.openWorldHint).toBe(true);
		});
	});

	describe('AnalysisWorkerState seed error resilience', () => {
		it('drops broken workbook entry without throwing on bad seed input', () => {
			const state = new AnalysisWorkerState();
			expect(() => state.handle({
				kind: 'seed',
				projectKey: 'broken-proj',
				generation: 1,
				modules: null as unknown as [],
			})).not.toThrow();
		});
	});

	describe('ProjectEngine.writeModule source validation', () => {
		it('refuses missing or non-string source instead of wiping the module', async () => {
			const engine = new ProjectEngine(
				{ extensionUri: vscode.Uri.file('/ext') } as unknown as vscode.ExtensionContext,
			);
			await expect(
				engine.call('writeModule', { path: '/nonexistent/Book.xlsm', module: 'Module1' }),
			).rejects.toThrow(ProjectEngineError);
		});
	});
});
