// Hover and signature-help provider for VBA, resolving against the shared
// editor project-context service with budgeted full-project fallbacks.
//
// Extracted verbatim from vbaMemberCompletion.ts (audit #27).

import * as vscode from 'vscode';
import { XLIDE_SCHEME } from './xlideFileSystem';
import { VBA_LANGUAGE_ID } from './languageIds';
import { analysisSourceForDocument, moduleLocationOfDocument } from './vbaDocumentLocation';
import {
	DocRegistry,
	HoverContext,
	resolveHover,
	hoverMayResolveAt,
	resolveSignatureHelp,
	findActiveCallSite,
	SignatureHelpContext,
} from './analyzer';
import { startPerformanceTrace } from './performanceTrace';
import {
	VbaEditorProjectContextService,
	toMemberCompletionContext,
	type EditorProjectContext,
} from './vbaEditorProjectContext';

const HOVER_PROJECT_CONTEXT_BUDGET_MS = 120;
const SIGNATURE_HELP_PROJECT_CONTEXT_BUDGET_MS = 150;
const HOVER_IDENT_CHAR_RE = /[\p{L}\p{M}\p{N}_$%&!#@^]/u;

/**
 * Cheap O(1) single-line gate so mouse hovers over blank lines, indentation,
 * operators/punctuation, or plain non-annotation comments return immediately
 * without copying the full module text or running the full-module lexer.
 */
export function lineMayHoverAt(lineText: string, character: number): boolean {
	if (lineText.length === 0) {
		return false;
	}
	const at = character < lineText.length ? lineText[character] : '';
	const before = character > 0 ? lineText[character - 1] : '';
	if (HOVER_IDENT_CHAR_RE.test(at) || HOVER_IDENT_CHAR_RE.test(before)) {
		return true;
	}
	// Bracketed identifiers (`[Sheet 1]`), quoted macro-name strings, or
	// comment annotations (`'@Folder`, `' @xlide-test`) can contain spaces.
	return lineText.includes('[') || lineText.includes('"') || lineText.includes('@');
}

export class VbaHoverSignatureProvider
	implements vscode.HoverProvider, vscode.SignatureHelpProvider
{
	constructor(
		private readonly _projectContext: VbaEditorProjectContextService,
		private readonly _docs?: DocRegistry,
	) {}

	async provideHover(
		document: vscode.TextDocument,
		position: vscode.Position,
		token?: vscode.CancellationToken,
	): Promise<vscode.Hover | undefined> {
		const trace = startPerformanceTrace('hover', document.uri.scheme);
		const requestVersion = document.version;
		try {
			const result = await this._provideHover(document, position, token);
			return token?.isCancellationRequested || document.isClosed || document.version !== requestVersion
				? undefined : result;
		} finally {
			trace.end(token?.isCancellationRequested ? 'canceled' : 'ok', document.uri.scheme);
		}
	}

	private async _provideHover(
		document: vscode.TextDocument,
		position: vscode.Position,
		token?: vscode.CancellationToken,
	): Promise<vscode.Hover | undefined> {
		if (token?.isCancellationRequested || document.isClosed) {
			return undefined;
		}
		if (typeof document.lineAt === 'function' && position.line < document.lineCount) {
			if (!lineMayHoverAt(document.lineAt(position.line).text, position.character)) {
				return undefined;
			}
		}
		const source = analysisSourceForDocument(document);
		const offset = document.offsetAt(position);
		if (!hoverMayResolveAt(source, offset)) { return undefined; }
		const info = await this._resolveWithProjectContext(
			document,
			source,
			HOVER_PROJECT_CONTEXT_BUDGET_MS,
			token,
			(ctx) => resolveHover(source, offset, this._hoverContext(ctx)),
		);
		if (!info) {
			return undefined;
		}
		return this._toHover(info, document);
	}

	async provideSignatureHelp(
		document: vscode.TextDocument,
		position: vscode.Position,
		token?: vscode.CancellationToken,
	): Promise<vscode.SignatureHelp | undefined> {
		const trace = startPerformanceTrace('signatureHelp', document.uri.scheme);
		const requestVersion = document.version;
		try {
			const result = await this._provideSignatureHelp(document, position, token);
			return token?.isCancellationRequested || document.isClosed || document.version !== requestVersion
				? undefined : result;
		} finally {
			trace.end(token?.isCancellationRequested ? 'canceled' : 'ok', document.uri.scheme);
		}
	}

	private async _provideSignatureHelp(
		document: vscode.TextDocument,
		position: vscode.Position,
		token?: vscode.CancellationToken,
	): Promise<vscode.SignatureHelp | undefined> {
		if (token?.isCancellationRequested || document.isClosed) {
			return undefined;
		}
		// Fast single-line pre-gate: avoid copying the full module text on
		// spaces outside active call sites (blank lines, comments, Dim/End, etc.).
		if (typeof document.lineAt === 'function' && position.line < document.lineCount) {
			const rawPrefix = document.lineAt(position.line).text.slice(0, position.character);
			const linePrefix = rawPrefix.trimStart();
			const prevContinued = position.line > 0 && document.lineAt(position.line - 1).text.trimEnd().endsWith('_');
			if (!prevContinued) {
				if (!linePrefix || linePrefix.startsWith("'") || /^Rem(?:\s|$)/i.test(linePrefix)) {
					return undefined;
				}
				if (!findActiveCallSite(rawPrefix, rawPrefix.length)) {
					return undefined;
				}
			}
		}
		const source = analysisSourceForDocument(document);
		const offset = document.offsetAt(position);
		// Spaces trigger this provider throughout ordinary code. No project
		// context can produce a call tip when the syntax has no active call.
		if (!findActiveCallSite(source, offset)) { return undefined; }
		const info = await this._resolveWithProjectContext(
			document,
			source,
			SIGNATURE_HELP_PROJECT_CONTEXT_BUDGET_MS,
			token,
			(ctx) => resolveSignatureHelp(source, offset, this._signatureHelpContext(ctx, source)),
		);
		if (!info) {
			return undefined;
		}
		const sig = new vscode.SignatureInformation(info.label);
		sig.parameters = info.parameters.map((p) => {
			const pi = new vscode.ParameterInformation(p.label);
			if (p.documentation) {
				pi.documentation = new vscode.MarkdownString(p.documentation);
			}
			return pi;
		});
		if (info.documentation) {
			sig.documentation = new vscode.MarkdownString(info.documentation);
		}
		const help = new vscode.SignatureHelp();
		help.signatures = [sig];
		help.activeSignature = 0;
		help.activeParameter = info.activeParameter;
		return help;
	}

	private _toHover(
		info: NonNullable<ReturnType<typeof resolveHover>>,
		document: vscode.TextDocument,
	): vscode.Hover {
		const md = new vscode.MarkdownString();
		md.appendCodeblock(info.signature, VBA_LANGUAGE_ID);
		if (info.documentation) {
			md.appendMarkdown('\n\n');
			md.appendMarkdown(info.documentation);
		}
		if (info.details.length > 0) {
			md.appendMarkdown('\n\n');
			md.appendMarkdown(info.details.join('  \n'));
		}
		const range = new vscode.Range(
			document.positionAt(info.span.start),
			document.positionAt(info.span.end),
		);
		return new vscode.Hover(md, range);
	}

	/**
	 * Resolves against the cheapest project context that answers: the cached
	 * one when there is one, else the module's own text, then a project
	 * context built within the budget. Undefined once the request is stale.
	 */
	private async _resolveWithProjectContext<T>(
		document: vscode.TextDocument,
		source: string,
		budgetMs: number,
		token: vscode.CancellationToken | undefined,
		resolve: (ctx: EditorProjectContext) => T | undefined,
	): Promise<T | undefined> {
		const requestVersion = document.version;
		const cached = this._projectContext.cachedEditorProjectContext(document)
			?? this._projectContext.readyEditorProjectContext?.(document);
		const hasProject = document.uri.scheme === XLIDE_SCHEME || Boolean(moduleLocationOfDocument(document));
		const fastCtx = cached ?? this._projectContext.cheapEditorProjectContext(document);
		if (!cached && hasProject) {
			this._projectContext.warmEditorProjectContext(document, source);
		}
		let info = resolve(fastCtx);
		if (!info && !cached) {
			info = resolve(this._projectContext.localEditorProjectContext(document, source));
		}
		if (!info && !cached && hasProject) {
			const build = this._projectContext.buildEditorProjectContextWithin(document, source, budgetMs);
			let cancelSub: vscode.Disposable | undefined;
			const projectCtx = token && typeof token.onCancellationRequested === 'function'
				? await Promise.race([
					build,
					new Promise<undefined>((resolve) => {
						if (token.isCancellationRequested) {
							resolve(undefined);
							return;
						}
						cancelSub = token.onCancellationRequested(() => resolve(undefined));
					}),
				]).finally(() => cancelSub?.dispose())
				: await build;
			if (token?.isCancellationRequested || document.isClosed || document.version !== requestVersion) {
				return undefined;
			}
			if (projectCtx) {
				info = resolve(projectCtx);
			}
		}
		return info;
	}

	private _hoverContext(ctx: EditorProjectContext): HoverContext {
		return {
			...toMemberCompletionContext(ctx),
			moduleName: ctx.moduleName,
			moduleKind: ctx.moduleKind,
			projectTypes: ctx.projectTypes,
			projectProcedures: ctx.projectProcedures,
			macroProcedures: ctx.macroProcedures,
			docRegistry: this._docs,
		};
	}

	private _signatureHelpContext(
		ctx: EditorProjectContext,
		source: string,
	): SignatureHelpContext {
		return {
			...toMemberCompletionContext(ctx),
			moduleName: ctx.moduleName,
			moduleSource: source,
			projectProcedures: ctx.projectProcedures,
			macroProcedures: ctx.macroProcedures,
			docRegistry: this._docs,
		};
	}
}
