// Full VS Code IntelliSense & language providers for Power Query M:
//   - Completion (Excel M stdlib namespaces & members, local let steps,
//     sibling workbook queries, inferred [Column] names, keywords, types,
//     # intrinsics)
//   - Hover (rich Markdown signature, parameter table, docs, step expression,
//     and sibling query summary)
//   - SignatureHelp (active parameter highlighting across all Excel M functions)
//   - Go to Definition & Find References & Rename (local steps + sibling queries)
//   - Document Symbols (let steps + result)
//   - Semantic Tokens
//   - Document Formatting
//   - Live Diagnostics

import '../uiI18nViewsCatalog';
import { uiT } from '../uiI18n';
import { localizedPqStepCategory } from '../vbaOutlineCore';
import * as vscode from 'vscode';
import { ProjectEngine } from '../projectEngine';
import {
	extractAppliedSteps,
	formatMIdentifier,
	unquoteMIdentifier,
	type PowerQueryStep,
} from '../vba/powerQuery/sectionParser';
import type { PowerQueryProjectListing } from '../vba/powerQuery/workbookPowerQuery';
import { hasPowerQuery, isPowerQueryExcelPath } from '../vba/powerQuery/workbookPowerQuery';
import { findMacroContainerFiles, findPowerQueryXlsxFiles } from '../macroContainerDiscovery';
import { projectIdentityKey } from '../projectIdentity';
import {
	M_KEYWORDS_LIST,
	M_PRIMITIVE_TYPES,
	M_STDLIB_BY_NAME,
	M_STDLIB_BY_NAMESPACE,
	M_STDLIB_ENTRIES,
	M_STDLIB_NAMESPACES,
	type MLibraryEntry,
} from './mStdLib';
import {
	analyzeMFormula,
	computeMFoldingRanges,
	findMIdentifierOccurrences,
	formatMFormula,
	inferKnownColumns,
	resolveMCallAtOffset,
	tokenizeM,
	type MToken,
} from './mLanguage';
import {
	decodePowerQueryUri,
	encodePowerQueryUri,
	isPowerQueryDocument,
	POWER_QUERY_LANGUAGE_ID,
	XLIDE_PQ_SCHEME,
} from './pqFileSystem';

const PQ_DOCUMENT_SELECTOR: vscode.DocumentSelector = [
	{ language: POWER_QUERY_LANGUAGE_ID },
	{ scheme: XLIDE_PQ_SCHEME },
];

const SEMANTIC_TOKEN_TYPES = [
	'namespace',
	'function',
	'variable',
	'type',
	'keyword',
	'property',
	'macro',
] as const;

const SEMANTIC_LEGEND = new vscode.SemanticTokensLegend([...SEMANTIC_TOKEN_TYPES], []);

function entryHoverMarkdown(entry: MLibraryEntry): vscode.MarkdownString {
	const md = new vscode.MarkdownString();
	md.appendCodeblock(entry.signature, 'powerquery');
	md.appendMarkdown(`\n${entry.documentation}\n`);
	if (entry.parameters.length > 0) {
		md.appendMarkdown(`\n**${uiT('ui.views.pq.parametersHeading')}**\n`);
		for (const p of entry.parameters) {
			const opt = p.optional ? `*${uiT('ui.views.pq.optionalTag')}* ` : '';
			md.appendMarkdown(`- \`${p.name}\` ${opt}(\`${p.type}\`)\n`);
		}
	}
	return md;
}

interface ParsedMDocumentCache {
	version: number;
	tokens: MToken[];
	steps?: PowerQueryStep[];
	columns?: string[];
}

function isOffsetInsideCommentOrString(tokens: readonly MToken[], offset: number): boolean {
	let lo = 0;
	let hi = tokens.length - 1;
	while (lo <= hi) {
		const mid = (lo + hi) >>> 1;
		const tok = tokens[mid];
		if (offset < tok.start) {
			hi = mid - 1;
		} else if (offset >= tok.end) {
			lo = mid + 1;
		} else {
			return tok.kind === 'comment' || tok.kind === 'string';
		}
	}
	return false;
}

function wordAtPosition(
	document: vscode.TextDocument,
	position: vscode.Position,
	tokens: readonly MToken[],
): {
	word: string;
	range: vscode.Range;
} | undefined {
	if (isOffsetInsideCommentOrString(tokens, document.offsetAt(position))) {
		return undefined;
	}
	const line = document.lineAt(position.line).text;
	const col = position.character;

	// Check quoted identifier #"..."
	const quotedRe = /#"(?:""|[^"])*"/g;
	let qm: RegExpExecArray | null;
	while ((qm = quotedRe.exec(line)) !== null) {
		if (col >= qm.index && col <= qm.index + qm[0].length) {
			return {
				word: qm[0],
				range: new vscode.Range(position.line, qm.index, position.line, qm.index + qm[0].length),
			};
		}
	}

	// Check qualified identifier (`Table.SelectRows`), intrinsic (`#table`), or bare identifier
	const identRe = /#[A-Za-z_][A-Za-z0-9_]*|[A-Za-z_][A-Za-z0-9_]*(?:\.[A-Za-z_][A-Za-z0-9_]*)*/g;
	let im: RegExpExecArray | null;
	while ((im = identRe.exec(line)) !== null) {
		if (col >= im.index && col <= im.index + im[0].length) {
			return {
				word: im[0],
				range: new vscode.Range(position.line, im.index, position.line, im.index + im[0].length),
			};
		}
	}
	return undefined;
}

function buildStaticCompletionCatalog(): {
	nsItems: vscode.CompletionItem[];
	nsMemberItems: Map<string, vscode.CompletionItem[]>;
	intrinsicItems: vscode.CompletionItem[];
	stdlibItems: vscode.CompletionItem[];
	keywordItems: vscode.CompletionItem[];
	typeItems: vscode.CompletionItem[];
} {
	const nsItems: vscode.CompletionItem[] = M_STDLIB_NAMESPACES.map((ns) => {
		const count = M_STDLIB_BY_NAMESPACE.get(ns)?.length ?? 0;
		const item = new vscode.CompletionItem(ns, vscode.CompletionItemKind.Module);
		item.detail = uiT('ui.views.pq.namespaceDetail', { count });
		item.sortText = `2_${ns}`;
		return item;
	});

	const nsMemberItems = new Map<string, vscode.CompletionItem[]>();
	for (const [ns, members] of M_STDLIB_BY_NAMESPACE) {
		nsMemberItems.set(
			ns,
			members.map((entry) => {
				const item = new vscode.CompletionItem(
					entry.member,
					entry.kind === 'function'
						? vscode.CompletionItemKind.Method
						: entry.kind === 'type'
							? vscode.CompletionItemKind.TypeParameter
							: vscode.CompletionItemKind.EnumMember,
				);
				item.detail = entry.signature;
				item.documentation = entryHoverMarkdown(entry);
				item.sortText = `0_${entry.member}`;
				return item;
			}),
		);
	}

	const intrinsicItems = M_STDLIB_ENTRIES
		.filter((e) => e.name.startsWith('#'))
		.map((entry) => {
			const item = new vscode.CompletionItem(entry.name, vscode.CompletionItemKind.Keyword);
			item.detail = entry.signature;
			item.documentation = entryHoverMarkdown(entry);
			item.insertText = entry.name;
			return item;
		});

	const stdlibItems = M_STDLIB_ENTRIES.map((entry) => {
		const item = new vscode.CompletionItem(
			entry.name,
			entry.kind === 'function'
				? vscode.CompletionItemKind.Function
				: entry.kind === 'type'
					? vscode.CompletionItemKind.TypeParameter
					: vscode.CompletionItemKind.Constant,
		);
		item.detail = entry.signature;
		item.documentation = entryHoverMarkdown(entry);
		item.sortText = `3_${entry.name}`;
		return item;
	});

	const keywordItems = M_KEYWORDS_LIST.map((kw) => {
		const item = new vscode.CompletionItem(kw, vscode.CompletionItemKind.Keyword);
		item.sortText = `4_${kw}`;
		return item;
	});

	const typeItems = M_PRIMITIVE_TYPES.map((ty) => {
		const item = new vscode.CompletionItem(ty, vscode.CompletionItemKind.TypeParameter);
		item.detail = uiT('ui.views.pq.primitiveTypeDetail');
		item.sortText = `4_${ty}`;
		return item;
	});

	return { nsItems, nsMemberItems, intrinsicItems, stdlibItems, keywordItems, typeItems };
}

export function registerPowerQueryLanguageProviders(
	bridge: ProjectEngine,
	options?: {
		onDidSaveQuery?: vscode.Event<{ projectPath: string; queryName: string }>;
		onDidNotifyQueryChanged?: vscode.Event<{ projectPath: string; queryName: string }>;
	},
): vscode.Disposable[] {
	const disposables: vscode.Disposable[] = [];
	const diagnostics = vscode.languages.createDiagnosticCollection('xlide-powerquery');
	disposables.push(diagnostics);

	let cachedStaticCatalog: ReturnType<typeof buildStaticCompletionCatalog> | undefined;
	let cachedStaticCatalogStamp: string | undefined;
	const getStaticCatalog = (): ReturnType<typeof buildStaticCompletionCatalog> => {
		const stamp = `${uiT('ui.views.pq.namespaceDetail', { count: 0 })}|${uiT('ui.views.pq.parametersHeading')}|${uiT('ui.views.pq.optionalTag')}|${uiT('ui.views.pq.primitiveTypeDetail')}`;
		if (!cachedStaticCatalog || cachedStaticCatalogStamp !== stamp) {
			cachedStaticCatalog = buildStaticCompletionCatalog();
			cachedStaticCatalogStamp = stamp;
		}
		return cachedStaticCatalog;
	};
	const parseCache = new Map<string, ParsedMDocumentCache>();
	const getParsedDoc = (document: vscode.TextDocument): ParsedMDocumentCache => {
		const key = document.uri.toString();
		const cached = parseCache.get(key);
		if (cached && cached.version === document.version) {
			return cached;
		}
		const entry: ParsedMDocumentCache = {
			version: document.version,
			tokens: tokenizeM(document.getText()),
		};
		parseCache.set(key, entry);
		return entry;
	};
	const getDocSteps = (document: vscode.TextDocument): PowerQueryStep[] => {
		const entry = getParsedDoc(document);
		if (!entry.steps) {
			entry.steps = extractAppliedSteps(document.getText());
		}
		return entry.steps;
	};
	const getDocColumns = (document: vscode.TextDocument): string[] => {
		const entry = getParsedDoc(document);
		if (!entry.columns) {
			entry.columns = inferKnownColumns(document.getText());
		}
		return entry.columns;
	};

	// Small cached lookup of sibling queries per workbook path with in-flight deduplication
	const MAX_SIBLING_CACHE = 32;
	const siblingCache = new Map<string, { at: number; listing: PowerQueryProjectListing }>();
	const siblingInFlight = new Map<string, Promise<PowerQueryProjectListing | undefined>>();
	const setSiblingCache = (key: string, listing: PowerQueryProjectListing): void => {
		siblingCache.delete(key);
		siblingCache.set(key, { at: Date.now(), listing });
		while (siblingCache.size > MAX_SIBLING_CACHE) {
			const oldest = siblingCache.keys().next().value;
			if (oldest === undefined) { break; }
			siblingCache.delete(oldest);
		}
	};
	const refreshSiblingListing = (projectPath: string): Promise<PowerQueryProjectListing | undefined> => {
		const key = projectIdentityKey(projectPath);
		const pending = siblingInFlight.get(key);
		if (pending) { return pending; }
		const req = bridge.call<PowerQueryProjectListing>('listPowerQueries', { path: projectPath })
			.then((listing) => {
				setSiblingCache(key, listing);
				return listing;
			})
			.catch(() => undefined)
			.finally(() => {
				siblingInFlight.delete(key);
			});
		siblingInFlight.set(key, req);
		return req;
	};
	const getSiblingListing = async (projectPath: string): Promise<PowerQueryProjectListing | undefined> => {
		const key = projectIdentityKey(projectPath);
		const cached = siblingCache.get(key);
		if (cached && Date.now() - cached.at < 3000) {
			return cached.listing;
		}
		return refreshSiblingListing(projectPath);
	};
	const getCachedSiblingListing = (projectPath: string): { listing?: PowerQueryProjectListing; isStale: boolean } => {
		const key = projectIdentityKey(projectPath);
		const cached = siblingCache.get(key);
		if (!cached) {
			void refreshSiblingListing(projectPath);
			return { listing: undefined, isStale: true };
		}
		if (Date.now() - cached.at >= 3000) {
			void refreshSiblingListing(projectPath);
			return { listing: cached.listing, isStale: true };
		}
		return { listing: cached.listing, isStale: false };
	};

	const offsetToPos = (text: string, offset: number): vscode.Position => {
		const clamped = Math.max(0, Math.min(offset, text.length));
		let line = 0;
		let lastLineStart = 0;
		for (let i = 0; i < clamped; i++) {
			if (text.charCodeAt(i) === 10) {
				line++;
				lastLineStart = i + 1;
			}
		}
		return new vscode.Position(line, clamped - lastLineStart);
	};

	const diagnosticsFromFormula = (formula: string, doc?: vscode.TextDocument): vscode.Diagnostic[] => {
		const findings = analyzeMFormula(formula);
		return findings.map((f) => {
			const endOffset = Math.max(f.end, f.start + 1);
			const start = doc ? doc.positionAt(f.start) : offsetToPos(formula, f.start);
			const end = doc ? doc.positionAt(endOffset) : offsetToPos(formula, endOffset);
			const severity = f.severity === 'error'
				? vscode.DiagnosticSeverity.Error
				: f.severity === 'warning'
					? vscode.DiagnosticSeverity.Warning
					: vscode.DiagnosticSeverity.Information;
			const d = new vscode.Diagnostic(new vscode.Range(start, end), f.message, severity);
			d.source = 'XLIDE/PowerQuery';
			d.code = f.code;
			return d;
		});
	};

	const diagTimers = new Map<string, ReturnType<typeof setTimeout>>();
	const publishedUrisByProject = new Map<string, Set<string>>();
	const analyzeInFlight = new Map<string, { rerun: boolean }>();
	let disposed = false;

	const refreshDiagnostics = (doc: vscode.TextDocument): void => {
		if (!isPowerQueryDocument(doc)) {
			return;
		}
		diagnostics.set(doc.uri, diagnosticsFromFormula(doc.getText(), doc));
	};
	const scheduleDiagnostics = (doc: vscode.TextDocument): void => {
		if (!isPowerQueryDocument(doc)) { return; }
		const key = doc.uri.toString();
		const prev = diagTimers.get(key);
		if (prev !== undefined) { clearTimeout(prev); }
		diagTimers.set(key, setTimeout(() => {
			diagTimers.delete(key);
			refreshDiagnostics(doc);
		}, 120));
	};

	const clearPublishedForProject = (projectKey: string): void => {
		const prevUris = publishedUrisByProject.get(projectKey);
		if (!prevUris) { return; }
		for (const oldUriKey of prevUris) {
			diagnostics.delete(vscode.Uri.parse(oldUriKey));
		}
		publishedUrisByProject.delete(projectKey);
	};

	const analyzeWorkbookPowerQueries = async (filePath: string): Promise<void> => {
		if (disposed || !isPowerQueryExcelPath(filePath)) {
			return;
		}
		const projectKey = projectIdentityKey(filePath);
		const existing = analyzeInFlight.get(projectKey);
		if (existing) {
			existing.rerun = true;
			return;
		}
		const state = { rerun: false };
		analyzeInFlight.set(projectKey, state);
		try {
			do {
				state.rerun = false;
				if (disposed) { return; }
				let batch: (PowerQueryProjectListing & { formulas?: Record<string, string> }) | undefined;
				try {
					batch = await bridge.call<PowerQueryProjectListing & { formulas?: Record<string, string> }>(
						'readAllPowerQueries',
						{ path: filePath },
					);
				} catch {
					// Fallback for mock bridges that only implement listPowerQueries/readPowerQuery.
					batch = await refreshSiblingListing(filePath);
				}
				if (disposed || !batch) {
					return;
				}
				siblingCache.set(projectKey, {
					at: Date.now(),
					listing: {
						hasDataMashup: batch.hasDataMashup,
						sectionName: batch.sectionName,
						queries: batch.queries,
						groups: batch.groups,
					},
				});
				if (!batch.hasDataMashup || batch.queries.length === 0) {
					clearPublishedForProject(projectKey);
					continue;
				}
				const prevUris = publishedUrisByProject.get(projectKey) ?? new Set<string>();
				const nextUris = new Set<string>();
				const dirtyOpenKeys = new Set<string>();
				for (const d of vscode.workspace.textDocuments) {
					if (d.isDirty && d.uri.scheme === XLIDE_PQ_SCHEME) {
						const dec = decodePowerQueryUri(d.uri);
						if (dec) {
							dirtyOpenKeys.add(`${projectIdentityKey(dec.projectPath)}::${dec.queryName.toLowerCase()}`);
						}
					}
				}

				for (const q of batch.queries) {
					if (disposed) { return; }
					const uri = encodePowerQueryUri(filePath, q.name);
					const uriKey = uri.toString();
					nextUris.add(uriKey);
					if (dirtyOpenKeys.has(`${projectKey}::${q.name.toLowerCase()}`)) {
						continue;
					}
					try {
						let formula = batch.formulas?.[q.name];
						if (formula === undefined) {
							const read = await bridge.call<{ formula: string }>('readPowerQuery', { path: filePath, query: q.name });
							if (disposed) { return; }
							formula = read.formula;
						}
						const vsDiags = diagnosticsFromFormula(formula);
						if (vsDiags.length > 0) {
							diagnostics.set(uri, vsDiags);
						} else {
							diagnostics.delete(uri);
						}
					} catch {
						// Skip unreadable query; opening it directly will surface errors.
					}
				}
				for (const oldUriKey of prevUris) {
					if (!nextUris.has(oldUriKey)) {
						diagnostics.delete(vscode.Uri.parse(oldUriKey));
					}
				}
				publishedUrisByProject.set(projectKey, nextUris);
			} while (state.rerun && !disposed);
		} finally {
			analyzeInFlight.delete(projectKey);
		}
	};

	const scanWorkspacePowerQueries = async (): Promise<void> => {
		if (disposed) { return; }
		try {
			const [macroUris, pqXlsxUris] = await Promise.all([
				findMacroContainerFiles(),
				findPowerQueryXlsxFiles(),
			]);
			if (disposed) { return; }
			const seen = new Set<string>();
			const candidates: string[] = [];
			// `findPowerQueryXlsxFiles()` already verified DataMashup asynchronously;
			// skip redundant synchronous `hasPowerQuery` disk reads for those `.xlsx` files.
			for (const uri of pqXlsxUris) {
				const filePath = uri.fsPath;
				if (!isPowerQueryExcelPath(filePath)) { continue; }
				const key = projectIdentityKey(filePath);
				if (seen.has(key)) { continue; }
				seen.add(key);
				candidates.push(filePath);
			}
			for (const uri of macroUris) {
				const filePath = uri.fsPath;
				if (!isPowerQueryExcelPath(filePath)) { continue; }
				const key = projectIdentityKey(filePath);
				if (seen.has(key)) { continue; }
				seen.add(key);
				if (hasPowerQuery(filePath)) {
					candidates.push(filePath);
				}
			}
			for (const filePath of candidates) {
				if (disposed) { return; }
				await analyzeWorkbookPowerQueries(filePath);
			}
		} catch {
			// Best-effort background scan; opening a query still analyzes live.
		}
	};

	// Live diagnostics on open/edit/close + proactive workspace scan
	for (const doc of vscode.workspace.textDocuments) {
		refreshDiagnostics(doc);
	}
	const startupScanTimer = setTimeout(() => {
		void scanWorkspacePowerQueries();
	}, 300);
	(startupScanTimer as unknown as { unref?: () => void }).unref?.();

	disposables.push(
		vscode.workspace.onDidOpenTextDocument(refreshDiagnostics),
		vscode.workspace.onDidChangeTextDocument((e) => {
			if (e.contentChanges.length === 0) { return; }
			scheduleDiagnostics(e.document);
		}),
		...(options?.onDidSaveQuery
			? [options.onDidSaveQuery(({ projectPath }) => {
				siblingCache.delete(projectIdentityKey(projectPath));
				void analyzeWorkbookPowerQueries(projectPath);
			})]
			: [vscode.workspace.onDidSaveTextDocument((doc) => {
				if (doc.uri.scheme === XLIDE_PQ_SCHEME) {
					const decoded = decodePowerQueryUri(doc.uri);
					if (decoded) {
						siblingCache.delete(projectIdentityKey(decoded.projectPath));
						void analyzeWorkbookPowerQueries(decoded.projectPath);
					}
				}
			})]),
		...(options?.onDidNotifyQueryChanged
			? [options.onDidNotifyQueryChanged(({ projectPath }) => {
				siblingCache.delete(projectIdentityKey(projectPath));
				void analyzeWorkbookPowerQueries(projectPath);
			})]
			: []),
		vscode.workspace.onDidCloseTextDocument((doc) => {
			const key = doc.uri.toString();
			parseCache.delete(key);
			const prev = diagTimers.get(key);
			if (prev !== undefined) {
				clearTimeout(prev);
				diagTimers.delete(key);
			}
			if (doc.uri.scheme === XLIDE_PQ_SCHEME) {
				const decoded = decodePowerQueryUri(doc.uri);
				if (decoded) {
					void analyzeWorkbookPowerQueries(decoded.projectPath);
					return;
				}
			}
			diagnostics.delete(doc.uri);
		}),
		new vscode.Disposable(() => {
			disposed = true;
			clearTimeout(startupScanTimer);
			for (const timer of diagTimers.values()) { clearTimeout(timer); }
			diagTimers.clear();
			parseCache.clear();
			siblingCache.clear();
			siblingInFlight.clear();
			analyzeInFlight.clear();
			publishedUrisByProject.clear();
		}),
	);

	// 1. Completion Provider (never blocks on workbook loading; returns cached/local items immediately)
	disposables.push(
		vscode.languages.registerCompletionItemProvider(
			PQ_DOCUMENT_SELECTOR,
			{
				provideCompletionItems(document, position) {
					const parsed = getParsedDoc(document);
					const offset = document.offsetAt(position);
					if (isOffsetInsideCommentOrString(parsed.tokens, offset)) {
						return undefined;
					}
					const staticCatalog = getStaticCatalog();
					const linePrefix = document.lineAt(position.line).text.slice(0, position.character);

					const cloneWithRange = (
						src: readonly vscode.CompletionItem[],
						range: vscode.Range,
					): vscode.CompletionItem[] => src.map((base) => {
						const copy = new vscode.CompletionItem(base.label, base.kind);
						copy.detail = base.detail;
						copy.documentation = base.documentation;
						copy.insertText = base.insertText;
						copy.filterText = base.filterText;
						copy.sortText = base.sortText;
						copy.range = range;
						return copy;
					});

					// Case A: Member completion after `Namespace.` (e.g. `Table.`)
					const dotMatch = /\b([A-Z][A-Za-z0-9]*)\.([A-Za-z0-9_]*)$/.exec(linePrefix);
					if (dotMatch) {
						const memberItems = staticCatalog.nsMemberItems.get(dotMatch[1]);
						if (memberItems) {
							const replaceRange = new vscode.Range(
								position.line,
								position.character - dotMatch[2].length,
								position.line,
								position.character,
							);
							return cloneWithRange(memberItems, replaceRange);
						}
					}

					// Case B: Column completion inside `[...`
					const colMatch = /\[([A-Za-z0-9_ ]*)$/.exec(linePrefix);
					if (colMatch) {
						const cols = getDocColumns(document);
						const replaceRange = new vscode.Range(
							position.line,
							position.character - colMatch[1].length,
							position.line,
							position.character,
						);
						return cols.map((col) => {
							const item = new vscode.CompletionItem(col, vscode.CompletionItemKind.Field);
							item.detail = uiT('ui.views.pq.tableColumnDetail');
							item.range = replaceRange;
							item.sortText = `0_${col}`;
							return item;
						});
					}

					// Case C: `#` intrinsics (`#table`, `#date`, `#shared`, ...)
					const hashMatch = /#([A-Za-z]*)$/.exec(linePrefix);
					if (hashMatch) {
						const replaceRange = new vscode.Range(
							position.line,
							position.character - hashMatch[0].length,
							position.line,
							position.character,
						);
						return cloneWithRange(staticCatalog.intrinsicItems, replaceRange);
					}

					const quotedMatch = /#"[^"]*$/.exec(linePrefix);
					const quotedRange = quotedMatch
						? new vscode.Range(
							position.line,
							position.character - quotedMatch[0].length,
							position.line,
							position.character,
						)
						: undefined;

					const items: vscode.CompletionItem[] = [];

					// Local `let` steps defined before the caret (highest priority)
					const steps = getDocSteps(document);
					for (const step of steps) {
						if (step.startOffset >= offset) { continue; }
						const insert = formatMIdentifier(step.name);
						const item = new vscode.CompletionItem(step.name, vscode.CompletionItemKind.Variable);
						item.insertText = insert;
						item.filterText = `${step.name} ${insert}`;
						item.detail = uiT('ui.views.pq.stepDetail', { expression: step.expression.slice(0, 60) });
						item.sortText = `0_${step.name}`;
						if (quotedRange) { item.range = quotedRange; }
						items.push(item);
					}

					// Sibling Power Queries in the same workbook (non-blocking: use cached immediately, refresh in background)
					let isIncomplete = false;
					const decoded = decodePowerQueryUri(document.uri);
					if (decoded) {
						const { listing, isStale } = getCachedSiblingListing(decoded.projectPath);
						if (!listing && isStale) {
							isIncomplete = true;
						}
						if (listing) {
							for (const q of listing.queries) {
								if (q.name.toLowerCase() === decoded.queryName.toLowerCase()) { continue; }
								const insert = formatMIdentifier(q.name);
								const item = new vscode.CompletionItem(
									q.name,
									q.isFunction
										? vscode.CompletionItemKind.Function
										: q.isParameter
											? vscode.CompletionItemKind.Constant
											: vscode.CompletionItemKind.Reference,
								);
								item.insertText = insert;
								item.filterText = `${q.name} ${insert}`;
								item.detail = q.description
									? uiT('ui.views.pq.workbookQueryWithDescDetail', { description: q.description })
									: uiT('ui.views.pq.workbookQueryStepsDetail', { count: q.stepCount });
								item.sortText = `1_${q.name}`;
								if (quotedRange) { item.range = quotedRange; }
								items.push(item);
							}
						}
					}

					// Prebuilt static stdlib, namespaces, keywords, and primitive types
					items.push(
						...staticCatalog.nsItems,
						...staticCatalog.stdlibItems,
						...staticCatalog.keywordItems,
						...staticCatalog.typeItems,
					);

					return isIncomplete ? new vscode.CompletionList(items, true) : items;
				},
			},
			'.', '[', '#',
		),
	);

	// 2. Hover Provider (non-blocking: uses cached document parse & cached sibling listing)
	disposables.push(
		vscode.languages.registerHoverProvider(PQ_DOCUMENT_SELECTOR, {
			provideHover(document, position) {
				const parsed = getParsedDoc(document);
				const hit = wordAtPosition(document, position, parsed.tokens);
				if (!hit) { return undefined; }

				// Standard library lookup
				const std = M_STDLIB_BY_NAME.get(hit.word);
				if (std) {
					return new vscode.Hover(entryHoverMarkdown(std), hit.range);
				}

				// Namespace hover
				const nsEntries = M_STDLIB_BY_NAMESPACE.get(hit.word);
				if (nsEntries) {
					const md = new vscode.MarkdownString();
					md.appendMarkdown(`${uiT('ui.views.pq.namespaceHoverHeader', { name: hit.word, count: nsEntries.length })}\n\n`);
					md.appendMarkdown(nsEntries.slice(0, 8).map((e) => `\`${e.name}\``).join(', ') + (nsEntries.length > 8 ? ', ...' : ''));
					return new vscode.Hover(md, hit.range);
				}

				// Local `let` step hover
				const unquoted = unquoteMIdentifier(hit.word);
				const steps = getDocSteps(document);
				const step = steps.find((s) => s.name === unquoted);
				if (step) {
					const md = new vscode.MarkdownString();
					md.appendMarkdown(`${uiT('ui.views.pq.appliedStepHoverHeader', { name: step.name, line: step.line + 1 })}\n`);
					md.appendCodeblock(`${step.rawName} = ${step.expression}`, 'powerquery');
					return new vscode.Hover(md, hit.range);
				}

				// Sibling workbook query hover (non-blocking: use cached listing immediately, refresh in background)
				const decoded = decodePowerQueryUri(document.uri);
				if (decoded) {
					const { listing } = getCachedSiblingListing(decoded.projectPath);
					const sibling = listing?.queries.find((q) => q.name.toLowerCase() === unquoted.toLowerCase());
					if (sibling) {
						const md = new vscode.MarkdownString();
						md.appendMarkdown(`${uiT('ui.views.pq.workbookQueryHoverHeader', { name: sibling.name })}\n\n`);
						if (sibling.description) {
							md.appendMarkdown(`${sibling.description}\n\n`);
						}
						md.appendMarkdown(uiT('ui.views.pq.workbookQueryHoverMeta', { count: sibling.stepCount, load: sibling.fillObjectType }));
						return new vscode.Hover(md, hit.range);
					}
				}
				return undefined;
			},
		}),
	);

	// 3. Signature Help Provider
	disposables.push(
		vscode.languages.registerSignatureHelpProvider(
			PQ_DOCUMENT_SELECTOR,
			{
				provideSignatureHelp(document, position) {
					const ctx = resolveMCallAtOffset(document.getText(), document.offsetAt(position));
					if (!ctx?.entry || ctx.entry.parameters.length === 0) {
						return undefined;
					}
					const sig = new vscode.SignatureInformation(ctx.entry.signature, new vscode.MarkdownString(ctx.entry.documentation));
					sig.parameters = ctx.entry.parameters.map((p) => {
						const label = `${p.optional ? 'optional ' : ''}${p.name} as ${p.type}`;
						return new vscode.ParameterInformation(label);
					});
					const help = new vscode.SignatureHelp();
					help.signatures = [sig];
					help.activeSignature = 0;
					help.activeParameter = Math.min(ctx.activeParameter, Math.max(0, sig.parameters.length - 1));
					return help;
				},
			},
			'(', ',',
		),
	);

	// 4. Definition Provider (local step or sibling query)
	disposables.push(
		vscode.languages.registerDefinitionProvider(PQ_DOCUMENT_SELECTOR, {
			async provideDefinition(document, position) {
				const hit = wordAtPosition(document, position, getParsedDoc(document).tokens);
				if (!hit) { return undefined; }
				const name = unquoteMIdentifier(hit.word);
				const steps = getDocSteps(document);
				const step = steps.find((s) => s.name === name);
				if (step) {
					const pos = document.positionAt(step.startOffset);
					return new vscode.Location(document.uri, new vscode.Range(pos, document.positionAt(step.startOffset + step.rawName.length)));
				}
				const decoded = decodePowerQueryUri(document.uri);
				if (decoded) {
					const listing = await getSiblingListing(decoded.projectPath);
					const sibling = listing?.queries.find((q) => q.name.toLowerCase() === name.toLowerCase());
					if (sibling) {
						return new vscode.Location(
							encodePowerQueryUri(decoded.projectPath, sibling.name),
							new vscode.Position(0, 0),
						);
					}
				}
				return undefined;
			},
		}),
	);

	// 5. Reference Provider (local step occurrences)
	disposables.push(
		vscode.languages.registerReferenceProvider(PQ_DOCUMENT_SELECTOR, {
			provideReferences(document, position) {
				const hit = wordAtPosition(document, position, getParsedDoc(document).tokens);
				if (!hit) { return []; }
				const name = unquoteMIdentifier(hit.word);
				return findMIdentifierOccurrences(document.getText(), name).map(
					(occ) => new vscode.Location(document.uri, new vscode.Range(document.positionAt(occ.start), document.positionAt(occ.end))),
				);
			},
		}),
	);

	// 6. Rename Provider (local step rename with prepareRename)
	disposables.push(
		vscode.languages.registerRenameProvider(PQ_DOCUMENT_SELECTOR, {
			prepareRename(document, position) {
				const hit = wordAtPosition(document, position, getParsedDoc(document).tokens);
				if (!hit) {
					throw new Error(uiT('ui.views.pq.cannotRenameSymbol'));
				}
				const name = unquoteMIdentifier(hit.word);
				const steps = getDocSteps(document);
				if (!steps.some((s) => s.name === name)) {
					throw new Error(uiT('ui.views.pq.onlyLocalStepsCanBeRenamed'));
				}
				return { range: hit.range, placeholder: name };
			},
			provideRenameEdits(document, position, newName) {
				const hit = wordAtPosition(document, position, getParsedDoc(document).tokens);
				if (!hit) { return undefined; }
				const oldName = unquoteMIdentifier(hit.word);
				const steps = getDocSteps(document);
				if (!steps.some((s) => s.name === oldName)) {
					return undefined;
				}
				const cleaned = unquoteMIdentifier(newName.trim()).trim();
				if (!cleaned) {
					return undefined;
				}
				if (cleaned !== oldName && steps.some((s) => s.name === cleaned)) {
					throw new Error(uiT('ui.views.pq.stepAlreadyExists', { name: cleaned }));
				}
				const replacement = formatMIdentifier(cleaned);
				const edit = new vscode.WorkspaceEdit();
				for (const occ of findMIdentifierOccurrences(document.getText(), oldName)) {
					edit.replace(
						document.uri,
						new vscode.Range(document.positionAt(occ.start), document.positionAt(occ.end)),
						replacement,
					);
				}
				return edit;
			},
		}),
	);

	// 7. Document Symbol Provider (Applied Steps for native Outline & Breadcrumbs)
	disposables.push(
		vscode.languages.registerDocumentSymbolProvider(PQ_DOCUMENT_SELECTOR, {
			provideDocumentSymbols(document) {
				const steps = getDocSteps(document);
				return steps.map((step) => {
					const start = document.positionAt(step.startOffset);
					const end = document.positionAt(step.endOffset);
					const selEnd = document.positionAt(step.startOffset + step.rawName.length);
					const categoryLabel = localizedPqStepCategory(step.category);
					return new vscode.DocumentSymbol(
						step.name || step.rawName || uiT('ui.views.pq.unnamedStep'),
						step.isResult
							? uiT('ui.views.outline.pqResultDetail', { category: categoryLabel })
							: categoryLabel,
						step.isResult ? vscode.SymbolKind.Interface : vscode.SymbolKind.Variable,
						new vscode.Range(start, end),
						new vscode.Range(start, selEnd),
					);
				});
			},
		}),
	);

	// 8. Semantic Tokens Provider
	disposables.push(
		vscode.languages.registerDocumentSemanticTokensProvider(
			PQ_DOCUMENT_SELECTOR,
			{
				provideDocumentSemanticTokens(document) {
					const builder = new vscode.SemanticTokensBuilder(SEMANTIC_LEGEND);
					const parsed = getParsedDoc(document);
					const tokens = parsed.tokens;
					const stepNames = new Set(getDocSteps(document).map((s) => s.name));
					for (let i = 0; i < tokens.length; i++) {
						const tok = tokens[i];
						let typeIdx = -1;
						if (tok.kind === 'intrinsic') {
							typeIdx = 6; // macro
						} else if (tok.kind === 'ident' && M_STDLIB_BY_NAMESPACE.has(tok.text) && tokens[i + 1]?.text === '.') {
							typeIdx = 0; // namespace
						} else if (tok.kind === 'ident' && tokens[i - 1]?.text === '.' && tokens[i - 2]?.kind === 'ident' && M_STDLIB_BY_NAMESPACE.has(tokens[i - 2].text)) {
							const entry = M_STDLIB_BY_NAME.get(`${tokens[i - 2].text}.${tok.text}`);
							typeIdx = entry?.kind === 'type' ? 3 : 1; // type or function
						} else if (
							(tok.kind === 'ident' || tok.kind === 'quotedIdent')
							&& tokens[i - 1]?.text !== '.'
							&& tokens[i - 1]?.text !== '['
							&& stepNames.has(unquoteMIdentifier(tok.text))
						) {
							typeIdx = 2; // variable (applied step)
						}
						if (typeIdx >= 0) {
							const pos = document.positionAt(tok.start);
							const endPos = document.positionAt(tok.end);
							if (pos.line === endPos.line) {
								builder.push(pos.line, pos.character, endPos.character - pos.character, typeIdx, 0);
							}
						}
					}
					return builder.build();
				},
			},
			SEMANTIC_LEGEND,
		),
	);

	// 9. Document Formatting Provider
	disposables.push(
		vscode.languages.registerDocumentFormattingEditProvider(PQ_DOCUMENT_SELECTOR, {
			provideDocumentFormattingEdits(document) {
				const formatted = formatMFormula(document.getText());
				if (formatted === document.getText()) {
					return [];
				}
				const lastLine = Math.max(0, document.lineCount - 1);
				const fullRange = new vscode.Range(0, 0, lastLine, document.lineAt(lastLine).text.length);
				return [vscode.TextEdit.replace(fullRange, formatted)];
			},
		}),
	);

	// 10. Quick-Fix Code Actions Provider for XLIDE/PowerQuery diagnostics
	disposables.push(
		vscode.languages.registerCodeActionsProvider(
			PQ_DOCUMENT_SELECTOR,
			{
				provideCodeActions(document, _range, context) {
					const actions: vscode.CodeAction[] = [];
					for (const diag of context.diagnostics) {
						if (diag.source !== 'XLIDE/PowerQuery') { continue; }
						const code = typeof diag.code === 'string' ? diag.code : '';
						if (code === 'pq-unknown-stdlib-member') {
							const match = /Did you mean '([^']+)'\?/.exec(diag.message);
							if (match) {
								const suggestion = match[1];
								const fix = new vscode.CodeAction(
									uiT('ui.views.pq.quickFixReplaceWith', { suggestion }),
									vscode.CodeActionKind.QuickFix,
								);
								fix.diagnostics = [diag];
								fix.isPreferred = true;
								fix.edit = new vscode.WorkspaceEdit();
								fix.edit.replace(document.uri, diag.range, suggestion);
								actions.push(fix);
							}
						} else if (code === 'pq-trailing-comma') {
							const fix = new vscode.CodeAction(
								uiT('ui.views.pq.quickFixRemoveTrailingComma'),
								vscode.CodeActionKind.QuickFix,
							);
							fix.diagnostics = [diag];
							fix.isPreferred = true;
							fix.edit = new vscode.WorkspaceEdit();
							fix.edit.delete(document.uri, diag.range);
							actions.push(fix);
						} else if (code === 'pq-cyclic-step' && diag.message.includes("without '@")) {
							const diagStart = document.offsetAt(diag.range.start);
							const step = getDocSteps(document).find((s) => s.startOffset === diagStart);
							if (step) {
								const tokens = getParsedDoc(document).tokens;
								const eqIdx = tokens.findIndex(
									(t) => t.start >= step.startOffset + step.rawName.length && t.end <= step.endOffset && t.text === '=',
								);
								if (eqIdx >= 0) {
									const edit = new vscode.WorkspaceEdit();
									let editCount = 0;
									let prevNonComment: string | undefined;
									for (let ti = eqIdx + 1; ti < tokens.length; ti++) {
										const tok = tokens[ti];
										if (tok.start >= step.endOffset) { break; }
										if (tok.kind === 'comment') { continue; }
										if (
											(tok.kind === 'ident' || tok.kind === 'quotedIdent')
											&& prevNonComment !== '@'
											&& prevNonComment !== '.'
											&& prevNonComment !== '['
											&& unquoteMIdentifier(tok.text) === step.name
										) {
											edit.insert(document.uri, document.positionAt(tok.start), '@');
											editCount++;
										}
										prevNonComment = tok.text;
									}
									if (editCount > 0) {
										const fix = new vscode.CodeAction(
											uiT('ui.views.pq.quickFixPrefixRecursiveStep'),
											vscode.CodeActionKind.QuickFix,
										);
										fix.diagnostics = [diag];
										fix.edit = edit;
										actions.push(fix);
									}
								}
							}
						}
					}
					return actions;
				},
			},
			{ providedCodeActionKinds: [vscode.CodeActionKind.QuickFix] },
		),
	);

	// 11. Folding Ranges Provider (`let...in`, `[...]`, `{...}`, `(...)`, `/*...*/`)
	disposables.push(
		vscode.languages.registerFoldingRangeProvider(PQ_DOCUMENT_SELECTOR, {
			provideFoldingRanges(document) {
				return computeMFoldingRanges(document.getText(), getParsedDoc(document).tokens).map(
					(r) => new vscode.FoldingRange(
						r.startLine,
						r.endLine,
						r.kind === 'comment' ? vscode.FoldingRangeKind.Comment : undefined,
					),
				);
			},
		}),
	);

	return disposables;
}
