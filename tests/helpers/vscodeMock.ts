import { vi } from 'vitest';

/**
 * Shared `vscode` module stub for vitest. Each test file still declares its own
 * `vi.mock('vscode', ...)` (vitest hoisting prevents a single global mock), but
 * the factory delegates here so every file shares one stub vocabulary:
 *
 *   vi.mock('vscode', async () => (await import('./helpers/vscodeMock')).vscodeMock());
 *
 * Per-file overrides merge into the base shape (one level deep for the
 * `commands`/`env`/`lm`/`window`/`workspace` namespaces):
 *
 *   vi.mock('vscode', async () => (await import('./helpers/vscodeMock')).vscodeMock({
 *       workspace: { findFiles: myHoistedSpy },
 *   }));
 *
 * Per-test overrides go through the vi.fn() leaves, e.g.
 * `vi.mocked(vscode.window.createWebviewPanel).mockReturnValue(panel)`.
 */

export class Disposable {
	static from(...disposables: Array<{ dispose?: () => void }>): Disposable {
		return new Disposable(() => disposables.forEach((disposable) => disposable.dispose?.()));
	}
	constructor(private readonly callOnDispose: () => void = () => undefined) {}
	dispose(): void { this.callOnDispose(); }
}

/** Functional EventEmitter: `fire` notifies subscribed listeners and records values. */
export class EventEmitter<T> {
	readonly events: T[] = [];
	private readonly listeners = new Set<(value: T) => void>();
	readonly event = (listener: (value: T) => void): Disposable => {
		this.listeners.add(listener);
		return new Disposable(() => this.listeners.delete(listener));
	};
	fire(value: T): void {
		this.events.push(value);
		for (const listener of [...this.listeners]) {
			listener(value);
		}
	}
	dispose(): void { this.listeners.clear(); }
}

export class CancellationError extends Error {}

export class CancellationTokenSource {
	private cancelled = false;
	private readonly listeners = new Set<() => void>();
	readonly token = {
		get isCancellationRequested(): boolean { return this._get(); },
		_get: () => this.cancelled,
		onCancellationRequested: (listener: () => void): Disposable => {
			if (this.cancelled) {
				listener();
				return new Disposable();
			}
			this.listeners.add(listener);
			return new Disposable(() => this.listeners.delete(listener));
		},
	};
	cancel(): void {
		if (this.cancelled) {
			return;
		}
		this.cancelled = true;
		for (const listener of [...this.listeners]) {
			listener();
		}
	}
	dispose(): void {
		this.listeners.clear();
	}
}

export class Position {
	constructor(
		public line: number,
		public character: number,
	) {}
}

export class Range {
	public start: Position;
	public end: Position;
	constructor(
		startOrLine: Position | number,
		endOrChar: Position | number,
		endLine?: number,
		endChar?: number,
	) {
		if (typeof startOrLine === 'number' && typeof endOrChar === 'number') {
			this.start = new Position(startOrLine, endOrChar);
			this.end = new Position(endLine ?? startOrLine, endChar ?? endOrChar);
		} else {
			this.start = startOrLine as Position;
			this.end = endOrChar as Position;
		}
	}
	get isEmpty(): boolean {
		return this.start.line === this.end.line && this.start.character === this.end.character;
	}
}

export class CodeLens {
	constructor(
		public range: Range,
		public command?: { title: string; command: string; tooltip?: string; arguments?: unknown[] },
	) {}
	get isResolved(): boolean {
		return this.command !== undefined;
	}
}

export class Location {
	constructor(
		public uri: unknown,
		public range: Range,
	) {}
}

export class MarkdownString {
	supportThemeIcons = false;
	constructor(public value = '') {}
	appendMarkdown = vi.fn((text: string) => { this.value += text; });
	appendCodeblock = vi.fn((code: string, language = '') => { this.value += `\n\`\`\`${language}\n${code}\n\`\`\`\n`; });
}

export class ThemeIcon {
	constructor(readonly id: string, readonly color?: ThemeColor) {}
}

export class ThemeColor {
	constructor(readonly id: string) {}
}

export class TreeItem {
	id?: string;
	iconPath?: unknown;
	tooltip?: unknown;
	description?: string;
	contextValue?: string;
	command?: unknown;
	constructor(
		readonly label: string,
		readonly collapsibleState?: number,
	) {}
}

export class RelativePattern {
	constructor(
		public baseUri: unknown,
		public pattern: string,
	) {}
}

export class TextEdit {
	constructor(readonly range: unknown, readonly newText: string) {}

	static replace(range: unknown, newText: string): TextEdit {
		return new TextEdit(range, newText);
	}
}

export class TabInputText {
	constructor(readonly uri: unknown) {}
}

export class TabInputTextDiff {
	constructor(readonly original: unknown, readonly modified: unknown) {}
}

export class TabInputCustom {
	constructor(readonly uri: unknown, readonly viewType: string) {}
}

export class LanguageModelTextPart {
	constructor(readonly value: string) {}
}

export class LanguageModelToolResult {
	constructor(readonly parts: unknown[]) {}
}

/** Builds the mocked `vscode` module shape, merging `overrides` over the base stubs. */
export function vscodeMock(overrides: Record<string, unknown> = {}): Record<string, unknown> {
	const base: Record<string, Record<string, unknown>> = {
		commands: {
			executeCommand: vi.fn(),
			registerCommand: vi.fn(() => new Disposable()),
		},
		env: {
			clipboard: { writeText: vi.fn() },
		},
		languages: {
			setTextDocumentLanguage: vi.fn(async (document: unknown) => document),
			registerCallHierarchyProvider: vi.fn(() => new Disposable()),
			registerCodeLensProvider: vi.fn(() => new Disposable()),
		},
		lm: {
			registerTool: vi.fn(() => new Disposable()),
		},
		window: {
			createWebviewPanel: vi.fn(),
			showErrorMessage: vi.fn(async () => undefined),
			showInformationMessage: vi.fn(async () => undefined),
			showSaveDialog: vi.fn(async () => undefined),
			showWarningMessage: vi.fn(async () => undefined),
			tabGroups: { all: [], close: vi.fn(async () => true) },
			visibleTextEditors: [],
		},
		workspace: {
			textDocuments: [],
			findFiles: vi.fn(async () => []),
			getConfiguration: vi.fn(() => ({
				get: (_key: string, fallback?: unknown) => fallback,
				inspect: () => ({}),
			})),
			onDidChangeConfiguration: vi.fn(() => new Disposable()),
			onDidChangeWorkspaceFolders: vi.fn(() => new Disposable()),
			onDidChangeTextDocument: vi.fn(() => new Disposable()),
			onDidSaveTextDocument: vi.fn(() => new Disposable()),
			onDidCloseTextDocument: vi.fn(() => new Disposable()),
			onDidOpenTextDocument: vi.fn(() => new Disposable()),
			registerTextDocumentContentProvider: vi.fn(() => new Disposable()),
			createFileSystemWatcher: vi.fn(() => ({
				dispose: vi.fn(),
				onDidCreate: vi.fn(() => new Disposable()),
				onDidChange: vi.fn(() => new Disposable()),
				onDidDelete: vi.fn(() => new Disposable()),
			})),
			fs: { writeFile: vi.fn() },
		},
	};
	const merged: Record<string, unknown> = {
		CancellationError,
		CancellationTokenSource,
		CodeLens,
		Disposable,
		EventEmitter,
		LanguageModelTextPart,
		LanguageModelToolResult,
		Location,
		MarkdownString,
		Position,
		Range,
		RelativePattern,
		TabInputCustom,
		TabInputText,
		TabInputTextDiff,
		TextEdit,
		ThemeColor,
		ThemeIcon,
		TreeItem,
		FileChangeType: { Changed: 1, Created: 2, Deleted: 3 },
		FileType: { Unknown: 0, File: 1, Directory: 2 },
		CodeActionTriggerKind: { Invoke: 1, Automatic: 2 },
		FoldingRangeKind: { Comment: 1, Imports: 2, Region: 3 },
		TreeItemCollapsibleState: { None: 0, Collapsed: 1, Expanded: 2 },
		ViewColumn: { Active: -1, Beside: -2, One: 1, Two: 2 },
		FileSystemError: {
			FileNotFound: (message?: string) => new Error(message),
			NoPermissions: (message?: string) => new Error(message),
			Unavailable: (message?: string) => new Error(message),
		},
		Uri: {
            joinPath: (base: { scheme: string; path: string; fsPath?: string; toString(): string }, ...parts: string[]) => {
                const joined = [base.path.replace(/\/$/, ''), ...parts].join('/');
                return { scheme: base.scheme, path: joined, fsPath: joined, toString: () => joined };
            },
			file: (fsPath: string) => ({
				scheme: 'file',
				fsPath,
				path: fsPath,
				toString: () => fsPath,
			}),
			parse: (value: string) => ({
				scheme: value.split(':', 1)[0],
				path: value.includes(':') ? value.slice(value.indexOf(':') + 1) : value,
				toString: () => value,
			}),
			from: (components: { scheme?: string; authority?: string; path?: string; query?: string }) => ({
				scheme: components.scheme ?? '',
				authority: components.authority ?? '',
				path: components.path ?? '',
				query: components.query ?? '',
				fsPath: components.path ?? '',
				toString: () => `${components.scheme ?? ''}:${components.path ?? ''}${components.query ? `?${components.query}` : ''}`,
			}),
		},
		...base,
		...overrides,
	};
	for (const namespace of ['commands', 'env', 'lm', 'window', 'workspace']) {
		const override = overrides[namespace];
		if (override && typeof override === 'object') {
			merged[namespace] = { ...base[namespace], ...override };
		}
	}
	return merged;
}
