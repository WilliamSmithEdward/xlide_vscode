/**
 * Shared registry of Rubberduck VBA annotations and XLIDE comment directives.
 *
 * Pure analyzer code (no `vscode` dependency) used by hover, doc-comment
 * fallback, and completion across both `xlide_vscode` and `xlide_vbide`.
 */

import type { HoverInfo } from '../hover/resolveHover';
import { lineEndAtOrAfter, lineStartAtAnyBreak } from '../../vbaSourceScan';

type CommentAnnotationScope = 'module' | 'member' | 'statement';

interface CommentAnnotationSpec {
	/** Canonical name including leading `@`, e.g. `@EntryPoint`. */
	readonly name: string;
	/** Snippet insert text for completion (without leading `'`). */
	readonly snippet: string;
	/** Short one-line description for completion detail and hover header. */
	readonly detail: string;
	/** Origin label shown in hover details. */
	readonly origin: 'Rubberduck annotation' | 'XLIDE directive';
	/** Where the annotation applies. */
	readonly scope: CommentAnnotationScope;
	/** Markdown documentation shown in hover and completion docs. */
	readonly documentation: string;
}

interface RubberduckIgnoreMapping {
	/** Canonical Rubberduck inspection name. */
	readonly rubberduckName: string;
	/** Corresponding XLIDE diagnostic code. */
	readonly xlideCode: string;
	/** Short description for completion. */
	readonly detail: string;
}

const RUBBERDUCK_IGNORE_MAPPINGS: readonly RubberduckIgnoreMapping[] = [
	{
		rubberduckName: 'ProcedureNotUsed',
		xlideCode: 'unused-procedure',
		detail: 'Suppresses unused-procedure on the following Private procedure',
	},
	{
		rubberduckName: 'VariableNotUsed',
		xlideCode: 'unused-variable',
		detail: 'Suppresses unused-variable on the following variable declaration',
	},
	{
		rubberduckName: 'ConstantNotUsed',
		xlideCode: 'unused-variable',
		detail: 'Suppresses unused-variable on the following constant declaration',
	},
	{
		rubberduckName: 'LineLabelNotUsed',
		xlideCode: 'unused-label',
		detail: 'Suppresses unused-label on the following line label',
	},
	{
		rubberduckName: 'EmptyStringLiteral',
		xlideCode: 'empty-string-literal',
		detail: 'Suppresses empty-string-literal on the following statement or declaration',
	},
	{
		rubberduckName: 'UnreachableCode',
		xlideCode: 'unreachable-code',
		detail: 'Suppresses unreachable-code on the following statement',
	},
	{
		rubberduckName: 'OptionExplicit',
		xlideCode: 'option-explicit-missing',
		detail: 'Suppresses option-explicit-missing in the module',
	},
];

const COMMENT_ANNOTATION_SPECS: readonly CommentAnnotationSpec[] = [
	// ---- Rubberduck member annotations ----
	{
		name: '@EntryPoint',
		snippet: '@EntryPoint',
		detail: 'Marks a Private procedure as externally called',
		origin: 'Rubberduck annotation',
		scope: 'member',
		documentation:
			'Marks the following `Private` Sub, Function, or Property as an external entry point (for example, a Ribbon callback, `OnAction`, or `OnTime` target) so `unused-procedure` does not flag it.\n\n```vba\n\'@EntryPoint\nPrivate Sub RunProcedure(ByVal control As IRibbonControl)\n```\n\nConvention from [Rubberduck](https://github.com/rubberduck-vba/Rubberduck).',
	},
	{
		name: '@Description',
		snippet: '@Description("$1")',
		detail: 'Sets VB_Description on the following procedure',
		origin: 'Rubberduck annotation',
		scope: 'member',
		documentation:
			'Sets the hidden `VB_Description` attribute on the following procedure and serves as fallback hover/completion documentation when no `///` XML doc comment is present.\n\n```vba\n\'@Description("Calculates the net total.")\nPublic Function NetTotal() As Double\n```',
	},
	{
		name: '@VariableDescription',
		snippet: '@VariableDescription("$1")',
		detail: 'Sets VB_VarDescription on the following module variable',
		origin: 'Rubberduck annotation',
		scope: 'member',
		documentation:
			'Sets the hidden `VB_VarDescription` attribute on the following module-level variable and serves as fallback hover documentation.\n\n```vba\n\'@VariableDescription("Active workbook cache.")\nPrivate m_cache As Collection\n```',
	},
	{
		name: '@DefaultMember',
		snippet: '@DefaultMember',
		detail: 'Marks the following procedure as the class default member (VB_UserMemId = 0)',
		origin: 'Rubberduck annotation',
		scope: 'member',
		documentation:
			'Sets `Attribute <Member>.VB_UserMemId = 0` on the following class member so callers can omit the member name, and keeps `Private` default members quiet for `unused-procedure`.',
	},
	{
		name: '@Enumerator',
		snippet: '@Enumerator',
		detail: 'Marks the following procedure as the For Each enumerator (VB_UserMemId = -4)',
		origin: 'Rubberduck annotation',
		scope: 'member',
		documentation:
			'Sets `Attribute <Member>.VB_UserMemId = -4` on the following class member so `For Each` can iterate the class, and keeps `Private` enumerators quiet for `unused-procedure`.',
	},
	{
		name: '@ExcelHotkey',
		snippet: '@ExcelHotkey("$1")',
		detail: 'Assigns an Excel macro keyboard shortcut (VB_Invoke_Func)',
		origin: 'Rubberduck annotation',
		scope: 'member',
		documentation:
			'Assigns a single-letter Excel macro shortcut (`VB_ProcData.VB_Invoke_Func`): lowercase for `Ctrl+<key>`, uppercase for `Ctrl+Shift+<key>`. Also keeps `Private` hotkey macros quiet for `unused-procedure`.\n\n```vba\n\'@ExcelHotkey("D")\nPrivate Sub RunDaily()\n```',
	},
	{
		name: '@Ignore',
		snippet: '@Ignore ${1:ProcedureNotUsed}',
		detail: 'Suppresses named Rubberduck inspections on the next declaration/statement',
		origin: 'Rubberduck annotation',
		scope: 'statement',
		documentation:
			'Suppresses comma-separated Rubberduck inspection names on the following declaration or statement. XLIDE honors `ProcedureNotUsed`, `VariableNotUsed`, `ConstantNotUsed`, `LineLabelNotUsed`, `EmptyStringLiteral`, `UnreachableCode`, and `OptionExplicit` and silently ignores other Rubberduck inspection names.\n\n```vba\n\'@Ignore ProcedureNotUsed\nPrivate Sub Callback()\n```',
	},
	{
		name: '@TestMethod',
		snippet: '@TestMethod("$1")',
		detail: 'Marks the following zero-argument Sub as a test',
		origin: 'Rubberduck annotation',
		scope: 'member',
		documentation:
			'Marks the following zero-argument public Sub in a standard module as a test discovered by the XLIDE test runner. An optional category argument becomes a test tag.\n\n```vba\n\'@TestMethod("Billing")\nPublic Sub TestInvoiceTotal()\n```',
	},
	{
		name: '@IgnoreTest',
		snippet: '@IgnoreTest("$1")',
		detail: 'Skips the following @TestMethod with an optional reason',
		origin: 'Rubberduck annotation',
		scope: 'member',
		documentation:
			'Marks the following `@TestMethod` as skipped in the XLIDE test runner, recording the optional reason.\n\n```vba\n\'@TestMethod("Billing")\n\'@IgnoreTest("Needs fixture update")\nPublic Sub TestInvoiceTotal()\n```',
	},
	{
		name: '@ModuleInitialize',
		snippet: '@ModuleInitialize',
		detail: 'Rubberduck test module setup hook',
		origin: 'Rubberduck annotation',
		scope: 'member',
		documentation:
			'Marks a test module setup procedure (Rubberduck convention). Kept quiet for `unused-procedure`.',
	},
	{
		name: '@ModuleCleanup',
		snippet: '@ModuleCleanup',
		detail: 'Rubberduck test module teardown hook',
		origin: 'Rubberduck annotation',
		scope: 'member',
		documentation:
			'Marks a test module teardown procedure (Rubberduck convention). Kept quiet for `unused-procedure`.',
	},
	{
		name: '@TestInitialize',
		snippet: '@TestInitialize',
		detail: 'Rubberduck per-test setup hook',
		origin: 'Rubberduck annotation',
		scope: 'member',
		documentation:
			'Marks a per-test setup procedure (Rubberduck convention). Kept quiet for `unused-procedure`.',
	},
	{
		name: '@TestCleanup',
		snippet: '@TestCleanup',
		detail: 'Rubberduck per-test teardown hook',
		origin: 'Rubberduck annotation',
		scope: 'member',
		documentation:
			'Marks a per-test teardown procedure (Rubberduck convention). Kept quiet for `unused-procedure`.',
	},

	// ---- Rubberduck module annotations ----
	{
		name: '@Folder',
		snippet: '@Folder("$1")',
		detail: 'Places the module in a virtual folder in the project explorer',
		origin: 'Rubberduck annotation',
		scope: 'module',
		documentation:
			'Groups the module under a dot-separated folder path in the project explorer\'s Folders view.\n\n```vba\n\'@Folder("App.Ribbon")\n```',
	},
	{
		name: '@PredeclaredId',
		snippet: '@PredeclaredId',
		detail: 'Sets VB_PredeclaredId = True on a class module',
		origin: 'Rubberduck annotation',
		scope: 'module',
		documentation:
			'Sets `Attribute VB_PredeclaredId = True` on a class module, giving the class a default global instance named after itself.',
	},
	{
		name: '@ModuleDescription',
		snippet: '@ModuleDescription("$1")',
		detail: 'Sets VB_Description on the module',
		origin: 'Rubberduck annotation',
		scope: 'module',
		documentation:
			'Sets the hidden `VB_Description` attribute on the module and serves as fallback module hover documentation when no `///` header doc comment is present.\n\n```vba\n\'@ModuleDescription("Ribbon callback handlers.")\n```',
	},
	{
		name: '@Exposed',
		snippet: '@Exposed',
		detail: 'Sets VB_Exposed = True on a class module',
		origin: 'Rubberduck annotation',
		scope: 'module',
		documentation:
			'Sets `Attribute VB_Exposed = True` on a class module so other VBA projects referencing this project can instantiate it.',
	},
	{
		name: '@IgnoreModule',
		snippet: '@IgnoreModule ${1:ProcedureNotUsed}',
		detail: 'Suppresses named Rubberduck inspections across the entire module',
		origin: 'Rubberduck annotation',
		scope: 'module',
		documentation:
			'Suppresses comma-separated Rubberduck inspection names for the whole module. XLIDE honors `ProcedureNotUsed`, `VariableNotUsed`, `ConstantNotUsed`, `LineLabelNotUsed`, `EmptyStringLiteral`, `UnreachableCode`, and `OptionExplicit` and silently ignores other Rubberduck inspection names.',
	},
	{
		name: '@TestModule',
		snippet: '@TestModule',
		detail: 'Marks a standard module as a Rubberduck test module',
		origin: 'Rubberduck annotation',
		scope: 'module',
		documentation:
			'Marks a standard module as a Rubberduck test module containing `@TestMethod` procedures.',
	},

	// ---- XLIDE analysis & test directives ----
	{
		name: '@xlide-analysis-disable-next-line',
		snippet: '@xlide-analysis-disable-next-line ${1:code}',
		detail: 'Suppresses XLIDE diagnostics on the next statement',
		origin: 'XLIDE directive',
		scope: 'statement',
		documentation:
			'Suppresses `all` or a comma-separated list of XLIDE diagnostic codes on the following statement (including line continuations).\n\n```vba\n\' @xlide-analysis-disable-next-line unused-procedure -- ribbon callback\n```',
	},
	{
		name: '@xlide-analysis-disable-line',
		snippet: '@xlide-analysis-disable-line ${1:code}',
		detail: 'Suppresses XLIDE diagnostics on the current statement',
		origin: 'XLIDE directive',
		scope: 'statement',
		documentation:
			'Suppresses `all` or a comma-separated list of XLIDE diagnostic codes on the current statement.',
	},
	{
		name: '@xlide-analysis-disable-next-member',
		snippet: '@xlide-analysis-disable-next-member ${1:code}',
		detail: 'Suppresses XLIDE diagnostics for the entire next procedure, Type, or Enum',
		origin: 'XLIDE directive',
		scope: 'member',
		documentation:
			'Suppresses `all` or a comma-separated list of XLIDE diagnostic codes across the entire following `Sub`, `Function`, `Property`, `Type`, or `Enum` (including its `///` doc comment).',
	},
	{
		name: '@xlide-analysis-disable-file',
		snippet: '@xlide-analysis-disable-file ${1:code}',
		detail: 'Suppresses XLIDE diagnostics for the entire module',
		origin: 'XLIDE directive',
		scope: 'module',
		documentation:
			'Suppresses `all` or a comma-separated list of XLIDE diagnostic codes across the whole module. Must appear before the first non-comment, non-attribute source line.',
	},
	{
		name: '@xlide-analysis-disable-block',
		snippet: '@xlide-analysis-disable-block ${1:code}',
		detail: 'Starts an XLIDE diagnostic suppression block',
		origin: 'XLIDE directive',
		scope: 'statement',
		documentation:
			'Begins suppressing `all` or a comma-separated list of XLIDE diagnostic codes until a matching `@xlide-analysis-enable-block`.',
	},
	{
		name: '@xlide-analysis-enable-block',
		snippet: '@xlide-analysis-enable-block ${1:code}',
		detail: 'Ends an XLIDE diagnostic suppression block',
		origin: 'XLIDE directive',
		scope: 'statement',
		documentation:
			'Ends the innermost matching `@xlide-analysis-disable-block`.',
	},
	{
		name: '@xlide-test',
		snippet: '@xlide-test',
		detail: 'Marks the following zero-argument public Sub as an XLIDE test',
		origin: 'XLIDE directive',
		scope: 'member',
		documentation:
			'Marks the following zero-argument public Sub in a standard module as a test discovered by the XLIDE test runner. Supports metadata keys such as `tags="..."`, `owner=...`, `expected-error`.',
	},
	{
		name: '@xlide-test-skip',
		snippet: '@xlide-test-skip reason="$1"',
		detail: 'Marks the following XLIDE test as skipped',
		origin: 'XLIDE directive',
		scope: 'member',
		documentation:
			'Marks the following XLIDE test as skipped and records the reason.',
	},
	{
		name: '@xlide-test-xfail',
		snippet: '@xlide-test-xfail reason="$1"',
		detail: 'Marks the following XLIDE test as expected to fail',
		origin: 'XLIDE directive',
		scope: 'member',
		documentation:
			'Marks the following XLIDE test as expected to fail (`xfail`).',
	},

	// ---- Custom foldable region directives ----
	{
		name: '@Region',
		snippet: '@Region ${1:Name}',
		detail: 'Starts a custom foldable region (paired with \'@End Region)',
		origin: 'XLIDE directive',
		scope: 'statement',
		documentation:
			'Opens a custom foldable code region that groups declarations, procedures, or statements in folding, the XLIDE Outline, and the XLIDE Regions view.\n\n```vba\n\'@Region Helper Functions\nPublic Sub DoWork()\nEnd Sub\n\'@End Region\n```\n\nSupports nesting, optional `:` delimiter (`\'@Region: Name`), `#region` / `#endregion` aliases, and `Rem` comment equivalents. Use `Ctrl+K Ctrl+8` / `Ctrl+K Ctrl+9` (or XLIDE Fold/Unfold All Regions) to toggle all regions.',
	},
	{
		name: '@End Region',
		snippet: '@End Region',
		detail: 'Ends the nearest open \'@Region foldable block',
		origin: 'XLIDE directive',
		scope: 'statement',
		documentation:
			'Closes the nearest enclosing `\'@Region` block. Also accepts `\'@EndRegion` and `Rem @End Region`.',
	},
];

const HASH_REGION_SPECS: readonly CommentAnnotationSpec[] = [
	{
		name: '#region',
		snippet: '#region ${1:Name}',
		detail: 'Starts a custom foldable region (paired with \'#endregion)',
		origin: 'XLIDE directive',
		scope: 'statement',
		documentation:
			'Opens a custom foldable code region (alias of `\'@Region`), grouped in folding, the XLIDE Outline, and the XLIDE Regions view.\n\n```vba\n\'#region Helpers\nPublic Sub DoWork()\nEnd Sub\n\'#endregion\n```',
	},
	{
		name: '#endregion',
		snippet: '#endregion',
		detail: 'Ends the nearest open \'#region foldable block',
		origin: 'XLIDE directive',
		scope: 'statement',
		documentation:
			'Closes the nearest enclosing `\'#region` block. Also accepts `\'#end region` and `Rem #endregion`.',
	},
];

const SPEC_BY_LOWER = new Map<string, CommentAnnotationSpec>(
	[...COMMENT_ANNOTATION_SPECS, ...HASH_REGION_SPECS].map((spec) => [spec.name.toLowerCase(), spec]),
);

const COMMENT_ANNOTATION_LINE_RE = /^(\s*'(?!'')[ \t]*)(@[A-Za-z][A-Za-z0-9-]*)(?=$|\s|\()/;
const REGION_DIRECTIVE_LINE_RE =
	/^([ \t]*(?:'(?!'')|Rem(?=[ \t]))[ \t]*)(@End[ \t]*Region|@Region|#end[ \t]*region|#region)(?=$|[^A-Za-z0-9_])/i;

/**
 * Extracts an unquoted description argument from a Rubberduck
 * `'@Description(...)`, `'@ModuleDescription(...)`, or
 * `'@VariableDescription(...)` line.
 */
export function extractRubberduckDescriptionArgument(
	line: string,
	expectedNames: readonly string[],
): string | undefined {
	const match = /^\s*'(?!'')[ \t]*@([A-Za-z]+)(?=\s|\(|")\s*(?:\(\s*(?:"((?:[^"]|"")*)"|([^)]*?))\s*\)|"((?:[^"]|"")*)")\s*$/i.exec(line);
	if (!match) {
		return undefined;
	}
	const name = match[1].toLowerCase();
	if (!expectedNames.includes(name)) {
		return undefined;
	}
	const raw = match[2] !== undefined
		? match[2].replace(/""/g, '"')
		: match[4] !== undefined
			? match[4].replace(/""/g, '"')
			: (match[3] ?? '').trim();
	const trimmed = raw.trim();
	return trimmed.length > 0 ? trimmed : undefined;
}

/** Fast check for whether `offset` sits on a recognized comment annotation. */
export function commentAnnotationMayHoverAt(source: string, offset: number): boolean {
	return resolveCommentAnnotationAt(source, offset) !== undefined;
}

/** Resolves a hover card when `offset` sits on a recognized `'@Annotation` or region directive. */
export function resolveCommentAnnotationHover(
	source: string,
	offset: number,
): HoverInfo | undefined {
	const hit = resolveCommentAnnotationAt(source, offset);
	if (!hit) {
		return undefined;
	}
	const { spec, span, signature } = hit;
	return {
		signature,
		details: [`${spec.origin} (${spec.scope})`],
		span,
		documentation: spec.documentation,
	};
}

function canonicalRegionSpecKey(rawDirective: string): string {
	const lower = rawDirective.toLowerCase().replace(/[ \t]+/g, ' ');
	if (lower === '@region') { return '@region'; }
	if (lower === '@end region' || lower === '@endregion') { return '@end region'; }
	if (lower === '#region') { return '#region'; }
	return '#endregion';
}

function resolveCommentAnnotationAt(
	source: string,
	offset: number,
): { spec: CommentAnnotationSpec; span: { start: number; end: number }; signature: string } | undefined {
	if (offset < 0 || offset > source.length) {
		return undefined;
	}
	const lineStart = lineStartAtAnyBreak(source, offset);
	const lineEnd = lineEndAtOrAfter(source, lineStart);
	const line = source.slice(lineStart, lineEnd);

	const regionMatch = REGION_DIRECTIVE_LINE_RE.exec(line);
	if (regionMatch) {
		const start = lineStart + regionMatch[1].length;
		const end = start + regionMatch[2].length;
		if (offset >= start && offset <= end) {
			const spec = SPEC_BY_LOWER.get(canonicalRegionSpecKey(regionMatch[2]));
			if (spec) {
				const isRem = /^[ \t]*Rem\b/i.test(regionMatch[1]);
				return {
					spec,
					span: { start, end },
					signature: isRem ? `Rem ${spec.name}` : `'${spec.name}`,
				};
			}
		}
	}

	const match = COMMENT_ANNOTATION_LINE_RE.exec(line);
	if (!match) {
		return undefined;
	}
	const start = lineStart + match[1].length;
	const end = start + match[2].length;
	if (offset < start || offset > end) {
		return undefined;
	}
	const spec = SPEC_BY_LOWER.get(match[2].toLowerCase());
	if (!spec) {
		return undefined;
	}
	return { spec, span: { start, end }, signature: `'${spec.name}` };
}

export interface CommentAnnotationCompletion {
	label: string;
	insertText: string;
	detail: string;
	documentation: string;
	sortText: string;
	range: { start: number; end: number };
	exclusive: boolean;
}

/**
 * Resolves completions for Rubberduck annotations (`'@EntryPoint`, `'@Folder`,
 * etc.), XLIDE directives (`' @xlide-analysis-*`), and `@Ignore` inspection
 * names when the caret is inside a single-apostrophe comment.
 */
export function resolveCommentAnnotationCompletions(
	line: string,
	character: number,
): CommentAnnotationCompletion[] {
	const cursor = Math.max(0, Math.min(character, line.length));
	const before = line.slice(0, cursor);
	const comment = /^\s*'(?!'')[ \t]*/.exec(before);
	if (!comment) {
		return [];
	}
	const commentStart = comment[0].length;
	const commentBefore = before.slice(commentStart);

	// 1. After `'@Ignore ` / `'@IgnoreModule `: complete supported Rubberduck inspection names.
	const ignoreHead = /^@(ignoremodule|ignore)(?:\s+|\(\s*)/i.exec(commentBefore);
	if (ignoreHead) {
		const afterHead = commentBefore.slice(ignoreHead[0].length);
		if (afterHead.includes(')')) {
			return [];
		}
		const tailMatch = /([A-Za-z0-9_]*)$/.exec(afterHead);
		const typed = tailMatch?.[1] ?? '';
		const start = cursor - typed.length;
		let end = cursor;
		while (end < line.length && /[A-Za-z0-9_]/.test(line[end])) {
			end += 1;
		}
		const used = new Set(
			afterHead
				.slice(0, afterHead.length - typed.length)
				.split(',')
				.map((part) => part.trim().toLowerCase())
				.filter(Boolean),
		);
		const prefix = typed.toLowerCase();
		return RUBBERDUCK_IGNORE_MAPPINGS
			.filter((item) => !used.has(item.rubberduckName.toLowerCase()) && item.rubberduckName.toLowerCase().startsWith(prefix))
			.map((item, index) => ({
				label: item.rubberduckName,
				insertText: item.rubberduckName,
				detail: `${item.xlideCode}: ${item.detail}`,
				documentation: `Maps to XLIDE's \`${item.xlideCode}\` diagnostic rule.`,
				sortText: `0:${index}:${item.rubberduckName}`,
				range: { start: Math.max(commentStart, start), end },
				exclusive: true,
			}));
	}

	// 2. At the start of a comment with `#`: complete `#region` / `#endregion`.
	if (/^#[A-Za-z0-9-]*$/.test(commentBefore)) {
		const prefix = commentBefore.toLowerCase();
		let end = cursor;
		while (end < line.length && /[A-Za-z0-9-]/.test(line[end])) {
			end += 1;
		}
		return HASH_REGION_SPECS
			.filter((spec) => spec.name.toLowerCase().startsWith(prefix))
			.map((spec, index) => ({
				label: spec.name,
				insertText: spec.snippet,
				detail: spec.detail,
				documentation: spec.documentation,
				sortText: `3:${String(index).padStart(2, '0')}:${spec.name}`,
				range: { start: commentStart, end },
				exclusive: true,
			}));
	}

	// 3. At the start of a comment with `@`: complete annotation / directive names.
	if (!/^@[A-Za-z0-9-]*$/.test(commentBefore) && !/^@end[ \t]+[A-Za-z]*$/i.test(commentBefore)) {
		return [];
	}
	const prefix = commentBefore.toLowerCase().replace(/[ \t]+/g, ' ');
	let end = cursor;
	while (end < line.length && /[A-Za-z0-9-]/.test(line[end])) {
		end += 1;
	}
	return COMMENT_ANNOTATION_SPECS
		.filter((spec) => spec.name.toLowerCase().startsWith(prefix))
		.map((spec, index) => ({
			label: spec.name,
			insertText: spec.snippet,
			detail: spec.detail,
			documentation: spec.documentation,
			sortText: `3:${String(index).padStart(2, '0')}:${spec.name}`,
			range: { start: commentStart, end },
			exclusive: true,
		}));
}
