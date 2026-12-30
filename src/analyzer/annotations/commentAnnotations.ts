/**
 * Shared registry of Rubberduck VBA annotations and XLIDE comment directives.
 *
 * Pure analyzer code (no `vscode` dependency) used by hover, doc-comment
 * fallback, and completion across both `xlide_vscode` and `xlide_vbide`.
 */

import type { HoverInfo } from '../hover/resolveHover';
import { formatDiagnosticRuleLabel } from '../diagnostics/ruleMetadata';
import { t } from '../i18n';
import { lineEndAtOrAfter, lineStartAtAnyBreak } from '../../vbaSourceScan';

type CommentAnnotationScope = 'module' | 'member' | 'statement';
type CommentAnnotationOrigin = 'rubberduck' | 'xlide';

interface CommentAnnotationSpec {
	/** Canonical name including leading `@`, e.g. `@EntryPoint`. */
	readonly name: string;
	/** Snippet insert text for completion (without leading `'`). */
	readonly snippet: string;
	/** Short one-line description for completion detail and hover header. */
	readonly detail: () => string;
	/** Origin category shown in hover details. */
	readonly origin: CommentAnnotationOrigin;
	/** Where the annotation applies. */
	readonly scope: CommentAnnotationScope;
	/** Markdown documentation shown in hover and completion docs. */
	readonly documentation: () => string;
}

interface RubberduckIgnoreMapping {
	/** Canonical Rubberduck inspection name. */
	readonly rubberduckName: string;
	/** Corresponding XLIDE diagnostic code. */
	readonly xlideCode: string;
	/** Short description for completion. */
	readonly detail: () => string;
}

function annotationOriginLabel(origin: CommentAnnotationOrigin): string {
	return origin === 'rubberduck'
		? t('vba.annotation.origin.rubberduck')
		: t('vba.annotation.origin.xlide');
}

function annotationScopeLabel(scope: CommentAnnotationScope): string {
	switch (scope) {
		case 'module':
			return t('vba.annotation.scope.module');
		case 'member':
			return t('vba.annotation.scope.member');
		case 'statement':
			return t('vba.annotation.scope.statement');
	}
}

const RUBBERDUCK_IGNORE_MAPPINGS: readonly RubberduckIgnoreMapping[] = [
	{
		rubberduckName: 'ProcedureNotUsed',
		xlideCode: 'unused-procedure',
		detail: () => t('vba.annotation.ignore.procedureNotUsed'),
	},
	{
		rubberduckName: 'ParameterNotUsed',
		xlideCode: 'unused-parameter',
		detail: () => t('vba.annotation.ignore.parameterNotUsed'),
	},
	{
		rubberduckName: 'VariableNotUsed',
		xlideCode: 'unused-variable',
		detail: () => t('vba.annotation.ignore.variableNotUsed'),
	},
	{
		rubberduckName: 'ConstantNotUsed',
		xlideCode: 'unused-variable',
		detail: () => t('vba.annotation.ignore.constantNotUsed'),
	},
	{
		rubberduckName: 'LineLabelNotUsed',
		xlideCode: 'unused-label',
		detail: () => t('vba.annotation.ignore.lineLabelNotUsed'),
	},
	{
		rubberduckName: 'EmptyStringLiteral',
		xlideCode: 'empty-string-literal',
		detail: () => t('vba.annotation.ignore.emptyStringLiteral'),
	},
	{
		rubberduckName: 'UnreachableCode',
		xlideCode: 'unreachable-code',
		detail: () => t('vba.annotation.ignore.unreachableCode'),
	},
	{
		rubberduckName: 'OptionExplicit',
		xlideCode: 'option-explicit-missing',
		detail: () => t('vba.annotation.ignore.optionExplicit'),
	},
];

const COMMENT_ANNOTATION_SPECS: readonly CommentAnnotationSpec[] = [
	// ---- Rubberduck member annotations ----
	{
		name: '@EntryPoint',
		snippet: '@EntryPoint',
		detail: () => t('vba.annotation.entryPoint.detail'),
		origin: 'rubberduck',
		scope: 'member',
		documentation: () => t('vba.annotation.entryPoint.doc'),
	},
	{
		name: '@Description',
		snippet: '@Description("$1")',
		detail: () => t('vba.annotation.description.detail'),
		origin: 'rubberduck',
		scope: 'member',
		documentation: () => t('vba.annotation.description.doc'),
	},
	{
		name: '@VariableDescription',
		snippet: '@VariableDescription("$1")',
		detail: () => t('vba.annotation.variableDescription.detail'),
		origin: 'rubberduck',
		scope: 'member',
		documentation: () => t('vba.annotation.variableDescription.doc'),
	},
	{
		name: '@DefaultMember',
		snippet: '@DefaultMember',
		detail: () => t('vba.annotation.defaultMember.detail'),
		origin: 'rubberduck',
		scope: 'member',
		documentation: () => t('vba.annotation.defaultMember.doc'),
	},
	{
		name: '@Enumerator',
		snippet: '@Enumerator',
		detail: () => t('vba.annotation.enumerator.detail'),
		origin: 'rubberduck',
		scope: 'member',
		documentation: () => t('vba.annotation.enumerator.doc'),
	},
	{
		name: '@ExcelHotkey',
		snippet: '@ExcelHotkey("$1")',
		detail: () => t('vba.annotation.excelHotkey.detail'),
		origin: 'rubberduck',
		scope: 'member',
		documentation: () => t('vba.annotation.excelHotkey.doc'),
	},
	{
		name: '@Ignore',
		snippet: '@Ignore ${1:ProcedureNotUsed}',
		detail: () => t('vba.annotation.ignore.detail'),
		origin: 'rubberduck',
		scope: 'statement',
		documentation: () => t('vba.annotation.ignore.doc'),
	},
	{
		name: '@TestMethod',
		snippet: '@TestMethod("$1")',
		detail: () => t('vba.annotation.testMethod.detail'),
		origin: 'rubberduck',
		scope: 'member',
		documentation: () => t('vba.annotation.testMethod.doc'),
	},
	{
		name: '@IgnoreTest',
		snippet: '@IgnoreTest("$1")',
		detail: () => t('vba.annotation.ignoreTest.detail'),
		origin: 'rubberduck',
		scope: 'member',
		documentation: () => t('vba.annotation.ignoreTest.doc'),
	},
	{
		name: '@ModuleInitialize',
		snippet: '@ModuleInitialize',
		detail: () => t('vba.annotation.moduleInitialize.detail'),
		origin: 'rubberduck',
		scope: 'member',
		documentation: () => t('vba.annotation.moduleInitialize.doc'),
	},
	{
		name: '@ModuleCleanup',
		snippet: '@ModuleCleanup',
		detail: () => t('vba.annotation.moduleCleanup.detail'),
		origin: 'rubberduck',
		scope: 'member',
		documentation: () => t('vba.annotation.moduleCleanup.doc'),
	},
	{
		name: '@TestInitialize',
		snippet: '@TestInitialize',
		detail: () => t('vba.annotation.testInitialize.detail'),
		origin: 'rubberduck',
		scope: 'member',
		documentation: () => t('vba.annotation.testInitialize.doc'),
	},
	{
		name: '@TestCleanup',
		snippet: '@TestCleanup',
		detail: () => t('vba.annotation.testCleanup.detail'),
		origin: 'rubberduck',
		scope: 'member',
		documentation: () => t('vba.annotation.testCleanup.doc'),
	},

	// ---- Rubberduck module annotations ----
	{
		name: '@Folder',
		snippet: '@Folder("$1")',
		detail: () => t('vba.annotation.folder.detail'),
		origin: 'rubberduck',
		scope: 'module',
		documentation: () => t('vba.annotation.folder.doc'),
	},
	{
		name: '@PredeclaredId',
		snippet: '@PredeclaredId',
		detail: () => t('vba.annotation.predeclaredId.detail'),
		origin: 'rubberduck',
		scope: 'module',
		documentation: () => t('vba.annotation.predeclaredId.doc'),
	},
	{
		name: '@ModuleDescription',
		snippet: '@ModuleDescription("$1")',
		detail: () => t('vba.annotation.moduleDescription.detail'),
		origin: 'rubberduck',
		scope: 'module',
		documentation: () => t('vba.annotation.moduleDescription.doc'),
	},
	{
		name: '@Exposed',
		snippet: '@Exposed',
		detail: () => t('vba.annotation.exposed.detail'),
		origin: 'rubberduck',
		scope: 'module',
		documentation: () => t('vba.annotation.exposed.doc'),
	},
	{
		name: '@IgnoreModule',
		snippet: '@IgnoreModule ${1:ProcedureNotUsed}',
		detail: () => t('vba.annotation.ignoreModule.detail'),
		origin: 'rubberduck',
		scope: 'module',
		documentation: () => t('vba.annotation.ignoreModule.doc'),
	},
	{
		name: '@TestModule',
		snippet: '@TestModule',
		detail: () => t('vba.annotation.testModule.detail'),
		origin: 'rubberduck',
		scope: 'module',
		documentation: () => t('vba.annotation.testModule.doc'),
	},

	// ---- XLIDE analysis & test directives ----
	{
		name: '@xlide-analysis-disable-next-line',
		snippet: '@xlide-analysis-disable-next-line ${1:code}',
		detail: () => t('vba.annotation.disableNextLine.detail'),
		origin: 'xlide',
		scope: 'statement',
		documentation: () => t('vba.annotation.disableNextLine.doc'),
	},
	{
		name: '@xlide-analysis-disable-line',
		snippet: '@xlide-analysis-disable-line ${1:code}',
		detail: () => t('vba.annotation.disableLine.detail'),
		origin: 'xlide',
		scope: 'statement',
		documentation: () => t('vba.annotation.disableLine.doc'),
	},
	{
		name: '@xlide-analysis-disable-next-member',
		snippet: '@xlide-analysis-disable-next-member ${1:code}',
		detail: () => t('vba.annotation.disableNextMember.detail'),
		origin: 'xlide',
		scope: 'member',
		documentation: () => t('vba.annotation.disableNextMember.doc'),
	},
	{
		name: '@xlide-analysis-disable-file',
		snippet: '@xlide-analysis-disable-file ${1:code}',
		detail: () => t('vba.annotation.disableFile.detail'),
		origin: 'xlide',
		scope: 'module',
		documentation: () => t('vba.annotation.disableFile.doc'),
	},
	{
		name: '@xlide-analysis-disable-block',
		snippet: '@xlide-analysis-disable-block ${1:code}',
		detail: () => t('vba.annotation.disableBlock.detail'),
		origin: 'xlide',
		scope: 'statement',
		documentation: () => t('vba.annotation.disableBlock.doc'),
	},
	{
		name: '@xlide-analysis-enable-block',
		snippet: '@xlide-analysis-enable-block ${1:code}',
		detail: () => t('vba.annotation.enableBlock.detail'),
		origin: 'xlide',
		scope: 'statement',
		documentation: () => t('vba.annotation.enableBlock.doc'),
	},
	{
		name: '@xlide-test',
		snippet: '@xlide-test',
		detail: () => t('vba.annotation.xlideTest.detail'),
		origin: 'xlide',
		scope: 'member',
		documentation: () => t('vba.annotation.xlideTest.doc'),
	},
	{
		name: '@xlide-test-skip',
		snippet: '@xlide-test-skip reason="$1"',
		detail: () => t('vba.annotation.xlideTestSkip.detail'),
		origin: 'xlide',
		scope: 'member',
		documentation: () => t('vba.annotation.xlideTestSkip.doc'),
	},
	{
		name: '@xlide-test-xfail',
		snippet: '@xlide-test-xfail reason="$1"',
		detail: () => t('vba.annotation.xlideTestXfail.detail'),
		origin: 'xlide',
		scope: 'member',
		documentation: () => t('vba.annotation.xlideTestXfail.doc'),
	},

	// ---- Custom foldable region directives ----
	{
		name: '@Region',
		snippet: '@Region ${1:Name}',
		detail: () => t('vba.annotation.region.detail'),
		origin: 'xlide',
		scope: 'statement',
		documentation: () => t('vba.annotation.region.doc'),
	},
	{
		name: '@End Region',
		snippet: '@End Region',
		detail: () => t('vba.annotation.endRegion.detail'),
		origin: 'xlide',
		scope: 'statement',
		documentation: () => t('vba.annotation.endRegion.doc'),
	},
];

const HASH_REGION_SPECS: readonly CommentAnnotationSpec[] = [
	{
		name: '#region',
		snippet: '#region ${1:Name}',
		detail: () => t('vba.annotation.hashRegion.detail'),
		origin: 'xlide',
		scope: 'statement',
		documentation: () => t('vba.annotation.hashRegion.doc'),
	},
	{
		name: '#endregion',
		snippet: '#endregion',
		detail: () => t('vba.annotation.hashEndRegion.detail'),
		origin: 'xlide',
		scope: 'statement',
		documentation: () => t('vba.annotation.hashEndRegion.doc'),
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
		details: [t('vba.annotation.hoverDetail', {
			origin: annotationOriginLabel(spec.origin),
			scope: annotationScopeLabel(spec.scope),
		})],
		span,
		documentation: spec.documentation(),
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
				detail: `${item.xlideCode}: ${item.detail()}`,
				documentation: t('vba.annotation.ignore.mapsToRule', { code: formatDiagnosticRuleLabel(item.xlideCode) }),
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
				detail: spec.detail(),
				documentation: spec.documentation(),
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
			detail: spec.detail(),
			documentation: spec.documentation(),
			sortText: `3:${String(index).padStart(2, '0')}:${spec.name}`,
			range: { start: commentStart, end },
			exclusive: true,
		}));
}
