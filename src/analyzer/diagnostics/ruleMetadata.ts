// Diagnostic rule catalog (MS-VBAL Phase 5: Active Diagnostics).
//
// Every active diagnostic the analyzer can raise is described here once: a
// stable `code` (shown in the Problems panel and usable in `// xlide-disable`
// style tooling later), a human title, a default severity, category, VBE compile
// equivalence, the MS-VBAL section it enforces, and a confidence level. Only
// *high-confidence*, deterministic rules are enabled - rules that would need an
// expression-level binder or a complete host catalogue to avoid false positives
// remain deliberately out of scope until the binder can prove them.
//
// The cross-module call rule that is enabled - `unknownCallStatement` - fires
// only on a *call statement* whose callee is a bare (non-member) identifier (the
// lone-identifier `DoStartup`, the parenless `MsgBox "hi"`, or `Call Foo`) whose
// name resolves to no procedure anywhere in the project, no VBA runtime
// function/statement, no host global or Application member, and no in-scope
// declaration. The `undeclaredVariable` rule follows the same shape: it only
// fires when project-visible identifiers are available, and it scans
// high-confidence write/read positions while skipping type-name, label,
// named-argument, and unresolved external-call positions.
//
// Pure data: no `vscode` dependency. The VS Code layer maps `severity` onto
// `vscode.DiagnosticSeverity` and `code`/`source` onto the diagnostic.

import { registerCanonicalAnalyzerMessages, t } from '../i18n';
import { DIAGNOSTIC_RULES_CORE } from './ruleMetadataCore';
import { DIAGNOSTIC_RULES_LANGUAGE } from './ruleMetadataLanguage';
import { DIAGNOSTIC_RULES_RUNTIME } from './ruleMetadataRuntime';
import type {
	DiagnosticRuleMetadata,
	DiagnosticSeverityOverride,
	DiagnosticSuppressionScope,
} from './ruleMetadataTypes';

export type {
	DiagnosticCategory,
	DiagnosticEvidenceKind,
	DiagnosticRuleMetadata,
	DiagnosticSeverity,
	DiagnosticSeverityOverride,
	DiagnosticSuppressionScope,
} from './ruleMetadataTypes';

const DEFAULT_DIAGNOSTIC_SUPPRESSION_SCOPES: readonly DiagnosticSuppressionScope[] = [
	'block',
	'member',
	'module',
];


/** The catalogue of active diagnostic rules, keyed by a stable rule name. */
export const DIAGNOSTIC_RULES = {
	...DIAGNOSTIC_RULES_CORE,
	...DIAGNOSTIC_RULES_RUNTIME,
	...DIAGNOSTIC_RULES_LANGUAGE,
} satisfies Record<string, DiagnosticRuleMetadata>;

/** Structural diagnostics emitted by the dependency-free block-balance analyzer. */
export const STRUCTURAL_DIAGNOSTIC_RULES = {
	missingBlockCloser: {
		code: 'missing-block-closer',
		title: 'Missing block closer',
		defaultSeverity: 'error',
		category: 'syntax',
		vbeCompileEquivalent: true,
		diagnosticKind: 'compile-error',
		source: 'XLIDE',
		specReference: 'MS-VBAL 5.4 (block statements) / VBE compile structure',
		confidence: 'high',
	},
	unmatchedBlockCloser: {
		code: 'unmatched-block-closer',
		title: 'Unmatched block closer',
		defaultSeverity: 'error',
		category: 'syntax',
		vbeCompileEquivalent: true,
		diagnosticKind: 'compile-error',
		source: 'XLIDE',
		specReference: 'MS-VBAL 5.4 (block statements) / VBE compile structure',
		confidence: 'high',
	},
	mismatchedEndKeyword: {
		code: 'mismatched-end-keyword',
		title: 'Mismatched procedure End keyword',
		defaultSeverity: 'warning',
		category: 'syntax',
		// The finding sets its own level. A Property takes any procedure
		// closer, so there it is this style warning. A Sub or a Function
		// closed with another's closer is refused, "Expected End Sub" or
		// "Expected End Function", and is reported at error level (issue
		// #1726, measured in Excel, Word, PowerPoint and Access 16.0).
		vbeCompileEquivalent: false,
		diagnosticKind: 'style-policy',
		source: 'XLIDE',
		specReference: 'VBE oracle: a Property closes with End Sub, End Function or End Property; a Sub or Function with its own closer only, else "Expected End Sub" / "Expected End Function"; MS-VBAL 5.3.1',
		allowSeverityDowngrade: true,
		confidence: 'high',
	},
} satisfies Record<string, DiagnosticRuleMetadata>;

const ALL_DIAGNOSTIC_RULE_ENTRIES: DiagnosticRuleMetadata[] = [
	...Object.values(DIAGNOSTIC_RULES),
	...Object.values(STRUCTURAL_DIAGNOSTIC_RULES),
];

// Register every rule's canonical English title under `rule.<code>.title` and
// replace `rule.title` with an enumerable getter backed by `t(...)` so runtime
// locale changes take effect immediately with zero startup overhead.
const canonicalRuleTitles: Record<string, string> = {};
for (const rule of ALL_DIAGNOSTIC_RULE_ENTRIES) {
	const key = `rule.${rule.code}.title`;
	canonicalRuleTitles[key] = rule.title;
	Object.defineProperty(rule, 'title', {
		get: () => t(key),
		enumerable: true,
		configurable: true,
	});
}
registerCanonicalAnalyzerMessages(canonicalRuleTitles);

const DIAGNOSTIC_METADATA_BY_CODE = new Map<string, DiagnosticRuleMetadata>(
	ALL_DIAGNOSTIC_RULE_ENTRIES.map((rule) => [rule.code, rule]),
);

const XLIDE_DIAGNOSTIC_SOURCE = 'XLIDE';

/** Returns metadata for semantic and structural diagnostic codes. */
export function diagnosticMetadataForCode(
	code: string | undefined,
): DiagnosticRuleMetadata | undefined {
	const normalized = normalizeDiagnosticRuleCode(code);
	if (!normalized) {
		return undefined;
	}
	return DIAGNOSTIC_METADATA_BY_CODE.get(normalized);
}

/**
 * Formats a diagnostic rule for user-facing action labels as
 * "<localized title> (<code>)", falling back to `code` when no metadata entry
 * exists or the title already matches the code.
 */
export function formatDiagnosticRuleLabel(code: string): string {
	const title = diagnosticMetadataForCode(code)?.title?.trim();
	if (!title || title.toLowerCase() === code.trim().toLowerCase()) {
		return code;
	}
	return `${title} (${code})`;
}

/** Metadata for every active diagnostic rule, sorted by stable diagnostic code. */
export function allDiagnosticRuleMetadata(): DiagnosticRuleMetadata[] {
	return Array.from(DIAGNOSTIC_METADATA_BY_CODE.values())
		.sort((left, right) => left.code.localeCompare(right.code));
}

/** Severity override choices allowed for one diagnostic code. */
export function allowedDiagnosticSeverityOverridesForCode(
	code: string | undefined,
): readonly DiagnosticSeverityOverride[] {
	const meta = diagnosticMetadataForCode(code);
	if (!meta) {
		return [];
	}
	if (meta.defaultSeverity === 'error') {
		return meta.allowSeverityDowngrade ? ['warning'] : [];
	}
	return ['off'];
}

/** Normalizes one guarded severity override. Invalid or disallowed values are ignored. */
export function normalizeDiagnosticSeverityOverride(
	code: string | undefined,
	value: unknown,
): DiagnosticSeverityOverride | undefined {
	if (!isDiagnosticSeverityOverride(value)) {
		return undefined;
	}
	const allowed = allowedDiagnosticSeverityOverridesForCode(code);
	return allowed.includes(value) ? value : undefined;
}

/** Normalizes a user-provided map keyed by stable diagnostic code. */
export function normalizeDiagnosticSeverityOverrides(
	value: unknown,
): Record<string, DiagnosticSeverityOverride> {
	if (!value || typeof value !== 'object' || Array.isArray(value)) {
		return {};
	}
	const normalized: Record<string, DiagnosticSeverityOverride> = {};
	for (const [rawCode, rawSeverity] of Object.entries(value)) {
		const code = normalizeDiagnosticRuleCode(rawCode);
		const severity = normalizeDiagnosticSeverityOverride(code, rawSeverity);
		if (code && severity) {
			normalized[code] = severity;
		}
	}
	return sortDiagnosticSeverityOverrides(normalized);
}

/** True when a raw value is part of the severity-override vocabulary. */
function isDiagnosticSeverityOverride(value: unknown): value is DiagnosticSeverityOverride {
	return value === 'off' || value === 'information' || value === 'warning' || value === 'error';
}

export function normalizeDiagnosticRuleCode(code: unknown): string | undefined {
	return typeof code === 'string' ? code.trim().toLowerCase() || undefined : undefined;
}

function sortDiagnosticSeverityOverrides(
	overrides: Record<string, DiagnosticSeverityOverride>,
): Record<string, DiagnosticSeverityOverride> {
	return Object.fromEntries(
		Object.entries(overrides).sort(([left], [right]) => left.localeCompare(right)),
	);
}

/** Rule-level suppression scopes before narrowing by the diagnostic's source position. */
export function diagnosticSuppressionScopesForCode(
	code: string | undefined,
): readonly DiagnosticSuppressionScope[] {
	return diagnosticMetadataForCode(code)?.suppressionScopes ?? DEFAULT_DIAGNOSTIC_SUPPRESSION_SCOPES;
}

/** Problems-panel source label for a diagnostic code. */
export function diagnosticSourceForCode(code: string | undefined): string {
	const meta = diagnosticMetadataForCode(code);
	if (!meta) {
		return XLIDE_DIAGNOSTIC_SOURCE;
	}
	if (meta.vbeCompileEquivalent) {
		return `${XLIDE_DIAGNOSTIC_SOURCE}/VBE`;
	}
	switch (meta.diagnosticKind) {
		case 'deterministic-runtime-error':
			return `${XLIDE_DIAGNOSTIC_SOURCE}/runtime`;
		case 'runtime-risk':
			return `${XLIDE_DIAGNOSTIC_SOURCE}/risk`;
		case 'style-policy':
			return `${XLIDE_DIAGNOSTIC_SOURCE}/style`;
		case 'compile-error':
			return XLIDE_DIAGNOSTIC_SOURCE;
	}
}

/** True for canonical and metadata-expanded XLIDE diagnostic source labels. */
export function isXlideDiagnosticSource(source: string | undefined): boolean {
	return source === XLIDE_DIAGNOSTIC_SOURCE || source?.startsWith(`${XLIDE_DIAGNOSTIC_SOURCE}/`) === true;
}

/** Stable rule-name keys of {@link DIAGNOSTIC_RULES}. */
export type DiagnosticRuleName = keyof typeof DIAGNOSTIC_RULES;
