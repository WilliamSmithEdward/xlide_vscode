// Shared type definitions for the diagnostic rule catalog.

/** Severity of a diagnostic, independent of the VS Code enum. */
export type DiagnosticSeverity = 'error' | 'warning' | 'information';

/** User-configurable severity override value for an analysis rule. */
export type DiagnosticSeverityOverride = DiagnosticSeverity | 'off';

/** Analysis suppression scopes exposed by the project analysis UI. */
export type DiagnosticSuppressionScope = 'block' | 'member' | 'module';

/** Broad purpose bucket used by tests, docs, and future filtering. */
export type DiagnosticCategory =
	| 'syntax'
	| 'lexer'
	| 'parser'
	| 'realtime-recovery'
	| 'declaration'
	| 'semantic'
	| 'project-symbol'
	| 'module-kind'
	| 'office-host'
	| 'style';

/** Why a rule is surfaced at its default severity. */
export type DiagnosticEvidenceKind =
	| 'compile-error'
	| 'deterministic-runtime-error'
	| 'runtime-risk'
	| 'style-policy';

/** Static description of a single diagnostic rule. */
export interface DiagnosticRuleMetadata {
	/** Stable identifier shown as the diagnostic code. */
	code: string;
	/** Short human-readable title. */
	title: string;
	/** Severity used unless the user overrides it. */
	defaultSeverity: DiagnosticSeverity;
	/** Broad purpose bucket for the diagnostic. */
	category: DiagnosticCategory;
	/** True when the diagnostic is expected to match a VBE compile failure. */
	vbeCompileEquivalent: boolean;
	/** Distinguishes compile-time errors from deterministic runtime errors. */
	diagnosticKind: DiagnosticEvidenceKind;
	/** Always 'XLIDE' - the diagnostic source label. */
	source: 'XLIDE';
	/** MS-VBAL section (or other authority) the rule enforces. */
	specReference?: string;
	/** True when the rule needs the whole project, not a single module. */
	requiresWholeProject?: boolean;
	/** Suppression scopes that make sense for this diagnostic rule before source-position filtering. */
	suppressionScopes?: readonly DiagnosticSuppressionScope[];
	/** True when an error rule is allowed to be downgraded to warning by user settings. */
	allowSeverityDowngrade?: boolean;
	/**
	 * `unnecessary` marks code the module does not need: the editor fades
	 * the range instead of underlining it, the way it does for an unused
	 * import elsewhere.
	 */
	tag?: 'unnecessary';
	/** How certain the rule is that a flagged construct is genuinely wrong. */
	confidence: 'high' | 'medium' | 'low';
}
