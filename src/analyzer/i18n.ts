// Host-agnostic localization seam for the shared VBA and Power Query analyzer.
//
// Pure TypeScript with zero `vscode` and zero Node-builtin dependencies so it
// runs identically in the VS Code desktop extension host, VS Code Web, and
// standalone Node.js sidecars such as `xlide_vbide`.
//
// Hosts inject a flat `{ [key]: template }` catalog via `setAnalyzerMessages`,
// and any key absent (or empty) in the injected catalog falls back to the
// canonical English (`en`) template. Placeholders are always named (`{name}`)
// so target locales can reorder clauses freely.

import {
	CANONICAL_PQ_MESSAGES,
	CANONICAL_VBA_CORE_DIAG_MESSAGES,
	CANONICAL_VBA_FIX_MESSAGES,
	CANONICAL_VBA_HOVER_MESSAGES,
	CANONICAL_VBA_REFACTOR_MESSAGES,
} from './i18nCatalog';
import { CANONICAL_VBA_COMPLETION_MESSAGES } from './i18nCompletionCatalog';
import { CANONICAL_VBA_DIRECT_DIAG_MESSAGES } from './i18nVbaDirectDiagCatalog';
import { CANONICAL_VBA_RULE_DIAG_MESSAGES } from './i18nVbaDiagnosticsCatalog';
import { CANONICAL_VBA_ERROR_MESSAGES } from './i18nVbaErrorsCatalog';
import { CANONICAL_VBA_PHRASES_PART1_MESSAGES } from './i18nVbaPhrasesPart1Catalog';
import { CANONICAL_VBA_PHRASES_PART2_MESSAGES } from './i18nVbaPhrasesPart2Catalog';
import { CANONICAL_VBA_PHRASES_PART3_MESSAGES } from './i18nVbaPhrasesPart3Catalog';
import { CANONICAL_VBA_PHRASES_PART4_MESSAGES } from './i18nVbaPhrasesPart4Catalog';

export type AnalyzerMessageParams = Readonly<Record<string, string | number | boolean | null | undefined>>;

export interface LocaleCatalogValidationIssue {
	kind: 'unknown-key' | 'placeholder-mismatch' | 'empty-template';
	key: string;
	missingPlaceholders?: string[];
	extraPlaceholders?: string[];
}

const PLACEHOLDER_RE = /\{([A-Za-z_][A-Za-z0-9_]*)\}/g;

const canonicalMessages = new Map<string, string>([
	...Object.entries(CANONICAL_PQ_MESSAGES),
	...Object.entries(CANONICAL_VBA_CORE_DIAG_MESSAGES),
	...Object.entries(CANONICAL_VBA_RULE_DIAG_MESSAGES),
	...Object.entries(CANONICAL_VBA_ERROR_MESSAGES),
	...Object.entries(CANONICAL_VBA_PHRASES_PART1_MESSAGES),
	...Object.entries(CANONICAL_VBA_PHRASES_PART2_MESSAGES),
	...Object.entries(CANONICAL_VBA_PHRASES_PART3_MESSAGES),
	...Object.entries(CANONICAL_VBA_PHRASES_PART4_MESSAGES),
	...Object.entries(CANONICAL_VBA_DIRECT_DIAG_MESSAGES),
	...Object.entries(CANONICAL_VBA_COMPLETION_MESSAGES),
	...Object.entries(CANONICAL_VBA_FIX_MESSAGES),
	...Object.entries(CANONICAL_VBA_HOVER_MESSAGES),
	...Object.entries(CANONICAL_VBA_REFACTOR_MESSAGES),
]);
let activeOverrides: Map<string, string> | null = null;

/**
 * Registers canonical English (`en`) templates from analyzer submodules (such
 * as `ruleMetadata.ts`) without creating circular imports or duplicating text.
 */
export function registerCanonicalAnalyzerMessages(entries: Readonly<Record<string, string>>): void {
	for (const [key, template] of Object.entries(entries)) {
		canonicalMessages.set(key, template);
	}
}

/**
 * Injects a localized message catalog (or `null` to restore canonical English).
 * Any key omitted or empty in `catalog` automatically falls back to `en`.
 */
export function setAnalyzerMessages(catalog: Readonly<Record<string, string>> | null): void {
	if (!catalog) {
		activeOverrides = null;
		return;
	}
	const map = new Map<string, string>();
	for (const [key, value] of Object.entries(catalog)) {
		if (typeof value === 'string' && value.length > 0) {
			map.set(key, value);
		}
	}
	activeOverrides = map.size > 0 ? map : null;
}

/** Restores the default canonical English (`en`) catalog. */
export function resetAnalyzerMessages(): void {
	activeOverrides = null;
}

/** Returns a snapshot of the canonical English (`en`) message catalog. */
export function getCanonicalAnalyzerMessages(): Readonly<Record<string, string>> {
	const out: Record<string, string> = {};
	for (const [key, value] of canonicalMessages) {
		out[key] = value;
	}
	return out;
}

/** Returns a snapshot of the effective message catalog (`en` merged with active overrides). */
export function getAnalyzerMessages(): Readonly<Record<string, string>> {
	const out = getCanonicalAnalyzerMessages() as Record<string, string>;
	if (activeOverrides) {
		for (const [key, value] of activeOverrides) {
			out[key] = value;
		}
	}
	return out;
}

/** Extracts the set of named `{placeholder}` identifiers in a message template. */
export function extractPlaceholders(template: string): Set<string> {
	const found = new Set<string>();
	PLACEHOLDER_RE.lastIndex = 0;
	let match: RegExpExecArray | null;
	while ((match = PLACEHOLDER_RE.exec(template)) !== null) {
		found.add(match[1]);
	}
	return found;
}

/**
 * Translates a message key using the active locale catalog with per-key `en`
 * fallback and named `{placeholder}` interpolation.
 */
export function t(key: string, params?: AnalyzerMessageParams): string {
	const template = activeOverrides?.get(key) ?? canonicalMessages.get(key) ?? key;
	if (!params) {
		return template;
	}
	return template.replace(PLACEHOLDER_RE, (whole, name: string) => (
		Object.prototype.hasOwnProperty.call(params, name) ? String(params[name]) : whole
	));
}

/** Joins items with a locale-aware "and" conjunction (`" and "` in English). */
export function joinLocalizedAnd(items: readonly string[]): string {
	return items.join(t('vba.common.listAndSep'));
}

/** Joins items with a locale-aware "or" conjunction (`" or "` in English). */
export function joinLocalizedOr(items: readonly string[]): string {
	return items.join(t('vba.common.listOrSep'));
}

/**
 * Formats a type or construct name with a locale-appropriate indefinite phrase
 * (`"a Long"` / `"an Integer"` in English, `"{name}"` in article-less locales).
 */
export function formatLocalizedIndefinite(name: string, soundHint = name): string {
	return /^[aeiou]/i.test(soundHint)
		? t('vba.common.indefiniteAn', { name })
		: t('vba.common.indefiniteA', { name });
}

/** Localizes a host or runtime member kind (`method`, `property`, `event`, `function`, `statement`). */
export function localizedMemberKind(kind: string): string {
	switch (kind) {
		case 'method':
			return t('vba.hover.kind.method');
		case 'property':
			return t('vba.hover.kind.property');
		case 'event':
			return t('vba.hover.kind.event');
		case 'function':
			return t('vba.hover.kind.function');
		case 'statement':
			return t('vba.hover.kind.statement');
		default:
			return kind;
	}
}

/** Localizes a property read/write access contract (`read-only`, `read/write`, `write-only`). */
export function localizedMemberAccess(access: string): string {
	switch (access) {
		case 'read-only':
			return t('vba.hover.access.readOnly');
		case 'read/write':
			return t('vba.hover.access.readWrite');
		case 'write-only':
			return t('vba.hover.access.writeOnly');
		default:
			return access;
	}
}

/**
 * Validates an external locale catalog against the canonical `en` catalog:
 * flags unknown keys, empty templates, and any key whose `{placeholder}` set
 * differs from the canonical English template.
 */
export function validateLocaleCatalog(
	catalog: Readonly<Record<string, string>>,
): LocaleCatalogValidationIssue[] {
	const issues: LocaleCatalogValidationIssue[] = [];
	for (const [key, value] of Object.entries(catalog)) {
		const canonical = canonicalMessages.get(key);
		if (canonical === undefined) {
			issues.push({ kind: 'unknown-key', key });
			continue;
		}
		if (typeof value !== 'string' || value.trim().length === 0) {
			issues.push({ kind: 'empty-template', key });
			continue;
		}
		const expected = extractPlaceholders(canonical);
		const actual = extractPlaceholders(value);
		const missing = [...expected].filter((name) => !actual.has(name)).sort();
		const extra = [...actual].filter((name) => !expected.has(name)).sort();
		if (missing.length > 0 || extra.length > 0) {
			issues.push({
				kind: 'placeholder-mismatch',
				key,
				...(missing.length > 0 ? { missingPlaceholders: missing } : {}),
				...(extra.length > 0 ? { extraPlaceholders: extra } : {}),
			});
		}
	}
	return issues;
}
