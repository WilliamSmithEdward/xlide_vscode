// Diagnostics rule registry (audit #0).
//
// One ordered table of every active rule, each entry adapting the shared
// per-pass context to the rule function's signature. `runRules` in
// analyzeModule.ts is a loop over this array; the entry order is the
// engine's historical invocation order and is part of the public behavior
// (diagnostic output order), so append new rules thoughtfully and keep the
// slice ordering in sync with tests/analyzer/vbaDiagnostics.test.ts and
// tests/analyzer/diagnostics/.

import type { DiagnosticRuleEntry } from './registryTypes';
import { REGISTRY_STRUCTURE_RULES } from './registryStructureRules';
import { REGISTRY_SEMANTIC_RULES } from './registrySemanticRules';

export type { DiagnosticRuleEntry } from './registryTypes';

/**
 * Every active rule in invocation order. Rules are independent: each only
 * reads the shared context and reports through its own `push`, so an entry
 * can be understood (and profiled) in isolation.
 */
export const DIAGNOSTIC_RULE_REGISTRY: readonly DiagnosticRuleEntry[] = [
	...REGISTRY_STRUCTURE_RULES,
	...REGISTRY_SEMANTIC_RULES,
];
