// Canonical English (`en`) message templates for the shared VBA and Power Query
// analyzer. Rule titles (`rule.<code>.title`) are registered directly from
// `ruleMetadata.ts` so there is a single source of truth for all 230+ rules.
//
// Invariants:
// - Every placeholder is a named `{identifier}` (never positional `{0}`) so
//   target locales like Japanese, Korean, and German can reorder clauses.
// - Never translate diagnostic rule codes, `'@Ignore` directives, VBA/M
//   keywords, or type names.

export const CANONICAL_PQ_MESSAGES: Readonly<Record<string, string>> = {
	'pq.diag.unterminatedBlockComment': 'Unterminated block comment (missing */).',
	'pq.diag.unterminatedQuotedIdentifier': 'Unterminated quoted identifier (missing closing ").',
	'pq.diag.unterminatedStringLiteral': 'Unterminated string literal (missing closing ").',
	'pq.diag.unexpectedToken': "Unexpected '{token}' with no matching opener.",
	'pq.diag.mismatchedDelimiter': "Expected '{expected}' to close '{open}', found '{actual}'.",
	'pq.diag.unexpectedIn': "Unexpected 'in' without a matching 'let'.",
	'pq.diag.trailingCommaBeforeIn': "Trailing comma before 'in' is not valid in Power Query M.",
	'pq.diag.unclosedDelimiter': "Unclosed '{open}' (missing '{expected}').",
	'pq.diag.letMissingIn': "'let' expression is missing a matching 'in' clause.",
	'pq.diag.letEmptyBindings': "'let' expression must contain at least one variable binding before 'in'.",
	'pq.diag.divisionByZero': 'Division by literal zero produces Infinity or NaN in Power Query M.',
	'pq.diag.duplicateStepName': "Duplicate step name '{name}' in let expression.",
	'pq.diag.tableBufferBeforeStep': "Step '{bufferStep}' calls Table.Buffer before '{step}', which breaks query folding and forces full table materialization.",
	'pq.diag.unusedStep': "Step '{name}' is never referenced by a later step or the 'in' result.",
	'pq.diag.unknownStdlibMemberWithSuggestion': "'{fullName}' is not a known Excel Power Query member. Did you mean '{suggestion}'?",
	'pq.diag.unknownStdlibMember': "'{fullName}' is not a known Excel Power Query member.",
	'pq.diag.cyclicQueryDependency': 'Cyclic query dependency detected: {cycle}.',
	'pq.diag.duplicateRecordField': "Duplicate record field '{field}' in record literal.",
	'pq.diag.selfReferencingStep': "Step '{name}' references itself without '@{name}', causing a cyclic reference error at runtime.",
	'pq.diag.cyclicStepDependency': 'Cyclic step dependency detected: {cycle}.',
	'pq.diag.duplicateTableColumn': "Duplicate column name '{column}' in #table literal.",
	'pq.diag.dynamicWebContentsUrl': "Web.Contents uses dynamic URL concatenation ('&'). Prefer a static base URL with [RelativePath = ..., Query = ...] options for refresh compatibility.",
	'pq.diag.hardcodedUserProfilePath': 'Hardcoded user-profile path in {fullName}. Consider using a Power Query Parameter so the workbook stays portable across machines.',
	'pq.diag.duplicateRenameTargetColumn': "Duplicate target column name '{target}' in Table.RenameColumns.",
	'pq.diag.expensiveCallInEach': "Calling '{fullName}' inside an 'each' row expression can cause O(N^2) evaluation. Precompute counts in a prior step when possible.",
	'pq.diag.argumentCountMismatch': "'{name}' expects {expected} argument(s), but got {actual}.",
};
