// Empty string literal style/performance rule (#353):
// `""` allocates an empty BSTR in VBA, whereas `vbNullString` is a null BSTR
// pointer with zero allocation.
//
// Deliberately skips every context where `vbNullString` is invalid syntax or
// changes runtime behavior:
//   - `Attribute` lines (`Attribute VB_Description = ""`)
//   - Conditional compilation directives (`#Const`, `#If`, `#ElseIf`)
//   - `Declare` statements (`Lib ""`, `Alias ""`, external `Optional` defaults)
//   - `StrPtr("")` / `VBA.StrPtr("")` (`StrPtr("") <> 0`, `StrPtr(vbNullString) = 0`)
//   - Arguments to `Declare`d external DLL/Win32 procedures, where C APIs often
//     distinguish a NULL pointer (`vbNullString`) from an empty string buffer (`""`)
//   - Inactive `#If` arms

import type { VbaToken } from '../../lexer/tokenKinds';
import { tokenizeCached } from '../../lexer/tokenize';
import type { ModuleNode, Span } from '../../parser/nodes';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { PushFn } from '../analysisContext';

function offsetInSpans(offset: number, spans: readonly Span[]): boolean {
	for (const span of spans) {
		if (offset >= span.start && offset < span.end) {
			return true;
		}
	}
	return false;
}

/**
 * Splits a token stream into logical statements (separated by `newline` or
 * `colon`), dropping comments. Preserves original token offsets.
 */
function logicalStatements(tokens: readonly VbaToken[]): VbaToken[][] {
	const statements: VbaToken[][] = [];
	let current: VbaToken[] = [];
	for (const token of tokens) {
		if (token.kind === 'comment') {
			continue;
		}
		if (token.kind === 'newline' || token.kind === 'colon') {
			if (current.length > 0) {
				statements.push(current);
				current = [];
			}
			continue;
		}
		current.push(token);
	}
	if (current.length > 0) {
		statements.push(current);
	}
	return statements;
}

/**
 * True when `index` is directly inside a call to `StrPtr(...)` (or `VBA.StrPtr(...)`),
 * or inside a call to a `Declare`d external DLL procedure.
 */
function isPointerSensitiveCallArg(
	stmt: readonly VbaToken[],
	index: number,
	externalNames: ReadonlySet<string>,
): boolean {
	// 1. Direct parenthesized argument: check enclosing call frame(s) on the paren stack.
	const parenCalls: string[] = [];
	for (let i = 0; i < index; i++) {
		const tok = stmt[i];
		if (tok.kind === 'punctuation' && tok.rawText === '(') {
			const prev = stmt[i - 1];
			const name = prev && (prev.kind === 'identifier' || prev.kind === 'keyword')
				? prev.rawText.toLowerCase()
				: '';
			parenCalls.push(name);
		} else if (tok.kind === 'punctuation' && tok.rawText === ')') {
			parenCalls.pop();
		}
	}

	// Check immediate enclosing call for StrPtr(...) and any enclosing call for external Declare.
	const innermost = parenCalls.length > 0 ? parenCalls[parenCalls.length - 1] : '';
	if (innermost === 'strptr') {
		return true;
	}
	for (const callee of parenCalls) {
		if (callee.length > 0 && externalNames.has(callee)) {
			return true;
		}
	}

	// 2. Parenless statement call to a Declared external sub: `ApiSub arg1, ""` or `Call ApiSub(...)`.
	if (externalNames.size > 0 && parenCalls.length === 0) {
		const head = stmt[0];
		if (head && (head.kind === 'identifier' || head.kind === 'keyword')) {
			const headLower = head.rawText.toLowerCase();
			if (externalNames.has(headLower) && index > 0) {
				return true;
			}
		}
	}

	return false;
}

export function checkEmptyStringLiterals(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	// Fast exit: modules without two adjacent quotes cannot hold `""`.
	if (!source.includes('""')) {
		return;
	}

	const skipSpans: Span[] = [];
	const externalNames = new Set<string>();
	for (const member of mod.members) {
		if (member.kind === 'Declare') {
			skipSpans.push(member.span);
			if (member.name) {
				externalNames.add(member.name.toLowerCase());
			}
		} else if (member.kind === 'Attribute') {
			skipSpans.push(member.span);
		}
	}

	const tokens = tokenizeCached(source);
	for (const stmt of logicalStatements(tokens)) {
		const first = stmt[0];
		if (!first) {
			continue;
		}

		// Conditional compilation directives (`#Const`, `#If`, `#ElseIf`) cannot use `vbNullString`.
		if (first.kind === 'directive') {
			continue;
		}

		// Module or procedure-level `Attribute` lines require literal strings.
		if ((first.kind === 'keyword' || first.kind === 'identifier')
			&& first.rawText.toLowerCase() === 'attribute') {
			continue;
		}

		for (let i = 0; i < stmt.length; i++) {
			const token = stmt[i];
			if (token.kind !== 'stringLiteral' || token.rawText !== '""') {
				continue;
			}

			if (activity && activity.isInactive({ start: token.start, end: token.end })) {
				continue;
			}

			if (offsetInSpans(token.start, skipSpans)) {
				continue;
			}

			if (isPointerSensitiveCallArg(stmt, i, externalNames)) {
				continue;
			}

			push(
				'emptyStringLiteral',
				'Empty string literal "" allocates a BSTR; use vbNullString instead.',
				{ start: token.start, end: token.end },
			);
		}
	}
}
