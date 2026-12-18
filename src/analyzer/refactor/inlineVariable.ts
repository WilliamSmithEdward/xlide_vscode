import { parseModule } from '../parser/parseModule';
import type { ModuleNode } from '../parser/nodes';
import { procedureAtOffset } from '../parser/nodes';
import { refactor, refuse, type VbaRefactorResult, type VbaTextEdit } from './refactorTypes';
import { assignmentAt, localDeclaration, localUsesIn, nameAt } from './shared';
import { statementRemovalSpan, mergeRemovals } from './shared';
import { IDENT_RE } from '../lexer/tokenHelpers';
import { t } from '../i18n';

/**
 * Inline Variable: a local is replaced by what it was assigned, and its
 * declaration and assignment go.
 *
 *     Dim limit As Long
 *     limit = 3
 *     If n > limit Then
 *
 *     If n > 3 Then
 *
 * Only an ATOMIC value - a literal or a plain name - is inlined, and this is
 * where VBA differs from every language that has this refactoring. Elsewhere a
 * compound initialiser is inlined with brackets round it to keep precedence.
 * In VBA `Foo (x)` passes x BY VALUE where `Foo x` passes it by reference, so
 * adding brackets can change what a call does to its arguments. There is no
 * safe bracket, so a compound value is refused outright rather than
 * parenthesised.
 */

export interface InlineVariableInput {
	source: string;
	/** Offset of the caret, on the local's declaration or on any use of it. */
	offset: number;
}

export function inlineVariable(input: InlineVariableInput): VbaRefactorResult {
	const { source } = input;
	const name = nameAt(source, input.offset);
	if (!name) {
		return refuse(t('vba.refactor.inlineVariable.caretOnVariable'));
	}

	const module: ModuleNode = parseModule(source);
	const procedure = procedureAtOffset(module, input.offset);
	if (!procedure) {
		return refuse(t('vba.refactor.inlineVariable.insideProcedure'));
	}

	const group = localDeclaration(procedure.body, name);
	if (!group) {
		return refuse(t('vba.refactor.shared.notLocalInProcedure', { name }));
	}
	const declSpan = group.span;
	if (group.isConst) {
		return refuse(t('vba.refactor.inlineVariable.isConst', { name }));
	}
	if (/^static$/i.test(group.modifier)) {
		return refuse(t('vba.refactor.shared.staticKeepsValue', { name }));
	}
	if (group.declarations.length > 1) {
		return refuse(t('vba.refactor.shared.sharesDeclarationLine', { name }));
	}
	if (group.declarations[0].isArray) {
		return refuse(t('vba.refactor.inlineVariable.isArray', { name }));
	}

	// Every occurrence inside the procedure, typed. The declaration's own name
	// is not a use; the one write is the assignment being inlined.
	const { uses, writes } = localUsesIn(source, procedure, declSpan, name);
	if (writes.length === 0) {
		return refuse(t('vba.refactor.inlineVariable.neverAssigned', { name }));
	}
	if (writes.length > 1) {
		return refuse(t('vba.refactor.inlineVariable.assignedMultipleTimes', { name, count: writes.length }));
	}

	const assigned = assignmentAt(source, procedure.body, writes[0].offset, name);
	if ('refusal' in assigned) {
		return refuse(assigned.refusal);
	}
	const { assignment, value } = assigned;
	if (!isAtomic(value)) {
		return refuse(t('vba.refactor.inlineVariable.nonAtomicExpression', { name }));
	}
	// Every remaining use has to come AFTER the assignment; a read above it
	// reads the default value, and inlining would silently change it.
	const reads = uses.filter((occ) => occ.offset !== writes[0].offset);
	const early = reads.find((occ) => occ.offset < assignment.span.start);
	if (early) {
		return refuse(t('vba.refactor.inlineVariable.readBeforeAssigned', { name, value }));
	}

	const edits: VbaTextEdit[] = [
		{ span: statementRemovalSpan(source, group.span), newText: '' },
		{ span: statementRemovalSpan(source, assignment.span), newText: '' },
		...reads.map((occ) => {
			// In VBA `^` binds tighter than unary `-`: `-1 ^ 2` is `-(1 ^ 2) = -1`,
			// whereas `x ^ 2` with `x = -1` is `(-1) ^ 2 = 1`.
			let replacement = value;
			if (value.startsWith('-')) {
				let after = occ.offset + name.length;
				while (after < source.length && (source[after] === ' ' || source[after] === '\t')) {
					after++;
				}
				if (source[after] === '^') {
					replacement = `(${value})`;
				}
			}
			return {
				span: { start: occ.offset, end: occ.offset + name.length },
				newText: replacement,
			};
		}),
	];

	return refactor(t('vba.refactor.inlineVariable.title', { name }), mergeRemovals(edits));
}

/**
 * A literal or a plain name - the only values that mean the same thing
 * wherever they are dropped, with no brackets and no precedence to keep.
 */
function isAtomic(value: string): boolean {
	return /^-?\d+(?:\.\d+)?$/.test(value)
		|| /^&[HO][0-9A-F]+&?$/i.test(value)
		|| /^"(?:[^"]|"")*"$/.test(value)
		|| /^#[^#]*#$/.test(value)
		|| /^(?:True|False|Nothing|Empty|Null)$/i.test(value)
		|| IDENT_RE.test(value);
}
