// Rule: conditional-compilation directive forms the VBE refuses (issue #130).
// Measured in Excel 16.0 (build 20326, 2026-09-26):
//
//  - duplicate-const-directive: `#Const FEATURE = 1` twice in one module ->
//    "Duplicate definition".
//  - directive-trailing-statement: code after a colon on a directive line,
//    `#If VBA7 Then: Debug.Print 1` -> "An # ElseIf, # Else, or # EndIf must
//    be preceded by an # If clause" (the colon ends the directive, and what
//    follows is no longer part of it).
//  - null-directive-condition: `#If Null Then`, `#If Null = 1 Then`, or `#If N`
//    after `#Const N = Null` -> "Invalid use of Null" (issue #208), also in an
//    arm the VBE skips and after a taken arm (issue #1351).
//  - directive-type-mismatch: a condition that is a string VBA cannot read as
//    True or False (`#If "abc"`, `#If ""`, `#If " True "`), or that hands such
//    a string to an operator (`#If Not "abc"`, `#If "abc" = 1`) -> "Type
//    mismatch", even in an arm the VBE skips (Excel 16.0, 2026-10-12); and a
//    `#Const` value that does the same (`#Const A = "abc" + 1`), even unread.
//  - nothing-directive-condition: `#If Nothing Then`, `#If Not Nothing Then`
//    -> "Invalid use of object" (issue #1351), wherever the line is.

import type { ConditionalDirectiveNode, ModuleNode, BodyNode } from '../../parser/nodes';
import {
	invalidConditionDirectives,
	type ConditionalActivityTracker,
	type ConditionalCompilationEnvironment,
} from '../../conditional/conditionalCompilation';
import type { PushFn } from '../analysisContext';
import { tokenizeCached } from '../../lexer/tokenize';
import { colonDirectiveStarts, directiveColon, firstTokenAtOrAfter, tokenWord as tokenText } from '../../lexer/tokenHelpers';
import { lineEndAtOrAfter } from '../../../vbaSourceScan';
import { t } from '../../i18n';

/** What a directive line a colon follows fails to do, by its keyword (issue #1323). */
function colonDirectiveEffect(keyword: string): string {
	switch (keyword) {
		case 'elseif':
		case 'else':
			return t('vba.phrase.directiveForms.colonEffectElse');
		case 'end':
		case 'endif':
			return t('vba.phrase.directiveForms.colonEffectEnd');
		case 'const':
			return t('vba.phrase.directiveForms.colonEffectConst');
		default:
			return t('vba.phrase.directiveForms.colonEffectIf');
	}
}

export function checkDirectiveForms(
	source: string,
	mod: ModuleNode,
	conditionalCompilation: ConditionalCompilationEnvironment | undefined,
	push: PushFn,
	activity?: ConditionalActivityTracker,
): void {
	const directives: ConditionalDirectiveNode[] = [];
	const visit = (nodes: readonly BodyNode[]): void => {
		for (const node of nodes) {
			if (node.kind === 'ConditionalDirective') {
				directives.push(node);
			} else if ('body' in node && Array.isArray(node.body)) {
				visit(node.body as BodyNode[]);
			}
		}
	};
	for (const member of mod.members) {
		if (member.kind === 'ConditionalDirective') {
			directives.push(member);
		} else if (member.kind === 'Procedure') {
			visit(member.body);
		} else if (member.kind === 'Enum' || member.kind === 'Type') {
			for (const directive of member.directives ?? []) {
				directives.push(directive);
			}
		}
	}
	const defined = new Map<string, ConditionalDirectiveNode>();
	for (const directive of directives) {
		if (directive.directiveKind === 'Const' && directive.name) {
			const lower = directive.name.toLowerCase();
			const earlier = defined.get(lower);
			if (earlier) {
				push(
					'duplicateConstDirective',
					t('vba.diag.directiveForms.constIsAlreadyDefinedInThis', { name: directive.name }),
					directive.nameSpan ?? directive.span,
				);
			} else {
				defined.set(lower, directive);
			}
		}
	}
	// A directive line a statement colon follows is no directive: the VBE
	// reads the whole line as code, refused where it is compiled and skipped
	// with a skipped arm (issue #1323). The parser and analyzeVbaStructure
	// read the same lines, so the #If pairing a refused line breaks is theirs.
	const starts = colonDirectiveStarts(source);
	if (starts.size > 0) {
		const tokens = tokenizeCached(source);
		for (const start of starts) {
			if (activity?.isInactive({ start, end: start })) {
				continue;
			}
			const hash = firstTokenAtOrAfter(tokens, start);
			const colon = directiveColon(tokens, hash);
			if (!colon) {
				continue;
			}
			const keyword = tokenText(tokens[hash + 1]);
			const effect = colonDirectiveEffect(keyword);
			// What follows the colon, or the colon itself when nothing does.
			const lineEnd = lineEndAtOrAfter(source, colon.start);
			const after = tokens[tokens.indexOf(colon, hash) + 1];
			const from = after && after.kind !== 'newline' && after.start < lineEnd ? after.start : colon.start;
			push(
				'directiveTrailingStatement',
				t('vba.diag.directiveForms.aAfterACompilerDirectiveMakes', { effect }),
				{ start: from, end: from === colon.start ? colon.end : lineEnd },
			);
		}
	}
	for (const item of invalidConditionDirectives(mod, conditionalCompilation)) {
		const { directive } = item;
		if (item.reason === 'null') {
			push(
				'nullDirectiveCondition',
				t('vba.diag.directiveForms.thisConditionIsNullWhichIs', { directiveKind: directive.directiveKind }),
				directive.span,
			);
		} else if (item.reason === 'nothing') {
			push(
				'nothingDirectiveCondition',
				t('vba.diag.directiveForms.thisConditionUsesTheLiteralNothing', { directiveKind: directive.directiveKind }),
				directive.span,
			);
		} else {
			const what = directive.directiveKind === 'Const'
				? t('vba.phrase.directiveForms.constValue')
				: t('vba.phrase.directiveForms.directiveCondition', { directiveKind: directive.directiveKind });
			const as = item.as === 'boolean'
				? t('vba.phrase.directiveForms.asBoolean')
				: item.as === 'number'
					? t('vba.phrase.directiveForms.asNumber')
					: t('vba.phrase.directiveForms.asDate');
			push(
				'directiveTypeMismatch',
				t('vba.diag.directiveForms.thisNeedsTheStringAsAnd', { what, value: vbaStringLiteral(item.value), as }),
				directive.span,
			);
		}
	}
}

/** A string as VBA writes it, shortened past 40 characters. */
function vbaStringLiteral(value: string): string {
	const shown = value.length > 40 ? `${value.slice(0, 40)}...` : value;
	return `"${shown.replace(/"/g, '""')}"`;
}
