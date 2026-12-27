// Control-flow rules for Exit statements, labels, and line numbers.

import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import {
	collectProcedureLabelDeclarations,
	collectProcedureLabelReferences,
} from '../../flow/procedureLabels';
import { isReservedIdentifier } from '../../lexer/keywordTable';
import { isDecimalLineNumber, startsPhysicalLine } from '../../lexer/tokenHelpers';
import type { VbaToken } from '../../lexer/tokenKinds';
import type { ModuleNode, ProcedureNode, Span } from '../../parser/nodes';
import type { PushFn } from '../analysisContext';
import {
	absoluteSpan,
	activeModuleMembers,
	forEachProcedureBodyLine,
	forEachStatement,
	statementAndBranchSpans,
	statementTokens,
	statementTokensAfterLeadingLabel,
	tokenText,
	type ProcedureStatementVisitor,
} from '../walker';
import { t } from '../../i18n';

/**
 * Rule: an `Exit Sub` / `Exit Function` / `Exit Property` must match the kind of
 * the procedure that encloses it (the three Property accessors all map to
 * `Property`). `Exit Do` / `Exit For` are loop exits and are ignored here.
 *
 * Per-statement rule: rides the shared procedure-statement walk (audit #0).
 */
export function checkExitStatements(
	source: string,
	push: PushFn,
): ProcedureStatementVisitor {
	return (member) => {
		// VBE special-cases Property Get: it accepts `Exit Function` and `Exit Sub`
		// in addition to `Exit Property` (oracle-verified). A Property Get is
		// internally value-returning, so `Exit Function` compiles there, and
		// `Exit Sub` is tolerated too. Property Let/Set and Sub/Function still
		// require the matching keyword, so only Property Get is exempt.
		if (member.procKind === 'PropertyGet') {
			return () => undefined;
		}
		const expected = expectedExitWord(member.procKind);
		const label = enclosingProcLabel(member.procKind);
		return (stmt) => {
			for (const span of statementAndBranchSpans(stmt)) {
				const hit = exitTarget(source, span);
				if (hit && hit.word !== expected) {
					push(
						'exitWrongProcedure',
						t('vba.diag.controlFlow.exitIsNotValidInsideA', { word: hit.word, label, expected }),
						hit.span,
					);
				}
			}
		};
	};
}

/** Maps a procedure kind to the keyword its `Exit` statement must use. */
function expectedExitWord(kind: ProcedureNode['procKind']): string {
	if (kind === 'Sub') {
		return 'Sub';
	}
	if (kind === 'Function') {
		return 'Function';
	}
	return 'Property';
}

/** Human label for a procedure kind, for diagnostic messages. */
function enclosingProcLabel(kind: ProcedureNode['procKind']): string {
	if (kind === 'Sub') {
		return 'Sub';
	}
	if (kind === 'Function') {
		return 'Function';
	}
	return t('vba.phrase.controlFlowLabels.propertyProcedure');
}

/** If a statement is `Exit Sub|Function|Property`, returns the word and span. */
function exitTarget(
	source: string,
	span: Span,
): { word: string; span: Span } | undefined {
	const toks = statementTokensAfterLeadingLabel(source, span);
	if (toks.length < 2 || toks[0].rawText.toLowerCase() !== 'exit') {
		return undefined;
	}
	const w = toks[1].rawText.toLowerCase();
	let word: string;
	if (w === 'sub') {
		word = 'Sub';
	} else if (w === 'function') {
		word = 'Function';
	} else if (w === 'property') {
		word = 'Property';
	} else {
		return undefined; // Exit Do / Exit For etc.
	}
	return {
		word,
		span: { start: span.start + toks[0].start, end: span.start + toks[1].end },
	};
}

/**
 * Rule: procedure-local control-flow labels must exist in the same procedure.
 * This covers the deterministic VBE "Label not defined" cases without letting
 * labels leak across procedures or across inactive conditional-compilation code.
 */
export function checkUndefinedLabels(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		// Grouped rather than deduplicated by name: a label placed once per arm
		// of a `#If` chain has several declarations, and which of them can serve
		// a given reference depends on where that reference sits. Keeping only
		// the first would answer for the wrong arm.
		const declarations = new Map<string, Span[]>();
		for (const label of collectProcedureLabelDeclarations(source, member, activity)) {
			const spans = declarations.get(label.key);
			if (spans) {
				spans.push(label.span);
			} else {
				declarations.set(label.key, [label.span]);
			}
		}
		for (const ref of collectProcedureLabelReferences(source, member, activity)) {
			// A label in a different arm from the reference is not a target: the
			// build that compiles the `GoTo` does not compile that label
			// (github.com/WilliamSmithEdward/xlide_vscode/issues/58).
			const reachable = (declarations.get(ref.key) ?? []).some(
				(span) => !activity?.mutuallyExclusive(span, ref.span),
			);
			if (!reachable) {
				push(
					'undefinedLabel',
					t('vba.diag.controlFlow.labelIsNotDefinedInProcedure', { ref: ref.text, name: member.name }),
					ref.span,
				);
			}
		}
	}
}

/**
 * The reserved words a line may start with before a colon without a syntax
 * error, because the VBE reads them as their own statement there: `End:`,
 * `Stop:`, `Close:`, `Do:` (Do without Loop), `Print:` and the like (issue
 * #272, measured in Excel 16.0). Every other reserved word is "Syntax error"
 * as a label. Rem starts a comment.
 */
const RESERVED_LINE_STARTS: ReadonlySet<string> = new Set([
	'close', 'end', 'resume', 'return', 'stop', 'doevents', 'do', 'else', 'endif', 'loop', 'next', 'wend', 'rem',
]);

/** The reserved words that, before a colon, are a statement the VBE refuses for another reason. */
function reservedLineError(word: string): string | undefined {
	switch (word) {
		case 'print':
		case 'scale':
			return t('vba.vbeError.methodNotValidWithoutSuitableObject');
		case 'cdec':
			return t('vba.vbeError.argumentNotOptional');
		case 'date':
			return t('vba.vbeError.invalidUseOfProperty');
		default:
			return undefined;
	}
}

/**
 * Rule: a line label cannot be a reserved word (issue #272, measured in Excel
 * 16.0 for every reserved word): `GoTo Fix` and a line `Fix:` are "Syntax
 * error", where `GoTo Mid` and `Mid:` compile, since Mid is a library
 * function a label may shadow. A jump's target is checked after GoTo, GoSub,
 * On ... GoTo and Resume, `On Error GoTo 0` and `Resume Next` aside.
 */
export function checkReservedLabels(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const reserved = (tok: VbaToken | undefined): boolean => tok !== undefined && tok.kind !== 'integerLiteral' && isReservedIdentifier(tok.rawText);
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		// A line that starts `Word:`. Read from the source, since the parser
		// takes `Dim:` and `Const:` as declarations and splits `Fix:` at the
		// colon (issue #272).
		forEachProcedureBodyLine(source, member, (line) => {
			if (activity?.isInactive(line)) {
				return;
			}
			const label = /^([ \t]*)([A-Za-z][A-Za-z0-9_]*)[ \t]*:(?!=)/.exec(source.slice(line.start, line.end));
			const lower = label?.[2].toLowerCase();
			if (!label || !lower || !isReservedIdentifier(lower) || RESERVED_LINE_STARTS.has(lower)
				|| (line.start > 0 && /[ \t]_[ \t]*\r?\n$/.test(source.slice(Math.max(0, line.start - 64), line.start)))) {
				return;
			}
			const span = { start: line.start + label[1].length, end: line.start + label[1].length + label[2].length };
			const lineError = reservedLineError(lower);
			push(
				'malformedStatement',
				lineError ? t('vba.diag.controlFlow.isTheStatementNotALine', { arg: label[2], arg2: lineError }) : t('vba.diag.controlFlow.isAReservedWordSoCannot', { arg: label[2] }),
				span,
			);
		});
		forEachStatement(member.body, (stmt) => {
			const toks = statementTokens(source, stmt.span);
			for (let k = 0; k + 1 < toks.length; k++) {
				const word = tokenText(toks[k]);
				const jumps = word === 'goto' || word === 'gosub' || (word === 'resume' && tokenText(toks[k + 1]) !== 'next');
				if (!jumps) {
					continue;
				}
				// `On x GoTo A, B`: each target after the comma too.
				for (let ti = k + 1; ti < toks.length; ti += 2) {
					if (reserved(toks[ti])) {
						push(
							'malformedStatement',
							t('vba.diag.controlFlow.isAReservedWordJumpLabel', { token: toks[ti].rawText }),
							absoluteSpan(stmt.span, toks[ti]),
						);
						break;
					}
					if ((word !== 'goto' && word !== 'gosub') || toks[ti + 1]?.rawText !== ',') {
						break;
					}
				}
			}
		}, activity);
	}
}

/**
 * Rule: procedure-local labels must be unique within the same procedure. This
 * catches duplicate named labels and normalized decimal line labels.
 *
 * A label placed once in each arm of a `#If` chain is placed once in whatever
 * build the compiler makes, so it is not a repeat - the same reasoning the
 * duplicate declaration rules use, and the same `mutuallyExclusive` question
 * (github.com/WilliamSmithEdward/xlide_vscode/issues/58). An `On Error GoTo
 * Fail` with a per-platform `Fail:` handler is the shape that hit this.
 */
export function checkDuplicateLabels(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		const placed = new Map<string, Span[]>();
		for (const label of collectProcedureLabelDeclarations(source, member, activity)) {
			const earlier = placed.get(label.key);
			if (!earlier) {
				placed.set(label.key, [label.span]);
				continue;
			}
			const collides = earlier.some(
				(prior) => !activity?.mutuallyExclusive(prior, label.span),
			);
			earlier.push(label.span);
			if (collides) {
				push(
					'duplicateLabel',
					t('vba.diag.controlFlow.labelIsAlreadyDefinedInProcedure', { label: label.text, name: member.name }),
					label.span,
				);
			}
		}
	}
}

/** The largest line number the VBE accepts, the top of the Long range. */
const MAX_LINE_NUMBER = 2147483647;

/**
 * Rule: a line number is 0 to 2147483647. `2147483648 x = 1` and `-1 x = 1`
 * are each "Syntax error" in the VBE (issue #210, measured in Excel 16.0).
 */
export function checkLineNumberRange(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind !== 'Procedure') {
			continue;
		}
		forEachStatement(member.body, (stmt) => {
			const toks = statementTokens(source, stmt.span);
			const first = toks[0];
			if (first?.kind === 'integerLiteral' && /^\d+$/.test(first.rawText) && Number(first.rawText) > MAX_LINE_NUMBER) {
				push(
					'invalidLineNumber',
					t('vba.diag.controlFlow.lineNumberIsPastTheLargest', { first: first.rawText, MAX_LINE_NUMBER }),
					absoluteSpan(stmt.span, first),
				);
				return;
			}
			// `x = 1: 20 y = 2`, `10 L1: 20`: a line number after a colon, even in
			// a one-line If's tail (issue #230, measured in Excel 16.0).
			if (isDecimalLineNumber(first) && !startsPhysicalLine(source, stmt.span.start)) {
				push(
					'invalidLineNumber',
					t('vba.diag.controlFlow.lineNumberIsNotAtThe', { first: first.rawText }),
					absoluteSpan(stmt.span, first),
				);
				return;
			}
			// `-1 x = 1`: a negative number where a line number goes. A
			// statement never opens with a minus, so this is no expression.
			const number = toks[1];
			const next = toks[2];
			if (
				first?.rawText === '-' && number?.kind === 'integerLiteral' && /^\d+$/.test(number.rawText)
				&& (next?.kind === 'identifier' || next?.kind === 'keyword')
			) {
				push(
					'invalidLineNumber',
					t('vba.diag.controlFlow.aLineNumberCannotBeNegative', { number: number.rawText }),
					{ start: absoluteSpan(stmt.span, first).start, end: absoluteSpan(stmt.span, number).end },
				);
			}
		}, activity);
	}
}
