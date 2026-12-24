// Rule: pasted `Attribute VB_*` lines in VBA module bodies (xlide_vbide #489).
//
// Exported `.bas`/`.cls`/`.frm` files carry hidden `Attribute VB_*` metadata
// lines in three VBE-recognized slots:
//   1. Leading module header attributes at column 0 before any code.
//   2. Unindented `Attribute <Var>.VB_Var*` lines in the declarations section
//      for a declared module-level variable.
//   3. Unindented `Attribute <Proc>.VB_*` lines immediately after a procedure
//      header (parsed into `ProcedureNode.attributes`, never `ProcedureNode.body`).
//
// Any other `Attribute VB_*` line (such as code copied from a web page or
// exported file and pasted into the module body or inside a procedure) is
// rejected by the VBE and offered single-line and remove-all quick fixes.

import { lineEndAtOrAfter, lineStartAtAnyBreak } from '../../../vbaSourceScan';
import type { ConditionalActivityTracker } from '../../conditional/conditionalCompilation';
import type { BodyNode, ModuleNode, Span } from '../../parser/nodes';
import { isLeafStatement } from '../../parser/nodes';
import { t } from '../../i18n';
import type { PushFn } from '../analysisContext';
import {
	absoluteSpan,
	activeModuleMembers,
	firstExecutableTokenIndex,
	isInactiveNode,
	statementTokens,
	tokenText,
} from '../walker';

interface PastedAttributeHit {
	attrName: string;
	span: Span;
	removeLineEdit: {
		span: Span;
		newText: string;
	};
}

const VB_ATTRIBUTE_NAME_RE =
	/^(?:([\p{L}_][\p{L}\p{N}_]*|\[[^\]]+\])\.)?(VB_[A-Za-z0-9_]+(?:\.VB_[A-Za-z0-9_]+)*)$/iu;

function stripBrackets(name: string): string {
	return name.startsWith('[') && name.endsWith(']') ? name.slice(1, -1) : name;
}

function startsAtColumnZero(source: string, offset: number): boolean {
	const lineStart = lineStartAtAnyBreak(source, offset);
	return offset === lineStart || (lineStart === 0 && offset === 1 && source.charCodeAt(0) === 0xfeff);
}

function physicalLineRemovalEdit(
	source: string,
	offset: number,
): { span: Span; newText: string } {
	const lineStart = lineStartAtAnyBreak(source, offset);
	const lineEnd = lineEndAtOrAfter(source, lineStart);
	let removeEnd = lineEnd;
	if (removeEnd < source.length) {
		removeEnd += source[removeEnd] === '\r' && source[removeEnd + 1] === '\n' ? 2 : 1;
	}
	return {
		span: { start: lineStart, end: removeEnd },
		newText: '',
	};
}

function parsePastedAttributeLine(
	source: string,
	span: Span,
): { attrName: string; targetName?: string; vbAttrName: string; trimSpan: Span } | undefined {
	const toks = statementTokens(source, span);
	const firstIdx = firstExecutableTokenIndex(toks);
	const first = toks[firstIdx];
	if (!first || tokenText(first) !== 'attribute') {
		return undefined;
	}
	let eqIdx = -1;
	for (let i = firstIdx + 1; i < toks.length; i++) {
		if (toks[i].rawText === '=') {
			eqIdx = i;
			break;
		}
		if (toks[i].kind === 'colon' || toks[i].kind === 'comment') {
			return undefined;
		}
	}
	if (eqIdx <= firstIdx + 1) {
		return undefined;
	}
	const attrName = toks
		.slice(firstIdx + 1, eqIdx)
		.map((tok) => tok.rawText)
		.join('');
	const match = VB_ATTRIBUTE_NAME_RE.exec(attrName);
	if (!match) {
		return undefined;
	}
	const start = absoluteSpan(span, first).start;
	let end = span.end;
	while (end > start && (source[end - 1] === ' ' || source[end - 1] === '\t' || source[end - 1] === '\r' || source[end - 1] === '\n')) {
		end--;
	}
	return {
		attrName,
		targetName: match[1] ? stripBrackets(match[1]) : undefined,
		vbAttrName: match[2],
		trimSpan: { start, end },
	};
}

function collectProcedureBodyHits(
	source: string,
	body: readonly BodyNode[],
	activity: ConditionalActivityTracker | undefined,
	hits: PastedAttributeHit[],
): void {
	for (const node of body) {
		if (isInactiveNode(activity, node)) {
			continue;
		}
		if (isLeafStatement(node)) {
			const parsed = parsePastedAttributeLine(source, node.span);
			if (parsed) {
				hits.push({
					attrName: parsed.attrName,
					span: parsed.trimSpan,
					removeLineEdit: physicalLineRemovalEdit(source, node.span.start),
				});
			}
			continue;
		}
		if (node.kind === 'IfBlock') {
			for (const branch of node.branches) {
				if (!activity?.isInactive(branch.headerSpan)) {
					collectProcedureBodyHits(source, branch.body, activity, hits);
				}
			}
		} else if ('body' in node && Array.isArray(node.body)) {
			collectProcedureBodyHits(source, node.body as BodyNode[], activity, hits);
		}
	}
}

/** Flags pasted `Attribute VB_*` lines inside the analyzed VBA module body. */
export function checkPastedAttributes(
	source: string,
	mod: ModuleNode,
	activity: ConditionalActivityTracker | undefined,
	push: PushFn,
): void {
	const hits: PastedAttributeHit[] = [];
	const declaredModuleVars = new Set<string>();
	let seenNonAttribute = false;
	let seenProcedure = false;

	for (const member of activeModuleMembers(mod, activity)) {
		if (member.kind === 'Attribute') {
			const parsed = parsePastedAttributeLine(source, member.span);
			if (!parsed) {
				continue;
			}
			const atColZero = startsAtColumnZero(source, member.span.start);
			// Valid leading exported module header attribute (e.g. `Attribute VB_Name = "Module1"`).
			if (!seenNonAttribute && !parsed.targetName && atColZero) {
				continue;
			}
			// Valid exported module-variable attribute (e.g. `Attribute m_val.VB_VarUserMemId = 0`).
			if (
				!seenProcedure &&
				parsed.targetName !== undefined &&
				atColZero &&
				/^VB_Var/i.test(parsed.vbAttrName) &&
				declaredModuleVars.has(parsed.targetName.toLowerCase())
			) {
				continue;
			}
			hits.push({
				attrName: parsed.attrName,
				span: parsed.trimSpan,
				removeLineEdit: physicalLineRemovalEdit(source, member.span.start),
			});
			continue;
		}

		seenNonAttribute = true;
		if (member.kind === 'VariableGroup' && !member.isConst) {
			for (const decl of member.declarations) {
				declaredModuleVars.add(decl.name.toLowerCase());
			}
		} else if (member.kind === 'Procedure') {
			seenProcedure = true;
			collectProcedureBodyHits(source, member.body, activity, hits);
		}
	}

	if (hits.length === 0) {
		return;
	}

	const removeAllEdits = hits.length > 1 ? hits.map((hit) => hit.removeLineEdit) : undefined;
	for (const hit of hits) {
		push(
			'pastedAttribute',
			t('vba.diag.pastedAttribute', { attribute: `Attribute ${hit.attrName}` }),
			hit.span,
			{
				pastedAttribute: {
					removeLineEdit: hit.removeLineEdit,
					...(removeAllEdits ? { removeAllEdits } : {}),
				},
			},
		);
	}
}
