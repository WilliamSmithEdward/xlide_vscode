// Issue #1732: an expression with a part missing. A trailing `+` or `-`, an
// operator before Then, `)`, a comma, To, Step, Else or a colon, an operator
// an expression starts with, and the same in a Const's value, an array's
// bound and an Optional's default. Each is a compile error in the VBE.
//
// Beside them, three lines the VBE compiles and the analyzer refused:
// `If n = 1 GoTo Done`, `Case = 3` and `Debug.Print big^`.
//
// Every shape was compiled in Excel, Word, PowerPoint and Access 16.0 (build
// 20625.20142) through the VBE oracle, and the four hosts agree on all of
// them: the issue1732_* cases of syntax_corpus/oracle/vbe_oracle_cases.json.

import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { analyzeVbaModuleSource } from '../../../src/vbaModuleAnalysis';

interface OracleCase {
	id: string;
	expected: 'accepted' | 'rejected';
	host?: 'excel' | 'word' | 'powerpoint' | 'access';
	modules: { name: string; source: string }[];
}

const corpus: { cases: OracleCase[] } = JSON.parse(
	readFileSync(join(process.cwd(), 'syntax_corpus', 'oracle', 'vbe_oracle_cases.json'), 'utf8'),
);
const MEASURED = corpus.cases.filter((one) => one.id.startsWith('issue1732_'));
const byName = (name: string) => MEASURED.find((one) => one.id === `issue1732_excel_${name}`)!;

function errors(source: string, host: OracleCase['host'] = 'excel') {
	return analyzeVbaModuleSource({ source, moduleName: 'XlideOracleModule', moduleType: 'standard', host, knownIdentifiers: new Set<string>() })
		.diagnostics.filter((d) => d.severity === 'error');
}

const lf = (text: string) => text.split('\r\n').join('\n');
const body = (...lines: string[]) => ['Option Explicit', 'Public Sub Main()', '    Dim n As Long', ...lines.map((line) => `    ${line}`), 'End Sub', ''].join('\n');

describe('an expression with a part missing (issue #1732)', () => {
	it('has every measured shape, in four hosts', () => {
		expect(MEASURED.length).toBe(864);
	});

	it.each(MEASURED.map((one) => [one.id, one] as const))('%s: an error exactly where the VBE refuses the module', (_id, one) => {
		const [{ source }] = one.modules;
		expect(errors(source, one.host).length > 0).toBe(one.expected === 'rejected');
		expect(errors(lf(source), one.host).length > 0).toBe(one.expected === 'rejected');
	});

	it.each([
		['print_plus', '+'], ['assign_plus', '+'], ['assign_minus', '-'], ['if_gt_then', '>'], ['paren_plus', '+'], ['paren_star', '*'], ['abs_plus', '+'],
		['plus_before_else', '+'], ['plus_before_colon', '+'], ['twice_plus_comma', '+'], ['for_from_plus_to', '+'], ['for_to_plus_step', '+'],
		['loop_until_gt', '>'], ['case_plus', '+'], ['twice_named_nothing', ':='], ['paren_not', 'Not'], ['print_plus_semicolon', '+'],
	])('%s: the operator is reported, once, and has nothing after it', (name, operator) => {
		const { source } = byName(name).modules[0];
		const found = errors(source);
		expect(found.map((d) => d.code)).toEqual(['invalid-expression-syntax']);
		expect(source.slice(found[0].span.start, found[0].span.end)).toBe(operator);
		expect(found[0].message).toBe(`'${operator}' has nothing after it. This is a VBE compile error: Syntax error.`);
	});

	it.each([
		['paren_leading_star', '*'], ['if_leading_gt', '>'], ['arg_leading_star', '*'], ['comma_leading_star', '*'], ['for_to_leading_star', '*'],
		['case_leading_star', '*'], ['print_semicolon_leading_star', '*'],
	])('%s: the operator has nothing before it', (name, operator) => {
		const { source } = byName(name).modules[0];
		const found = errors(source);
		expect(found.map((d) => d.code)).toEqual(['invalid-expression-syntax']);
		expect(found[0].message).toBe(`'${operator}' has nothing before it. This is a VBE compile error: Syntax error.`);
	});

	it.each([
		['if_nothing_then', "'If' has no condition."], ['elseif_nothing_then', "'ElseIf' has no condition."], ['with_nothing', "'With' has nothing after it."],
		['case_nothing', "'Case' has nothing after it."], ['select_nothing', "'Select Case' has nothing to test."], ['case_to_nothing', "'To' has nothing after it."],
	])('%s: a line that tests or names nothing', (name, why) => {
		const found = errors(byName(name).modules[0].source);
		expect(found.map((d) => d.message)).toEqual([`${why} This is a VBE compile error: Syntax error.`]);
	});

	it('says what the VBE says of a declaration: Syntax error in a procedure, Expected: expression outside one', () => {
		const message = (name: string) => errors(byName(name).modules[0].source).map((d) => `${d.code}: ${d.message}`);
		expect(message('const_plus')).toEqual(["unexpected-declaration-token: '+' has nothing after it. This is a VBE compile error: Syntax error."]);
		expect(message('dim_bound_plus')).toEqual(["unexpected-declaration-token: '+' has nothing after it. This is a VBE compile error: Syntax error."]);
		expect(message('module_const_plus')).toEqual(["unexpected-declaration-token: '+' has nothing after it. This is a VBE compile error: Expected: expression."]);
		expect(message('module_bound_plus_to')).toEqual(["unexpected-declaration-token: '+' has nothing after it. This is a VBE compile error: Expected: expression."]);
		expect(message('module_optional_plus')).toEqual(["unexpected-declaration-token: '+' has nothing after it. This is a VBE compile error: Expected: expression."]);
		expect(message('module_const_leading_star')).toEqual(["unexpected-declaration-token: '*' has nothing before it. This is a VBE compile error: Expected: expression."]);
	});

	it('reads a block line inside an inactive #If arm as nothing', () => {
		expect(errors(body('#If Mac Then', 'If n > Then', 'End If', 'n = 1 +', '#End If'))).toEqual([]);
	});

	it('leaves a comment, a string and a continued line alone', () => {
		expect(errors(body("n = 1 ' +", 'Debug.Print "1 +"', 'n = 1 + _', '    2', 'If n > _', '    1 Then n = 2'))).toEqual([]);
	});

	it('reports the first of two on a line, and each line of its own', () => {
		const source = body('n = (1 +) + (2 *)', 'n = 2 -');
		expect(errors(source).map((d) => source.slice(d.span.start, d.span.end))).toEqual(['+', '-']);
	});

	it('takes an If that jumps without Then, and still wants one where it does not', () => {
		expect(errors(body('If n = 1 GoTo Done', 'If n = -1 GoTo Done Else GoTo 10', '10 n = 2', 'Done:'))).toEqual([]);
		expect(errors(body('If n = 1 GoSub Done', 'Done:')).map((d) => d.code)).toContain('if-missing-then');
		expect(errors(body('If n = 1 GoTo')).map((d) => d.code)).toContain('if-missing-then');
		expect(errors(body('If n = 1 n = 2')).map((d) => d.code)).toContain('if-missing-then');
	});

	it('reads Go To as GoTo, and calls nothing', () => {
		const all = (source: string) => analyzeVbaModuleSource({ source, moduleName: 'XlideOracleModule', moduleType: 'standard', knownProcedures: new Set<string>() }).diagnostics;
		expect(all(body('Go To Done', 'Done:')).map((d) => d.code)).not.toContain('unknown-call');
		expect(all(body('Go 1')).map((d) => d.code)).toContain('unknown-call');
	});

	it('reads Case = 3 as a Select arm, not an assignment', () => {
		expect(errors(body('Select Case n', 'Case = 3', 'Case > 5, < 0', 'End Select'))).toEqual([]);
	});

	it('reads a ^ that ends a statement after a name as its type character', () => {
		expect(errors(body('Dim big^', 'big^ = 5', 'Debug.Print big^', 'Debug.Print big^; big^'))).toEqual([]);
		expect(errors(body('n = 2 ^')).map((d) => d.code)).toEqual(['invalid-expression-syntax']);
	});
});
