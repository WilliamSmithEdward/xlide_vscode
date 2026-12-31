// Issue #1949: Broken string continuations, bare literal/operator statements,
// juxtaposed typed Const literals, and module-level invalid statement starts.
// Verified across Excel, Word, PowerPoint, and Access 16.0 through the VBE oracle.

import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { analyzeVbaModuleSource } from '../../../src/vbaModuleAnalysis';
import {
	buildVbaProjectIndex,
	effectiveModuleKind,
	projectAnalysisOptionsForModule,
	projectProcedureSignatures,
	type VbaProjectModuleInput,
} from '../../../src/vbaProjectAnalysis';

const HOSTS = ['excel', 'word', 'powerpoint', 'access'] as const;

interface OracleCase {
	id: string;
	expected: 'accepted' | 'rejected';
	host?: (typeof HOSTS)[number];
	modules: { name: string; type?: string; source: string }[];
}

const ORACLE_CORPUS: { cases: OracleCase[] } = JSON.parse(
	readFileSync(join(process.cwd(), 'syntax_corpus', 'oracle', 'vbe_oracle_cases.json'), 'utf8'),
);
const ORACLE_1949_CASES = ORACLE_CORPUS.cases.filter((one) => one.id.startsWith('issue1949_'));
const lf = (text: string) => text.split('\r\n').join('\n');

function errors(source: string, host: (typeof HOSTS)[number] = 'excel') {
	return analyzeVbaModuleSource({
		source,
		moduleName: 'TestMod',
		moduleType: 'standard',
		moduleKind: 'standard',
		host,
		knownIdentifiers: new Set<string>(),
	}).diagnostics.filter((d) => d.severity === 'error');
}

function oracleCaseErrors(one: OracleCase, transform: (s: string) => string = (s) => s) {
	const modules: VbaProjectModuleInput[] = one.modules.map((mod) => ({
		moduleName: mod.name,
		type: mod.type,
		source: transform(mod.source),
	}));
	const project = buildVbaProjectIndex(modules, undefined, { conditionalCompilation: { projectConstants: {} } });
	const procedures = projectProcedureSignatures(project);
	const host = one.host ?? 'excel';
	return modules.flatMap((mod) => analyzeVbaModuleSource({
		source: mod.source,
		moduleName: mod.moduleName,
		moduleKind: effectiveModuleKind(mod),
		host,
		...projectAnalysisOptionsForModule(project, mod.moduleName, procedures),
	}).diagnostics.filter((d) => d.severity === 'error'));
}

function inSub(...lines: string[]): string {
	return [
		'Option Explicit',
		'Public Sub Main()',
		'    Dim s As String',
		'    Dim x As Long',
		'    Dim o As Object',
		...lines.map((line) => `    ${line}`),
		'End Sub',
		'',
	].join('\n');
}

describe('issue #1949 part 1: broken string continuations and bare string literals', () => {
	it.each([
		['Const broken continuation', inSub('Const str As String = "text 1 "', '    "text 2 "'), '"text 2 "'],
		['Assignment broken continuation', inSub('s = "text 1 "', '    "text 2 "'), '"text 2 "'],
		['Orphan string literal', inSub('"orphan string"'), '"orphan string"'],
		['Colon-separated orphan string', inSub('x = 1: "orphan"'), '"orphan"'],
		['Single-line If Then orphan string', inSub('If True Then "orphan"'), '"orphan"'],
		['Single-line If Else orphan string', inSub('If True Then Beep Else "orphan"'), '"orphan"'],
		['Nested single-line If orphan string', inSub('If True Then If False Then "orphan"'), '"orphan"'],
		['Block If Else inline orphan string', inSub('If True Then', '    Beep', 'Else "orphan"', 'End If'), '"orphan"'],
		['Line number followed by orphan string', inSub('10 "orphan"'), '"orphan"'],
		['Hex line number followed by orphan string', inSub('&HFF "orphan"'), '"orphan"'],
	])('reports %s as malformed-statement', (_label, src, token) => {
		const errs = errors(src);
		expect(errs.map((e) => e.code)).toEqual(['malformed-statement']);
		expect(src.slice(errs[0].span.start, errs[0].span.end)).toBe(token);
		expect(errs[0].message).toContain('Syntax error');
	});
});

describe('issue #1949 part 2: leading non-statement-start operators, punctuation, and word operators', () => {
	it.each([
		['leading &', inSub('s = "text 1 "', '    & "text 2 "'), '&'],
		['leading +', inSub('+ 1'), '+'],
		['bare +', inSub('+'), '+'],
		['leading -', inSub('- 1'), '-'],
		['bare -', inSub('-'), '-'],
		['leading *', inSub('* 2'), '*'],
		['leading /', inSub('/ 2'), '/'],
		['leading \\', inSub('\\ 2'), '\\'],
		['leading ^', inSub('^ 2'), '^'],
		['leading =', inSub('= 1'), '='],
		['leading <', inSub('< 1'), '<'],
		['leading >', inSub('> 1'), '>'],
		['leading <=', inSub('<= 1'), '<='],
		['leading >=', inSub('>= 1'), '>='],
		['leading <>', inSub('<> 1'), '<>'],
		['leading :=', inSub(':= 1'), ':='],
		['leading comma', inSub(', 1'), ','],
		['leading And', inSub('And True'), 'And'],
		['leading Or', inSub('Or True'), 'Or'],
		['leading Xor', inSub('Xor True'), 'Xor'],
		['leading Eqv', inSub('Eqv True'), 'Eqv'],
		['leading Imp', inSub('Imp True'), 'Imp'],
		['leading Mod', inSub('Mod 2'), 'Mod'],
		['leading Like', inSub('Like "a"'), 'Like'],
		['leading Is', inSub('Is Nothing'), 'Is'],
		['leading Not True', inSub('Not True'), 'Not'],
		['colon leading &', inSub('x = 1: & "x"'), '&'],
		['label leading &', inSub('Lbl: & "x"'), '&'],
		['If Then + 1', inSub('If True Then + 1'), '+'],
		['If Then - 1', inSub('If True Then - 1'), '-'],
		['If Then Not True', inSub('If True Then Not True'), 'Not'],
		['If Then , 1', inSub('If True Then , 1'), ','],
		['If Else + 1', inSub('If True Then Beep Else + 1'), '+'],
	])('reports %s as malformed-statement', (_label, src, token) => {
		const errs = errors(src);
		expect(errs.map((e) => e.code)).toEqual(['malformed-statement']);
		expect(src.slice(errs[0].span.start, errs[0].span.end)).toBe(token);
		expect(errs[0].message).toContain('Syntax error');
	});

	it.each([
		['negative line number (-10 Beep)', inSub('-10 Beep'), 'invalid-line-number'],
		['leading semicolon (; 1)', inSub('; 1'), 'stray-character'],
		['bare Not', inSub('Not'), 'invalid-expression-syntax'],
		['bare &', inSub('&'), 'invalid-expression-syntax'],
		['If Then & "x"', inSub('If True Then & "x"'), 'invalid-expression-syntax'],
		['reserved label True:', 'Option Explicit\nPublic Sub Main()\nTrue:\nEnd Sub\n', 'malformed-statement'],
		['reserved label True: Beep', 'Option Explicit\nPublic Sub Main()\nTrue: Beep\nEnd Sub\n', 'malformed-statement'],
		['literal assignment 1 = 2', inSub('1 = 2'), 'invalid-assignment-target'],
		['literal assignment 1.5 = 2', inSub('1.5 = 2'), 'invalid-assignment-target'],
		['unterminated string at start', inSub('"unclosed'), 'unterminated-string'],
	])('does not duplicate dedicated rule on %s', (_label, src, expectedCode) => {
		const errs = errors(src);
		expect(errs.map((e) => e.code)).toEqual([expectedCode]);
	});
});

describe('issue #1949 part 3: bare value keywords, float/date literals, non-line-start integers, and valid line numbers', () => {
	it.each([
		['bare True', inSub('True'), 'True'],
		['bare False', inSub('False'), 'False'],
		['bare Null', inSub('Null'), 'Null'],
		['bare Nothing', inSub('Nothing'), 'Nothing'],
		['bare Empty', inSub('Empty'), 'Empty'],
		['True = 1', inSub('True = 1'), 'True'],
		['bare float 1.5', inSub('1.5'), '1.5'],
		['bare scientific float 1E2', inSub('1E2'), '1E2'],
		['bare Single-suffixed 123!', inSub('123!'), '123!'],
		['colon hex &HFF', inSub('x = 1: &HFF'), '&HFF'],
		['colon typed integer 123&', inSub('x = 1: 123&'), '123&'],
		['line number then integer 10 20', inSub('10 20'), '20'],
		['line number then hex 10 &HFF', inSub('10 &HFF'), '&HFF'],
		['If Then float 1.5', inSub('If True Then 1.5'), '1.5'],
		['If Then integer expression 10 + 1', inSub('If True Then 10 + 1', '10'), '10'],
		['If Then integer + call 10 Beep', inSub('If True Then 10 Beep', '10'), '10'],
		['If Then date literal', inSub('If True Then #1/1/2026#'), '#1/1/2026#'],
		['line number then date literal', inSub('10 #1/1/2026#'), '#1/1/2026#'],
		['If Else True', inSub('If True Then Beep Else True'), 'True'],
	])('reports %s as malformed-statement', (_label, src, token) => {
		const errs = errors(src);
		expect(errs.map((e) => e.code)).toEqual(['malformed-statement']);
		expect(src.slice(errs[0].span.start, errs[0].span.end)).toBe(token);
		expect(errs[0].message).toContain('Syntax error');
	});

	it('keeps single invalid-line-number diagnostic on colon/label decimal line numbers', () => {
		expect(errors(inSub('x = 1: 123')).map((e) => e.code)).toEqual(['invalid-line-number']);
		expect(errors(inSub('Lbl: 123')).map((e) => e.code)).toEqual(['invalid-line-number']);
	});

	it('accepts VBE-valid line numbers and implicit single-line If GoTo targets without false positives', () => {
		const src = [
			'Option Explicit',
			'Public Sub Main()',
			'    If True Then 10 Else 20',
			'    If False Then &HFF',
			'    If True Then 10: Beep',
			'10',
			'20 Beep',
			'&HFF Beep',
			'&HFFFFFFFF',
			'&O7',
			'123&',
			'124%',
			'End Sub',
			'',
		].join('\n');
		expect(errors(src)).toEqual([]);
	});
});

describe('issue #1949 part 4: juxtaposed literals in typed Const declarations', () => {
	it.each([
		['module typed Const string', 'Option Explicit\nConst str As String = "text 1 " "text 2 "\n', '"text 2 "', 'Expected: end of statement'],
		['procedure typed Const string', inSub('Const str As String = "text 1 " "text 2 "'), '"text 2 "', 'Syntax error'],
		['module typed Const number', 'Option Explicit\nConst n As Long = 1 2\n', '2', 'Expected: end of statement'],
		['procedure typed Const number', inSub('Const n As Long = 1 2'), '2', 'Syntax error'],
		['procedure typed Const continued without &', inSub('Const str As String = "text 1 " _', '    "text 2 "'), '"text 2 "', 'Syntax error'],
		['module typed Const boolean keyword', 'Option Explicit\nConst flag As Boolean = True False\n', 'False', 'Expected: end of statement'],
		['module typed Const literal then paren', 'Option Explicit\nConst str As String = "text 1 " ("text 2 ")\n', '(', 'Expected: end of statement'],
	])('reports %s', (_label, src, token, expectedVbeError) => {
		const errs = errors(src);
		expect(errs.map((e) => e.code)).toEqual(['unexpected-declaration-token']);
		expect(src.slice(errs[0].span.start, errs[0].span.end)).toBe(token);
		expect(errs[0].message).toContain(expectedVbeError);
	});

	it('reports juxtaposed literals in single-line If branch assignments, literal-then-paren assignments, and Optional defaults', () => {
		const ifAssign = inSub('If True Then s = "text 1 " "text 2 "');
		const ifErrs = errors(ifAssign);
		expect(ifErrs.map((e) => e.code)).toEqual(['invalid-expression-syntax']);
		expect(ifAssign.slice(ifErrs[0].span.start, ifErrs[0].span.end)).toBe('"text 2 "');

		const litParen = inSub('s = "text 1 " ("text 2 ")');
		const lpErrs = errors(litParen);
		expect(lpErrs.map((e) => e.code)).toEqual(['invalid-expression-syntax']);
		expect(litParen.slice(lpErrs[0].span.start, lpErrs[0].span.end)).toBe('(');

		const optParam = 'Option Explicit\nPublic Sub S(Optional s As String = "text 1 " "text 2 ")\nEnd Sub\n';
		const opErrs = errors(optParam);
		expect(opErrs.map((e) => e.code)).toEqual(['unexpected-declaration-token']);
		expect(optParam.slice(opErrs[0].span.start, opErrs[0].span.end)).toBe('"text 2 "');
	});

	it('also reports juxtaposed values on a qualified-type Const alongside const-invalid-type', () => {
		const src = 'Option Explicit\nConst r As VBA.VbMsgBoxResult = 1 2\n';
		const jux = errors(src).filter((e) => e.code === 'unexpected-declaration-token');
		expect(jux).toHaveLength(1);
		expect(src.slice(jux[0].span.start, jux[0].span.end)).toBe('2');
		expect(jux[0].message).toContain('Expected: end of statement');
	});

	it('accepts valid typed Const expressions and line continuations with &', () => {
		const src = [
			'Option Explicit',
			'Private Const MOD_STR As String = "text 1 " & _',
			'    "text 2 "',
			'Private Const MOD_NUM As Long = 1 + 2',
			'Public Sub Main()',
			'    Const localStr As String = "text 1 " & _',
			'        "text 2 "',
			'    Dim s As String',
			'    s = MOD_STR & localStr & CStr(MOD_NUM)',
			'End Sub',
			'',
		].join('\n');
		expect(errors(src)).toEqual([]);
	});
});

describe('issue #1949 part 5: module-level invalid statement starts', () => {
	it.each([
		['broken string continuation after module Const', 'Option Explicit\nConst str As String = "text 1 "\n    "text 2 "\n', '"text 2 "'],
		['colon orphan string after module Const', 'Option Explicit\nConst str As String = "text 1 ": "text 2 "\n', '"text 2 "'],
		['leading & after module Const', 'Option Explicit\nConst str As String = "text 1 "\n    & "text 2 "\n', '&'],
		['module-level bare True', 'Option Explicit\nTrue\n', 'True'],
		['module-level bare float 1.5', 'Option Explicit\n1.5\n', '1.5'],
		['module-level parenthesized expression (1)', 'Option Explicit\n(1)\n', '('],
		['module-level leading comma', 'Option Explicit\n, 1\n', ','],
		['module-level leading And', 'Option Explicit\nAnd True\n', 'And'],
	])('reports %s as malformed-statement with VBE expected-line-number-or-label error', (_label, src, token) => {
		const errs = errors(src);
		expect(errs.map((e) => e.code)).toEqual(['malformed-statement']);
		expect(src.slice(errs[0].span.start, errs[0].span.end)).toBe(token);
		expect(errs[0].message).toContain('Expected: line number or label or statement or end of statement');
	});

	it('reports module-level invalid statement start after End Sub with Syntax error', () => {
		const src = 'Option Explicit\nPublic Sub Main()\nEnd Sub\n"orphan"\n';
		const errs = errors(src);
		expect(errs.map((e) => e.code)).toEqual(['malformed-statement']);
		expect(src.slice(errs[0].span.start, errs[0].span.end)).toBe('"orphan"');
		expect(errs[0].message).toContain('Syntax error');
	});

	it('keeps module-level integer line numbers and executable statements as statement-outside-procedure', () => {
		expect(errors('Option Explicit\n10\n').map((e) => e.code)).toEqual(['statement-outside-procedure']);
		expect(errors('Option Explicit\n&HFF\n').map((e) => e.code)).toEqual(['statement-outside-procedure']);
		expect(errors('Option Explicit\nDebug.Print 1\n').map((e) => e.code)).toEqual(['statement-outside-procedure']);
	});

	it('keeps With-block leaders, directives, comments, bracketed names, and inactive #If blocks clean', () => {
		const src = [
			'Option Explicit',
			'Public Sub Main(ByVal o As Object)',
			'    With o',
			'        .Run',
			'        !Prop = 1',
			'        .And = True',
			'        .True = False',
			'    End With',
			"    ' \"not a statement\"",
			'    Rem & "not a statement"',
			'#If False Then',
			'    "ignored in inactive branch"',
			'    & "ignored"',
			'    True',
			'#End If',
			'End Sub',
			'',
		].join('\n');
		for (const host of HOSTS) {
			expect(errors(src, host), host).toEqual([]);
		}
	});
});

describe('issue #1949 four-host VBE oracle corpus parity', () => {
	it('covers all four Office hosts (excel, word, powerpoint, access)', () => {
		expect(ORACLE_1949_CASES.length).toBeGreaterThanOrEqual(120);
		const seenHosts = new Set(ORACLE_1949_CASES.map((c) => c.host ?? 'excel'));
		expect([...seenHosts].sort()).toEqual([...HOSTS].sort());
	});

	it.each(ORACLE_1949_CASES.map((one) => [one.id, one] as const))(
		'matches four-host VBE oracle outcome (CRLF and LF): %s',
		(_id, one) => {
			for (const [eol, transform] of [['CRLF', (s: string) => s], ['LF', lf]] as const) {
				const errs = oracleCaseErrors(one, transform);
				if (one.expected === 'accepted') {
					expect(errs, `${one.id} (${eol})`).toEqual([]);
				} else {
					expect(errs.length, `${one.id} (${eol})`).toBeGreaterThan(0);
				}
			}
		},
	);
});
