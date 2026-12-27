import { readFileSync } from 'fs';
import { describe, expect, it } from 'vitest';
import { loadPatchedPackageJson } from '../helpers/packageManifestNls';
import { formatVbaModule } from '../../src/analyzer/format/formatModule';
import { detectSmartBlockOpener } from '../../src/vbaSmartEnter';
import { VBA_SMART_BLOCK_SNIPPETS } from '../../src/vbaSmartBlockSnippets';
import { XLIDE_VBA_EDITOR_OVERRIDES } from '../../src/xlideVbaEditorOverrides';

interface VbaLanguageConfiguration {
	wordPattern?: { pattern: string; flags: string };
	indentationRules?: Record<string, string>;
	folding?: { markers?: Record<string, string> };
	onEnterRules?: Array<{ beforeText?: string; afterText?: string }>;
}

interface PackageConfiguration {
	activationEvents?: string[];
	contributes?: {
		commands?: PackageCommand[];
		configuration?: {
			properties?: Record<string, PackageSetting>;
		};
		configurationDefaults?: Record<string, Record<string, unknown>>;
		languages?: PackageLanguage[];
		grammars?: PackageGrammar[];
		keybindings?: PackageKeybinding[];
		viewsContainers?: {
			activitybar?: PackageViewContainer[];
		};
		views?: Record<string, PackageView[]>;
		viewsWelcome?: PackageViewWelcome[];
		menus?: {
			'view/item/context'?: PackageMenuContribution[];
			'editor/context'?: PackageMenuContribution[];
			commandPalette?: PackageMenuContribution[];
		} & Record<string, PackageMenuContribution[] | undefined>;
	};
}

interface PackageSetting {
	default?: unknown;
	enum?: string[];
	scope?: string;
	additionalProperties?: {
		enum?: string[];
	};
}

interface PackageViewContainer {
	id?: string;
	title?: string;
	icon?: string;
}

interface PackageView {
	id?: string;
	name?: string;
	contextualTitle?: string;
	type?: string;
}

interface PackageViewWelcome {
	view?: string;
	contents?: string;
	when?: string;
}

interface PackageCommand {
	command?: string;
	title?: string;
	category?: string;
}

interface PackageLanguage {
	id?: string;
	aliases?: string[];
	extensions?: string[];
	configuration?: string;
}

interface PackageGrammar {
	language?: string;
	scopeName?: string;
	path?: string;
}

interface PackageKeybinding {
	command?: string;
	key?: string;
	when?: string;
}

interface PackageMenuContribution {
	command?: string;
	when?: string;
	group?: string;
}

function loadConfig(): VbaLanguageConfiguration {
	return JSON.parse(
		readFileSync('language-configuration/vba-language-configuration.json', 'utf8'),
	) as VbaLanguageConfiguration;
}

function loadPackage(): PackageConfiguration {
	return loadPatchedPackageJson<PackageConfiguration>();
}

function enterRuleMatches(config: VbaLanguageConfiguration, line: string): boolean {
	return (config.onEnterRules ?? []).some((rule) =>
		rule.beforeText ? new RegExp(rule.beforeText).test(line) : false,
	);
}

describe('VBA language configuration', () => {
	it('indents non-ASCII procedure, property, type, enum and loop names', () => {
		const config = loadConfig();
		for (const name of ['名前', 'État', 'Größe', 'ячейка', 'ค่า', 'E\u0301tat', 'ÉRem', 'Remé', 'Asé', 'As名前']) {
			for (const line of [`Sub ${name}()`, `Public Static Function ${name}() As Long`,
				`Private Property Get ${name}()`, `Public Static Property Let ${name}(v)`,
				`Public Type ${name}`, `Private Enum ${name}`,
				`For ${name} = 1 To 5`, ...['ThisWorkbook.Worksheets', 'ActiveDocument.Paragraphs',
					'ActivePresentation.Slides', 'CurrentDb.TableDefs'].map((collection) => `For Each ${name} In ${collection}`)]) {
				expect(lineRules(config, line), line).toEqual({ increase: true, decrease: false, enter: true });
			}
			for (const line of [`For ${name} = 1 To 5: Next`, `For Each ${name} In items: Next`,
				`For ${name} = 1 ' To 5`, `For Each ${name} In`, `' Sub ${name}()`]) {
				expect(lineRules(config, line), line).toEqual({ increase: false, decrease: false, enter: false });
			}
		}
	});

	it('keeps actual As and Rem keywords distinct from non-ASCII names', () => {
		const config = loadConfig();
		for (const line of ['Public Type As Long', 'Private Enum As Long', 'For 名前 = Toé', 'For 名前 = éTo 5']) {
			expect(lineRules(config, line), line).toEqual({ increase: false, decrease: false, enter: false });
		}
		for (const line of ['For ÉRem = 1 To 5 Rem note: Next', 'For Remé = 1 To 5 Rem note: Next',
			'For Each ÉRem In items Rem note: Next', 'For Each Remé In items Rem note: Next',
			'For 名前 = 1 To 5: Nexté = 2', 'For Each 名前 In items: Nexté = 2',
			'For 名前 = 1 To 5: Next名前 = 2', 'For Each 名前 In items: Next名前 = 2',
			'For 名前 = 1 To 5: NextValue = 2']) {
			expect(lineRules(config, line), line).toEqual({ increase: true, decrease: false, enter: true });
		}
	});

	it('reads a keyword joined to a non-ASCII character as a name, in every rule', () => {
		const config = loadConfig();
		for (const line of [
			'If ÉRem > ThisWorkbook.Sheets.Count Then', 'If Remé > ActiveDocument.Paragraphs.Count Then', 'If Thené = 1 Then', 'If a = éThen Then',
			'While n < ActivePresentation.Slides.Count: Wendé = 1', 'Do While CurrentDb.TableDefs.Count > n: Loopé = 1',
			'With ThisWorkbook: End Withé', 'Select Case n: End Selecté',
		]) {
			expect(lineRules(config, line), line).toEqual({ increase: true, decrease: false, enter: true });
		}
		for (const line of ['ElseIf ÉRem > 1 Then', 'Case ÉRem', 'Else: End Ifé', 'Case 1: End Selecté']) {
			expect(lineRules(config, line), line).toEqual({ increase: true, decrease: true, enter: true });
		}
		for (const line of ['If a Thené', 'If a éThen', '#If a Thené', '#If a éThen',
			'Caseé = 1', 'Elseé = 1', 'ElseIfé = 1', 'Nexté = 2', 'Loopé = 2', 'Wendé = 2', 'EndIfé = 1',
			'Doé = 1', 'Whileé = 1', 'Withé = 1', 'Foré = 1', 'Selecté = 1',
		]) {
			expect(lineRules(config, line), line).toEqual({ increase: false, decrease: false, enter: false });
		}
		// A name holding Rem hides no closer behind a comment that is not there.
		for (const line of ['With ÉRem: End With', 'Do While Remé: Loop', 'While ÉRem: Wend', 'Select Case Remé: End Select']) {
			expect(lineRules(config, line), line).toEqual({ increase: false, decrease: false, enter: false });
		}
		expect(lineRules(config, 'Case ÉRem: End Select')).toEqual({ increase: false, decrease: true, enter: false });
	});

	it('reindents statements on names joined to keywords as Format Document lays them out', () => {
		const source = ['Sub Main()', '    If ÉRem > 1 Then', '        n = 1', '    End If', '    Nexté = 2', '    Caseé = 3', '    Elseé = 4',
			'    Loopé = 5', '    Wendé = 6', '    With ÉRem: End With', '    n = 7', 'End Sub'].join('\r\n');
		expect(formatted(source)).toBe(source);
		expect(reindent(loadConfig(), source)).toBe(source);
	});

	it('uses JavaScript-compatible indentation, folding, and enter regexes', () => {
		const config = loadConfig();
		const patterns = [
			...Object.values(config.indentationRules ?? {}),
			...Object.values(config.folding?.markers ?? {}),
			...(config.onEnterRules ?? []).flatMap((rule) =>
				[rule.beforeText, rule.afterText].filter((pattern): pattern is string => Boolean(pattern)),
			),
		];

		for (const pattern of patterns) {
			expect(() => new RegExp(pattern)).not.toThrow();
		}
	});

	it('keeps static editor block indentation aligned with smart block openers', () => {
		const config = loadConfig();
		const increase = new RegExp(config.indentationRules?.increaseIndentPattern ?? '');
		const cases = Array.from(new Set(
			VBA_SMART_BLOCK_SNIPPETS
				.map((spec) => spec.smartEnterExample)
				.filter((line): line is string => Boolean(line)),
		));

		for (const line of cases) {
			expect(detectSmartBlockOpener(line), line).toBeDefined();
			expect(increase.test(`    ${line}`), line).toBe(true);
			expect(enterRuleMatches(config, `    ${line}`), line).toBe(true);
		}
	});

	it('does not indent incomplete block openers that smart enter rejects', () => {
		const config = loadConfig();
		const increase = new RegExp(config.indentationRules?.increaseIndentPattern ?? '');
		const cases = [
			'if ready then value = 1',
			'if then',
			'for',
			'for i = 1',
			'for each item in',
			'do while',
			'do until',
			'while',
			'with',
			'select case',
			'#if vba7',
			'declare sub sleep lib "kernel32" ()',
		];

		for (const line of cases) {
			expect(detectSmartBlockOpener(line), line).toBeUndefined();
			expect(increase.test(`    ${line}`), line).toBe(false);
			expect(enterRuleMatches(config, `    ${line}`), line).toBe(false);
		}
	});

	it('indents after a continuation underscore, whitespace after it included (issue #83)', () => {
		const config = loadConfig();
		expect(enterRuleMatches(config, '    total = a + _')).toBe(true);
		expect(enterRuleMatches(config, '    total = a + _  ')).toBe(true);
		expect(enterRuleMatches(config, '    total = a_')).toBe(false);
	});

	it('starts a fold at a Property with Static among its modifiers, as at a Sub or Function', () => {
		// Oracle: issue1496_{,word_,powerpoint_,access_}static_public_property_compile
		// (`Static Public Property Get` and `Let` compile in all four hosts).
		const start = new RegExp(loadConfig().folding?.markers?.start ?? '');
		for (const modifiers of ['', 'Public ', 'Private ', 'Friend ', 'Static ', 'Public Static ', 'Static Public ', 'Private Static ', 'Static Private ', 'Friend Static ', 'Static Friend ']) {
			for (const header of ['Sub Main()', 'Function Count() As Long', 'Property Get Count() As Long', 'Property Let Count(ByVal v As Long)', 'Property Set Target(ByVal o As Object)']) {
				expect(start.test(`${modifiers}${header}`), `${modifiers}${header}`).toBe(true);
				expect(start.test(`    ${modifiers}${header}`), `indented ${modifiers}${header}`).toBe(true);
			}
		}
		expect(start.test('Static n As Long')).toBe(false);
		expect(start.test('Public Property')).toBe(false);
	});

	it('outdents the one-word EndIf like End If (issue #88)', () => {
		const decrease = new RegExp(loadConfig().indentationRules?.decreaseIndentPattern ?? '');
		for (const line of ['    EndIf', '    endif', '    End If']) {
			expect(decrease.test(line), line).toBe(true);
		}
		expect(decrease.test('    EndIfDone = 1')).toBe(false);
	});

	it('indents after a Type, an Enum and a Static Property with modifiers, as the formatter does', () => {
		// The formatter's modifiers (Global before Type or Enum follows it; no
		// oracle case has it). Oracle:
		// modifier_type_enum_static_property_headers_{excel,word,powerpoint,access}_compile
		// (Public Type, Private Enum, Public and Private Static Property) and
		// static_public_property_compile (`Static Public`).
		const config = loadConfig();
		for (const line of [
			'Public Type Rec', 'Private Enum Colour', 'Global Type Pair',
			'Public Static Property Get Total() As Long', 'Private Static Property Let Total(ByVal v As Long)',
			'Static Public Property Get P() As Long', 'Friend Static Property Set Target(ByVal o As Object)',
		]) {
			expect(lineRules(config, `    ${line}`), line).toEqual({ increase: true, decrease: false, enter: true });
		}
		// A Type field named Type or Enum is no header.
		for (const line of ['Type As Long', 'Enum As Long']) {
			expect(lineRules(config, `    ${line}`), line).toEqual({ increase: false, decrease: false, enter: false });
		}
	});

	it('reads a Type field named like a block word as a field, not a block line (issue #1619)', () => {
		// Oracle reserved_member_name_every_reserved_word_type_fields_compile: Excel compiles
		// a Type field named after most keywords, and the VBE shows each as a name. A real
		// block line is never followed by As, so the guard hides none.
		const config = loadConfig();
		for (const word of ['Sub', 'Function', 'While', 'With', 'Next', 'Loop', 'Wend', 'Else', 'ElseIf', 'Case', 'EndIf']) {
			for (const field of [`${word} As Long`, `${word}(1 To 2) As Long`, `${word.toLowerCase()}   As tPointer`]) {
				expect(lineRules(config, `    ${field}`), field).toEqual({ increase: false, decrease: false, enter: false });
				// Smart Enter inserts no closer after one either.
				expect(detectSmartBlockOpener(field), field).toBeUndefined();
			}
		}
		for (const field of ['Type As Long', 'Enum As Long', 'Property As Long', 'Select As Long', 'Do As Long']) {
			expect(detectSmartBlockOpener(field), field).toBeUndefined();
		}
		// stdVBA's src/WIP/stdDictionary/trick/stdDictionary.cls, line 121 at 7e063cf.
		const source = ['Private Type tPointer', '    Next            As tPointer', '    Sub As Long', '    While As Long', 'End Type'].join('\r\n');
		expect(reindent(config, source)).toBe(source);
		// The block lines these words start still work.
		for (const line of ['Sub Main()', 'Function F() As Long', 'While n < 3', 'With ws']) {
			expect(lineRules(config, `    ${line}`), line).toMatchObject({ increase: true, enter: true });
			expect(detectSmartBlockOpener(line), line).toBeDefined();
		}
		for (const line of ['Next', 'Next i', 'Loop', 'Loop Until n > 3', 'Wend', 'EndIf', 'Case 1', 'Else']) {
			expect(lineRules(config, `    ${line}`).decrease, line).toBe(true);
		}
	});

	it('reads a line number before a block statement, as Format Document does (issue #1644)', () => {
		// The VBE stores `    80 If x Then` as `80     If x Then` in every host, so the number
		// can be followed by several spaces, and `240: If x Then` as added. Each of these
		// numbered lines compiles in Excel, Word, PowerPoint and Access.
		const config = loadConfig();
		const openers = ['If x Then', 'For i = 1 To 3', 'For Each c In cs', 'Do', 'Do While n < 3', 'While n < 3', 'With ws', 'Select Case n'];
		for (const line of openers) {
			for (const numbered of [`20 ${line}`, `80     ${line}`, `240: ${line}`, `    30\t${line}`]) {
				expect(lineRules(config, numbered), numbered).toMatchObject({ increase: true, enter: true });
			}
		}
		for (const line of ['ElseIf y Then', 'Else', 'Case 2', 'Case Else']) {
			expect(lineRules(config, `50 ${line}`), line).toEqual({ increase: true, decrease: true, enter: true });
		}
		for (const line of ['End If', 'EndIf', 'Next', 'Next i', 'Loop', 'Wend', 'End With', 'End Select', 'End Sub', 'End Function']) {
			expect(lineRules(config, `60 ${line}`).decrease, line).toBe(true);
			expect(lineRules(config, `60: ${line}`).decrease, line).toBe(true);
		}
		// One-line blocks, fields and plain statements stay as they are without a number.
		for (const line of ['If x Then y = 1', 'For i = 1 To 3: Next', 'Do: Loop', 'With ws: End With', 'Next As Long', 'x = 1', 'GoTo 10', "' 20 If x Then"]) {
			expect(lineRules(config, `20 ${line}`), line).toEqual(lineRules(config, line));
		}
		// A number before a directive is no directive line, and stays unmatched.
		for (const line of ['#If VBA7 Then', '#Else', '#ElseIf Win64 Then', '#End If']) {
			expect(lineRules(config, `10 ${line}`), line).toEqual({ increase: false, decrease: false, enter: false });
		}
		// Reindent Lines works from the line's own indent, number included, so it gives the
		// body one level; Format Document keeps the number at the margin and the body two in.
		const source = ['Sub Main()', '20 If x Then', '    y = 2', '40 Else', '    y = 3', '60 End If', 'End Sub'].join('\r\n');
		expect(reindent(config, source)).toBe(['Sub Main()', '    20 If x Then', '        y = 2', '    40 Else', '        y = 3', '    60 End If', 'End Sub'].join('\r\n'));
	});

	it('outdents #Else and #ElseIf and indents after them, as after #If', () => {
		const config = loadConfig();
		for (const line of ['#Else', '#ElseIf Win64 Then', '# Else \' 32-bit', '#ElseIf #12:00:00 PM# = 0.5 Then', '#ElseIf True Then: \' note']) {
			expect(lineRules(config, line), line).toEqual({ increase: true, decrease: true, enter: true });
		}
		// Not complete yet, like `#If VBA7` without Then.
		expect(lineRules(config, '#ElseIf Win64')).toEqual({ increase: false, decrease: true, enter: false });
		expect(lineRules(config, '#ElseIf  Then')).toEqual({ increase: false, decrease: true, enter: false });
		expect(lineRules(config, '#If  Then')).toEqual({ increase: false, decrease: false, enter: false });
		expect(lineRules(config, '#End If')).toEqual({ increase: false, decrease: true, enter: false });
	});

	it('finds no word inside a number, so typing one opens no suggestions (issue #1577)', () => {
		const wordsOf = wordsReader();
		for (const number of ['123', '1.5e3', '1.5E+3', '1.e3', '.5e3', '1.5e', '2D-1', '1d', '&HFF', '&H1F&', '&hff', '&H', '&O17', '&o', '&17']) {
			expect(wordsOf(number), number).toEqual([]);
			expect(wordsOf(`x = ${number} + y`), number).toEqual(['x', 'y']);
		}
		expect(wordsOf('b&17')).toEqual(['b']);
		// Names stay words, whatever they are spelled like and wherever they follow a digit.
		for (const [line, words] of [
			['e3 = D + H + hex1 + _x', ['e3', 'D', 'H', 'hex1', '_x']],
			['x1.e3 = a(1).e3 + x.D', ['x1', 'e3', 'a', 'e3', 'x', 'D']],
			['1.foo', ['foo']],
			['s & HFF', ['s', 'HFF']],
			['s &Hello &Hex(1) &Option', ['s', 'Hello', 'Hex', 'Option']],
		] as const) {
			expect(wordsOf(line), line).toEqual(words);
		}
	});

	// Every host compiles accented Latin names (oracle nonascii_names_<host>_runtime).
	// The other scripts follow the lexer, since the test projects' code page holds Latin only.
	it('finds a name outside ASCII as one word, as the lexer reads it (issue #1604)', () => {
		const wordsOf = wordsReader();
		for (const [line, words] of [
			['Set État = ThisWorkbook.Sheets(Größe)', ['Set', 'État', 'ThisWorkbook', 'Sheets', 'Größe']],
			['Set Абзац = ActiveDocument.Paragraphs(1)', ['Set', 'Абзац', 'ActiveDocument', 'Paragraphs']],
			['値 = ActivePresentation.Slides.Count', ['値', 'ActivePresentation', 'Slides', 'Count']],
			['ค่า = CurrentDb.TableDefs!Länge', ['ค่า', 'CurrentDb', 'TableDefs', 'Länge']],
			['e\u0301tat = cafe\u0301 + Zähler1', ['e\u0301tat', 'cafe\u0301', 'Zähler1']],
			['If値 = 値If', ['If値', '値If']],
		] as const) {
			expect(wordsOf(line), line).toEqual(words);
		}
		// What is neither a letter nor a mark ends a name.
		expect(wordsOf('a\u00a0b + c\u3000d + e×f + g\u{1F600}h')).toEqual(['a', 'b', 'c', 'd', 'e', 'f', 'g', 'h']);
		// The number guards read the wider characters: these are numbers, then names.
		for (const [line, words] of [
			['値 = 1.5e3 + &HFF + 2D-1 + 1.e3', ['値']],
			['É1.e3 = x', ['É1', 'e3', 'x']],
			['1.e3値 + &HFF値 + &O7é', ['e3値', 'HFF値', 'O7é']],
		] as const) {
			expect(wordsOf(line), line).toEqual(words);
		}
	});

	it('indents after Else, ElseIf ... Then and Case on Reindent Lines too, not only on Enter', () => {
		const config = loadConfig();
		for (const line of [
			'Else', "Else ' otherwise", 'ElseIf ready Then', 'ElseIf(ready) Then', 'Case 1', 'Case Else', 'Case Is > 10, 20 To 30', 'Case(1)',
			'Case (1), 2',
		]) {
			expect(lineRules(config, `    ${line}`), line).toEqual({ increase: true, decrease: true, enter: true });
		}
		// Not yet a branch: ElseIf without its condition or its Then, Case
		// without its list. A Type field named Else or Case is no branch either.
		for (const line of [
			'ElseIf ready', 'ElseIf Then', 'Case', "Case ' later", 'Else As Long', 'Case As Long',
			'Else(0) As Long', 'Case(1 To 2) As Long', 'Elsewhere = 1', 'Cases = 2',
		]) {
			expect(lineRules(config, `    ${line}`), line).toMatchObject({ increase: false, enter: false });
		}
	});

	it('indents after Else and ElseIf with a statement on their line, in a block If, for each Office host', () => {
		// Oracle, in Excel, Word, PowerPoint and Access:
		// block_if_else_same_line_statement_<host>_runtime (`Else x = 2`) and
		// block_if_elseif_same_line_statement_<host>_runtime (`ElseIf b Then x = 2`):
		// the arm goes on to the lines below, up to End If.
		const config = loadConfig();
		for (const line of [
			'Else Set ws = ThisWorkbook.Sheets(1)',
			'ElseIf ActiveDocument.Paragraphs.Count > 1 Then n = 2',
			'Else: n = ActivePresentation.Slides.Count',
			'ElseIf CurrentDb.TableDefs.Count = 0 Then: n = 0',
		]) {
			expect(lineRules(config, `    ${line}`), line).toEqual({ increase: true, decrease: true, enter: true });
		}
	});

	it('reindents the arms of a Select Case one level in from each Case', () => {
		// Format Document nests each Case one level inside Select Case, and its
		// arm one more. Line rules move a line out at most one level, so
		// Reindent Lines keeps Case at the level of Select Case and End Select;
		// each arm still goes one level in from its Case.
		const source = [
			'Sub Main()',
			'    Select Case ThisWorkbook.Sheets.Count',
			'    Case 1',
			'        n = 1',
			'    Case 2, 3: n = 2',
			'        n = n + 1',
			'    Case Else',
			'        n = 0',
			'    End Select',
			'End Sub',
		].join('\r\n');
		expect(reindent(loadConfig(), source)).toBe(source);
	});

	it('reindents a block If with Else and ElseIf arms as Format Document lays it out, for each Office host', () => {
		const modules = [
			['If ThisWorkbook.Sheets.Count > 1 Then', '    n = 1', 'ElseIf ThisWorkbook.Sheets.Count = 1 Then n = 2', '    n = n + 10', 'Else', '    n = 0', 'End If'],
			['If ActiveDocument.Paragraphs.Count > 1 Then', '    n = 1', "Else ' empty", '    n = 0', 'End If'],
			['If ActivePresentation.Slides.Count = 0 Then', '    n = 0', 'Else n = ActivePresentation.Slides.Count', '    n = n + 1', 'End If'],
			['If CurrentDb.TableDefs.Count = 0 Then', '    n = 0', 'ElseIf CurrentDb.TableDefs.Count = 1 Then: n = 1', '    n = n + 1', 'Else: n = 2', 'End If'],
		].map((body) => ['Sub Main()', ...body.map((line) => `    ${line}`), 'End Sub'].join('\r\n'));
		const config = loadConfig();
		for (const source of modules) {
			expect(formatted(source), source).toBe(source);
			expect(reindent(config, source), source).toBe(source);
		}
	});

	it('reads only code: a string or a comment does not supply the Then of an If or ElseIf', () => {
		const config = loadConfig();
		for (const line of [
			"If ready Then value = 1 ' only if ready Then", 'If a = "Then"', 'ElseIf a = "Then"', "ElseIf ready ' Then",
		]) {
			expect(lineRules(config, `    ${line}`), line).toMatchObject({ increase: false, enter: false });
		}
		for (const line of ['If a = "Then" Then', "If ready Then ' Then", 'ElseIf a = "Then" Then', 'If [Then] Then', 'If rs!Rem Then', 'If rs.Rem Then']) {
			expect(lineRules(config, `    ${line}`), line).toMatchObject({ increase: true, enter: true });
		}
	});

	it('does not indent after a line that closes the block it opens', () => {
		const config = loadConfig();
		for (const line of [
			'Else: End If', 'Else n = 1: End If', 'ElseIf ready Then n = 1: End If', 'Else: EndIf', 'Case 1: End Select', 'Case Else: n = 0: End Select',
			'Select Case n: Case 1: End Select', 'With ws: n = .Index: End With', 'With rs!Rem: End With',
		]) {
			expect(lineRules(config, `    ${line}`), line).toMatchObject({ increase: false, enter: false });
		}
		// A closer inside a string or a comment closes nothing.
		for (const line of [
			'Case "a: End Select"', 'With ws: n = "End With"', "Else ' End If", 'Else Rem note', 'For i = 1 To 5: Rem : Next', 'With rs: Rem : End With',
		]) {
			expect(lineRules(config, `    ${line}`), line).toMatchObject({ increase: true, enter: true });
		}
	});

	it('does not indent after a one-line loop, for each Office host', () => {
		// Oracle: issue447_07_runtime to issue447_12_runtime (one-line `For Each … In …: Next` over worksheets,
		// workbooks, a range and its rows) and issue342_30_runtime (`For i = 0 To UBound(a): Next`) compile
		// and run in Excel; issue342_04_runtime,
		// issue342_06_runtime and issue411b_02_runtime (`Do While ...: Loop`, `While ...: Wend`,
		// `With ...: End With`) compile and stop at run time.
		const config = loadConfig();
		for (const line of [
			'For Each ws In ThisWorkbook.Worksheets: Next',
			'For Each p In ActiveDocument.Paragraphs: n = n + 1: Next p',
			'For i = 1 To ActivePresentation.Slides.Count: n = n + i: Next',
			'Do While CurrentDb.TableDefs.Count > n: n = n + 1: Loop',
			'Do: n = n + 1: Loop Until n > 9',
			'While n < ThisWorkbook.Sheets.Count: n = n + 1: Wend',
		]) {
			expect(lineRules(config, `    ${line}`), line).toMatchObject({ increase: false, enter: false });
		}
		for (const line of [
			'For Each ws In ThisWorkbook.Worksheets', 'For Each p In ActiveDocument.Paragraphs: n = n + 1',
			'For i = 1 To ActivePresentation.Slides.Count', 'Do While CurrentDb.TableDefs.Count > n: n = n + 1', 'Do', "Do ' until done",
			'While n < ThisWorkbook.Sheets.Count', 'For i = 1 To 5: s = "Next"', "For i = 1 To 5 ' then Next",
		]) {
			expect(lineRules(config, `    ${line}`), line).toMatchObject({ increase: true, enter: true });
		}
	});

	it('reindents one-line loops and closed arms as Format Document lays them out, for each Office host', () => {
		const modules = [
			['For Each ws In ThisWorkbook.Worksheets: Next', 'n = 1', 'For i = 1 To ThisWorkbook.Sheets.Count: n = n + i: Next', 'n = 2'],
			['If ActiveDocument.Paragraphs.Count > 1 Then', '    n = 1', 'Else: End If', 'n = 2', 'If n > 1 Then n = 0 \' only when n > 1 Then', 'n = 3'],
			['While n < ActivePresentation.Slides.Count: n = n + 1: Wend', 'n = 1', "If n > 1 Then ' Then", '    n = 2', 'End If'],
			['With CurrentDb: n = .TableDefs.Count: End With', 'n = 1', 'Do Until n > 9: n = n + 1: Loop', 'n = 2'],
		].map((body) => ['Sub Main()', ...body.map((line) => `    ${line}`), 'End Sub'].join('\r\n'));
		const config = loadConfig();
		for (const source of modules) {
			expect(formatted(source), source).toBe(source);
			expect(reindent(config, source), source).toBe(source);
		}
	});

	it('does not indent after a procedure, Type or Enum declared and closed on one line', () => {
		// Oracle, in all four Office hosts: one_line_procedures_types_and_do_colon_*_runtime.
		const config = loadConfig();
		for (const line of [
			'Public Sub Delete(): End Sub', 'Sub Skip(): End Sub', 'Private Sub Reset(): n = 0: End Sub',
			'Public Function IsEqual(v As Variant) As Boolean: End Function', 'Private Function Twice(ByVal v As Long) As Long: Twice = 2 * v: End Function',
			'Public Static Property Get Count() As Long: Count = m: End Property', 'Property Let Count(ByVal v As Long): m = v: End Property',
			'Friend Property Set Target(ByVal ws As Object): Set m_ws = ws: End Property',
			'Private Type Rec: n As Long: End Type', 'Public Enum Colour: Red = 1: Green: End Enum',
		]) {
			expect(lineRules(config, line), line).toMatchObject({ increase: false, enter: false });
		}
		// A header with a statement after it still opens its block, and an End inside a string or a comment closes nothing.
		for (const line of [
			'Sub Main(): n = 0', 'Function Name() As String: Name = ": End Function"', "Property Get Count() As Long ' : End Property",
			'Sub Main(): Rem : End Sub', 'Private Type Rec: n As Long', 'Private Enum Colour: Red',
		]) {
			expect(lineRules(config, line), line).toMatchObject({ increase: true, enter: true });
		}
	});

	it('indents after Do with a statement after it on its line, as after Do alone', () => {
		// Oracle, in all four Office hosts: one_line_procedures_types_and_do_colon_*_runtime runs the
		// statement after `Do:` on each pass of the loop.
		const config = loadConfig();
		for (const line of ['Do: n = n + 1', 'Do:', 'Do: n = ThisWorkbook.Sheets.Count \' note']) {
			expect(lineRules(config, `    ${line}`), line).toMatchObject({ increase: true, enter: true });
		}
		for (const line of ['Do: n = n + 1: Loop Until n > 9', 'Do: Loop', 'Do:Loop While n < 9']) {
			expect(lineRules(config, `    ${line}`), line).toMatchObject({ increase: false, enter: false });
		}
	});

	it('reindents one-line procedures, Types and Enums and a Do: loop as Format Document lays them out, for each Office host', () => {
		const modules = [
			['Private Type Rec: n As Long: End Type', 'Public Sub Delete(): End Sub', 'Sub Main()', '    n = ThisWorkbook.Sheets.Count', 'End Sub'],
			['Public Enum Colour: Red = 1: Green: End Enum', 'Private Function Twice(ByVal v As Long) As Long: Twice = 2 * v: End Function',
				'Function Main() As Long', '    Main = Twice(ActiveDocument.Paragraphs.Count)', 'End Function'],
			['Public Static Property Get Count() As Long: Count = m: End Property', 'Property Let Count(ByVal v As Long): m = v: End Property',
				'Sub Main()', '    Do: m = m + 1', '        n = ActivePresentation.Slides.Count', '    Loop Until m > n', 'End Sub'],
			['Sub Main()', '    Do: n = n + 1', '        If n > CurrentDb.TableDefs.Count Then Exit Do', '    Loop', 'End Sub', 'Sub Skip(): End Sub', 'Sub Last()', 'End Sub'],
		].map((lines) => lines.join('\r\n'));
		const config = loadConfig();
		for (const source of modules) {
			expect(formatted(source), source).toBe(source);
			expect(reindent(config, source), source).toBe(source);
		}
	});

	it('reindents headers with modifiers and directive arms as Format Document lays them out, for each Office host', () => {
		const config = loadConfig();
		const modules = [
			[
				'Public Type Rec',
				'    n As Long',
				'End Type',
				'Private Enum Colour',
				'    Red',
				'End Enum',
				'Public Static Property Get Total() As Long',
				'    Total = ThisWorkbook.Sheets.Count',
				'End Property',
			],
			[
				'Sub Main()',
				'    #If Win64 Then',
				'        n = ActiveDocument.Paragraphs.Count',
				'    #ElseIf VBA7 Then',
				'        n = 7',
				'    #Else',
				'        n = 0',
				'    #End If',
				'End Sub',
			],
			[
				'Global Type Pair',
				'    a As Long',
				'End Type',
				'Static Public Property Let Name(ByVal v As String)',
				'    ActivePresentation.Slides(1).Name = v',
				'End Property',
			],
			[
				'#If VBA7 Then',
				'    Private Type Row',
				'        ID As Long',
				'    End Type',
				'#Else',
				'    Private Type Row',
				'        ID As Integer',
				'    End Type',
				'#End If',
				'Function Main() As Variant',
				'    Main = CurrentDb.TableDefs.Count',
				'End Function',
			],
		].map((lines) => lines.join('\r\n'));
		for (const source of modules) {
			expect(formatted(source), source).toBe(source);
			expect(reindent(config, source), source).toBe(source);
		}
	});

	it('answers quickly on long lines of blanks, letters, digits, punctuation, strings or keywords after any keyword', () => {
		// The line-continuation rule began with `.*`, so its search for ` _`
		// started over at every character: about 0.3 s for a line of 16,000
		// blanks. A run that two parts of any pattern can both read slows a
		// line the same way. VS Code compiles these patterns without flags; each
		// is tried with the `i` flag too, which takes a different path through
		// the regex engine. Each of these lines takes a few milliseconds when the
		// time grows with the line's length, far under the bound even on a busy
		// machine; the 2,185 lines together take a few seconds, so the test gets
		// its own time limit.
		const config = loadConfig();
		const sources = [
			...Object.values(config.indentationRules ?? {}),
			...(config.onEnterRules ?? []).map((rule) => rule.beforeText ?? ''),
		];
		const patterns = ['', 'i'].flatMap((flags) => sources.map((source) => new RegExp(source, flags)));
		const keywords = [
			'', 'If', 'If a', 'ElseIf', 'Else', 'Case', 'For', 'For i =', 'For Each x In', 'Do', 'Do While', 'While', 'With',
			'Select Case', 'Public Sub', 'Property Get', 'Public Type', 'Enum', '#If', '#ElseIf', '#Else', 'End', 'Next',
		];
		const fragments = [
			' ', '\t', 'a', '_', ':', '"', "'", '1', '.', ' a', ': ', '" ', ' _', '1:', ':=', '"a"', 'Then ', 'To ', ': End If ',
		];
		const n = 20000;
		for (const keyword of keywords) {
			for (const fragment of fragments) {
				for (const ending of ['', 'x', ' Then', '"', ': Next']) {
					const line = `    ${keyword}${fragment.repeat(n)}${ending}`;
					const start = performance.now();
					for (const pattern of patterns) {
						pattern.test(line);
					}
					expect(performance.now() - start, JSON.stringify(`${keyword}${fragment}...${ending}`)).toBeLessThan(250);
				}
			}
		}
	}, 30_000);

	it('contributes the shared Smart Enter/snippet block layout setting', () => {
		const setting = loadPackage()
			.contributes
			?.configuration
			?.properties
			?.['xlide.editor.blockLayout'];

		expect(setting?.default).toBe('comfy');
		expect(setting?.enum).toEqual(['comfy', 'compact']);
	});

	it('scopes noisy editor defaults to XLIDE virtual VBA modules only', () => {
		const contributes = loadPackage().contributes;
		const xlideLanguage = contributes?.languages?.find((language) => language.id === 'xlide-vba');
		const standaloneLanguage = contributes?.languages?.find((language) => language.id === 'vba');

		expect(contributes?.configurationDefaults?.['[vba]']).toBeUndefined();
		expect(contributes?.configurationDefaults?.['[xlide-vba]']).toEqual(Object.fromEntries(
			XLIDE_VBA_EDITOR_OVERRIDES.map(({ key, value }) => [`editor.${key}`, value]),
		));
		// Every file a VB6 project names as a module, so a UserControl or a
		// PropertyPage opened from disk colours and completes like a form.
		expect(standaloneLanguage?.extensions).toEqual(['.bas', '.cls', '.frm', '.ctl', '.pag', '.dsr']);
		expect(xlideLanguage).toMatchObject({
			id: 'xlide-vba',
			configuration: './language-configuration/vba-language-configuration.json',
		});
		expect(xlideLanguage?.extensions).toBeUndefined();
		expect(contributes?.grammars).toEqual(expect.arrayContaining([
			expect.objectContaining({ language: 'vba', scopeName: 'source.vba' }),
			expect.objectContaining({ language: 'xlide-vba', scopeName: 'source.vba' }),
		]));
		expect(contributes?.keybindings?.find((entry) => entry.key === 'backspace' && entry.when?.includes('xlide.vba.backspaceNeedsExtension'))?.when)
			.toContain('xlide-vba');
	});

	it('registers the form designer as the DEFAULT editor for .form documents', () => {
		// The designer and the markup are one unit: opening a .form face
		// anywhere lands in the custom editor, and F5 works from inside it.
		const pkg = loadPackage() as PackageConfiguration & {
			contributes?: { customEditors?: Array<{ viewType?: string; selector?: Array<{ filenamePattern?: string }>; priority?: string }> };
		};
		const editor = pkg.contributes?.customEditors?.find((e) => e.viewType === 'xlideFormDesigner');
		expect(editor?.priority).toBe('default');
		expect(editor?.selector?.some((s) => s.filenamePattern === '*.form')).toBe(true);
		expect(pkg.contributes?.keybindings?.some((k) =>
			k.command === 'xlide.launchFormHost' && k.when?.includes('xlideFormDesigner'))).toBe(true);
		// The old webview-panel undo bindings are gone: undo is text undo now.
		expect(pkg.contributes?.commands?.some((c) => c.command === 'xlide.designerUndo')).toBe(false);
	});

	it('lets the smartTab keybinding yield to a visible inline suggestion', () => {
		// When AI ghost text (an inline suggestion) is showing, Tab must reach
		// VS Code's editor.action.inlineSuggest.commit to accept it, not be
		// hijacked by smartTab's indentation. The guard is `!inlineSuggestionVisible`.
		const smartTab = loadPackage().contributes?.keybindings?.find(
			(entry) => entry.command === 'xlide.vba.smartTab',
		);
		expect(smartTab?.key).toBe('tab');
		expect(smartTab?.when).toContain('!inlineSuggestionVisible');
	});

	it('keeps analysis rule severity overrides guarded by the shared severity vocabulary', () => {
		const setting = loadPackage()
			.contributes
			?.configuration
			?.properties
			?.['xlide.analysis.ruleSeverityOverrides'];

		expect(setting?.default).toEqual({});
		expect(setting?.additionalProperties?.enum).toEqual(['off', 'warning']);
	});

	it('keeps contributed XLIDE settings machine-scoped', () => {
		const settings = loadPackage()
			.contributes
			?.configuration
			?.properties ?? {};
		const xlideSettings = Object.entries(settings)
			.filter(([key]) => key.startsWith('xlide.'))
			.sort(([a], [b]) => a.localeCompare(b));

		expect(xlideSettings.map(([key]) => key)).toEqual([
			'xlide.agent.mirrorMcpEdits',
			'xlide.agent.showWriteDiffs',
			'xlide.analysis.ignoreFilesOutsideTree',
			'xlide.analysis.ruleSeverityOverrides',
			'xlide.analysis.untrackedRules',
			'xlide.analysis.visibleSeverities',
			// The names the Office integration settings had while they only
			// served Excel: still contributed, marked deprecated, so a value a
			// user already stored keeps working and is not flagged as unknown.
			'xlide.attachToRunningExcel',
			'xlide.codeLens.enabled',
			'xlide.diagnostics.enabled',
			'xlide.docs.enabled',
			'xlide.docs.metadataGlob',
			'xlide.editor.blockLayout',
			'xlide.editor.continueCommentOnNewline',
			'xlide.editor.declareVariablePosition',
			'xlide.editor.mirrorCommentSpacing',
			'xlide.excelIntegration.coordinationMode',
			'xlide.excelIntegration.reopenAfterClose',
			'xlide.excelIntegration.reopenMode',
			'xlide.excelIntegration.reopenReadOnlyAfterSave',
			'xlide.excelIntegration.trackOpenedWorkbooks',
			'xlide.explorer.autoExpandCollapse',
			'xlide.explorer.memberSort',
			'xlide.explorer.view',
			'xlide.formRun.injectShowMacro',
			'xlide.language',
			'xlide.officeIntegration.attachToRunning',
			'xlide.officeIntegration.coordinationMode',
			'xlide.officeIntegration.reopenAfterClose',
			'xlide.officeIntegration.reopenMode',
			'xlide.officeIntegration.reopenReadOnlyAfterSave',
			'xlide.officeIntegration.trackOpenedFiles',
			'xlide.outline.autoExpandCollapse',
			'xlide.outline.followCursor',
			'xlide.outline.sort',
			'xlide.performance.trace',
			'xlide.smartEnter.autoInsertOnErrorGoTo0',
			'xlide.smartEnter.omitNextLoopVariable',
			'xlide.templates.custom',
			'xlide.vb6.codePage',
		]);

		const deprecated = xlideSettings.filter(([, setting]) => setting.deprecationMessage !== undefined);
		expect(deprecated.map(([key]) => key)).toEqual([
			'xlide.attachToRunningExcel',
			'xlide.excelIntegration.coordinationMode',
			'xlide.excelIntegration.reopenAfterClose',
			'xlide.excelIntegration.reopenMode',
			'xlide.excelIntegration.reopenReadOnlyAfterSave',
			'xlide.excelIntegration.trackOpenedWorkbooks',
		]);
		for (const [key, setting] of deprecated) {
			expect(setting.deprecationMessage, key).toMatch(/^Renamed to xlide\.officeIntegration\./);
		}

		for (const [key, setting] of xlideSettings) {
			expect(setting.scope, key).toBe('machine');
		}
	});

	it('contributes one dedicated XLIDE activity bar sidebar without replacing the explorer tree', () => {
		const contributes = loadPackage().contributes;
		const activityContainers = contributes?.viewsContainers?.activitybar ?? [];
		const xlideContainer = activityContainers.find((container) => container.id === 'xlide');

		expect(xlideContainer).toMatchObject({
			id: 'xlide',
			title: 'XLIDE',
			icon: 'assets/icons/xlide-activity.svg',
		});
		expect(contributes?.views?.xlide).toEqual([
			expect.objectContaining({
				id: 'xlide.sidebar',
				type: 'webview',
			}),
		]);
		expect(contributes?.views?.explorer?.map((view) => view.id)).toContain('xlide.explorer');
		expect(loadPackage().activationEvents).not.toEqual(expect.arrayContaining([
			'onView:xlide.sidebar',
			'onView:xlide.explorer',
		]));
		expect(contributes?.viewsWelcome?.map((entry) => entry.view)).not.toContain('xlide.sidebar');
		// The workbook engine runs in-process, so no setup gate stands between
		// the user and the tree: the only welcome view is the empty-workspace one,
		// and it is unconditional.
		expect(contributes?.viewsWelcome?.filter((entry) => entry.view === 'xlide.explorer')).toEqual([
			{
				view: 'xlide.explorer',
				contents: expect.stringContaining('No macro-enabled Office files'),
			},
		]);
	});

	it('contributes the project settings command used by the XLIDE sidebar', () => {
		const commands = loadPackage()
			.contributes
			?.commands ?? [];
		const command = commands.find((entry) => entry.command === 'xlide.openProjectSettings');
		const globalCommand = commands.find((entry) => entry.command === 'xlide.openGlobalSettings');
		const runVbaTestsCommand = commands.find((entry) => entry.command === 'xlide.runVbaTests');
		const performanceCommand = commands.find((entry) => entry.command === 'xlide.copyPerformanceSnapshot');

		expect(command).toMatchObject({
			command: 'xlide.openProjectSettings',
			title: 'Open Project Settings',
			category: 'XLIDE',
		});
		expect(globalCommand).toMatchObject({
			command: 'xlide.openGlobalSettings',
			title: 'Open Global Settings',
			category: 'XLIDE',
		});
		expect(runVbaTestsCommand).toMatchObject({
			command: 'xlide.runVbaTests',
			title: 'Unit Tests',
			category: 'XLIDE',
		});
		expect(performanceCommand).toMatchObject({
			command: 'xlide.copyPerformanceSnapshot',
			title: 'Copy Performance Snapshot',
			category: 'XLIDE',
		});
	});

	it('keeps project tree tests centralized through the Unit Tests GUI', () => {
		// Workbook nodes carry contextValue 'xlsm'; other containers use
		// 'macroDocument'/'macroReadOnly', so a workbook-tree command is any
		// entry whose when-clause matches the xlsm context value.
		const matchesXlsm = (when: string | undefined): boolean =>
			when !== undefined
			&& when.startsWith('view == xlide.explorer && viewItem')
			&& /viewItem (== xlsm$|=~ .*[(|]xlsm[)|])/.test(when);
		const projectTreeCommands = loadPackage()
			.contributes
			?.menus
			?.['view/item/context']
			?.filter((entry) => matchesXlsm(entry.when))
			.map((entry) => entry.command) ?? [];

		expect(projectTreeCommands).toContain('xlide.analyzeProject');
		expect(projectTreeCommands).toContain('xlide.runVbaTests');
		expect(projectTreeCommands).not.toContain('xlide.validateProject');
	});

	it('gives a module row no Open Module button, since clicking the row opens it', () => {
		const moduleRowButtons = loadPackage()
			.contributes
			?.menus
			?.['view/item/context']
			?.filter((entry) => entry.group?.startsWith('inline') && entry.when?.includes('viewItem =~ /^module-/'))
			.map((entry) => entry.command) ?? [];

		expect(moduleRowButtons).not.toContain('xlide.openModule');
	});

	it('offers Rename and Delete on a form row, and never on a document module', () => {
		// A form's designer now follows a rename and goes with a delete, and a
		// rename updates the code that uses the form. A document module's name
		// is its document's, and the engine refuses both.
		const offeredOn = (command: string, contextValue: string): boolean => (loadPackage()
			.contributes
			?.menus
			?.['view/item/context'] ?? [])
			.filter((entry) => entry.command === command)
			.some((entry) => {
				const pattern = /viewItem =~ \/(.+)\/$/.exec(entry.when ?? '')?.[1];
				return pattern !== undefined && new RegExp(pattern).test(contextValue);
			});
		for (const command of ['xlide.renameModule', 'xlide.deleteModule']) {
			for (const row of ['module-userform', 'module-userform-agent-pending', 'module-standard', 'module-class']) {
				expect(offeredOn(command, row), `${command} on ${row}`).toBe(true);
			}
			expect(offeredOn(command, 'module-document'), `${command} on module-document`).toBe(false);
		}
	});

	it('puts Review, Keep and Revert on the hover bar of a row an agent changed', () => {
		const pendingRowButtons = loadPackage()
			.contributes
			?.menus
			?.['view/item/context']
			?.filter((entry) => entry.group?.startsWith('inline') && entry.when?.includes('-agent-pending$/'))
			.sort((a, b) => (a.group ?? '').localeCompare(b.group ?? ''))
			.map((entry) => entry.command) ?? [];

		expect(pendingRowButtons).toEqual(['xlide.reviewAgentChange', 'xlide.keepAgentChange', 'xlide.revertAgentChange']);
	});

	it('keeps commands that need a tree row out of the Command Palette', () => {
		// Picked from the palette with no row, these returned at once and did
		// nothing. A row-only command added later has to decide the same way.
		const manifest = loadPackage().contributes;
		const menus = manifest?.menus ?? {};
		const palette = new Map((menus.commandPalette ?? []).map((entry) => [entry.command, entry.when]));
		const elsewhere = new Set(Object.entries(menus)
			.filter(([menu]) => menu !== 'view/item/context' && menu !== 'commandPalette')
			.flatMap(([, entries]) => (entries ?? []).map((entry) => entry.command)));
		const rowOnly = [...new Set((menus['view/item/context'] ?? []).map((entry) => entry.command))]
			.filter((command) => command !== undefined && !elsewhere.has(command));
		// These answer a palette pick themselves: the open form or project, or
		// a message saying what to select.
		const answersThePalette = new Set([
			'xlide.previewForm',
			'xlide.analyzeProject',
			'xlide.runVbaTests',
			'xlide.exportReferenceMap',
			'xlide.newModuleFromTemplate',
			'xlide.openModuleDependencyGraph',
			'xlide.openProjectHealth',
			'xlide.openObjectBrowser',
		]);

		expect(rowOnly.filter((command) => !palette.has(command!) && !answersThePalette.has(command!))).toEqual([]);
		for (const command of [
			'xlide.openModule', 'xlide.findReferences', 'xlide.newModule', 'xlide.newClassModule',
			'xlide.newUserForm', 'xlide.newAccessForm', 'xlide.newAccessReport', 'xlide.openFormMarkup',
			'xlide.deleteModule', 'xlide.renameModule',
			'xlide.reviewAgentChange', 'xlide.keepAgentChange', 'xlide.revertAgentChange',
		]) {
			expect(palette.get(command), command).toBe('false');
		}
		// These fall back to the open module, so they show while one is open -
		// and only on a desktop, since the browser build does not register
		// them at all (see src/platformFeatures.ts).
		for (const command of [
			'xlide.openInOfficeApp', 'xlide.openInOfficeAppReadOnly',
			'xlide.exportModulesToFolder', 'xlide.importModulesFromFolder',
		]) {
			expect(palette.get(command), command).toBe('resourceScheme == xlide-vba && !xlide.isWeb');
		}
	});

	it('keeps every command the browser build cannot register out of its palette', () => {
		const menus = loadPackage().contributes?.menus ?? {};
		const palette = new Map((menus.commandPalette ?? []).map((entry) => [entry.command, entry.when]));

		// Registered by platformFeaturesNode and not by platformFeaturesWeb,
		// so in a browser the palette would otherwise offer a command that is
		// not there. A `when` of 'false' already hides it everywhere.
		for (const command of [
			'xlide.openInOfficeApp', 'xlide.openInOfficeAppReadOnly',
			'xlide.runMacroAtCursor', 'xlide.runVbaTests',
			'xlide.exportModulesToFolder', 'xlide.importModulesFromFolder',
			'xlide.exportCurrentModuleToFolder', 'xlide.exportSupportBundle',
			'xlide.compareModuleWithHead', 'xlide.compareModuleWithRevision',
			'xlide.compareProjectWithHead', 'xlide.restoreModuleFromHead',
			'xlide.moduleHistory', 'xlide.launchFormHost',
		]) {
			const when = palette.get(command);
			if (when === undefined) {
				continue; // not offered in the palette at all
			}
			expect(when === 'false' || when.includes('!xlide.isWeb'), `${command}: ${when}`).toBe(true);
		}
	});
});

/** The words the word pattern finds in a line, compiled as VS Code compiles it: its own flags and `g`. */
function wordsReader(): (line: string) => string[] {
	const { pattern = '', flags = '' } = loadConfig().wordPattern ?? {};
	const regex = new RegExp(pattern, `${flags}g`);
	return (line) => [...line.matchAll(regex)].map((match) => match[0]);
}

interface LineRules {
	increase: boolean;
	decrease: boolean;
	enter: boolean;
}

function lineRules(config: VbaLanguageConfiguration, line: string): LineRules {
	return {
		increase: new RegExp(config.indentationRules?.increaseIndentPattern ?? '').test(line),
		decrease: new RegExp(config.indentationRules?.decreaseIndentPattern ?? '').test(line),
		enter: enterRuleMatches(config, line),
	};
}

/**
 * Reindent Lines as VS Code computes it (getReindentEditOperations in
 * src/vs/editor/contrib/indentation/common/indentation.ts), for rules with no
 * indentNextLine or unIndentedLine pattern: a line matching the decrease
 * pattern moves out one level, and the line after one matching the increase
 * pattern moves in one. Starts from column 1, four spaces a level. Unlike
 * VS Code it leaves blank lines empty and does not skip a line that starts
 * inside a string; the modules here have neither.
 */
function reindent(config: VbaLanguageConfiguration, source: string): string {
	const increase = new RegExp(config.indentationRules?.increaseIndentPattern ?? '');
	const decrease = new RegExp(config.indentationRules?.decreaseIndentPattern ?? '');
	const lines = source.split('\r\n').map((line) => line.trimStart());
	let level = increase.test(lines[0]) ? 1 : 0;
	const out = [lines[0]];
	for (const line of lines.slice(1)) {
		if (decrease.test(line)) {
			level = Math.max(0, level - 1);
		}
		out.push(line === '' ? '' : '    '.repeat(level) + line);
		if (increase.test(line)) {
			level++;
		}
	}
	return out.join('\r\n');
}

/** Format Document's layout of the same module. */
function formatted(source: string): string | undefined {
	const unindented = source.split('\r\n').map((line) => line.trimStart()).join('\r\n');
	return formatVbaModule(unindented, { tabSize: 4, insertSpaces: true }).text;
}
