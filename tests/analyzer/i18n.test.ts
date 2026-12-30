import * as fs from 'node:fs';
import * as path from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import {
	DIAGNOSTIC_RULES,
	STRUCTURAL_DIAGNOSTIC_RULES,
	analyzeModule,
	diagnosticMetadataForCode,
	encapsulateField,
	extractPlaceholders,
	formatDiagnosticRuleLabel,
	getAnalyzerMessages,
	getCanonicalAnalyzerMessages,
	resetAnalyzerMessages,
	resolveDiagnosticCodeActions,
	resolveHover,
	setAnalyzerMessages,
	t,
	validateLocaleCatalog,
} from '../../src/analyzer';
import { resolveCommentAnnotationCompletions } from '../../src/analyzer/annotations/commentAnnotations';
import { analyzeMFormula } from '../../src/powerQuery/mLanguage';
import { M_STDLIB_ENTRIES } from '../../src/powerQuery/mStdLib';

const SRC_ROOT = path.resolve(__dirname, '../../src');

function collectTsFiles(dir: string): string[] {
	const out: string[] = [];
	for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
		const full = path.join(dir, entry.name);
		if (entry.isDirectory()) {
			out.push(...collectTsFiles(full));
		} else if (entry.isFile() && entry.name.endsWith('.ts')) {
			out.push(full);
		}
	}
	return out;
}

afterEach(() => {
	resetAnalyzerMessages();
});

describe('analyzer host-agnostic i18n seam (#1875)', () => {
	it('interpolates named placeholders, supports reordered clauses, and falls back per-key to en', () => {
		expect(
			t('pq.diag.argumentCountMismatch', { name: 'Text.Length', expected: 1, actual: 2 }),
		).toBe("'Text.Length' expects 1 argument(s), but got 2.");

		// Missing params keep the literal placeholder token rather than producing "undefined".
		expect(t('pq.diag.unusedStep', {})).toBe("Step '{name}' is never referenced by a later step or the 'in' result.");

		// Inject a partial Japanese catalog with reordered named placeholders.
		setAnalyzerMessages({
			'pq.diag.argumentCountMismatch': "{actual} 個の引数が渡されましたが、'{name}' には {expected} 個必要です。",
			'pq.diag.unusedStep': '', // empty override falls back to canonical en
		});

		expect(
			t('pq.diag.argumentCountMismatch', { name: 'Text.Length', expected: 1, actual: 2 }),
		).toBe("2 個の引数が渡されましたが、'Text.Length' には 1 個必要です。");
		// Empty override and unprovided keys both fall back to canonical English.
		expect(t('pq.diag.unusedStep', { name: 'Temp' })).toBe(
			"Step 'Temp' is never referenced by a later step or the 'in' result.",
		);
		expect(t('pq.diag.divisionByZero')).toBe(
			'Division by literal zero produces Infinity or NaN in Power Query M.',
		);

		const merged = getAnalyzerMessages();
		expect(merged['pq.diag.argumentCountMismatch']).toContain('個の引数が渡されましたが');
		expect(merged['pq.diag.unusedStep']).toBe(getCanonicalAnalyzerMessages()['pq.diag.unusedStep']);

		resetAnalyzerMessages();
		expect(
			t('pq.diag.argumentCountMismatch', { name: 'Text.Length', expected: 1, actual: 2 }),
		).toBe("'Text.Length' expects 1 argument(s), but got 2.");
	});

	it('localizes diagnostic rule titles dynamically without mutating stable rule codes', () => {
		const canonical = getCanonicalAnalyzerMessages();
		const allRules = [
			...Object.values(DIAGNOSTIC_RULES),
			...Object.values(STRUCTURAL_DIAGNOSTIC_RULES),
		];
		expect(allRules.length).toBeGreaterThan(200);
		for (const rule of allRules) {
			expect(canonical[`rule.${rule.code}.title`]).toBe(rule.title);
		}

		const originalTitle = DIAGNOSTIC_RULES.optionExplicitMissing.title;
		setAnalyzerMessages({
			'rule.option-explicit-missing.title': 'Option Explicit がありません',
		});

		expect(DIAGNOSTIC_RULES.optionExplicitMissing.code).toBe('option-explicit-missing');
		expect(DIAGNOSTIC_RULES.optionExplicitMissing.title).toBe('Option Explicit がありません');
		expect(diagnosticMetadataForCode('option-explicit-missing')?.title).toBe('Option Explicit がありません');
		// Spread / JSON serialization still sees enumerable localized `title`.
		expect({ ...DIAGNOSTIC_RULES.optionExplicitMissing }.title).toBe('Option Explicit がありません');

		resetAnalyzerMessages();
		expect(DIAGNOSTIC_RULES.optionExplicitMissing.title).toBe(originalTitle);
	});

	it('localizes Power Query diagnostics at runtime while preserving stable diagnostic codes', () => {
		setAnalyzerMessages({
			'pq.diag.unusedStep': "ステップ '{name}' は後続のステップまたは 'in' 句で参照されていません。",
			'pq.diag.argumentCountMismatch': "{actual} 個の引数が指定されましたが、'{name}' には {expected} 個必要です。",
		});

		const diags = analyzeMFormula([
			'let',
			'    Source = Text.Length("abc", "extra"),',
			'    Unused = 123',
			'in',
			'    Source',
		].join('\n'));

		const argDiag = diags.find((d) => d.code === 'pq-argument-count');
		const unusedDiag = diags.find((d) => d.code === 'pq-unused-step');
		expect(argDiag?.message).toBe("2 個の引数が指定されましたが、'Text.Length' には 1 個必要です。");
		expect(unusedDiag?.message).toBe("ステップ 'Unused' は後続のステップまたは 'in' 句で参照されていません。");
	});

	it('localizes VBA quick-fix titles and structural hover labels at runtime', () => {
		setAnalyzerMessages({
			'rule.option-explicit-missing.title': 'Option Explicit がありません',
			'vba.fix.addOptionExplicit': 'Option Explicit を追加',
			'vba.fix.suppressInFile': "このファイルで '{code}' を抑制",
			'vba.hover.declaredInModule': '宣言モジュール: {moduleName}',
			'vba.hover.visibility': '公開範囲: {visibility}',
			'vba.hover.localIn': '{container} 内のローカル変数',
		});

		const actions = resolveDiagnosticCodeActions('Sub Demo()\r\nEnd Sub\r\n', {
			code: 'option-explicit-missing',
			span: { start: 0, end: 3 },
			includeSuppressionAction: true,
		});
		expect(actions.some((a) => a.title === 'Option Explicit を追加')).toBe(true);
		expect(actions.some((a) => a.title === "このファイルで 'Option Explicit がありません (option-explicit-missing)' を抑制")).toBe(true);
		expect(formatDiagnosticRuleLabel('option-explicit-missing')).toBe('Option Explicit がありません (option-explicit-missing)');
		expect(formatDiagnosticRuleLabel('unknown-custom-rule')).toBe('unknown-custom-rule');

		const src = 'Public Sub Demo()\r\n    Dim total As Long\r\n    total = 1\r\nEnd Sub\r\n';
		const procHover = resolveHover(src, src.indexOf('Demo') + 1, { moduleName: 'Module1' });
		expect(procHover?.details).toEqual([
			'宣言モジュール: Module1',
			'公開範囲: Public',
		]);
		const localHover = resolveHover(src, src.lastIndexOf('total') + 1, { moduleName: 'Module1' });
		expect(localHover?.details).toEqual(['Demo 内のローカル変数']);
	});

	it('localizes VBA refactor titles and refusal reasons at runtime', () => {
		setAnalyzerMessages({
			'vba.refactor.encapsulate.title': "'{name}' をプロパティでカプセル化",
			'vba.refactor.encapsulate.isConst': "'{name}' は Const のため設定できません。",
		});

		const okRes = encapsulateField({ source: 'Public Total As Long\r\n', offset: 8 });
		expect(okRes.ok).toBe(true);
		if (okRes.ok) {
			expect(okRes.title).toBe("'Total' をプロパティでカプセル化");
		}

		const failRes = encapsulateField({ source: 'Public Const Limit As Long = 5\r\n', offset: 14 });
		expect(failRes.ok).toBe(false);
		if (!failRes.ok) {
			expect(failRes.reason).toBe("'Limit' は Const のため設定できません。");
		}
	});

	it('localizes core VBA diagnostic messages at runtime while preserving stable rule codes', () => {
		setAnalyzerMessages({
			'vba.diag.optionExplicitMissing': 'Option Explicit が指定されていません。',
			'vba.diag.unusedLocalVariable': "ローカル変数 '{name}' は宣言されていますが使用されていません。",
			'vba.diag.emptyStringLiteral': '空文字列リテラル "" の代わりに vbNullString を使用してください。',
		});

		const diags = analyzeModule([
			'Public Sub Demo()',
			'    Dim unusedCount As Long',
			'    Dim s As String',
			'    s = ""',
			'    Debug.Print s',
			'End Sub',
		].join('\r\n'));

		expect(diags.find((d) => d.code === 'option-explicit-missing')?.message)
			.toBe('Option Explicit が指定されていません。');
		expect(diags.find((d) => d.code === 'unused-variable')?.message)
			.toBe("ローカル変数 'unusedCount' は宣言されていますが使用されていません。");
		expect(diags.find((d) => d.code === 'empty-string-literal')?.message)
			.toBe('空文字列リテラル "" の代わりに vbNullString を使用してください。');
	});

	it('validates external locale catalogs for unknown keys, empty templates, and placeholder mismatches', () => {
		expect(validateLocaleCatalog({
			'pq.diag.argumentCountMismatch': "{actual} 個の引数 ('{name}' は {expected} 個必要)",
			'rule.option-explicit-missing.title': 'Option Explicit がありません',
		})).toEqual([]);

		const issues = validateLocaleCatalog({
			'nonexistent.key': 'hello',
			'pq.diag.divisionByZero': '   ',
			'pq.diag.argumentCountMismatch': "'{name}' expects {expected}, got {wrongParam}.",
		});
		expect(issues).toEqual([
			{ kind: 'unknown-key', key: 'nonexistent.key' },
			{ kind: 'empty-template', key: 'pq.diag.divisionByZero' },
			{
				kind: 'placeholder-mismatch',
				key: 'pq.diag.argumentCountMismatch',
				missingPlaceholders: ['actual'],
				extraPlaceholders: ['wrongParam'],
			},
		]);
		expect([...extractPlaceholders('{a} and {b} and {a}')].sort()).toEqual(['a', 'b']);
	});

	it('guardrail: every t(...) key in source exists in canonical en, no non-rule key is orphaned, and no positional placeholders exist', () => {
		const canonical = getCanonicalAnalyzerMessages();
		const files = [
			...collectTsFiles(path.join(SRC_ROOT, 'analyzer')),
			...collectTsFiles(path.join(SRC_ROOT, 'powerQuery')),
		];
		const callRe = /\bt\(\s*(['"])([^'"]+)\1/g;
		const referenced = new Set<string>();
		const missingInCatalog: Array<{ file: string; key: string }> = [];

		for (const file of files) {
			const content = fs.readFileSync(file, 'utf8');
			callRe.lastIndex = 0;
			let match: RegExpExecArray | null;
			while ((match = callRe.exec(content)) !== null) {
				const key = match[2];
				referenced.add(key);
				if (!(key in canonical)) {
					missingInCatalog.push({ file: path.relative(SRC_ROOT, file), key });
				}
			}
		}

		expect(missingInCatalog).toEqual([]);

		const orphanedNonRuleKeys = Object.keys(canonical).filter(
			(key) => !key.startsWith('rule.') && !referenced.has(key),
		);
		expect(orphanedNonRuleKeys).toEqual([]);

		const positionalTemplates = Object.entries(canonical)
			.filter(([, value]) => /\{\d+\}/.test(value))
			.map(([key]) => key);
		expect(positionalTemplates).toEqual([]);
	});

	it('validates every shipped locales/*.json pack against the canonical catalog', () => {
		const localesDir = path.resolve(__dirname, '../../locales');
		const localeFiles = fs.readdirSync(localesDir)
			.filter((name) => name.endsWith('.json') && !name.startsWith('ui.'))
			.sort();
		expect(localeFiles).toContain('ja.json');

		const canonical = getCanonicalAnalyzerMessages();
		const canonicalKeys = Object.keys(canonical);
		const strayControlRe = /[\x00-\x08\x0B\x0C\x0E-\x1F\uFFFD]/;

		for (const file of localeFiles) {
			const raw = fs.readFileSync(path.join(localesDir, file), 'utf8');
			expect(strayControlRe.test(raw), `${file} contains stray control or replacement characters`).toBe(false);
			const catalog = JSON.parse(raw) as Record<string, string>;
			expect(validateLocaleCatalog(catalog), `${file} validation issues`).toEqual([]);
			const missing = canonicalKeys.filter((k) => !(k in catalog));
			expect(missing, `${file} missing canonical keys`).toEqual([]);
			if (file === 'ja.json') {
				setAnalyzerMessages(catalog);
				const diags = analyzeModule('Sub Demo()\r\n    Dim s As String\r\n    s = ""\r\nEnd Sub\r\n');
				const emptyStr = diags.find((d) => d.code === 'empty-string-literal');
				expect(emptyStr?.message).toBe(catalog['vba.diag.emptyStringLiteral']);
				const unusedSrc = 'Option Explicit\r\nSub Demo()\r\n    Dim x As Long\r\nEnd Sub\r\n';
				const unusedDiag = analyzeModule(unusedSrc).find((d) => d.code === 'unused-variable');
				expect(unusedDiag).toBeDefined();
				const suppressActions = resolveDiagnosticCodeActions(unusedSrc, {
					code: 'unused-variable',
					span: unusedDiag!.span,
					includeSuppressionAction: true,
				});
				expect(suppressActions.some((a) => a.title === `次の行で '${catalog['rule.unused-variable.title']} (unused-variable)' を無効化`)).toBe(true);

				// unused-parameter localizes both its diagnostic message and suppression Quick Fix title.
				const unusedParamSrc = 'Option Explicit\r\nPublic Function Test(p1 As Long, p2 As Long) As Long\r\n    Test = p1\r\nEnd Function\r\n';
				const unusedParamDiag = analyzeModule(unusedParamSrc).find((d) => d.code === 'unused-parameter');
				expect(unusedParamDiag?.message).toBe(catalog['vba.diag.unusedParameter'].replace('{name}', 'p2'));
				const unusedParamActions = resolveDiagnosticCodeActions(unusedParamSrc, {
					code: 'unused-parameter',
					span: unusedParamDiag!.span,
					includeSuppressionAction: true,
				});
				expect(unusedParamActions.some((a) => a.title === `次の行で '${catalog['rule.unused-parameter.title']} (unused-parameter)' を無効化`)).toBe(true);

				// Hover member kind and access labels localize cleanly in Japanese.
				const hoverSrc = 'Public Sub Demo()\r\n    Dim n As Long\r\n    n = Len("abc")\r\n    Dim r As Range\r\n    Debug.Print r.Value\r\nEnd Sub\r\n';
				const lenHover = resolveHover(hoverSrc, hoverSrc.indexOf('Len') + 1, { moduleName: 'Module1' });
				expect(lenHover?.details).toContain(`VBA ランタイム ${catalog['vba.hover.kind.function']}`);
				const valHover = resolveHover(hoverSrc, hoverSrc.indexOf('Value') + 1, { moduleName: 'Module1' });
				expect(valHover?.details.some((d) => d.includes(catalog['vba.hover.kind.property']) && d.includes(catalog['vba.hover.access.readWrite']))).toBe(true);

				// @Ignore completion maps to localized rule title alongside stable rule code.
				const ignoreItems = resolveCommentAnnotationCompletions("'@Ignore ", 9);
				const unusedItem = ignoreItems.find((item) => item.label === 'VariableNotUsed');
				expect(unusedItem?.documentation).toContain(`${catalog['rule.unused-variable.title']} (unused-variable)`);

				// Singular and plural collection diagnostics emit clean Japanese without English suffix hacks.
				const colSingleSrc = 'Option Explicit\r\nSub Demo()\r\n    Dim c As New Collection\r\n    c.Add 1\r\n    Debug.Print c(2)\r\nEnd Sub\r\n';
				const colSingleMsg = analyzeModule(colSingleSrc).find((d) => d.code === 'collection-index-out-of-range')?.message ?? '';
				expect(colSingleMsg).toContain('1 個');
				expect(colSingleMsg).not.toContain('element');
				const colPluralSrc = 'Option Explicit\r\nSub Demo()\r\n    Dim c As New Collection\r\n    c.Add 1\r\n    c.Add 2\r\n    Debug.Print c(5)\r\nEnd Sub\r\n';
				const colPluralMsg = analyzeModule(colPluralSrc).find((d) => d.code === 'collection-index-out-of-range')?.message ?? '';
				expect(colPluralMsg).toContain('2 個');
				expect(colPluralMsg).not.toContain('element');

				// Power Query stdlib lazy documentation getters localize dynamically at runtime.
				const rawPqEntry = M_STDLIB_ENTRIES.find(
					(e) => e.kind === 'function' && Boolean(Object.getOwnPropertyDescriptor(e, 'documentation')?.get),
				);
				expect(rawPqEntry).toBeDefined();
				if (rawPqEntry) {
					const jaDoc = rawPqEntry.documentation;
					expect(jaDoc).toContain('Power Query');
					expect(jaDoc).not.toMatch(/function\.$/);
				}
			}
		}
	});
});
