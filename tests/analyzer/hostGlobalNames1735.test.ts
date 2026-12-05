// Issue #1735: every member of a host's app object is a name on its own.
// Excel, Word and PowerPoint mark a Global coclass the app object and Access
// marks Application, read from each installed type library; each name was
// compiled bare under Option Explicit through the VBE oracle (the
// issue1735_* fixtures), hidden members included.

import * as fs from 'node:fs';
import * as path from 'node:path';
import { describe, expect, it } from 'vitest';
import { resolveIdentifierCompletions } from '../../src/analyzer/completion/identifierCompletion';
import { resolveMemberCompletions } from '../../src/analyzer/completion/memberAccess';
import { getAccessObjectModel } from '../../src/analyzer/host/accessObjectModel';
import { getExcelObjectModel, type HostObjectModel } from '../../src/analyzer/host/excelObjectModel';
import { getHostGlobalMembers } from '../../src/analyzer/host/hostModel';
import { getPowerPointObjectModel } from '../../src/analyzer/host/powerpointObjectModel';
import { getWordObjectModel } from '../../src/analyzer/host/wordObjectModel';
import { resolveHover } from '../../src/analyzer/hover/resolveHover';
import { collectHostGlobalTokens } from '../../src/analyzer/semantic/typeSemanticTokens';
import { resolveSignatureHelp } from '../../src/analyzer/signature/signatureHelp';
import { analyzeVbaModuleSource } from '../../src/vbaModuleAnalysis';
import {
	buildVbaProjectIndex,
	effectiveModuleKind,
	projectAnalysisOptionsForModule,
	projectProcedureSignatures,
} from '../../src/vbaProjectAnalysis';
import { oracleModuleInput, oracleProjectReferences, type OracleFixtureModule } from '../helpers/oracleModuleInput';

const MODELS: Readonly<Record<string, () => HostObjectModel>> = {
	excel: getExcelObjectModel,
	word: getWordObjectModel,
	powerpoint: getPowerPointObjectModel,
	access: getAccessObjectModel,
};

/** How many names each library's app object carries, hidden ones included. */
const MEASURED_COUNT: Readonly<Record<string, number>> = { excel: 47, word: 76, powerpoint: 15, access: 156 };

const HEAD = 'Option Explicit\nPublic Sub Main()\n    Dim v As Variant\n    ';

function offered(typed: string, host: string): string[] {
	const source = HEAD + typed;
	return resolveIdentifierCompletions(source, source.length, { model: MODELS[host]() }).map((one) => one.name);
}

function errorCodes(source: string, host: string): string[] {
	const modules = [oracleModuleInput({ name: 'XlideOracleModule', type: 'standard', source })];
	const project = buildVbaProjectIndex(modules, undefined, { conditionalCompilation: { projectConstants: {} } });
	const procedures = projectProcedureSignatures(project);
	return modules.flatMap((mod) => analyzeVbaModuleSource({
		source: mod.source,
		moduleName: mod.moduleName,
		moduleKind: effectiveModuleKind(mod),
		host,
		...oracleProjectReferences({ host }),
		...projectAnalysisOptionsForModule(project, mod.moduleName, procedures),
	}).diagnostics.filter((diagnostic) => diagnostic.severity === 'error').map((diagnostic) => diagnostic.code ?? ''));
}

describe('a bare app-object name in completion', () => {
	it.each(['DLookup', 'DCount', 'DSum', 'Nz', 'CurrentDb', 'CodeDb', 'SysCmd', 'Eval', 'TempVars', 'CurrentProject', 'BuildCriteria', 'CurrentUser'])(
		'offers %s in an Access module, to start a statement and in an expression', (name) => {
			const prefix = name.slice(0, 3);
			expect(offered(prefix, 'access')).toContain(name);
			expect(offered(`v = ${prefix}`, 'access')).toContain(name);
		});

	it.each(Object.keys(MODELS))('offers every %s name its library shows, and none it hides', (host) => {
		const members = getHostGlobalMembers(MODELS[host]());
		expect(members).toHaveLength(MEASURED_COUNT[host]);
		for (const member of members) {
			const got = offered(`v = ${member.name.slice(0, 3)}`, host);
			if (member.hidden) {
				expect(got, member.name).not.toContain(member.name);
			} else {
				expect(got, member.name).toContain(member.name);
			}
		}
	});
});

describe('a bare app-object name elsewhere in the editor', () => {
	it.each(Object.keys(MODELS))('is described on hover and coloured in %s, hidden or not', (host) => {
		const model = MODELS[host]();
		for (const member of getHostGlobalMembers(model)) {
			const source = `${HEAD}v = ${member.name}\nEnd Sub\n`;
			const at = HEAD.length + 5;
			expect(resolveHover(source, at, { model }), member.name).toBeDefined();
			expect(collectHostGlobalTokens(source, model).map((token) => token.name.toLowerCase()), member.name).toContain(member.name.toLowerCase());
		}
	});

	it.each(Object.keys(MODELS))('gets a call tip for each %s method that takes arguments', (host) => {
		const model = MODELS[host]();
		for (const member of getHostGlobalMembers(model)) {
			if (member.kind !== 'method' || !member.signature || /\(\s*\)/.test(member.signature)) {
				continue;
			}
			const source = `${HEAD}v = ${member.name}(`;
			expect(resolveSignatureHelp(source, source.length, { model }), member.name).toBeDefined();
		}
	});

	it('offers the members of what an Access name returns', () => {
		const model = getAccessObjectModel();
		const after = (typed: string) => resolveMemberCompletions(HEAD + typed, (HEAD + typed).length, { model }).map((one) => one.name);
		expect(after('v = CurrentProject.')).toEqual(expect.arrayContaining(['Path', 'Name', 'AllForms']));
		expect(after('v = CodeProject.')).toContain('Path');
		expect(after('v = Screen.')).toContain('ActiveForm');
		expect(after('v = TempVars.')).toContain('Count');
	});
});

interface OracleCase {
	id: string;
	expected: 'accepted' | 'rejected';
	host?: string;
	modules: OracleFixtureModule[];
}

const calls = (JSON.parse(
	fs.readFileSync(path.join(process.cwd(), 'syntax_corpus', 'oracle', 'vbe_oracle_cases.json'), 'utf8'),
) as { cases: OracleCase[] }).cases.filter((kase) => /^issue1735_[a-z]+_call_/.test(kase.id));

/**
 * Refused by the VBE and not reported: a property's index, a Sub read as a
 * value, a method's result discarded, and Print's list, none of which the
 * argument count reaches.
 */
const KNOWN_QUIET: ReadonlySet<string> = new Set([
	'Debug.Print Nz', 'Debug.Print DLookup("a", "b"); Nz', 'v = Range', 'Range', 'Range "A1"', 'Range "A1", "B1", "C1"', 'Cells 1, 2, 3',
]);

describe('a bare app-object method without parentheses', () => {
	it('has measured fixtures in Excel, Word and Access', () => {
		expect(new Set(calls.map((kase) => kase.host ?? 'excel'))).toEqual(new Set(['excel', 'word', 'access']));
	});

	it.each(calls.map((kase) => [kase.id, kase] as const))('%s', (_id, kase) => {
		const source = kase.modules[0].source;
		const line = source.split('\r\n')[3].trim();
		const got = errorCodes(source, kase.host ?? 'excel');
		if (kase.expected === 'accepted' || KNOWN_QUIET.has(line)) {
			expect(got, line).toEqual([]);
		} else {
			expect(got, line).toEqual(['argument-count']);
		}
	});

	it('leaves a name the module or the project declares to its declaration', () => {
		const sub = (...lines: string[]) => ['Option Explicit', ...lines, ''].join('\r\n');
		expect(errorCodes(sub('Private Sub Echo()', 'End Sub', 'Sub Main()', '    Echo', 'End Sub'), 'access')).toEqual([]);
		expect(errorCodes(sub('Sub Main()', '    Dim Nz As Long', '    Nz = 1', '    Debug.Print Nz + 1', 'End Sub'), 'access')).toEqual([]);
		expect(errorCodes(sub('Sub Main()', '    Dim v As Variant', '    v = Application.Nz(1)', 'Echo:', '    Application.Echo True', 'End Sub'), 'access')).toEqual([]);
	});
});
