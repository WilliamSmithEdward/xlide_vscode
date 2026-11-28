// Issue #1712: a host can tell the analysis worker its compiler constants.
//
// The defaults are 64-bit Office's. A host running inside 32-bit Office knows
// Win64 is 0 and had no way to say so: the seed carried only the project's
// constants, and a project's `Win64 = 0` turns `#If Win64` off and nothing
// else (#1528). Its `#Else` arm then went live while declare-missing-ptrsafe
// still read the host as 64-bit, so a Declare without PtrSafe was reported in
// both places, though 32-bit Office compiles them.

import { describe, expect, it } from 'vitest';
import { AnalysisWorkerState } from '../../src/analysisWorkerLogic';
import type { ConditionalValue } from '../../src/analyzer/conditional/conditionalCompilation';

const SRC = [
	'Option Explicit',
	'',
	'#If Win64 Then',
	'Private Declare PtrSafe Function Tick64 Lib "kernel32" Alias "GetTickCount64" () As LongLong',
	'#Else',
	'Private Declare Function Tick32 Lib "kernel32" Alias "GetTickCount" () As Long',
	'#End If',
	'',
	'Private Declare Function Beep Lib "kernel32" (ByVal f As Long, ByVal d As Long) As Long',
].join('\r\n') + '\r\n';

interface Sent {
	conditionalConstants?: string;
	compilerConstants?: Record<string, ConditionalValue>;
}

/** The Declares declare-missing-ptrsafe reports, by the name each one declares. */
function lines(diagnostics: readonly { code?: string; span: { start: number } }[]): string[] {
	return diagnostics
		.filter((d) => d.code === 'declare-missing-ptrsafe')
		.map((d) => {
			const line = SRC.slice(SRC.lastIndexOf('\n', d.span.start) + 1, SRC.indexOf('\r\n', d.span.start));
			return /Function (\w+)/.exec(line)?.[1] ?? `@${d.span.start}`;
		})
		.sort();
}

/** What declare-missing-ptrsafe reports when the module is seeded as a project. */
function seeded(sent: Sent): string[] {
	const state = new AnalysisWorkerState();
	state.handle({ kind: 'seed', projectKey: 'p', generation: 1, modules: [{ moduleName: 'M', source: SRC, type: 'standard' }], ...sent });
	const result = state.handle({ kind: 'analyze', requestId: 1, docKey: 'd', projectKey: 'p', generation: 1, source: SRC, moduleName: 'M', moduleType: 'standard' });
	if (result?.kind !== 'result') { throw new Error('the worker returned no result'); }
	return lines(result.diagnostics);
}

/** The same with no project seeded, the constants on the analyze request. */
function standalone(compilerConstants?: Record<string, ConditionalValue>): string[] {
	const result = new AnalysisWorkerState().handle({
		kind: 'analyze', requestId: 1, docKey: 'd', source: SRC, moduleName: 'M', moduleType: 'standard',
		...(compilerConstants ? { compilerConstants } : {}),
	});
	if (result?.kind !== 'result') { throw new Error('the worker returned no result'); }
	return lines(result.diagnostics);
}

const TICK32 = 'Tick32';
const BEEP = 'Beep';

describe('compiler constants sent to the analysis worker (issue #1712)', () => {
	it('reads the host as 64-bit when none are sent', () => {
		expect(seeded({})).toEqual([BEEP]);
		expect(standalone()).toEqual([BEEP]);
	});

	it('leaves a project constant to the #If alone', () => {
		expect(seeded({ conditionalConstants: 'Win64 = 0' })).toEqual([BEEP, TICK32]);
	});

	it('reports nothing in 32-bit Office, sent with the seed', () => {
		expect(seeded({ compilerConstants: { Win64: 0 } })).toEqual([]);
	});

	it('reports nothing in 32-bit Office, sent with an analyze that has no project', () => {
		expect(standalone({ Win64: 0 })).toEqual([]);
	});

	it('keeps the seed and the project constants apart', () => {
		expect(seeded({ compilerConstants: { Win64: 0 }, conditionalConstants: 'Other = 1' })).toEqual([]);
		// The host says 64-bit and the project turns `#If Win64` off: the
		// project wins the #If, the host still decides PtrSafe.
		expect(seeded({ compilerConstants: { Win64: 1 }, conditionalConstants: 'Win64 = 0' })).toEqual([BEEP, TICK32]);
	});

	it('re-analyzes when a re-seed changes only the compiler constants', () => {
		const state = new AnalysisWorkerState();
		const run = (generation: number, compilerConstants?: Record<string, ConditionalValue>) => {
			state.handle({ kind: 'seed', projectKey: 'p', generation, modules: [{ moduleName: 'M', source: SRC, type: 'standard' }], ...(compilerConstants ? { compilerConstants } : {}) });
			const result = state.handle({ kind: 'analyze', requestId: generation, docKey: 'd', projectKey: 'p', generation, source: SRC, moduleName: 'M', moduleType: 'standard' });
			if (result?.kind !== 'result') { throw new Error('the worker returned no result'); }
			return lines(result.diagnostics);
		};
		expect(run(1)).toEqual([BEEP]);
		expect(run(2, { Win64: 0 })).toEqual([]);
		expect(run(3)).toEqual([BEEP]);
	});

	it('re-analyzes when only the constants on a standalone analyze change', () => {
		const state = new AnalysisWorkerState();
		const run = (requestId: number, compilerConstants?: Record<string, ConditionalValue>) => {
			const result = state.handle({ kind: 'analyze', requestId, docKey: 'd', source: SRC, moduleName: 'M', moduleType: 'standard', ...(compilerConstants ? { compilerConstants } : {}) });
			if (result?.kind !== 'result') { throw new Error('the worker returned no result'); }
			return lines(result.diagnostics);
		};
		expect(run(1)).toEqual([BEEP]);
		expect(run(2, { Win64: 0 })).toEqual([]);
		expect(run(3)).toEqual([BEEP]);
	});
});
