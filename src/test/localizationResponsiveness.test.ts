import * as assert from 'node:assert/strict';
import * as vscode from 'vscode';
import { activate, closeAllEditors, open, until, writeModule } from './support';

function quantile(sorted: readonly number[], q: number): number {
    if (sorted.length === 0) {
        return 0;
    }
    const idx = Math.min(sorted.length - 1, Math.floor(sorted.length * q));
    return sorted[idx];
}

suite('Localization live switch and editor responsiveness', () => {
    let document: vscode.TextDocument;
    let previousLanguage: unknown;

    suiteSetup(async () => {
        await activate();
        const config = vscode.workspace.getConfiguration('xlide');
        previousLanguage = config.inspect('language')?.globalValue;
        const padding = Array.from({ length: 600 }, (_, index) =>
            `Sub LocalePad${index}()\r\nEnd Sub\r\n`).join('');
        document = await open(await writeModule('LocalizationPerfProbe', padding + [
            "' Calculates total order cost.",
            'Public Function ComputeOrderCost(ByVal unitPrice As Double) As Double',
            '    ComputeOrderCost = unitPrice * 1.1',
            'End Function',
            'Public Sub LocaleTypingProbe()',
            '    Dim blankText As String',
            '    blankText = ""',
            '    Debug.Print ComputeOrderCost(25)',
            '    ThisWorkbook.Sheets(1).Name = "Probe"',
            'End Sub',
            '',
        ].join('\r\n')));
    });

    suiteTeardown(async () => {
        const config = vscode.workspace.getConfiguration('xlide');
        await config.update('language', previousLanguage, vscode.ConfigurationTarget.Global);
        if (document?.isDirty) {
            await document.save();
        }
        await closeAllEditors();
    });

    test('switches live diagnostics across en, ja, and ar while keeping ThisWorkbook.Sheets(1). completion and hover responsive', async () => {
        const config = vscode.workspace.getConfiguration('xlide');
        const source = document.getText();
        const dotOffset = source.lastIndexOf('ThisWorkbook.Sheets(1).') + 'ThisWorkbook.Sheets(1).'.length;
        const hoverOffset = source.indexOf('ComputeOrderCost(25)') + 4;
        const dotPos = document.positionAt(dotOffset);
        const hoverPos = document.positionAt(hoverOffset);

        const metrics: Record<string, unknown> = {};

        for (const lang of ['en', 'ja', 'ar'] as const) {
            const tSwitch = performance.now();
            await config.update('language', lang, vscode.ConfigurationTarget.Global);

            await until(async () => {
                const diags = vscode.languages.getDiagnostics(document.uri);
                const emptyStr = diags.find((d) => String(d.code) === 'empty-string-literal');
                if (!emptyStr) {
                    return undefined;
                }
                if (lang === 'en') {
                    return /use vbNullString instead/i.test(emptyStr.message) ? true : undefined;
                }
                // Non-English diagnostics preserve vbNullString while translating surrounding prose
                return emptyStr.message.includes('vbNullString') && !/use vbNullString instead/i.test(emptyStr.message)
                    ? true
                    : undefined;
            }, `diagnostics should switch to ${lang}`);
            const diagnosticSwitchMs = performance.now() - tSwitch;

            const tColdComp = performance.now();
            const coldList = await vscode.commands.executeCommand<vscode.CompletionList>(
                'vscode.executeCompletionItemProvider',
                document.uri,
                dotPos,
                '.',
            );
            const coldCompletionMs = performance.now() - tColdComp;
            assert.ok(
                coldList?.items.some((item) => (typeof item.label === 'string' ? item.label : item.label.label) === 'Name'),
                `expected Sheets(1).Name completion in ${lang}`,
            );

            const tColdHover = performance.now();
            const coldHovers = await vscode.commands.executeCommand<vscode.Hover[]>(
                'vscode.executeHoverProvider',
                document.uri,
                hoverPos,
            );
            const coldHoverMs = performance.now() - tColdHover;
            const hoverText = (coldHovers ?? [])
                .flatMap((h) => h.contents.map((c) => (typeof c === 'string' ? c : c.value)))
                .join('\n');
            assert.match(hoverText, /ComputeOrderCost/);

            const compSamples: number[] = [];
            const hoverSamples: number[] = [];
            for (let i = 0; i < 16; i++) {
                const c0 = performance.now();
                const list = await vscode.commands.executeCommand<vscode.CompletionList>(
                    'vscode.executeCompletionItemProvider',
                    document.uri,
                    dotPos,
                    '.',
                );
                compSamples.push(performance.now() - c0);
                assert.ok((list?.items.length ?? 0) > 20);

                const h0 = performance.now();
                const hovers = await vscode.commands.executeCommand<vscode.Hover[]>(
                    'vscode.executeHoverProvider',
                    document.uri,
                    hoverPos,
                );
                hoverSamples.push(performance.now() - h0);
                assert.ok((hovers?.length ?? 0) > 0);
            }
            compSamples.sort((a, b) => a - b);
            hoverSamples.sort((a, b) => a - b);

            metrics[lang] = {
                diagnosticSwitchMs: Number(diagnosticSwitchMs.toFixed(2)),
                coldCompletionMs: Number(coldCompletionMs.toFixed(2)),
                warmCompletionMedianMs: Number(quantile(compSamples, 0.5).toFixed(2)),
                warmCompletionP95Ms: Number(quantile(compSamples, 0.95).toFixed(2)),
                warmCompletionMaxMs: Number(compSamples[compSamples.length - 1].toFixed(2)),
                coldHoverMs: Number(coldHoverMs.toFixed(2)),
                warmHoverMedianMs: Number(quantile(hoverSamples, 0.5).toFixed(2)),
                warmHoverP95Ms: Number(quantile(hoverSamples, 0.95).toFixed(2)),
                warmHoverMaxMs: Number(hoverSamples[hoverSamples.length - 1].toFixed(2)),
            };
        }

        console.log('Extension host localization provider latency (ms):', JSON.stringify(metrics));
        await config.update('language', 'en', vscode.ConfigurationTarget.Global);
        await until(async () => {
            const diags = vscode.languages.getDiagnostics(document.uri);
            const emptyStr = diags.find((d) => String(d.code) === 'empty-string-literal');
            return emptyStr && /use vbNullString instead/i.test(emptyStr.message) ? true : undefined;
        }, 'diagnostics should restore to en');
    });
});
