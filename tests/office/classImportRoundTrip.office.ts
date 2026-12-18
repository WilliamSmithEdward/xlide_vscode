// Live 4-host Office COM validation for issue #1859:
// - Binary class module streams never leak `VERSION 1.0 CLASS / BEGIN / END`
//   into the VBE code window (verified via VBComponents.CodeModule.Lines).
// - Newly created, kind-flipped (`standard` -> `class`), and healed (previously
//   polluted) class modules all compile, instantiate (`New <Class>`), and
//   export cleanly with `VERSION 1.0 CLASS` via VBE's own `.Export()`.
// - PowerPoint projects with zero declarations anchor new `Class=`/`Module=`
//   lines immediately after `ID=` and open/run cleanly.
// - Access databases with case-mismatched `PROJECTwm`/`DirData` (`basket`/`Basket`)
//   survive rename/delete and class creation cleanly in live Access.

import * as fs from 'fs';
import * as path from 'path';
import { describe, expect, it } from 'vitest';
import { fileURLToPath } from 'url';
import {
    addVbaProject,
    deleteModule,
    listModules,
    renameModule,
    writeModule,
} from '../../src/vba/projectService';
import { openMacroContainer } from '../../src/vba/macroContainer';
import { VbaProject } from '../../src/vba/vbaProject';
import { dialogsSeen, fields, hostInstalled, hostIsFree, psFile, q, scratchCopy, watchLines } from './officeHarness';

const TEMPLATES = fileURLToPath(new URL('../../assets/templates/', import.meta.url));

function classBody(label: string): string {
    return [
        'Option Explicit',
        'Public Function Ping() As String',
        `    Ping = "${label}"`,
        'End Function',
        '',
    ].join('\r\n');
}

function probeBody(): string {
    return [
        'Option Explicit',
        'Public Function RunAll() As String',
        '    Dim a As New HealedClass',
        '    Dim b As New FreshClass',
        '    Dim c As New FlippedClass',
        '    RunAll = a.Ping() & "|" & b.Ping() & "|" & c.Ping()',
        'End Function',
        '',
    ].join('\r\n');
}

/** Seeds a CFB host file with a healed polluted class, a fresh class, a kind-flipped class, and a probe module. */
function seedThreeClassesCfb(file: string): void {
    // 1. Inject a polluted class (simulating v10.0.0-v12.0.4) directly into vbaProject.bin, then heal it via writeModule.
    const container = openMacroContainer(fs.readFileSync(file), file);
    const cfb = container.vbaCfb();
    const proj = VbaProject.parse(cfb);
    const polluted = [
        'VERSION 1.0 CLASS',
        'BEGIN',
        "  MultiUse = -1  'True",
        'END',
        'Attribute VB_Name = "HealedClass"',
        'Attribute VB_GlobalNameSpace = False',
        'Attribute VB_Creatable = False',
        'Attribute VB_PredeclaredId = False',
        'Attribute VB_Exposed = False',
        classBody('stale'),
    ].join('\r\n');
    proj.addModule('HealedClass', polluted, 'other');
    proj.save(cfb);
    fs.writeFileSync(file, container.toFileBytes(cfb));

    // Heal via writeModule (passing a .cls without VERSION 1.0 CLASS, matching the user's files).
    writeModule(
        file,
        'HealedClass',
        `Attribute VB_Name = "HealedClass"\r\n${classBody('healed')}`,
        'class',
        false,
    );

    // 2. Fresh class created directly via writeModule.
    writeModule(file, 'FreshClass', classBody('fresh'), 'class', false);

    // 3. Kind-mismatched standard -> class replacement.
    writeModule(file, 'FlippedClass', classBody('wrong'), 'standard', false);
    writeModule(file, 'FlippedClass', classBody('flipped'), 'class', true);

    // 4. Probe module that instantiates and invokes all three classes.
    writeModule(file, 'ClassProbe', probeBody(), 'standard', false);
}

describe.runIf(await hostInstalled('excel'))('Class binary headers & healing, validated in live Excel COM', () => {
    it.each([
        ['SheetsFixture.xlsm', 'xlsm'],
        ['NoVbaFixture.xlsm', 'novba-xlsm'],
        ['NoVbaSheetsFixture.xlsb', 'novba-xlsb'],
    ])('%s opens cleanly, shows zero VERSION preamble lines in VBE, instantiates all classes, and exports cleanly', async (fixture, label) => {
        const file = scratchCopy(fixture, `class-com-${label}`);
        if (fixture === 'NoVbaFixture.xlsm') {
            addVbaProject(file, path.join(TEMPLATES, 'blank.xlsm'));
        } else if (fixture === 'NoVbaSheetsFixture.xlsb') {
            addVbaProject(file, path.join(TEMPLATES, 'blank.xlsb'));
        }
        seedThreeClassesCfb(file);

        const log = path.join(path.dirname(file), 'dialogs.log');
        const vbeExport = path.join(path.dirname(file), 'FreshClass.vbe.cls');
        const result = await psFile([
            '$ErrorActionPreference = "Continue"',
            '$xl = [Activator]::CreateInstance([type]::GetTypeFromProgID("Excel.Application"))',
            ...watchLines('$xl.Hwnd', log),
            '$xl.DisplayAlerts = $true',
            '$wb = $null',
            `try { $wb = $xl.Workbooks.Open(${q(file)}); "opened=True" } catch { "opened=False"; "error=" + $_ }`,
            'if ($wb) {',
            '  foreach ($name in @("HealedClass", "FreshClass", "FlippedClass")) {',
            '    $c = $wb.VBProject.VBComponents.Item($name)',
            '    "${name}_type=" + $c.Type',
            '    $first = if ($c.CodeModule.CountOfLines -gt 0) { $c.CodeModule.Lines(1, 1) } else { "" }',
            '    $all = if ($c.CodeModule.CountOfLines -gt 0) { $c.CodeModule.Lines(1, $c.CodeModule.CountOfLines) } else { "" }',
            '    "${name}_first=" + $first',
            '    "${name}_hasVersion=" + ($all -match "VERSION\\s+1\\.0\\s+CLASS")',
            '  }',
            `  $wb.VBProject.VBComponents.Item("FreshClass").Export(${q(vbeExport)})`,
            '  try { "probe=" + $xl.Run("\'" + $wb.Name + "\'!ClassProbe.RunAll") } catch { "probe=failed: " + $_ }',
            '  try { $wb.Save(); "saved=True" } catch { "saved=False" }',
            '  $wb.Close($false)',
            '}',
            '$xl.DisplayAlerts = $false',
            '$wb = $null',
            '$xl.Quit()',
            '$xl = $null',
            '[GC]::Collect()',
            '[GC]::WaitForPendingFinalizers()',
            'Start-Sleep -Milliseconds 600',
        ].join('\r\n'), `excel-class-${label}.ps1`);

        const seen = fields(result.out);
        expect(seen.opened, `${seen.error ?? ''} ${result.err.join(' ')}`).toBe('True');
        expect(dialogsSeen(log)).toEqual([]);
        for (const name of ['HealedClass', 'FreshClass', 'FlippedClass']) {
            expect(seen[`${name}_type`]).toBe('2');
            expect(seen[`${name}_first`]).toBe('Option Explicit');
            expect(seen[`${name}_hasVersion`]).toBe('False');
        }
        expect(seen.probe).toBe('healed|fresh|flipped');
        expect(seen.saved).toBe('True');
        expect(fs.readFileSync(vbeExport, 'utf8')).toMatch(/^VERSION 1\.0 CLASS\r?\nBEGIN\r?\n/);
        expect(listModules(file).filter((m) => m.type === 'class').map((m) => m.name)).toEqual(
            expect.arrayContaining(['HealedClass', 'FreshClass', 'FlippedClass']),
        );
    });
});

describe.runIf(await hostIsFree('word'))('Class binary headers & healing, validated in live Word COM', () => {
    it('opens cleanly, shows zero VERSION preamble lines in VBE, instantiates all classes, and saves', async () => {
        const file = scratchCopy('WordFixture.docm', 'class-com-word');
        seedThreeClassesCfb(file);

        const log = path.join(path.dirname(file), 'dialogs.log');
        const result = await psFile([
            '$ErrorActionPreference = "Continue"',
            '$wd = [Activator]::CreateInstance([type]::GetTypeFromProgID("Word.Application"))',
            '$wd.Visible = $true',
            '$blank = $wd.Documents.Add()',
            ...watchLines('$wd.ActiveWindow.Hwnd', log),
            '$blank.Close(0)',
            '$wd.DisplayAlerts = -1',
            '$doc = $null',
            `try { $doc = $wd.Documents.Open(${q(file)}); "opened=True" } catch { "opened=False"; "error=" + $_ }`,
            'if ($doc) {',
            '  foreach ($name in @("HealedClass", "FreshClass", "FlippedClass")) {',
            '    $c = $doc.VBProject.VBComponents.Item($name)',
            '    "${name}_type=" + $c.Type',
            '    $first = if ($c.CodeModule.CountOfLines -gt 0) { $c.CodeModule.Lines(1, 1) } else { "" }',
            '    "${name}_first=" + $first',
            '  }',
            '  try { "probe=" + $wd.Run("ClassProbe.RunAll") } catch { "probe=failed: " + $_ }',
            '  try { $doc.Save(); "saved=True" } catch { "saved=False" }',
            '  $doc.Close(0)',
            '}',
            '$wd.DisplayAlerts = 0',
            '$doc = $null',
            '$blank = $null',
            '$wd.Quit(0)',
            '$wd = $null',
            '[GC]::Collect()',
            '[GC]::WaitForPendingFinalizers()',
        ].join('\r\n'), 'word-class-com.ps1');

        const seen = fields(result.out);
        expect(seen.opened, `${seen.error ?? ''} ${result.err.join(' ')}`).toBe('True');
        expect(dialogsSeen(log)).toEqual([]);
        for (const name of ['HealedClass', 'FreshClass', 'FlippedClass']) {
            expect(seen[`${name}_type`]).toBe('2');
            expect(seen[`${name}_first`]).toBe('Option Explicit');
        }
        expect(seen.probe).toBe('healed|fresh|flipped');
        expect(seen.saved).toBe('True');
    });
});

describe.runIf(await hostIsFree('powerpoint'))('Class binary headers & empty-PROJECT anchor, validated in live PowerPoint COM', () => {
    it('adds classes into an empty PowerPoint VBA project, instantiates them with zero VERSION lines, and saves', async () => {
        const file = scratchCopy('NoVbaFixture.pptm', 'class-com-ppt');
        addVbaProject(file, path.join(TEMPLATES, 'blank.pptm'));
        seedThreeClassesCfb(file);

        const log = path.join(path.dirname(file), 'dialogs.log');
        const result = await psFile([
            '$ErrorActionPreference = "Continue"',
            '$pp = [Activator]::CreateInstance([type]::GetTypeFromProgID("PowerPoint.Application"))',
            ...watchLines('$pp.HWND', log),
            '$pp.DisplayAlerts = 2',
            '$pres = $null',
            `try { $pres = $pp.Presentations.Open(${q(file)}, 0, 0, -1); "opened=True" } catch { "opened=False"; "error=" + $_ }`,
            'if ($pres) {',
            '  foreach ($name in @("HealedClass", "FreshClass", "FlippedClass")) {',
            '    $c = $pres.VBProject.VBComponents.Item($name)',
            '    "${name}_type=" + $c.Type',
            '    $first = if ($c.CodeModule.CountOfLines -gt 0) { $c.CodeModule.Lines(1, 1) } else { "" }',
            '    "${name}_first=" + $first',
            '  }',
            '  try { "probe=" + $pp.GetType().InvokeMember("Run", [Reflection.BindingFlags]::InvokeMethod, $null, $pp, @($pres.Name + "!ClassProbe.RunAll")) } catch { "probe=failed: " + $_ }',
            '  try { $pres.Save(); "saved=True" } catch { "saved=False" }',
            '  $pres.Close()',
            '}',
            '$pres = $null',
            '$pp.Quit()',
            '$pp = $null',
            '[GC]::Collect()',
            '[GC]::WaitForPendingFinalizers()',
        ].join('\r\n'), 'ppt-class-com.ps1');

        const seen = fields(result.out);
        expect(seen.opened, `${seen.error ?? ''} ${result.err.join(' ')}`).toBe('True');
        expect(dialogsSeen(log)).toEqual([]);
        for (const name of ['HealedClass', 'FreshClass', 'FlippedClass']) {
            expect(seen[`${name}_type`]).toBe('2');
            expect(seen[`${name}_first`]).toBe('Option Explicit');
        }
        expect(seen.probe).toBe('healed|fresh|flipped');
        expect(seen.saved).toBe('True');
    });
});

describe.runIf(await hostIsFree('access'))('Class binary headers & case-mismatched Access rename, validated in live Access COM', () => {
    it('adds, flips, and instantiates classes cleanly and handles basket/Basket rename in live Access', async () => {
        const file = scratchCopy('AccessFormFixture.accdb', 'class-com-access');
        renameModule(file, 'basket', 'CartItem');
        deleteModule(file, 'CartItem');
        writeModule(file, 'FreshClass', classBody('fresh'), 'class', false);
        writeModule(file, 'FlippedClass', classBody('wrong'), 'standard', false);
        writeModule(file, 'FlippedClass', classBody('flipped'), 'class', true);
        writeModule(
            file,
            'ClassProbe',
            [
                'Option Explicit',
                'Public Function RunAccess() As String',
                '    Dim b As New FreshClass',
                '    Dim c As New FlippedClass',
                '    RunAccess = b.Ping() & "|" & c.Ping()',
                'End Function',
                '',
            ].join('\r\n'),
            'standard',
            false,
        );

        const log = path.join(path.dirname(file), 'dialogs.log');
        const result = await psFile([
            '$ErrorActionPreference = "Continue"',
            '$acc = [Activator]::CreateInstance([type]::GetTypeFromProgID("Access.Application"))',
            ...watchLines('$acc.hWndAccessApp()', log),
            `try { $acc.OpenCurrentDatabase(${q(file)}); "opened=True" } catch { "opened=False"; "error=" + $_ }`,
            'if ($acc.CurrentDb()) {',
            '  foreach ($name in @("FreshClass", "FlippedClass")) {',
            '    $c = $acc.VBE.ActiveVBProject.VBComponents.Item($name)',
            '    "${name}_type=" + $c.Type',
            '    $first = if ($c.CodeModule.CountOfLines -gt 0) { $c.CodeModule.Lines(1, 1) } else { "" }',
            '    "${name}_first=" + $first',
            '  }',
            '  try { "probe=" + $acc.Run("RunAccess") } catch { "probe=failed: " + $_ }',
            '  $acc.CloseCurrentDatabase()',
            '}',
            '$acc.Quit()',
            '$acc = $null',
            '[GC]::Collect()',
            '[GC]::WaitForPendingFinalizers()',
        ].join('\r\n'), 'access-class-com.ps1');

        const seen = fields(result.out);
        expect(seen.opened, `${seen.error ?? ''} ${result.err.join(' ')}`).toBe('True');
        expect(dialogsSeen(log)).toEqual([]);
        for (const name of ['FreshClass', 'FlippedClass']) {
            expect(seen[`${name}_type`]).toBe('2');
            expect(seen[`${name}_first`]).toBe('Option Explicit');
        }
        expect(seen.probe).toBe('fresh|flipped');
    });
});
