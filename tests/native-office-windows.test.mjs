import { test } from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

test(
  'Windows native Office preserves PowerPoint append targets and Word write boundaries',
  {
    skip: process.platform !== 'win32' && 'Requires the Windows .NET Framework compiler.',
  },
  async () => {
    const directory = await mkdtemp(join(tmpdir(), 'triobridge-office-test-'));
    try {
      const executable = join(directory, 'OfficeTests.exe');
      execFileSync(
        join(process.env.SystemRoot, 'Microsoft.NET/Framework/v4.0.30319/csc.exe'),
        [
          '/nologo',
          '/utf8output',
          '/codepage:65001',
          '/target:exe',
          '/platform:anycpu',
          '/main:TrioBridge.WindowsOfficeTests',
          '/out:' + executable,
          '/reference:Microsoft.CSharp.dll',
          '/reference:System.Web.Extensions.dll',
          '/reference:System.Core.dll',
          ...[
            '../offline/windows/Office.cs',
            '../offline/windows/Workbook.cs',
            '../offline/windows/Document.cs',
            './native-office-windows.cs',
            './native-workbook-windows.cs',
          ].map((file) => fileURLToPath(new URL(file, import.meta.url))),
        ],
        { encoding: 'utf8', timeout: 30000 },
      );
      const output = execFileSync(executable, { encoding: 'utf8', timeout: 30000 });
      assert.match(output, /Windows PowerPoint insertion: 9 scenarios passed/);
      assert.match(output, /Windows PowerPoint removal: 6 scenarios passed/);
      assert.match(output, /Windows PowerPoint copies: 5 scenarios passed/);
      assert.match(output, /Windows PowerPoint backgrounds of slides: 11 scenarios passed/);
      assert.match(output, /Windows PowerPoint insertion at the front passed/);
      assert.match(output, /Windows PowerPoint selected insertion: 4 scenarios passed/);
      assert.match(output, /Windows PowerPoint existing-slide theme passed/);
      assert.match(output, /Windows PowerPoint edits on the reviewed slides: 8 scenarios passed/);
      assert.match(output, /Windows PowerPoint thirty changes: 5 scenarios passed/);
      assert.match(output, /Windows PowerPoint large decks: 9 scenarios passed/);
      assert.match(output, /Windows PowerPoint colors and selection: 11 scenarios passed/);
      assert.match(
        output,
        /Windows PowerPoint tables, theme colours and notes: 6 scenarios passed/,
      );
      assert.match(
        output,
        /Windows PowerPoint backgrounds and anchored insertion: 4 scenarios passed/,
      );
      assert.match(output, /Windows Word writing: 32 scenarios passed/);
      assert.match(output, /Windows pane dispatch: 10 scenarios passed/);
      assert.match(output, /Windows Excel workbook: \d+ checks passed/);
    } finally {
      await rm(directory, { recursive: true, force: true });
    }
  },
);
