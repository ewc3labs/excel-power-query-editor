import * as assert from 'assert';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';
import { execFileSync } from 'child_process';
import * as vscode from 'vscode';
import { getLiveStatus, writeLive, isLiveSyncSupported } from '../src/excelLive';
import { parseSection, buildSection } from '../src/mSection';
import { initTestConfig, cleanupTestConfig, testConfigUpdate } from './testUtils';

/**
 * The acid test for the two-tailed write: drive a real Excel, through the real helper.
 *
 * SKIPS ITSELF unless Windows has Excel installed, because CI has neither. That is a deliberate
 * trade - this cannot be the only place live sync is verified, which is why the unit tests cover
 * the contract when Excel is absent. What only this test can prove is that a formula written
 * through the object model comes back out of the FILE identical to what the section document said.
 */

function excelInstalled(): boolean {
	if (process.platform !== 'win32') { return false; }
	try {
		const out = execFileSync('powershell.exe',
			['-NoProfile', '-NonInteractive', '-Command',
				'try { $null = [Type]::GetTypeFromProgID("Excel.Application"); if ($null -ne [Type]::GetTypeFromProgID("Excel.Application")) { "yes" } else { "no" } } catch { "no" }'],
			{ encoding: 'utf8', timeout: 15000 }).trim();
		return out.endsWith('yes');
	} catch {
		return false;
	}
}

function ps(command: string): string {
	return execFileSync('powershell.exe',
		['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-Command', command],
		{ encoding: 'utf8', timeout: 60000 }).trim();
}

/** A multi-line script, passed as -EncodedCommand so no quoting or newline survives the command line wrong. */
function psScript(script: string): string {
	return execFileSync('powershell.exe',
		['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', Buffer.from(script, 'utf16le').toString('base64')],
		{ encoding: 'utf8', timeout: 60000 }).trim();
}

/** A literal for a single-quoted PowerShell string: only ' is special, and it is escaped by doubling. */
function psQuote(value: string): string {
	return `'${value.replace(/'/g, "''")}'`;
}

suite('Live sync against a real Excel', function () {
	/** Run a script with `$book` bound to the workbook this suite opened. */
	const excel = (script: string): string => psScript(`
		$ProgressPreference = 'SilentlyContinue'; $ErrorActionPreference = 'Stop'
		Add-Type -TypeDefinition (Get-Content -Raw ${psQuote(path.join(extensionPath, 'resources', 'live-sync', 'RunningObjects.cs.txt'))})
		$book = [RunningObjects]::Get(${psQuote(workbook)})
		${script}`);

	// Excel is slow to start and slower to quit.
	this.timeout(180_000);

	const available = excelInstalled();
	// Only an Excel this suite started may be quit by this suite - identified by PROCESS ID, not by
	// "whichever Excel COM hands us", which would be someone else's the moment they opened one.
	let excelPid = 0;
	const workdir = path.join(os.tmpdir(), 'epqe-live-integration');
	const workbook = path.join(workdir, 'live-integration.xlsx');
	let extensionPath = '';

	suiteSetup(function () {
		if (!available) {
			console.log('    [skipped] Excel is not available on this machine');
			this.skip();
			return;
		}

		// REFUSE TO RUN IF EXCEL IS ALREADY OPEN.
		//
		// This suite drives a real Excel and has to clean up after itself. There is no way to do that
		// safely alongside a developer's own session: COM hands out the one running instance, so any
		// cleanup we perform lands on THEIR workbooks. An earlier version of this teardown closed
		// every open workbook with SaveChanges=$false and quit Excel - which, on any machine with
		// Excel installed, is exactly the silent data loss this extension exists to avoid.
		//
		// So: if Excel is already running, skip. A skipped test costs a line of output. The other
		// outcome costs someone their morning.
		const running = Number(ps('@(Get-Process EXCEL -ErrorAction SilentlyContinue).Count')) || 0;
		if (running > 0) {
			console.log('    [skipped] Excel is already running - close it to run the live sync suite');
			this.skip();
			return;
		}
		extensionPath = vscode.extensions
			.getExtension('ewc3labs.excel-power-query-editor')?.extensionPath
			?? path.join(__dirname, '..', '..');

		fs.mkdirSync(workdir, { recursive: true });
		fs.copyFileSync(
			path.join(__dirname, '..', '..', 'test', 'fixtures', 'simple.xlsx'),
			workbook
		);

		// HIDDEN, so it can never take focus. Opened as a normal window it sat rejecting every call in two
		// runs on 2026-12-24 while someone was working - most likely it had caught their typing, which
		// puts a cell in edit mode. Minimized did not help: Excel ignored it.
		// UserControl keeps it running once this launcher's own reference is gone.
		excelPid = Number(psScript(`
			$ProgressPreference = 'SilentlyContinue'; $ErrorActionPreference = 'Stop'
			Add-Type 'using System; using System.Runtime.InteropServices; public static class Owner { [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint p); }'
			$xl = New-Object -ComObject Excel.Application
			$xl.UserControl = $true; $xl.Visible = $false
			$null = $xl.Workbooks.Open(${psQuote(workbook)})
			$id = 0; $null = [Owner]::GetWindowThreadProcessId([IntPtr]$xl.Hwnd, [ref]$id); $id`)) || 0;
		if (!excelPid) { throw new Error('could not identify the Excel process this suite launched'); }
		const deadline = Date.now() + 90_000;
		while (Date.now() < deadline) {
			const listed = ps(
				`Add-Type -TypeDefinition (Get-Content -Raw '${path.join(extensionPath, 'resources', 'live-sync', 'RunningObjects.cs.txt')}');` +
				`if ([RunningObjects]::Names() -contains '${workbook}') { 'ready' } else { 'waiting' }`
			);
			if (listed.endsWith('ready')) { return; }
			execFileSync('powershell.exe', ['-NoProfile', '-Command', 'Start-Sleep -Seconds 2']);
		}
		throw new Error('Excel never registered the workbook in the ROT');
	});

	suiteTeardown(() => {
		if (!available || !excelPid) { return; }

		// THE SUITE USED TO DISABLE ITSELF AFTER ONE RUN. Two defects, found 2026-09-14:
		//
		// 1. The workbook path was put in a single-quoted PowerShell string with every backslash
		//    doubled. Backslash is not an escape there, so the path never equalled FullName, nothing
		//    closed, and Excel was never quit.
		// 2. Even closed and quit correctly, EXCEL DOES NOT EXIT. Quit() is accepted and the process
		//    stays, with zero workbooks and no window - reproduced on every trial: quit at 0s, 45s and
		//    3 minutes after launch, with Saved set and COM references released, in /safe mode with
		//    no add-ins, and after a COM formula write. Same PID throughout. Cause not found.
		//
		// Either way the next run saw "Excel is already running" and skipped all five tests.
		//
		// So identify our Excel by the PID we launched, and if it outlives Quit() with NOTHING open,
		// end that process. If anything is open in it - someone opened a file mid-run and it joined
		// our instance - leave it and say so. Ending a process with unsaved work in it is the one
		// outcome this suite exists to never cause.
		const cs = path.join(extensionPath, 'resources', 'live-sync', 'RunningObjects.cs.txt');
		try {
			const outcome = psScript(`
				$excelPid = ${excelPid}
				Add-Type -TypeDefinition (Get-Content -Raw ${psQuote(cs)})
				$book = [RunningObjects]::Get(${psQuote(workbook)})
				if ($null -ne $book) {
					$app = $book.Application
					$book.Close($false)
					if (@($app.Workbooks).Count -eq 0) { $app.Quit() }
					$book = $null; $app = $null; [GC]::Collect(); [GC]::WaitForPendingFinalizers()
				}
				$deadline = (Get-Date).AddSeconds(15)
				while ((Get-Date) -lt $deadline -and (Get-Process -Id $excelPid -ErrorAction SilentlyContinue)) { Start-Sleep -Milliseconds 500 }
				if (-not (Get-Process -Id $excelPid -ErrorAction SilentlyContinue)) { 'exited'; return }
				$all = @(Get-Process EXCEL -ErrorAction SilentlyContinue)
				if ($all.Count -ne 1) { "left running: $($all.Count) Excel processes, so COM may not be pointing at ours"; return }
				$open = @([Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application').Workbooks).Count
				if ($open -eq 0) { Stop-Process -Id $excelPid -Force; 'ended: outlived Quit with nothing open' }
				else { "left running: $open workbook(s) open in it" }
			`);
			console.log(`    [teardown] Excel ${excelPid}: ${outcome.split(/\r?\n/).pop()}`);
		} catch (e) {
			// Not silent. A swallowed teardown failure is how this suite disabled itself unnoticed.
			console.log(`    [teardown] Excel ${excelPid}: teardown failed - ${e instanceof Error ? e.message : e}`);
		}
		try { fs.rmSync(workdir, { recursive: true, force: true }); } catch { /* best effort */ }
	});

	test('the workbook is seen as open, with its queries', async () => {
		const status = await getLiveStatus(workbook, extensionPath);
		assert.strictEqual(status.available, true, 'helper should be able to answer');
		assert.strictEqual(status.open, true, 'the workbook we just opened is open');
		assert.ok(status.queries.includes('StudentResults'), `queries were ${status.queries.join(',')}`);
	});

	test('a closed workbook next to it is NOT reported open, and is NOT opened', async () => {
		const closed = path.join(workdir, 'closed-neighbour.xlsx');
		fs.copyFileSync(workbook, closed);

		const before = ps('@(Get-Process EXCEL -EA SilentlyContinue).Count');
		const status = await getLiveStatus(closed, extensionPath);
		const after = ps('@(Get-Process EXCEL -EA SilentlyContinue).Count');

		assert.strictEqual(status.available, true, 'we could ask');
		assert.strictEqual(status.open, false, 'and the answer is no');
		assert.strictEqual(before, after, 'checking must not start or change Excel');
	});

	test('a live write reaches the workbook and leaves the FILE alone', async () => {
		const before = fs.statSync(workbook).mtimeMs;
		const marker = `// live integration ${Date.now()}`;
		const status = await getLiveStatus(workbook, extensionPath);
		const original = status.queries;

		const result = await writeLive(
			workbook,
			[{ name: 'StudentResults', formula: `let\r\n    ${marker}\r\n    Source = 1\r\nin\r\n    Source` }],
			extensionPath
		);

		assert.strictEqual(result.ok, true, JSON.stringify(result));
		assert.deepStrictEqual(result.updated, ['StudentResults']);
		assert.strictEqual(result.dirty, true, 'the workbook should now have unsaved changes');
		assert.strictEqual(fs.statSync(workbook).mtimeMs, before,
			'the file on disk must be untouched - that is the whole point');
		assert.deepStrictEqual((await getLiveStatus(workbook, extensionPath)).queries, original,
			'writing a formula must not change which queries exist');
	});

	test('PQ-15: a section document survives the round trip through Excel', async () => {
		// section document -> split -> N formulas -> Excel -> read back -> section document
		const source = fs.readFileSync(
			path.join(__dirname, '..', '..', 'test', 'fixtures', 'expected', 'simple_StudentResults.m'),
			'utf8');
		const parsed = parseSection(source);

		const written = await writeLive(
			workbook,
			parsed.queries.map(q => ({ name: q.name, formula: q.expression })),
			extensionPath
		);
		assert.strictEqual(written.ok, true, JSON.stringify(written));

		// Read it back as base64, so no console, pipe or trim can touch the line endings. The old
		// version rewrote them to CRLF before comparing, which passed only while the fixture was CRLF.
		const readBack = Buffer.from(excel(
			"[Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($book.Queries.Item('StudentResults').Formula))"
		), 'base64').toString('utf8');

		const rebuilt = buildSection(
			{ header: parsed.header, queries: [{ ...parsed.queries[0], expression: readBack }] });

		assert.strictEqual(rebuilt, source,
			'a document written through Excel and read back must be byte-identical');
	});

	test('a cell being edited is reported as busy, and nothing is changed', async () => {
		// F2 and Esc, posted to our own Excel's grid, so this needs neither focus nor a visible window.
		const key = (code: number) => psScript(`
			$ProgressPreference = 'SilentlyContinue'
			Add-Type @'
			using System; using System.Text; using System.Runtime.InteropServices;
			public static class Grid {
				public delegate bool Each(IntPtr h, IntPtr l);
				[DllImport("user32.dll")] static extern bool EnumWindows(Each e, IntPtr l);
				[DllImport("user32.dll")] static extern bool EnumChildWindows(IntPtr h, Each e, IntPtr l);
				[DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr h, out uint p);
				[DllImport("user32.dll", CharSet = CharSet.Unicode)] static extern int GetClassName(IntPtr h, StringBuilder s, int n);
				[DllImport("user32.dll")] static extern bool PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
				static string Name(IntPtr h) { var s = new StringBuilder(99); GetClassName(h, s, 99); return s.ToString(); }
				public static bool Press(uint pid, int key) {
					IntPtr grid = IntPtr.Zero;
					EnumWindows((h, l) => {
						uint p; GetWindowThreadProcessId(h, out p);
						if (p == pid && Name(h) == "XLMAIN") {
							EnumChildWindows(h, (c, m) => { if (Name(c) != "EXCEL7") return true; grid = c; return false; }, IntPtr.Zero);
						}
						return true;
					}, IntPtr.Zero);
					return grid != IntPtr.Zero && PostMessage(grid, 0x100, (IntPtr)key, (IntPtr)1) && PostMessage(grid, 0x101, (IntPtr)key, (IntPtr)1);
				}
			}
'@
			[Grid]::Press(${excelPid}, ${code}); Start-Sleep -Milliseconds 700`);
		const before = await getLiveStatus(workbook, extensionPath);
		assert.match(key(0x71), /True/, 'F2 must reach the grid');
		try {
			assert.strictEqual((await getLiveStatus(workbook, extensionPath)).reason, 'excel-busy');
			const write = await writeLive(workbook, [{ name: 'StudentResults', formula: '1' }], extensionPath);
			assert.deepStrictEqual([write.ok, write.reason], [false, 'excel-busy']);
		} finally {
			key(0x1B);
		}
		assert.deepStrictEqual(await getLiveStatus(workbook, extensionPath), before);
	});

	/*
	 * PQ-37, against a real workbook. The tests in excelLive.test.ts read the helper's source; these
	 * are the ones that show what it does.
	 */
	suite('PQ-37: full replace', () => {
		const M = 'let Source = #table({"a"},{{1},{2}}) in Source';
		const queries = async () => (await getLiveStatus(workbook, extensionPath)).queries.slice().sort();
		const add = (...names: string[]) => excel(names.map(n =>
			`$null = $book.Queries.Add(${psQuote(n)}, ${psQuote(M)})`).join('\n'));
		const keep = [{ name: 'StudentResults', formula: M }];

		test('queries missing from the file are deleted, whatever they were loaded to', async () => {
			add('OnlyConnection', 'InTable', 'InModel', 'Keys', 'Count');   // the last two are hashtable properties
			excel(`
				$ws = $book.Worksheets.Add()
				$c = 'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=InTable;Extended Properties=""'
				$lo = $ws.ListObjects.Add(0, $c, $null, 1, $ws.Range('A1'))
				$lo.QueryTable.CommandType = 2
				$lo.QueryTable.CommandText = 'SELECT * FROM [InTable]'
				$null = $lo.QueryTable.Refresh($false)
				$c = 'OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=InModel;Extended Properties=""'
				$null = $book.Connections.Add2('Query - InModel', '', $c, '"InModel"', 6, $true, $false)
			`);
			assert.strictEqual(excel('$book.Model.ModelTables.Count'), '1', 'the setup must really use the data model');

			const result = await writeLive(workbook, keep, extensionPath);
			assert.strictEqual(result.ok, true, JSON.stringify(result));
			assert.deepStrictEqual(result.removed.slice().sort(), ['Count', 'InModel', 'InTable', 'Keys', 'OnlyConnection']);
			assert.deepStrictEqual(await queries(), ['StudentResults']);
		});

		test('nothing is deleted when a write failed, so a bad rename cannot lose the query', async () => {
			add('OldName');
			const result = await writeLive(workbook,
				[...keep, { name: 'x'.repeat(300), formula: M }], extensionPath);
			assert.strictEqual(result.ok, false, 'Excel must reject the new name for this to test anything');
			assert.deepStrictEqual(result.removed, []);
			assert.deepStrictEqual(await queries(), ['OldName', 'StudentResults']);
		});

		suite('through the Sync command', () => {
			const mFile = `${workbook}_PowerQuery.m`;
			const sync = async (body: string) => {
				fs.writeFileSync(mFile, `// header line\n\nsection Section1;\n\n${body}`);
				await vscode.commands.executeCommand(
					'excel-power-query-editor.syncToExcel', vscode.Uri.file(mFile));
			};
			setup(async () => {
				initTestConfig();
				await testConfigUpdate('sync.liveWhenOpen', true);
				await testConfigUpdate('sync.requireSavedWorkbook', false);
				await testConfigUpdate('backup.autoBackupBeforeSync', false);
			});
			teardown(() => cleanupTestConfig());

			test('an unclosed quote deletes nothing', async () => {
				const before = await queries();
				assert.ok(before.includes('OldName'), 'there must be something to lose');
				await sync(`shared StudentResults = "oops;\n\nshared OldName = ${M};\n`);
				assert.deepStrictEqual(await queries(), before);
			});

			test('a file with no queries deletes nothing', async () => {
				const before = await queries();
				await sync('');
				assert.deepStrictEqual(await queries(), before);
			});

			test('unsaved work is protected even with watch.checkExcelWriteable off', async () => {
				await testConfigUpdate('sync.requireSavedWorkbook', true);
				await testConfigUpdate('watch.checkExcelWriteable', false);
				const before = await queries();
				assert.strictEqual((await getLiveStatus(workbook, extensionPath)).saved, false,
					'the workbook must be unsaved for this to test anything');
				await sync(`shared StudentResults = ${M};\n`);
				assert.deepStrictEqual(await queries(), before);
			});

			// Separately, never one of each in the same sync: a stale list with the right NUMBER of
			// queries is one Excel copes with, so removing one and adding one passes against the bug.
			const syncClosed = async (what: string, names: string[]) => {
				const closed = path.join(workdir, `closed-${what}.xlsx`);
				assert.deepStrictEqual(await queries(), ['OldName', 'StudentResults']);
				excel(`$book.SaveCopyAs(${psQuote(closed)})`);
				fs.writeFileSync(`${closed}_PowerQuery.m`, 'section Section1;\n\n'
					+ names.map(n => `shared #"${n}" = ${M};\n`).join('\n'));
				await vscode.commands.executeCommand('excel-power-query-editor.syncToExcel',
					vscode.Uri.file(`${closed}_PowerQuery.m`));
				// Formulas as well as names: when Excel cannot read the list it still counts the
				// queries, but every one comes back blank.
				const left = excel(`
					$twin = $book.Application.Workbooks.Open(${psQuote(closed)})
					try { $out = @($twin.Queries | ForEach-Object { "$($_.Name)=$($_.Formula)" }) -join '|' }
					finally { $twin.Close($false) }
					$out`);
				assert.deepStrictEqual(left.split('|').sort(), names.map(n => `${n}=${M}`).sort());
			};
			test('PQ-40: Excel can read a closed workbook after a query was removed', () =>
				syncClosed('removed', ['StudentResults']));
			test('PQ-40: Excel can read a closed workbook after a query was added', () =>
				syncClosed('added', ['StudentResults', 'OldName', 'New (1) & Co']));

			const syncAndRun = async (fixture: string) => {
				const synced = path.join(workdir, `synced-${fixture}`);
				const untouched = path.join(workdir, `untouched-${fixture}`);
				for (const to of [synced, untouched]) {
					fs.copyFileSync(path.join(__dirname, '..', '..', 'test', 'fixtures', fixture), to);
				}
				await vscode.commands.executeCommand('excel-power-query-editor.extractFromExcel', vscode.Uri.file(synced));
				const m = `${synced}_PowerQuery.m`;
				const code = fs.readFileSync(m, 'utf8');
				const edited = code.replace(/in\s+AddedDate\s*;/, ', Extra = Table.AddColumn(AddedDate, "PQ06", each "it ran") in Extra;');
				assert.notStrictEqual(edited, code, 'the edit must apply for this to test anything');
				fs.writeFileSync(m, edited);
				await vscode.commands.executeCommand('excel-power-query-editor.syncToExcel', vscode.Uri.file(m));

				const seen = JSON.parse(excel(`
					$xl = $book.Application
					function Show($path, [switch] $refresh) {
						$b = $xl.Workbooks.Open($path)
						try {
							$cells = foreach ($s in $b.Worksheets) { "[$($s.Name)]"; foreach ($c in $s.UsedRange.Cells) { "$($c.Address())=$($c.Formula)|$($c.NumberFormat)" } }
							$names = foreach ($n in $b.Names) { "$($n.Name)=$($n.RefersTo)" }
							$r = @{ cells = @($cells) + @($names) -join ';'; vba = $b.HasVBProject; format = $b.FileFormat; queries = @($b.Queries | ForEach-Object { $_.Name }) -join ',' }
							if ($refresh) {
								foreach ($s in $b.Worksheets) { foreach ($t in $s.ListObjects) { if ($t.SourceType -eq 3) {
									$null = $t.QueryTable.Refresh($false)
									$r.headers = @($t.HeaderRowRange.Cells | ForEach-Object { $_.Text }) -join ','
									$r.last = $t.DataBodyRange.Cells($t.DataBodyRange.Rows.Count, $t.DataBodyRange.Columns.Count).Text
								} } }
							}
							$r
						} finally { $b.Close($false) }
					}
					@{ was = (Show ${psQuote(untouched)}); now = (Show ${psQuote(synced)} -refresh) } | ConvertTo-Json -Compress`));
				const { headers, last, ...now } = seen.now;
				assert.ok(seen.was.cells.length > 20, 'there must be cells to compare');
				assert.deepStrictEqual(now, seen.was);
				assert.ok(String(headers).split(',').includes('PQ06'), `columns after a refresh: ${headers}`);
				assert.strictEqual(last, 'it ran');
			};
			// Two calls rather than a loop: the docs count the tests that need Excel by reading this file.
			test('PQ-06: Excel opens a synced .xlsm, finds nothing else changed, and runs the edit', () => syncAndRun('complex.xlsm'));
			test('PQ-06: Excel opens a synced .xlsb, finds nothing else changed, and runs the edit', () => syncAndRun('binary.xlsb'));

			test('a good file removes what it does not contain, and leaves the FILE alone', async () => {
				const before = fs.statSync(workbook).mtimeMs;
				await sync(`shared StudentResults = ${M};\n`);
				assert.deepStrictEqual(await queries(), ['StudentResults']);
				assert.strictEqual(fs.statSync(workbook).mtimeMs, before);
			});
		});
	});

	test('live sync is only offered where it can work', () => {
		assert.strictEqual(isLiveSyncSupported(), true, 'this suite only runs on Windows');
	});
});
