import * as assert from 'assert';
import * as path from 'path';
import * as os from 'os';
import * as fs from 'fs';
import { execFile } from 'child_process';
import { isLiveSyncSupported, getLiveStatus, writeLive, shouldRefuseUnsavedWorkbook, explainLiveSyncUnavailable, explainInvisibleWorkbook, describeLiveMatch } from '../src/excelLive';

/**
 * Live sync needs Windows, Excel, and a workbook actually open - none of which CI has. So these
 * cover the contract that matters when those things are ABSENT: every path returns a value the
 * caller can fall back on, and nothing throws.
 *
 * The COM behavior itself is verified by hand against a running Excel; see
 * docs/design/live-sync-to-open-excel.md for what was measured.
 */
suite('Live sync', function () {
	// Not the 2s default. Every call here spawns powershell.exe, which runs Add-Type and COMPILES
	// C# at runtime - a few hundred milliseconds on a warm machine and several seconds on a cold CI
	// runner. These passed locally and failed in CI purely on that, with one of the passing ones
	// taking 1842ms of the 2000ms allowed.
	this.timeout(30_000);

	const extensionPath = path.join(__dirname, '..', '..');

	test('support is platform-gated, and honestly reported', () => {
		assert.strictEqual(isLiveSyncSupported(), process.platform === 'win32');
	});

	test('status never throws - it reports why it cannot help', async () => {
		const status = await getLiveStatus(
			path.join(os.tmpdir(), 'definitely-not-open-' + Date.now() + '.xlsx'),
			extensionPath
		);
		assert.strictEqual(typeof status.available, 'boolean');
		assert.strictEqual(status.open, false, 'a file nobody has open is not open');
		assert.ok(Array.isArray(status.queries));
		if (!status.available) {
			assert.ok(status.reason, 'unavailable must come with a reason the caller can log');
		}
	});

	test('a missing helper degrades instead of exploding', async () => {
		const status = await getLiveStatus(
			path.join(os.tmpdir(), 'anything.xlsx'),
			path.join(os.tmpdir(), 'no-extension-here-' + Date.now())
		);
		assert.strictEqual(status.available, false);
		assert.ok(status.reason, 'the reason should name the missing helper');
	});

	test('writing nothing is a success, not a round trip to Excel', async () => {
		const result = await writeLive(
			path.join(os.tmpdir(), 'whatever.xlsx'), [], extensionPath
		);
		assert.strictEqual(result.ok, true);
		assert.deepStrictEqual(result.updated, []);
		assert.deepStrictEqual(result.added, []);
		// PQ-37: an empty payload must never come back claiming it removed anything. This is the
		// short-circuit path that does not reach the helper at all, so it is the one place the
		// helper's own refusal guard cannot cover.
		assert.deepStrictEqual(result.removed, []);
	});

	test('a write to a workbook nobody has open reports open=false, and never throws', async () => {
		const result = await writeLive(
			path.join(os.tmpdir(), 'not-open-' + Date.now() + '.xlsx'),
			[{ name: 'Q', formula: 'let x = 1 in x' }],
			extensionPath
		);
		assert.strictEqual(result.open, false, 'caller uses this to choose the on-disk writer');
		assert.ok(Array.isArray(result.failures));
	});

	test('the payload never touches disk', async () => {
		const before = fs.readdirSync(os.tmpdir()).filter(f => f.startsWith('epqe-live-')).length;
		await writeLive(
			path.join(os.tmpdir(), 'not-open.xlsx'),
			[{ name: 'Q', formula: 'let secret = "user M code" in secret' }],
			extensionPath
		);
		const after = fs.readdirSync(os.tmpdir()).filter(f => f.startsWith('epqe-live-')).length;
		// It is the user's source code. It travels on stdin and is never written anywhere.
		assert.strictEqual(after, before, 'no payload file should ever be created');
	});

	test('the shipped helper is where the code looks for it', () => {
		const helper = path.join(extensionPath, 'resources', 'live-sync', 'excel-live-sync.ps1');
		assert.ok(fs.existsSync(helper), `helper must ship at ${helper}`);
		const body = fs.readFileSync(helper, 'utf8');
		// Not GetActiveObject: that finds ONE instance and misses a workbook open in another.
		assert.ok(body.includes('[RunningObjects]::Get'),
			'helper must find the workbook through the ROT, not a single Excel instance');
		assert.ok(!body.includes('New-Object -ComObject Excel.Application'),
			'helper must never START Excel - that would surprise the user');
		// The CALL syntax, not the word: the helper's own comments explain why BindToMoniker is
		// avoided, and matching those would make this assertion pass for the wrong reason.
		assert.ok(!body.includes(']::BindToMoniker'),
			'BindToMoniker OPENS a closed file - measured. The ROT lookup exists to avoid that.');
		assert.ok(fs.existsSync(path.join(extensionPath, 'resources', 'live-sync', 'RunningObjects.cs.txt')),
			'the ROT interop source must ship alongside the helper');
	});
});

suite('Refusing to overwrite unsaved work', () => {
	// The backup taken before a sync copies the file on DISK. If Excel holds edits the user has not
	// saved, those edits are in no file at all, so the backup looks like protection and is not.
	test('refuses when the workbook is open with unsaved changes', () => {
		assert.strictEqual(shouldRefuseUnsavedWorkbook({ open: true, saved: false }), true);
	});

	test('allows a clean open workbook', () => {
		assert.strictEqual(shouldRefuseUnsavedWorkbook({ open: true, saved: true }), false);
	});

	test('does NOT refuse when the helper did not report', () => {
		// An older helper, or a status call that could not reach the workbook. Refusing on unknown
		// would block every sync the moment this field went missing.
		assert.strictEqual(shouldRefuseUnsavedWorkbook({ open: true, saved: undefined }), false);
	});

	test('is irrelevant when the workbook is not open', () => {
		assert.strictEqual(shouldRefuseUnsavedWorkbook({ open: false, saved: false }), false);
	});
});

suite('Live sync payload encoding', function () {
	this.timeout(30_000);

	const helper = path.join(__dirname, '..', '..', 'resources', 'live-sync', 'excel-live-sync.ps1');

	/*
	 * THE BUG THIS GUARDS. Node writes the M payload to the helper as UTF-8. PowerShell's
	 * [Console]::In decodes using [Console]::InputEncoding, which falls back to the system OEM
	 * codepage when no console is attached - and the extension spawns the helper with windowsHide,
	 * so there never is one.
	 *
	 * An em-dash is E2 80 94 in UTF-8. Those three bytes decoded as CP437 are the string a user
	 * reported seeing in round-tripped M. Every non-ASCII character had the same problem: accented
	 * names, smart quotes, degree signs.
	 *
	 * It survived manual testing because an interactive shell is usually already at 65001. The bug
	 * only existed under the spawn conditions the extension actually uses.
	 */

	test('the helper reads stdin with an explicit UTF-8 encoding', () => {
		// Runs everywhere, including CI on Linux, and it is the assertion that fails if somebody
		// reverts to the terser form. A true end-to-end check would need Excel and an open workbook,
		// which no CI runner has - so this guards the fix rather than re-proving the mechanism.
		const src = fs.readFileSync(helper, 'utf8');

		assert.ok(
			/OpenStandardInput\(\)[\s\S]{0,400}UTF8Encoding/.test(src),
			'stdin must be read through a StreamReader with an explicit UTF8Encoding'
		);
		assert.ok(
			!/\[Console\]::In\.ReadToEnd\(\)/.test(src),
			'[Console]::In.ReadToEnd() decodes with the console codepage - that was the bug'
		);
		assert.ok(
			/\[Console\]::OutputEncoding\s*=/.test(src),
			'the return trip needs pinning too, or non-ASCII mangles on the way back'
		);
	});

	test('non-ASCII survives the stdin construct the helper uses', async function () {
		if (process.platform !== 'win32') { this.skip(); return; }

		// Behavioural, and deliberately narrow: it runs the SAME reader construct through a real
		// powershell.exe and asserts the bytes come back intact. It cannot exercise the helper end to
		// end without Excel, so it proves the mechanism rather than the whole path.
		const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'epqe-enc-'));
		const payloadFile = path.join(dir, 'payload.txt');
		const readerFile = path.join(dir, 'read.ps1');

		const emDash = '—';
		fs.writeFileSync(payloadFile, `BCMDB2 (Baylor) ${emDash} doctor NPIs`, 'utf8');
		fs.writeFileSync(readerFile, [
			'$stdin  = [Console]::OpenStandardInput()',
			'$reader = New-Object System.IO.StreamReader($stdin, (New-Object System.Text.UTF8Encoding $false))',
			'$raw    = $reader.ReadToEnd()',
			'[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding $false',
			'$b = [System.Text.UTF8Encoding]::new($false).GetBytes($raw)',
			"Write-Output (($b | ForEach-Object { $_.ToString('X2') }) -join ' ')",
		].join(String.fromCharCode(10)), 'utf8');

		const hex: string = await new Promise((resolve, reject) => {
			const child = execFile(
				'powershell.exe',
				['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-File', readerFile],
				{ windowsHide: true },
				(err, stdout) => (err && !stdout ? reject(err) : resolve(stdout.trim()))
			);
			child.stdin?.end(fs.readFileSync(payloadFile));
		});

		assert.ok(
			hex.includes('E2 80 94'),
			`the em-dash did not survive as UTF-8. Got: ${hex.slice(0, 120)}`
		);
	});
});

suite('Why live sync did not run', function () {
	/*
	 * REPORTED BY A USER. The locked-workbook message used to blame integrity levels in every case,
	 * but the probe is gated on sync.liveWhenOpen - off by default - so the common case was "not
	 * turned on", answered with a paragraph about COM elevation. Their log even said the owner lock
	 * file was present, which rules elevation out.
	 */
	const base = { fileName: 'Book.xlsx', enabled: true, supported: true, ownerLockPresent: false };

	test('the setting being off says so, and offers to turn it on', () => {
		const r = explainLiveSyncUnavailable({ ...base, enabled: false });
		assert.ok(r.message.includes('sync.liveWhenOpen'), 'must name the setting to change');
		assert.strictEqual(r.offerEnable, true, 'the fix is one click, so offer it');
		assert.ok(!/elevat|privilege|integrity/i.test(r.message), 'must not blame elevation');
	});

	test('an unsupported platform is not a settings problem', () => {
		const r = explainLiveSyncUnavailable({ ...base, enabled: false, supported: false });
		assert.ok(/Windows/.test(r.message));
		assert.strictEqual(r.offerEnable, false, 'enabling it would not help');
	});

	test('an owner lock file rules elevation out, so it points at the log instead', () => {
		// ~$Book.xlsx means Excel opened it from disk as this user. Blaming integrity levels here is
		// contradicted by evidence we already have in hand.
		const r = explainLiveSyncUnavailable({ ...base, ownerLockPresent: true });
		assert.ok(!/elevat|privilege|integrity/i.test(r.message), 'the lock file disproves that');
		assert.ok(/debug|Output/i.test(r.message), 'send them where the real reason is printed');
		assert.strictEqual(r.offerEnable, false, 'it is already on');
	});

	test('enabled, supported, no lock file - elevation is a fair guess again', () => {
		const r = explainLiveSyncUnavailable(base);
		assert.ok(/privilege|elevat|integrity/i.test(r.message));
		assert.strictEqual(r.offerEnable, false);
	});
});

suite('Why a running Excel cannot see the workbook', function () {
	/*
	 * REPORTED FROM A NETWORK SHARE. The old message said "this usually means one of them is
	 * elevated" every time. The user's helper had measured itself NOT elevated, and the workbook was
	 * sitting in the Running Object Table under its UNC path. So these branch on what the helper SAW.
	 */
	const running = { available: true, open: false, queries: [], excelProcesses: 1 };

	test('nothing to explain when the workbook was found, or Excel is not running', () => {
		assert.strictEqual(explainInvisibleWorkbook({ ...running, open: true }), undefined);
		assert.strictEqual(explainInvisibleWorkbook({ ...running, excelProcesses: 0 }), undefined);
	});

	test('an elevated helper blames VS Code, specifically', () => {
		const m = explainInvisibleWorkbook({ ...running, elevated: true, registered: [] })!;
		assert.ok(/administrator/i.test(m));
		assert.ok(/VS Code is running as administrator/.test(m), 'we measured which side is elevated - say so');
	});

	test('zero visible workbooks while Excel runs is an integrity wall', () => {
		const m = explainInvisibleWorkbook({ ...running, elevated: false, registered: [] })!;
		assert.ok(/none of its workbooks/i.test(m));
		assert.ok(/administrator/i.test(m));
	});

	test('some workbooks visible rules elevation out and points at a different path', () => {
		// The network-drive report: we could see into Excel fine, the name just did not match.
		const m = explainInvisibleWorkbook({
			...running, elevated: false,
			registered: ['\\\\medarms01\\public\\IT\\Other.xlsx', 'C:\\Users\\me\\Book.xlsx']
		})!;
		assert.ok(!/elevat|administrator|integrity/i.test(m), 'we can see into Excel, so elevation is disproved');
		assert.ok(/2 workbooks are visible/.test(m), 'say how much we could see');
		assert.ok(/different path/i.test(m));
		assert.ok(/log/i.test(m), 'the names are in the log');
	});

	test('the log says HOW an open workbook was found, so a mapped-drive match is visible, not inferred', () => {
		// PQ-35's proof on a real share is this line reading exact-unc. The helper always reported it;
		// nothing printed it until now.
		assert.strictEqual(
			describeLiveMatch({ open: true, matchedHow: 'exact-unc', registeredAs: '\\\\medarms01\\public\\IT\\Book.xlsx' }),
			', found via exact-unc as \\\\medarms01\\public\\IT\\Book.xlsx');
		assert.strictEqual(describeLiveMatch({ open: true, matchedHow: 'exact-path' }), ', found via exact-path');
		assert.strictEqual(describeLiveMatch({ open: false, matchedHow: 'exact-unc' }), '', 'nothing was found, so nothing to describe');
		assert.strictEqual(describeLiveMatch({ open: true }), '', 'an older helper that does not report it');
	});

	test('visible workbooks outrank the helper being elevated', () => {
		// An elevated helper that can still SEE Excel's workbooks has proved there is no integrity
		// wall. The first version checked elevation first and blamed one anyway. (Codex review, PR #8.)
		const m = explainInvisibleWorkbook({ ...running, elevated: true, registered: ['C:\\Users\\me\\Other.xlsx'] })!;
		assert.ok(!/elevat|administrator|integrity/i.test(m), 'seeing into Excel disproves the wall');
		assert.ok(/1 workbook is visible/.test(m));
		assert.ok(/different path/i.test(m));
	});

	test('no evidence - an older helper, or a table the helper could not read - does not claim what is usual', () => {
		// `registered` absent is also what the helper sends when it FAILED to read the table. That must
		// not be mistaken for an empty table, which would blame an integrity wall nobody measured.
		const m = explainInvisibleWorkbook({ ...running, elevated: false })!;
		assert.ok(!/usually/i.test(m), 'we have no evidence either way, so do not rank the causes');
		assert.ok(/different path/i.test(m) && /administrator/i.test(m), 'name both possibilities');
	});
});

suite('Mapped network drives', function () {
	this.timeout(30_000);
	const helperDir = path.join(__dirname, '..', '..', 'resources', 'live-sync');

	test('the helper tries the UNC form after the exact path, before cloud URLs', () => {
		const src = fs.readFileSync(path.join(helperDir, 'excel-live-sync.ps1'), 'utf8');
		const exact = src.indexOf("how = 'exact-path'");
		const unc = src.indexOf('[NetworkPaths]::ToUnc(');
		const cloud = src.indexOf('ConvertTo-CloudUrl -LocalPath $FullPath');
		assert.ok(exact > 0 && unc > exact && cloud > unc, 'order must be exact, then UNC, then cloud');
	});

	test('the shipped C# still compiles, and ToUnc declines everything that is not a mapped drive', async function () {
		if (process.platform !== 'win32') { this.skip(); return; }

		// A compile error in RunningObjects.cs.txt would break EVERY live sync, not just network
		// ones, so compile the real file. A mapped drive cannot be created in CI without changing the
		// machine, and ToUnc's POSITIVE case has not run anywhere yet. What was verified by hand on
		// 2026-09-14 is only that Excel registered a P:\ workbook under \\medarms01\public in the ROT.
		const cs = path.join(helperDir, 'RunningObjects.cs.txt').replace(/'/g, "''");
		const script = [
			`Add-Type -TypeDefinition (Get-Content -Raw '${cs}') -ErrorAction Stop`,
			"$r = @('C:\\Windows\\win.ini', '\\\\server\\share\\x.xlsx', '', 'relative\\x.xlsx') | ForEach-Object { [string][NetworkPaths]::ToUnc($_) }",
			"Write-Output ('RESULT:' + ($r -join '|'))",
			// Names() returns NULL only when the table cannot be read. On a working machine it must be a
			// real array, even an empty one - otherwise null would mean something besides failure.
			"$n = [RunningObjects]::Names(); Write-Output ('NAMES:' + ($null -ne $n) + ':' + ($n -is [array]))",
		].join('; ');

		const out: string = await new Promise((resolve, reject) => {
			execFile('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', script], { windowsHide: true },
				(err, stdout, stderr) => (err ? reject(new Error(stderr || String(err))) : resolve(stdout)));
		});
		const line = out.split(/\r?\n/).find((l) => l.startsWith('RESULT:'));
		assert.ok(line, `helper C# did not compile or run: ${out}`);
		assert.strictEqual(line, 'RESULT:|||', 'local, UNC, empty and relative paths all have no second name');
		const names = out.split(/\r?\n/).find((l) => l.startsWith('NAMES:'));
		assert.strictEqual(names, 'NAMES:True:True', 'a readable table yields an array, so null is reserved for failure');
	});

	test('the shipped "registered" block reports an empty table as [] and a failed read as absent', async function () {
		if (process.platform !== 'win32') { this.skip(); return; }

		// Runs the EXACT block from excel-live-sync.ps1 - not a copy - against a table that is empty and
		// one that failed. PowerShell unrolls an empty array to $null the moment it passes through a
		// pipeline, so a harmless-looking refactor of this block would make "zero workbooks visible"
		// indistinguishable from "could not read". A review flagged that risk; measurement showed the
		// current block is correct; this keeps it that way.
		const src = fs.readFileSync(path.join(helperDir, 'excel-live-sync.ps1'), 'utf8');
		const start = src.indexOf('$registered = $null');
		const end = src.indexOf('Respond @{', start);
		assert.ok(start > 0 && end > start, 'the registered block moved - update this test to follow it');
		const block = src.slice(start, end);
		assert.ok(block.includes('[RunningObjects]::Names()'), 'the block no longer reads the ROT the way this test expects');

		const script = [
			'Add-Type -TypeDefinition \'public static class EmptyRot { public static string[] Names() { return new string[0]; } } public static class FailedRot { public static string[] Names() { return null; } }\'',
			...['EmptyRot', 'FailedRot'].map((cls) =>
				block.split('[RunningObjects]').join(`[${cls}]`) +
				`\nWrite-Output ('${cls}=' + (@{ registered = $registered } | ConvertTo-Json -Compress))`),
		].join('\n');

		const out: string = await new Promise((resolve, reject) => {
			execFile('powershell.exe', ['-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(script, 'utf16le').toString('base64')],
				{ windowsHide: true }, (err, stdout, stderr) => (err ? reject(new Error(stderr || String(err))) : resolve(stdout)));
		});
		const line = (p: string) => out.split(/\r?\n/).find((l) => l.startsWith(p + '='));
		assert.strictEqual(line('EmptyRot'), 'EmptyRot={"registered":[]}', `an empty table is evidence and must stay []: ${out}`);
		assert.strictEqual(line('FailedRot'), 'FailedRot={"registered":null}', `a failed read is no evidence and must stay absent: ${out}`);
	});
});

/*
 * PQ-37 - full replace on both write paths.
 *
 * The .m file is the queries in the workbook, so a query the file does not contain is DELETED.
 * This reversed the earlier 'report, never delete' behavior, which existed only on the live path
 * and made the outcome depend on whether Excel happened to have the workbook open.
 *
 * Deleting through COM needs a real Excel with a real workbook, which no CI runner has. So these
 * assert the SHAPE of the fix - the contract and the guard - the same way the UTF-8 tests above do.
 * The mechanism itself is proven on the bench, and the slice records where.
 */
suite('PQ-37: the .m file is authoritative', function () {
	const helper = path.join(__dirname, '..', '..', 'resources', 'live-sync', 'excel-live-sync.ps1');
	const src = () => fs.readFileSync(helper, 'utf8');

	test('the helper deletes workbook queries the payload does not contain', () => {
		const s = src();
		assert.ok(/\.Delete\(\)/.test(s), 'there must be a Delete call - without one nothing is removed');
		assert.ok(/\$removed\s*\+=/.test(s), 'every deletion must be recorded so the caller can name it');
		assert.ok(/removed\s*=\s*\$removed/.test(s), 'the removed list must come back in the response');
	});

	test('an empty payload deletes NOTHING, and a query named Keys does not hide the others', async function () {
		if (process.platform !== 'win32') { this.skip(); return; }
		// Runs the shipped block itself against stand-in queries, so it needs no Excel. A hashtable's
		// entries win over its properties: with a query named `Keys`, `$existing.Keys` is that query.
		const s = src();
		const start = s.indexOf('$wanted = @{}');
		const end = s.indexOf('Respond @{', start);
		assert.ok(start > 0 && end > start, 'the delete block moved - update this test to follow it');
		const run = async (...payload: string[]): Promise<{ deleted: string[]; removed: string[]; failures: string[] }> => {
			const script = [
				'function Invoke-WithRetry($b) { & $b }',
				'$failures = @(); $removed = @(); $script:deleted = @(); $existing = @{}',
				`$payload = @(${payload.map(n => `@{ name = '${n}' }`).join(',')})`,
				"foreach ($n in 'A', 'B', 'Keys', 'Count') {",
				'  $q = New-Object psobject -Property @{ Name = $n }',
				'  $q | Add-Member ScriptMethod Delete { $script:deleted += $this.Name }; $existing[$n] = $q }',
				s.slice(start, end),
				"'OUT:' + (@{ deleted = @($script:deleted | Sort-Object); removed = @($removed | Sort-Object); "
					+ 'failures = @($failures | ForEach-Object { $_.message }) } | ConvertTo-Json -Compress)'
			].join('\n');
			const out: string = await new Promise((resolve, reject) => {
				execFile('powershell.exe', ['-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(script, 'utf16le').toString('base64')],
					{ windowsHide: true }, (err, stdout, stderr) => (err ? reject(new Error(stderr || String(err))) : resolve(stdout)));
			});
			const line = out.split(/\r?\n/).find((l) => l.startsWith('OUT:'));
			assert.ok(line, `the block did not run: ${out}`);
			return JSON.parse(line.slice(4));
		};

		const empty = await run();
		assert.deepStrictEqual([empty.deleted, empty.removed], [[], []]);
		assert.match(empty.failures.join(), /Refusing to delete all 4 queries/);

		const some = await run('A', 'Count');
		assert.deepStrictEqual(some, { deleted: ['B', 'Keys'], removed: ['B', 'Keys'], failures: [] });
	});

	test('a busy Excel is retried, and any other error is not', async function () {
		if (process.platform !== 'win32') { this.skip(); return; }
		// Runs the shipped retry. It had never worked: comparing the error code threw an error itself.
		const s = src();
		const start = s.indexOf('$script:BusyHResults =');
		const end = s.indexOf('# POWERSHELL HIDES', start);
		assert.ok(start > 0 && end > start, 'the retry moved - update this test to follow it');
		const script = [
			s.slice(start, end),
			'function Start-Sleep { }',
			'function Try-It($hr, $times) { $script:calls = 0; try { $r = Invoke-WithRetry { $script:calls++; '
				+ 'if ($script:calls -le $times) { [Runtime.InteropServices.Marshal]::ThrowExceptionForHR($hr) }; "ok" } } '
				+ 'catch { $r = "failed" }; "$r/$script:calls" }',
			"'OUT:' + ((Try-It 0x80010001 2), (Try-It 0x8001010A 99), (Try-It 0x80004005 1) -join ' ')"
		].join('\n');
		const out: string = await new Promise((resolve, reject) => {
			execFile('powershell.exe', ['-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(script, 'utf16le').toString('base64')],
				{ windowsHide: true }, (err, stdout, stderr) => (err ? reject(new Error(stderr || String(err))) : resolve(stdout)));
		});
		assert.strictEqual(out.split(/\r?\n/).find(l => l.startsWith('OUT:')), 'OUT:ok/3 failed/5 failed/1');
	});

	test('deletion happens after the writes, so a failed delete cannot lose a good edit', () => {
		const s = src();
		const addIdx = s.indexOf('$book.Queries.Add(');
		const delIdx = s.indexOf('.Delete()');
		assert.ok(addIdx > -1 && delIdx > -1, 'both operations must exist to compare their order');
		assert.ok(delIdx > addIdx, 'deletes must run after updates and adds');
	});

	test('a delete that fails is a FAILURE, not a note', () => {
		// A query loaded to a table or the data model may refuse to delete. That leaves the workbook
		// disagreeing with the file, which is precisely the contract this slice exists to hold - so it
		// must turn ok=false rather than be logged and shrugged off.
		const s = src();
		assert.ok(
			/Could not delete/.test(s) && /\$failures\s*\+=[\s\S]{0,400}Could not delete/.test(s),
			'a failed delete must land in $failures, which is what clears ok'
		);
	});

	test('a malformed response degrades to no removals rather than undefined', () => {
		// The parse must not hand a caller `undefined` where it will read .length - the completion
		// message does exactly that.
		const ts = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'excelLive.ts'), 'utf8');
		assert.ok(
			/removed:\s*Array\.isArray\(r\.removed\)/.test(ts),
			'removed must be array-checked on the way in, like every other list in the response'
		);
	});
});

suite('PQ-38: finding workbooks in a synced OneDrive folder (#11)', function () {
	this.timeout(30_000);

	test('each kind of sync root maps to the URL Excel registers', async function () {
		if (process.platform !== 'win32') { this.skip(); return; }

		// Runs the shipped functions, lifted out of the helper by name, against sync roots copied from a
		// real machine that has both accounts (ids replaced).
		const src = fs.readFileSync(
			path.join(__dirname, '..', '..', 'resources', 'live-sync', 'excel-live-sync.ps1'), 'utf8');
		const fn = (name: string) => {
			const body = new RegExp(`^function ${name} \\{[\\s\\S]*?^\\}`, 'm').exec(src);
			assert.ok(body, `${name} is no longer in the helper`);
			return body[0];
		};
		const CID = '0123456789abcdef';
		const GUID = '11111111-2222-3333-4444-555555555555';
		const biz = 'https://contoso-my.sharepoint.com/personal/me_contoso_com/Documents';
		const root = (mount: string, url: string, cid: string) =>
			`[pscustomobject]@{ Mount = '${mount}'; Url = (Get-SyncRootUrl -UrlNamespace '${url}' -Cid '${cid}') }`;
		const cases: [string, string][] = [
			['D:\\OneDrive\\Folder\\Book.xlsm', `https://d.docs.live.net/${CID}/Folder/Book.xlsm`],
			// Business records LibraryType "personal" and a CID too, and must NOT get it appended.
			['D:\\OneDrive - Contoso\\Book.xlsx', `${biz}/Book.xlsx`],
			['D:\\OneDrive - Contoso\\Team\\Book.xlsx', 'https://contoso.sharepoint.com/sites/t/Shared Documents/Book.xlsx'],
			// "D:\OneDrive" is a prefix of this path and is not its parent folder.
			['D:\\OneDrive - Old Job\\Book.xlsx', ''],
			['C:\\Users\\me\\Book.xlsx', ''],
		];
		const script = [
			fn('Get-SyncRootUrl'), fn('ConvertTo-CloudUrl'),
			'$roots = @(',
			root('D:\\OneDrive - Contoso\\Team', 'https://contoso.sharepoint.com/sites/t/Shared Documents/', ''),
			root('D:\\OneDrive - Contoso', biz + '/', GUID),
			root('D:\\OneDrive', 'https://d.docs.live.net', CID),
			')',
			...cases.map(([p]) => `Write-Output ('=' + (ConvertTo-CloudUrl -LocalPath '${p}' -Roots $roots))`),
			`Write-Output ('=' + (Get-SyncRootUrl -UrlNamespace 'https://d.docs.live.net/${CID}' -Cid '${CID}'))`,
		].join('\n');
		const out: string = await new Promise((resolve, reject) => {
			execFile('powershell.exe', ['-NoProfile', '-NonInteractive', '-EncodedCommand', Buffer.from(script, 'utf16le').toString('base64')],
				{ windowsHide: true }, (err, stdout, stderr) => (err ? reject(new Error(stderr || String(err))) : resolve(stdout)));
		});
		const got = out.split(/\r?\n/).filter(l => l.startsWith('=')).map(l => l.slice(1));
		assert.deepStrictEqual(got, [...cases.map(c => c[1]), `https://d.docs.live.net/${CID}`]);
	});
});
