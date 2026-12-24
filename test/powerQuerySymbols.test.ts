import * as assert from 'assert';
import * as fs from 'fs';
import * as path from 'path';
import * as vscode from 'vscode';
import {
	registerExcelSymbols,
	unregisterExcelSymbols,
	explainRegistration,
	watchForPowerQueryExtension,
	namesLegacySymbolsDir,
	findLegacyLeftovers,
	removeLegacySymbolDirectories
} from '../src/powerQuerySymbols';

/**
 * The Power Query extension is a SEPARATE extension that we do not depend on and cannot require.
 * It may be absent, present, older than the API, or installed halfway through a session.
 *
 * The test host runs with only this extension loaded, so `powerquery.vscode-powerquery` is
 * genuinely absent here - which makes this suite a real test of the not-installed path rather than
 * a simulated one. When run in a development host that DOES have it, the same tests assert the
 * successful path instead. Both are checked below rather than assumed.
 */
suite('Excel symbols', function () {
	this.timeout(20_000);

	const extensionPath = path.join(__dirname, '..', '..');
	const powerQueryPresent = vscode.extensions.getExtension('powerquery.vscode-powerquery') !== undefined;
	const noop = () => { /* the tests assert on the result, not the log */ };

	suiteSetup(() => {
		console.log(`    [Power Query extension ${powerQueryPresent ? 'IS' : 'is NOT'} installed here]`);
	});

	test('the symbols we ship are well formed and match what the language service expects', () => {
		const file = path.join(extensionPath, 'resources', 'symbols', 'excel-pq-symbols.json');
		assert.ok(fs.existsSync(file), 'the symbols file must ship');

		const symbols = JSON.parse(fs.readFileSync(file, 'utf8'));
		assert.ok(Array.isArray(symbols) && symbols.length > 0, 'must be a non-empty array');

		// The shape was checked against the entry the language server holds for Excel.Workbook.
		// completionItemKind and type - NOT completionItemType/dataType, which an older revision
		// of the API declaration suggested.
		for (const s of symbols) {
			assert.ok(typeof s.name === 'string' && s.name.length > 0, 'every symbol needs a name');
			assert.ok('completionItemKind' in s, `${s.name} needs completionItemKind`);
			assert.ok('type' in s, `${s.name} needs type`);
			assert.ok('documentation' in s, `${s.name} needs documentation`);
		}

		// The reason this file exists at all.
		assert.ok(symbols.some((s: { name: string }) => s.name === 'Excel.CurrentWorkbook'),
			'Excel.CurrentWorkbook is the symbol the language service does not ship');
	});

	test('registering never throws, whether or not Power Query is installed', async () => {
		const result = await registerExcelSymbols(extensionPath, noop);
		assert.strictEqual(typeof result.ok, 'boolean');

		if (!powerQueryPresent) {
			assert.strictEqual(result.ok, false, 'cannot register without the extension');
			assert.strictEqual(result.reason, 'power-query-extension-not-installed');
		} else if (result.ok) {
			assert.ok(result.count > 0, 'a successful registration hands over symbols');
		}
	});

	test('a missing Power Query extension is explained, not reported as a fault', () => {
		const message = explainRegistration({
			ok: false, count: 0, reason: 'power-query-extension-not-installed'
		});
		assert.ok(/install the power query/i.test(message),
			'the message should tell the user what to do, not what failed');
		assert.ok(!/error|failed/i.test(message),
			'not having an optional extension is not an error');
	});

	test('an outdated Power Query extension is explained too', () => {
		const message = explainRegistration({ ok: false, count: 0, reason: 'api-not-available' });
		assert.ok(/update/i.test(message), 'tell them the actionable thing');
	});

	test('unregistering is safe when there is nothing to unregister', async () => {
		// Runs on deactivate, possibly with the Power Query extension already gone.
		await unregisterExcelSymbols();
		await unregisterExcelSymbols();
	});

	test('the watcher can be created and disposed without a Power Query extension', () => {
		const watcher = watchForPowerQueryExtension(extensionPath, noop);
		assert.ok(watcher, 'a disposable is returned');
		watcher.dispose();
		// Disposing twice is what happens if activation fails halfway.
		watcher.dispose();
	});

	test('a bad extension path is reported, not thrown', async () => {
		const result = await registerExcelSymbols(
			path.join(extensionPath, 'no-such-directory-' + Date.now()), noop
		);
		assert.strictEqual(result.ok, false);
		assert.ok(result.reason, 'a reason the caller can log');
		if (powerQueryPresent) {
			assert.ok(/symbols-unreadable/.test(result.reason!),
				'with the extension present, the failure should be about the missing file');
		}
	});
});

/*
 * FIX-2 - the leftovers from the file-based symbols version.
 *
 * THE BUG THESE GUARD. The old version wrote `excel-pq-symbols/` to disk and appended that folder
 * to `powerquery.client.additionalSymbolsDirectories`. Upgrading removed neither. We reported it,
 * revealed the folder, and the user deleted it - at which point the setting entry we left behind
 * pointed at nothing, and the Power Query extension reported EntryNotFound on EVERY window reload.
 *
 * Two things made that invisible:
 *
 *  1. the matcher stripped only forward slashes, so a Windows path ending in a backslash - the
 *     shape VS Code writes - was never recognised as ours at all;
 *  2. the notice was suppressed after one dismissal, while the error repeated forever.
 */
suite('FIX-2: legacy symbols leftovers', () => {
	// Built without a single escape, so the intent is readable and nothing depends on how this file
	// is encoded.
	const BS = String.fromCharCode(92);

	test('a Windows path with a trailing backslash IS recognised - the bug that hid this', () => {
		assert.ok(namesLegacySymbolsDir('C:' + BS + 'DEV' + BS + '.vscode' + BS + 'excel-pq-symbols' + BS),
			'this is the shape VS Code writes, and the old regex did not match it');
	});

	test('both separators, with and without a trailing one', () => {
		for (const p of [
			'C:/DEV/.vscode/excel-pq-symbols',
			'C:/DEV/.vscode/excel-pq-symbols/',
			'C:' + BS + 'DEV' + BS + '.vscode' + BS + 'excel-pq-symbols',
			'  C:/DEV/.vscode/excel-pq-symbols  '
		]) {
			assert.ok(namesLegacySymbolsDir(p), `should match: ${p}`);
		}
	});

	test('case does not decide it, because Windows paths do not care', () => {
		assert.ok(namesLegacySymbolsDir('C:/DEV/.vscode/Excel-PQ-Symbols'));
	});

	test("somebody else's symbols folder is NEVER ours to remove", () => {
		// The single most important negative case: this function decides what gets deleted from a
		// user's settings, and a false positive takes away a directory they configured themselves.
		for (const p of [
			'C:/DEV/my-own-symbols',
			'C:/DEV/excel-pq-symbols-backup',
			'C:/DEV/.vscode/excel-pq-symbols/nested',
			'C:/excel-pq-symbols.json',
			'',
			'   '
		]) {
			assert.ok(!namesLegacySymbolsDir(p), `must NOT match: ${JSON.stringify(p)}`);
		}
	});

	test('a non-string entry cannot crash the check', () => {
		// settings.json is user-editable, so the array can hold anything at all.
		for (const v of [undefined, null, 42, {}, [], true]) {
			assert.strictEqual(namesLegacySymbolsDir(v), false, `${JSON.stringify(v)}`);
		}
	});

	test('a dead path is reported separately from a stale one', () => {
		// The distinction the old code did not make: `deadSettingPaths` is the subset whose folder is
		// gone, and only that subset produces the reload error.
		const found = findLegacyLeftovers();
		assert.ok(Array.isArray(found.deadSettingPaths), 'the field must always be present');
		for (const p of found.deadSettingPaths) {
			assert.ok(namesLegacySymbolsDir(p), 'only our own folders may be listed as removable');
			assert.ok(!fs.existsSync(p), 'a path reported dead must really be absent');
		}
		if (found.deadSettingPaths.length > 0) {
			assert.ok(found.settingStillPoints, 'a dead path is also a path the setting names');
		}
	});

	// A stand-in for one settings file. VS Code will not write a setting that no installed extension
	// declares, and this host has no Power Query extension - so going through the real configuration
	// threw, was caught, and passed without checking anything.
	const fakeScope = (label: string, value: unknown, fail = false) => {
		const scope = {
			label, value, writes: [] as unknown[],
			update: async (v: unknown[] | undefined) => {
				if (fail) { throw new Error('read-only'); }
				scope.writes.push(v);
			}
		};
		return scope;
	};
	const mine = 'C:' + BS + 'x' + BS + '.vscode' + BS + 'excel-pq-symbols';

	test('removal takes OUR entry and leaves everyone else alone', async () => {
		const scope = fakeScope('user', ['C:/first', mine, 'C:/last']);
		const result = await removeLegacySymbolDirectories(() => [scope]);
		assert.deepStrictEqual(scope.writes, [['C:/first', 'C:/last']]);
		assert.deepStrictEqual(result, { removed: [mine], scopes: ['user'], failures: [] });
	});

	test('an emptied list is UNSET, not left as an empty array', async () => {
		const scope = fakeScope('workspace', [mine]);
		await removeLegacySymbolDirectories(() => [scope]);
		assert.deepStrictEqual(scope.writes, [undefined]);
	});

	test('every settings file is cleaned, and one that cannot be written does not stop the rest', async () => {
		const scopes = [
			fakeScope('user', undefined),
			fakeScope('workspace', [mine]),
			fakeScope('folder:a', [mine], true),
			fakeScope('folder:b', [mine, 'C:/theirs']),
			fakeScope('folder:c', ['C:/theirs']),
		];
		const result = await removeLegacySymbolDirectories(() => scopes);
		assert.deepStrictEqual(result.scopes, ['workspace', 'folder:b']);
		assert.deepStrictEqual(result.failures, [{ scope: 'folder:a', message: 'read-only' }]);
		assert.deepStrictEqual(scopes[4].writes, [], 'a file without our entry must not be rewritten');
	});

	test('removing is safe to call when there is nothing to remove', async () => {
		// The test host has no legacy entry, so this is the no-op path - and it must neither throw
		// nor report having changed a setting it did not touch.
		const before = vscode.workspace.getConfiguration('powerquery.client')
			.get<string[]>('additionalSymbolsDirectories');
		const result = await removeLegacySymbolDirectories();
		assert.deepStrictEqual(result.removed, []);
		assert.deepStrictEqual(result.scopes, []);
		const after = vscode.workspace.getConfiguration('powerquery.client')
			.get<string[]>('additionalSymbolsDirectories');
		assert.deepStrictEqual(after, before, 'a no-op must not rewrite the setting');
	});
});
