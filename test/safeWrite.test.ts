import * as assert from 'assert';
import { execFileSync } from 'child_process';
import * as fs from 'fs';
import * as path from 'path';
import JSZip from 'jszip';
import * as vscode from 'vscode';
import { backUpWorkbook, replaceWorkbook, restoreWorkbook, WorkbookDamagedError } from '../src/safeWrite';
import { initTestConfig, cleanupTestConfig, testConfigUpdate } from './testUtils';

const repo = path.join(__dirname, '..', '..');
const OLD = Buffer.from('the old workbook');
const NEW = Buffer.from('the new workbook, which is longer');

suite('PQ-05: a workbook is replaced whole or not at all', () => {
	const dir = path.join(__dirname, 'temp-safe-write');
	const book = path.join(dir, 'Umsätze $1 & Co.xlsx');
	const realFs = require('fs');
	const patched: [string, unknown][] = [];
	const patch = (name: string, value: unknown) => { patched.push([name, realFs[name]]); realFs[name] = value; };

	setup(() => {
		fs.mkdirSync(dir, { recursive: true });
		fs.writeFileSync(book, OLD);
	});
	teardown(() => {
		while (patched.length) { const [name, value] = patched.pop()!; realFs[name] = value; }
		if (fs.existsSync(book)) { fs.chmodSync(book, 0o666); }
		fs.rmSync(dir, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
	});
	const onlyTheBook = () => assert.deepStrictEqual(fs.readdirSync(dir), [path.basename(book)]);

	test('the real swap works, and leaves nothing behind', async () => {
		assert.strictEqual(await replaceWorkbook(book, NEW, OLD, repo), undefined);
		assert.ok(fs.readFileSync(book).equals(NEW));
		onlyTheBook();
	});

	test('Windows: permissions and the downloaded-from-the-internet mark survive', async function () {
		if (process.platform !== 'win32') { this.skip(); }
		const mark = `${book}:Zone.Identifier`;
		fs.writeFileSync(mark, '[ZoneTransfer]\r\nZoneId=3\r\n');
		execFileSync('icacls', [book, '/grant', '*S-1-1-0:(R)']);
		// Not the /save form: that prints a security descriptor, but only to a file.
		const access = () => execFileSync('icacls', [book], { encoding: 'latin1' });
		const before = access();
		assert.strictEqual(await replaceWorkbook(book, NEW, OLD, repo), undefined);
		assert.ok(fs.readFileSync(book).equals(NEW));
		assert.ok(fs.readFileSync(mark, 'utf8').includes('ZoneId=3'));
		assert.strictEqual(access(), before);
	});

	test('Mac and Linux: the mode survives, and a link stays a link', async function () {
		if (process.platform === 'win32') { this.skip(); }
		const link = path.join(dir, 'link.xlsx');
		fs.symlinkSync(book, link);
		fs.chmodSync(book, 0o640);
		assert.strictEqual(await replaceWorkbook(link, NEW, OLD, repo), undefined);
		assert.ok(fs.readFileSync(book).equals(NEW));
		assert.strictEqual(fs.statSync(book).mode & 0o777, 0o640);
		assert.ok(fs.lstatSync(link).isSymbolicLink());
		fs.rmSync(link);
	});

	test('Mac and Linux: the access list survives', async function () {
		if (process.platform === 'win32') { this.skip(); }
		const mac = process.platform === 'darwin';
		const acl = (file = book) => mac
			? execFileSync('ls', ['-le', file], { encoding: 'utf8' }).split('\n').slice(1).join('\n')
			: execFileSync('getfacl', ['-cE', file], { encoding: 'utf8' });
		if (mac) { execFileSync('chmod', ['+a', 'everyone deny execute', book]); } else { execFileSync('setfacl', ['-m', 'u:12345:r,g::-', book]); }
		const before = acl();
		const plain = path.join(dir, 'plain.xlsx');
		fs.writeFileSync(plain, OLD);
		assert.notStrictEqual(acl(plain), before, 'a lost access list must be noticeable for this to test anything');
		fs.rmSync(plain);
		assert.match(before, mac ? /everyone deny execute/ : /user:12345:r--/);
		assert.strictEqual(await replaceWorkbook(book, NEW, OLD, repo), undefined);
		assert.ok(fs.readFileSync(book).equals(NEW));
		assert.strictEqual(acl(), before);
		onlyTheBook();
	});

	test('a read-only workbook is refused before anything is created', async () => {
		fs.chmodSync(book, 0o444);
		await assert.rejects(replaceWorkbook(book, NEW, OLD, repo));
		assert.ok(fs.readFileSync(book).equals(OLD));
		onlyTheBook();
	});

	test('a workbook somebody saved during the sync keeps their save', async () => {
		fs.writeFileSync(book, 'their work');
		await assert.rejects(replaceWorkbook(book, NEW, OLD, repo), /changed by something else/);
		assert.strictEqual(fs.readFileSync(book, 'utf8'), 'their work');
		onlyTheBook();
	});

	test('a save that lands while the real swap is starting is kept too', async () => {
		const THEIRS = Buffer.from('somebody else saved this just now');
		// Everything up to the start of the swap has already run by the time this returns.
		const sync = replaceWorkbook(book, NEW, OLD, repo);
		fs.writeFileSync(book, THEIRS);
		await assert.rejects(sync, /changed by something else/);
		assert.ok(fs.readFileSync(book).equals(THEIRS));
		onlyTheBook();
	});

	test('Mac and Linux: no copy of a private workbook is readable by others', async function () {
		if (process.platform === 'win32') { this.skip(); }
		fs.chmodSync(book, 0o600);
		let copy = '';
		await assert.rejects(replaceWorkbook(book, NEW, OLD, repo, async (temp, target) => {
			assert.strictEqual(fs.statSync(temp).mode & 0o077, 0, 'beside the workbook');
			fs.rmSync(target);
			fs.rmSync(temp);
			throw new Error('no swap');
		}), (e: Error) => { copy = / is at (.*)$/.exec(e.message)?.[1] ?? ''; return e instanceof WorkbookDamagedError; });
		assert.strictEqual(fs.statSync(copy).mode & 0o077, 0, 'the recovery copy');
		fs.rmSync(copy);
	});

	test('a full disk is noticed while the workbook is still whole', async () => {
		patch('writeSync', () => { throw new Error('ENOSPC'); });
		await assert.rejects(replaceWorkbook(book, NEW, OLD, repo), /ENOSPC/);
		assert.ok(fs.readFileSync(book).equals(OLD));
		onlyTheBook();
	});

	test('no swap: written in place, and says why', async () => {
		const why = await replaceWorkbook(book, NEW, OLD, repo, async () => { throw new Error('no swap here'); });
		assert.strictEqual(why, 'no swap here');
		assert.ok(fs.readFileSync(book).equals(NEW));
		onlyTheBook();
	});

	test('no temporary file allowed: written in place', async () => {
		const write = fs.writeFileSync;
		patch('writeFileSync', (file: string, ...rest: [string]) => {
			if (String(file).endsWith('.tmp')) { throw new Error('EACCES'); }
			write(file, ...rest);
		});
		assert.match(await replaceWorkbook(book, NEW, OLD, repo) ?? '', /EACCES/);
		assert.ok(fs.readFileSync(book).equals(NEW));
	});

	test('a swap that worked but reported failure is a success', async () => {
		assert.strictEqual(await replaceWorkbook(book, NEW, OLD, repo, async (temp, target) => {
			fs.renameSync(temp, target);
			throw new Error('timed out');
		}), undefined);
		assert.ok(fs.readFileSync(book).equals(NEW));
	});

	test('a swap that left no workbook is finished', async () => {
		assert.strictEqual(await replaceWorkbook(book, NEW, OLD, repo, async (_temp, target) => {
			fs.rmSync(target);
			throw new Error('ERROR_UNABLE_TO_MOVE_REPLACEMENT');
		}), undefined);
		assert.ok(fs.readFileSync(book).equals(NEW));
		onlyTheBook();
	});

	test('a workbook that vanished and cannot be put back leaves a complete copy, and can be restored', async () => {
		let copy = '';
		await assert.rejects(replaceWorkbook(book, NEW, OLD, repo, async (_temp, target) => {
			fs.rmSync(target);
			patch('renameSync', () => { throw new Error('the network drive went away'); });
			throw new Error('no swap');
		}), (e: Error) => {
			copy = / is at (.*)$/.exec(e.message)?.[1] ?? '';
			return e instanceof WorkbookDamagedError;
		});
		assert.ok(fs.readFileSync(copy).equals(NEW));
		restoreWorkbook(copy, book);
		assert.ok(fs.readFileSync(book).equals(NEW));
	});

	test('a damaged workbook is reported as damaged even when no copy can be saved', async () => {
		await assert.rejects(replaceWorkbook(book, NEW, OLD, repo, async (temp, target) => {
			fs.rmSync(target);
			fs.rmSync(temp);
			patch('writeFileSync', () => { throw new Error('ENOSPC'); });
			throw new Error('no swap');
		}), (e: Error) => e instanceof WorkbookDamagedError && /still in your \.m file/.test(e.message));
	});

	test('a temporary file that cannot be deleted does not fail a finished sync', async () => {
		patch('rmSync', () => { throw new Error('EPERM'); });
		assert.strictEqual(await replaceWorkbook(book, NEW, OLD, repo, async () => { throw new Error('no swap'); }), 'no swap');
		assert.ok(fs.readFileSync(book).equals(NEW));
	});

	/** Swapping fails, then the next `good` writes stop halfway and later ones behave as `after` says. */
	const breakInPlace = (forever: boolean) => async () => {
		const write = fs.writeSync as (...a: unknown[]) => number;
		let calls = 0;
		patch('writeSync', (fd: number, bytes: Buffer, at: number) => {
			if (++calls === 1) { return write(fd, bytes, at, 5, at); }
			if (calls === 2 || forever) { throw new Error('the network drive went away'); }
			return write(fd, bytes, at, bytes.length - at, at);
		});
		throw new Error('no swap');
	};

	test('an in-place write that breaks halfway puts the original back', async () => {
		await assert.rejects(replaceWorkbook(book, NEW, OLD, repo, breakInPlace(false)),
			(e: Error) => /went away/.test(e.message) && !(e instanceof WorkbookDamagedError));
		assert.ok(fs.readFileSync(book).equals(OLD));
		onlyTheBook();
	});

	test('if even that fails, it says so and keeps a complete copy', async () => {
		let copy = '';
		await assert.rejects(replaceWorkbook(book, NEW, OLD, repo, breakInPlace(true)), (e: Error) => {
			copy = / is at (.*)$/.exec(e.message)?.[1] ?? '';
			return e instanceof WorkbookDamagedError;
		});
		assert.ok(!fs.readFileSync(book).equals(OLD), 'the workbook must really be broken for this to test anything');
		assert.ok(fs.readFileSync(copy).equals(NEW));
		while (patched.length) { const [name, value] = patched.pop()!; realFs[name] = value; }
		restoreWorkbook(copy, book);
		assert.ok(fs.readFileSync(book).equals(NEW));
	});

	test('a workbook that was never touched is not called damaged', async () => {
		await assert.rejects(replaceWorkbook(book, NEW, OLD, repo, async () => {
			fs.chmodSync(book, 0o444);
			throw new Error('no swap');
		}), (e: Error) => !(e instanceof WorkbookDamagedError));
		assert.ok(fs.readFileSync(book).equals(OLD));
	});

	test('a backup that cannot be finished does not exist', () => {
		patch('copyFileSync', (_from: string, to: string) => { fs.writeFileSync(to, 'half'); throw new Error('ENOSPC'); });
		assert.throws(() => backUpWorkbook(book, `${book}.backup.now`), /ENOSPC/);
		onlyTheBook();
	});
});

suite('PQ-06: a closed-file sync changes the queries and nothing else', () => {
	const dir = path.join(__dirname, 'temp-round-trip');
	const showError = vscode.window.showErrorMessage;
	let errors: string[] = [];

	suiteSetup(() => { initTestConfig(); });
	suiteTeardown(() => { cleanupTestConfig(); });
	setup(async () => {
		fs.mkdirSync(dir, { recursive: true });
		await testConfigUpdate('backup.location', 'sameFolder');
		errors = [];
		(vscode.window as { showErrorMessage: unknown }).showErrorMessage = async (m: string) => { errors.push(m); };
	});
	teardown(() => {
		(vscode.window as { showErrorMessage: unknown }).showErrorMessage = showError;
		fs.rmSync(dir, { recursive: true, force: true, maxRetries: 10, retryDelay: 100 });
	});

	const isMashup = (part: Buffer) =>
		/<DataMashup[^>]*>[^<]/.test(part[0] === 0xFF ? part.subarray(2).toString('utf16le') : part.toString('utf8'));
	const read = async (file: string) => {
		const zip = await JSZip.loadAsync(fs.readFileSync(file), { checkCRC32: true });
		const parts = new Map<string, Buffer>();
		for (const name of Object.keys(zip.files)) { parts.set(name, await zip.files[name].async('nodebuffer')); }
		const mashup = [...parts].filter(([name, part]) => name.startsWith('customXml/item') && isMashup(part));
		assert.strictEqual(mashup.length, 1);
		return { parts, where: mashup[0][0] };
	};
	const extract = async (book: string) => {
		await vscode.commands.executeCommand('excel-power-query-editor.extractFromExcel', vscode.Uri.file(book));
		return fs.readFileSync(`${book}_PowerQuery.m`, 'utf8');
	};
	const code = (m: string) => m.slice(m.search(/^section /m)).trim();
	/** Extract, edit, sync, through the real commands. Returns the M that was synced. */
	const edit = async (book: string, change: (m: string) => string) => {
		const edited = change(await extract(book));
		const m = `${book}_PowerQuery.m`;
		fs.writeFileSync(m, edited);
		await vscode.commands.executeCommand('excel-power-query-editor.syncToExcel', vscode.Uri.file(m));
		fs.rmSync(m);
		return code(edited);
	};
	const copy = (fixture: string) => {
		const book = path.join(dir, fixture);
		fs.copyFileSync(path.join(repo, 'test', 'fixtures', fixture), book);
		return book;
	};

	for (const fixture of ['simple.xlsx', 'complex.xlsm', 'binary.xlsb']) {
		test(`${fixture}: every other part is identical, byte for byte`, async () => {
			const book = copy(fixture);
			const before = await read(book);
			const size = fs.statSync(book).size;
			const synced = await edit(book, m => `${m.trimEnd()}\n\nshared Added = "PQ-06";\n`);
			assert.deepStrictEqual(errors, []);

			const after = await read(book);
			assert.strictEqual(after.where, before.where);
			assert.ok(synced.endsWith('shared Added = "PQ-06";'));
			assert.strictEqual(code(await extract(book)), synced);
			assert.deepStrictEqual([...after.parts.keys()], [...before.parts.keys()], 'the same parts in the same order');
			const changed = [...before.parts.keys()].filter(n => !after.parts.get(n)!.equals(before.parts.get(n)!));
			assert.deepStrictEqual(changed, [before.where]);
			// The fixtures are stored uncompressed, so a compressed result is far smaller.
			assert.ok(fs.statSync(book).size < size / 2, 'the workbook must be written compressed');
			assert.deepStrictEqual(fs.readdirSync(dir).filter(n => n.endsWith('.tmp')), []);
		});
	}

	test('if the backup cannot be made, the workbook is not touched and nothing offers to restore it', async () => {
		const book = copy('simple.xlsx');
		const before = fs.readFileSync(book);
		fs.writeFileSync(path.join(dir, 'a-file'), '');
		await testConfigUpdate('backup.location', 'custom');
		await testConfigUpdate('backup.customPath', path.join(dir, 'a-file', 'backups'));
		await edit(book, m => `${m.trimEnd()}\n\nshared Added = 1;\n`);
		assert.ok(fs.readFileSync(book).equals(before));
		assert.strictEqual(errors.length, 1, errors.join(' | '));
		assert.ok(!/DataMashup format/.test(errors[0]), errors[0]);
	});
});
