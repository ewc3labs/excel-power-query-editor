import { execFile } from 'child_process';
import { createHash, randomBytes } from 'crypto';
import * as fs from 'fs';
import * as os from 'os';
import * as path from 'path';

/*
 * PQ-05. The only code that writes a workbook on disk.
 *
 * A workbook written in place is broken from the first byte until the last, so a crash or a dropped
 * network drive in between leaves a file Excel cannot open. Here the new workbook is finished and
 * checked beside the old one, then swapped in.
 */

/** The workbook may be incomplete. Any other error from this module means it was not changed. */
export class WorkbookDamagedError extends Error {}

/** How the swap is done. Replaceable so the tests can make it fail partway. */
export type Swap = (temp: string, target: string) => Promise<void>;

// `.tmp`, which OneDrive does not upload, in the same folder, because a swap cannot cross drives.
const tempBeside = (file: string): string => `${file}.epqe-${randomBytes(4).toString('hex')}.tmp`;

/** Write through an existing file, so that its permissions and everything else about it are kept. */
function writeThrough(file: string, bytes: Buffer): void {
	const fd = fs.openSync(file, 'r+');
	try {
		for (let at = 0; at < bytes.length;) { at += fs.writeSync(fd, bytes, at, bytes.length - at, at); }
		fs.ftruncateSync(fd, bytes.length);
		fs.fsyncSync(fd);
	} finally {
		fs.closeSync(fd);
	}
	if (!fs.readFileSync(file).equals(bytes)) { throw new Error(`${path.basename(file)} did not read back as written`); }
}

function holds(file: string, bytes: Buffer): boolean {
	try { return fs.readFileSync(file).equals(bytes); } catch { return false; }
}

/** A leftover temporary file is untidy. It must never turn a finished write into a failure. */
function discard(temp: string): void {
	try { fs.rmSync(temp, { force: true, maxRetries: 5, retryDelay: 100 }); } catch { /* left behind */ }
}

/** The real swap. It checks for `original` again at the last moment, because starting it takes a while. */
function swapWith(extensionPath: string | undefined, original: Buffer): Swap {
	if (process.platform !== 'win32') {
		return async (temp, target) => {
			const [was, now] = [fs.statSync(target), fs.statSync(temp)];
			// A rename makes the file ours. In a shared folder that takes it from its owner.
			if (was.uid !== now.uid || was.gid !== now.gid) { throw new Error('the workbook has another owner'); }
			// A rename also drops the workbook's access list, which can let more people read it. `cp -p`
			// carries that over on both systems, and Node cannot. It copies the contents too, so the
			// new ones go back in afterwards.
			const bytes = fs.readFileSync(temp);
			await new Promise<void>((resolve, reject) => execFile('cp', ['-p', target, temp], { timeout: 30_000 },
				(error, _stdout, stderr) => error ? reject(new Error(stderr.trim() || error.message)) : resolve()));
			writeThrough(temp, bytes);
			if (!holds(target, original)) { throw new Error('the workbook was changed by something else'); }
			fs.renameSync(temp, target);
		};
	}
	return (temp, target) => new Promise((resolve, reject) => {
		if (!extensionPath) { reject(new Error('the extension folder is unknown')); return; }
		execFile('powershell.exe',
			['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass',
				'-File', path.join(extensionPath, 'resources', 'safe-write', 'replace-file.ps1'),
				'-Source', temp, '-Target', target,
				'-OriginalSha256', createHash('sha256').update(original).digest('hex')],
			{ timeout: 30_000, windowsHide: true },
			(error, _stdout, stderr) => error ? reject(new Error(stderr.trim() || error.message)) : resolve());
	});
}

/**
 * Replace a workbook's contents: all of it or none of it.
 *
 * `original` is what the caller read and based `bytes` on. If the file no longer matches, somebody
 * saved it in between, and writing would silently discard their work.
 *
 * Returns why the swap was not possible when the workbook had to be written in place instead.
 */
export async function replaceWorkbook(
	workbook: string, bytes: Buffer, original: Buffer, extensionPath: string | undefined,
	swap: Swap = swapWith(extensionPath, original)
): Promise<string | undefined> {
	const target = fs.realpathSync(workbook);  // swapping over a link would replace the link
	const name = path.basename(target);
	// Fails if the file is locked or read-only, before anything has been created.
	fs.closeSync(fs.openSync(target, 'r+'));

	const temp = tempBeside(target);
	let why: string | undefined;
	let keepTemp = false;
	/** Keep a complete workbook on disk if at all possible, and tell the user where. */
	const damaged = (what: string, e: unknown): WorkbookDamagedError => {
		let copy = temp;
		keepTemp = holds(temp, bytes);
		if (!keepTemp) {
			copy = path.join(os.tmpdir(), path.basename(temp));
			// If this fails too, the caller must still learn that the workbook is damaged, or it
			// would not offer the backup.
			try { fs.writeFileSync(copy, bytes, { flag: 'wx', mode: 0o600 }); } catch { discard(copy); copy = ''; }
		}
		return new WorkbookDamagedError(`${name} ${what} (${(e as Error).message}). ` + (copy
			? `A complete copy with your changes is at ${copy}`
			: 'No copy with your changes could be saved, but they are still in your .m file'));
	};
	try {
		try {
			fs.writeFileSync(temp, '', { flag: 'wx', mode: 0o600 });  // private until the swap copies the real access
		} catch (e) {
			// Some shares let you change a file but not create one.
			why = `no temporary file could be created: ${(e as Error).message}`;
		}
		// Outside that catch: if the disk is full, writing in place would fail too, but halfway.
		if (why === undefined) { writeThrough(temp, bytes); }

		// The real swap checks this once more, just before it replaces the file.
		if (!fs.readFileSync(target).equals(original)) {
			throw new Error(`${name} was changed by something else during the sync. It was not changed by the sync; try again`);
		}

		if (why === undefined) {
			try { await swap(temp, target); } catch (e) { why = (e as Error).message; }
			// Believe the file, not the exit code: a swap can report failure after doing its work, and
			// ReplaceFile has one failure that leaves no workbook at all.
			let now: Buffer;
			try {
				if (!fs.existsSync(target)) { fs.renameSync(temp, target); }
				now = fs.readFileSync(target);
			} catch (e) {
				throw damaged('could not be read after it was written', e);
			}
			if (now.equals(bytes)) { return undefined; }
			if (!now.equals(original)) { throw new Error(`${name} was changed by something else during the sync`); }
			why ??= 'the swap had no effect';
		}

		try {
			writeThrough(target, bytes);
		} catch (e) {
			// If it could not even be opened, nothing was written and there is nothing to put back.
			if (holds(target, original)) { throw e; }
			try {
				writeThrough(target, original);
			} catch {
				throw damaged('was only partly written', e);
			}
			throw e;
		}
		return why;
	} finally {
		if (!keepTemp) { discard(temp); }
	}
}

/** Copy a workbook to `backup`, which either ends up complete or does not exist. */
export function backUpWorkbook(workbook: string, backup: string): void {
	fs.mkdirSync(path.dirname(backup), { recursive: true });
	const temp = tempBeside(backup);
	try {
		fs.copyFileSync(workbook, temp);
		fs.renameSync(temp, backup);
	} finally {
		discard(temp);
	}
}

/** Put a backup's contents back, after a WorkbookDamagedError. */
export function restoreWorkbook(backup: string, workbook: string): void {
	if (fs.existsSync(workbook)) { writeThrough(workbook, fs.readFileSync(backup)); } else { fs.copyFileSync(backup, workbook); }
}
