import * as assert from 'assert';
import * as fs from 'fs';
import * as path from 'path';
import JSZip from 'jszip';
import { planMetadata } from '../src/mashupMetadata';

/*
 * PQ-40. Whether Excel can READ the result is only provable in Excel - liveSync.integration.test.ts
 * does that. These cover the edits Excel would not complain about.
 */
suite('PQ-40: the workbook\'s query list follows its code', () => {
	let original: string;

	suiteSetup(async () => {
		const book = path.join(__dirname, '..', '..', 'test', 'fixtures', 'simple.xlsx');
		const zip = await JSZip.loadAsync(fs.readFileSync(book));
		for (const name of Object.keys(zip.files).filter(n => /^customXml\/item\d+\.xml$/.test(n))) {
			const raw = await zip.file(name)!.async('nodebuffer');
			const xml = raw[0] === 0xFF ? raw.subarray(2).toString('utf16le') : raw.toString('utf8');
			const found = /<DataMashup[^>]*>(.*?)<\/DataMashup>/s.exec(xml);
			if (found) { original = found[1]; }
		}
		assert.ok(original, 'the fixture must hold a DataMashup');
	});

	const plan = (base64: string, ...names: string[]) => {
		const p = planMetadata(base64, names);
		assert.ok(p, 'the metadata must be readable');
		return p;
	};

	test('an edit that adds and removes nothing keeps every byte', () => {
		const p = plan(original, 'StudentResults');
		assert.deepStrictEqual([p.removed, p.added], [[], []]);
		assert.strictEqual(p.apply(), original);
	});

	test('names Excel escapes survive being added and listed again', () => {
		const names = ['StudentResults', 'Umsätze', 'Sales (EU) & Co', 'It\'s 100% + a/b', '$& $1'];
		const added = plan(original, ...names);
		assert.deepStrictEqual(added.added, names.slice(1));
		const again = plan(added.apply(), ...names);
		assert.deepStrictEqual([again.removed, again.added], [[], []]);
	});

	test('add then remove returns the original, so nothing else in the file moved', () => {
		const added = plan(original, 'StudentResults', 'Extra').apply();
		assert.notStrictEqual(added, original);
		const back = plan(added, 'StudentResults');
		assert.deepStrictEqual(back.removed, ['Extra']);
		assert.strictEqual(back.apply(), original);
	});

	test('a removed query takes its steps with it', () => {
		const text = Buffer.from(plan(original, 'Other').apply(), 'base64').toString('utf8');
		assert.ok(Buffer.from(original, 'base64').toString('utf8').includes('Section1/StudentResults/Source'));
		assert.ok(!text.includes('Section1/StudentResults'));
	});

	test('a list that cannot be read says so instead of guessing', () => {
		for (const bad of ['', 'AAAA', original.slice(0, 400)]) {
			assert.strictEqual(planMetadata(bad, ['StudentResults']), undefined);
		}
	});
});
