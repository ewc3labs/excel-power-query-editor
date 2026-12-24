import * as assert from 'assert';
import * as fs from 'fs';
import * as path from 'path';
import { parseSection, buildSection, detectEol, diffQueries, formatName, explainUnsafeSection } from '../src/mSection';

/**
 * The section document is the unit the extension reads and writes on disk. Excel's object model
 * works one query at a time. Live sync stands or falls on translating between the two without
 * changing a byte of anyone's M, so these tests are mostly about losslessness.
 */
suite('M section documents', () => {

	const fixture = (name: string) =>
		fs.readFileSync(path.join(__dirname, '..', '..', 'test', 'fixtures', 'expected', name), 'utf8');

	suite('parsing', () => {
		test('finds every query in a multi-query document', () => {
			const sec = parseSection(fixture('complex_FinalTable.m'));
			assert.deepStrictEqual(sec.queries.map(q => q.name),
				['fGetNamedRange', 'RawInput', 'FinalTable']);
		});

		test('keeps the header, including extraction comments', () => {
			const sec = parseSection(fixture('simple_StudentResults.m'));
			assert.ok(sec.header.includes('section Section1;'), 'section line belongs to the header');
			assert.ok(!sec.header.includes('shared '), 'header stops at the first binding');
		});

		test('an expression carries no trailing semicolon - that is what Excel wants', () => {
			const sec = parseSection(fixture('simple_StudentResults.m'));
			const expr = sec.queries[0].expression;
			assert.ok(!expr.trimEnd().endsWith(';'), 'expression must not end in the binding terminator');
			assert.ok(expr.startsWith('let'), 'expression starts at the M, not the whitespace');
		});

		test('a document with no bindings is not an error', () => {
			const sec = parseSection('// just a comment\r\nsection Section1;\r\n');
			assert.strictEqual(sec.queries.length, 0);
			assert.ok(sec.header.length > 0);
		});

		test('reads #"quoted names" and unescapes them', () => {
			const sec = parseSection('section Section1;\r\n\r\nshared #"Sales By Region" = let x = 1 in x;\r\n');
			assert.strictEqual(sec.queries[0].name, 'Sales By Region');
			assert.strictEqual(sec.queries[0].quoted, true);
		});

		test('does not mistake the word shared inside an expression for a binding', () => {
			const doc = 'section Section1;\r\n\r\nshared Real = let\r\n    note = "shared Fake = 1",\r\n' +
				'    // shared AlsoFake = 2\r\n    out = note\r\nin\r\n    out;\r\n';
			const sec = parseSection(doc);
			assert.deepStrictEqual(sec.queries.map(q => q.name), ['Real'],
				'only the top-level binding counts');
		});
	});

	suite('lexical state - expression contents are not structure', () => {
		test('a shared binding inside a BLOCK COMMENT is not a query', () => {
			const doc = [
				'section Section1;',
				'',
				'shared Real = let',
				'    x = 1,',
				'    /*',
				'shared Fake = 666;',
				'    */',
				'    y = 2',
				'in',
				'    y;',
				''
			].join('\n');

			const sec = parseSection(doc);
			assert.deepStrictEqual(sec.queries.map(q => q.name), ['Real'],
				'a commented-out binding must not become a workbook query');
			assert.ok(sec.queries[0].expression.includes('shared Fake'),
				'and it must still be carried inside the expression, verbatim');
		});

		test('a shared binding inside a STRING is not a query', () => {
			const doc = [
				'section Section1;',
				'',
				'shared Real = let',
				'    note = "',
				'shared Fake = 666;',
				'",',
				'    y = 2',
				'in',
				'    y;',
				''
			].join('\n');

			assert.deepStrictEqual(parseSection(doc).queries.map(q => q.name), ['Real']);
		});

		test('a shared binding inside a LINE COMMENT is not a query', () => {
			const doc = 'section Section1;\n\nshared Real = 1;\n// shared Fake = 2;\n';
			assert.deepStrictEqual(parseSection(doc).queries.map(q => q.name), ['Real']);
		});

		test('a semicolon inside a string does not terminate the binding', () => {
			const doc = 'section Section1;\n\nshared Real = "a; b";\n';
			const sec = parseSection(doc);
			assert.strictEqual(sec.queries[0].expression, '"a; b"');
		});

		test('a quoted #"name" containing a semicolon is handled', () => {
			const doc = 'section Section1;\n\nshared #"odd; name" = 1;\n';
			const sec = parseSection(doc);
			assert.deepStrictEqual(sec.queries.map(q => q.name), ['odd; name']);
			assert.strictEqual(sec.queries[0].expression, '1');
		});
	});

	suite('comments between bindings', () => {
		const DOC = [
			'section Section1;',
			'',
			'shared A = 1;',
			'',
			'// here is why B is weird',
			'shared B = 2;',
			''
		].join('\n');

		test('the comment is NOT folded into the previous expression', () => {
			const sec = parseSection(DOC);
			assert.strictEqual(sec.queries[0].expression, '1',
				'A ended at its own semicolon, not at the next binding');
		});

		test('both queries are found', () => {
			assert.deepStrictEqual(parseSection(DOC).queries.map(q => q.name), ['A', 'B']);
		});

		test('the comment survives a round trip', () => {
			const rebuilt = buildSection(parseSection(DOC), detectEol(DOC));
			assert.strictEqual(rebuilt, DOC, 'a comment about a query belongs to the document');
		});
	});

	suite('round trips - the invariant live sync depends on', () => {
		for (const name of ['simple_StudentResults.m', 'complex_FinalTable.m', 'binary_FinalTable.m']) {
			test(`${name} rebuilds byte for byte`, () => {
				const doc = fixture(name);
				assert.strictEqual(buildSection(parseSection(doc), detectEol(doc)), doc);
			});
		}

		test('a semicolon on its own line stays on its own line', () => {
			// Real extracted documents write it both ways. Tidying somebody's formatting is drift.
			const doc = 'section Section1;\r\n\r\nshared A = let x = 1 in x\r\n;\r\n';
			assert.strictEqual(buildSection(parseSection(doc), '\r\n'), doc);
		});

		test('LF documents stay LF', () => {
			const doc = 'section Section1;\n\nshared A = let x = 1 in x;\n';
			assert.strictEqual(detectEol(doc), '\n');
			assert.strictEqual(buildSection(parseSection(doc), '\n'), doc);
		});

		test('a quoted name survives the trip', () => {
			const doc = 'section Section1;\r\n\r\nshared #"Sales By Region" = let x = 1 in x;\r\n';
			assert.strictEqual(buildSection(parseSection(doc), '\r\n'), doc);
		});
	});

	suite('names', () => {
		test('quotes a name that needs it', () => {
			assert.strictEqual(formatName('Sales By Region', false), '#"Sales By Region"');
			assert.strictEqual(formatName('Plain', false), 'Plain');
		});

		test('keeps quoting a name that was quoted, even if it need not be', () => {
			assert.strictEqual(formatName('Plain', true), '#"Plain"');
		});
	});

	suite('diffing against a workbook', () => {
		const doc = parseSection(
			'section Section1;\r\n\r\nshared A = let x = 1 in x;\r\n\r\nshared B = let x = 2 in x;\r\n');

		test('matches by name for updates', () => {
			const d = diffQueries(doc, ['A', 'B']);
			assert.deepStrictEqual(d.update.map(q => q.name), ['A', 'B']);
			assert.strictEqual(d.add.length, 0);
			assert.strictEqual(d.missingFromDocument.length, 0);
		});

		test('a binding with no query is an add', () => {
			const d = diffQueries(doc, ['A']);
			assert.deepStrictEqual(d.add.map(q => q.name), ['B']);
		});

		test('a query with no binding is the DELETE list (PQ-37)', () => {
			const d = diffQueries(doc, ['A', 'B', 'Orphan']);
			assert.deepStrictEqual(d.missingFromDocument, ['Orphan']);
		});

		test('an empty document reports every workbook query, and the caller must refuse', () => {
			// The diff is honest here: no bindings means every query is missing from the document.
			// Acting on it would empty the workbook, which is why the REFUSAL lives in the helper
			// and not in this function - see the guard tests in excelLive.test.ts. This test exists
			// so that nobody later "fixes" the diff to hide the case and quietly moves the hazard.
			const emptyDoc = parseSection('section Section1;' + '\r\n');
			const d = diffQueries(emptyDoc, ['A', 'B']);
			assert.deepStrictEqual(d.missingFromDocument, ['A', 'B']);
			assert.strictEqual(d.update.length, 0);
			assert.strictEqual(d.add.length, 0);
		});
	});

	/*
	 * PQ-37 made a query's absence from the .m file mean "delete it". So every way this scanner can
	 * MISS a query is a way to delete one, and each of these did exactly that before 0.7.4.
	 */
	suite('PQ-37: a file we cannot fully read must not delete anything', () => {
		const H = 'section Section1;\n\n';
		const live = (doc: string) => explainUnsafeSection(parseSection(H + doc), 'live');
		const file = (doc: string) => explainUnsafeSection(parseSection(H + doc), 'file');
		const names = (doc: string) => parseSection(H + doc).queries.map(q => q.name);

		const broken: [string, string][] = [
			['an unclosed string', 'shared A = "oops;\n\nshared B = 2;\n'],
			['an unclosed string that balances again at a URL',
				'shared A = "oops;\nshared B = Web.Contents("http://x");\nshared C = 1;\n'],
			['an unclosed comment', 'shared A = 1 /* note;\n\nshared B = 2;\n'],
		];
		for (const [what, doc] of broken) {
			test(`${what} is refused by both writers, naming the line it starts on`, () => {
				assert.match(live(doc) ?? '', /^line 3: /);
				assert.match(file(doc) ?? '', /^line 3: /);
			});
		}

		test('no queries at all is refused by both writers', () => {
			for (const doc of ['', '// nothing here\n']) {
				assert.match(live(doc) ?? '', /no queries/);
				assert.match(file(doc) ?? '', /no queries/);
			}
		});

		// Measured in Excel: in a closed workbook each of these leaves EVERY query blank.
		const missed: [string, string][] = [
			['stray text', 'shared A = 1;\noops\n'],
			['a comment inside the declaration', 'shared A = 1;\nshared /* note */ B = 2;\n'],
			['a name we cannot read', 'shared A = 1;\nshared B C = 2;\n'],
			['a name we cannot read, after a missing semicolon', 'shared A = 1\nshared B C = 2;\n'],
			['the same name twice', 'shared A = 1;\nshared A = 2;\n'],
		];
		for (const [what, doc] of missed) {
			test(`${what} is refused by both writers`, () => {
				assert.match(live(doc) ?? '', /^line 4: /);
				assert.match(file(doc) ?? '', /^line 4: /);
			});
		}

		test('a member without `shared` stops a live sync, but not the writer that stores the text', () => {
			const doc = 'shared A = B;\nB = let x = "a;b" in x;\nshared C = 3;\n';
			assert.match(live(doc) ?? '', /^line 4: "B" is not a query/);
			assert.strictEqual(file(doc), undefined);      // Excel evaluates it: measured
			assert.deepStrictEqual(names(doc), ['A', 'C']);
			assert.strictEqual(buildSection(parseSection(H + doc)), H + doc);
		});

		test('valid M that used to be missed is now read', () => {
			assert.deepStrictEqual(names('shared A = 1;\n\nshared Umsätze = 2;\n'), ['A', 'Umsätze']);
			assert.deepStrictEqual(names('shared A = 1;\nshared B\n = 2;\n'), ['A', 'B']);
			assert.deepStrictEqual(names('shared A = 1; shared B = 2;\n'), ['A', 'B']);
			assert.deepStrictEqual(names('[ Description = "x" ] shared A = 1;\n'), ['A']);
		});

		test('ordinary files are not refused', () => {
			for (const doc of [
				'shared A = 1;\n/*\nshared B = 2;\n*/\nshared C = 3;\n',          // commented out on purpose
				'[ Description = "x" ]\nshared A = 1;\n',
				'shared A = Record.FieldNames(#shared) & [shared];\n',
				'shared A = 1\n\nshared B = 2;\n',
				'shared A = let sharedé = 1 in sharedé;\n',                      // Codex, PR #12
				'shared A = shared.Foo + _shared + éshared + shared_1 + unshared;\n',
				'shared A = let\n    sharedRate = 2,\n    sharedé = 3\nin sharedRate;\n',
				'[ a = 1, b = "x;y" ] shared A = 1; [ c = 2 ] shared B = 2;\n',
				'shared A = #!"bad ; shared B = 2" & "x";\n',
				'shared A = {"a".."z"} & {"b"} meta [d = "e"];\n',
				'shared A = if "a" = "b" then "c" else "d" as text;\n',
				'shared A = let a = try "a" otherwise "b", // why\n    B = "c" ?? "d" /* ; */ in B;\n',
				'shared A = (x as text) as text => "a" & x;\nshared B = A("shared C = 1;");\n',
				'shared A = "one\nshared Z = 1;\ntwo" // note\n    & "x";\n',
				'shared A = [#"a b" = 1, c d = 2][#"a b"];\nshared B = A[[c d]]?;\n',
				'shared A = "";\nshared B = """";\nshared C = "a""b;""";\n',
				'shared A = "C:\\";\nshared B = 1;\n',
				'shared A = 1 / 2; // trailing "quote\nshared B = 2; /* "odd */ shared C = 3;\n',
				'shared A = 1;\r\n\r\nshared B = 2;\r\n',
			]) { assert.strictEqual(live(doc), undefined, doc); }
			for (const name of ['simple_StudentResults.m', 'complex_FinalTable.m', 'binary_FinalTable.m']) {
				assert.strictEqual(explainUnsafeSection(parseSection(fixture(name)), 'live'), undefined, name);
			}
		});

		// Codex, PR #12: both of these are valid M, and were refused.
		test('text that merely looks like a query is allowed, unless that query would be deleted', () => {
			for (const [doc, line] of [
				['shared A = "example:\nshared B = 2;\n";\n', 3],
				['shared A = "x\nshared B = 2;" & "y";\n', 3],
				['shared A = 1;\n/* was a/*b\nshared B = 2;\n*/\nshared C = 3;\n', 4],
				// Really a missing quote or ending, and nothing in the file alone can prove it.
				['shared A = "oops;\nshared B = Text.Split(",", 1);\nshared C = 1; // 5"\n', 3],
				['shared A = 1 /* note;\nshared B = 2;\nshared C = /* x */ 3;\n', 3],
			] as [string, number][]) {
				const s = parseSection(H + doc);
				assert.strictEqual(explainUnsafeSection(s, 'live', 0, ['Other']), undefined, doc);
				const why = explainUnsafeSection(s, 'live', 0, ['B']) ?? '';
				assert.ok(why.startsWith(`line ${line}: `), `${doc} -> ${why}`);
			}
		});

		test('a name means what Excel says it means, escapes included', () => {
			assert.deepStrictEqual(
				names('shared #"A#(0020)B" = 1;\nshared #"Hash#(#)(x)" = 2;\nshared #"Q""q#(tab,00000041)" = 3;\n'),
				['A B', 'Hash#(x)', 'Q"q\tA']);
			assert.strictEqual(formatName('Hash#(x)', true), '#"Hash#(#)(x)"');
			for (const bad of ['A#(zz)', 'A#(20)', 'A#(FFFFFFFF)', 'A#(', 'A#(0020', 'A#( 0020 )', 'A#(constructor)']) {
				assert.match(live(`shared #"${bad}" = 1;\n`) ?? '', /^line 3: .*escape/, bad);
			}
		});

		test('the line number matches the file on disk, not the text we parsed', () => {
			const s = parseSection(H + 'shared A = "oops;\n');
			assert.match(explainUnsafeSection(s, 'live', 4) ?? '', /^line 7: /);
		});
	});
});
