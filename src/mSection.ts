/**
 * Power Query section documents.
 *
 * The extension reads and writes ONE unit on disk: a section document holding every query in the
 * workbook.
 *
 *     section Section1;
 *
 *     shared fGetNamedRange = let ... ;
 *     shared RawInput       = let ... ;
 *     shared FinalTable     = let ... ;
 *
 * Excel's object model works in a DIFFERENT unit. `WorkbookQuery.Formula` is one query's
 * expression, with no `shared` and no trailing semicolon. Measured: 160 characters written through
 * COM came back from a saved file as 199 — the delta being exactly the section header, the
 * `shared <name> = ` prefix and the closing `;`.
 *
 * So writing live cannot hand the file's text to Excel. The document has to be split by name, and
 * each expression written to its matching query. This module is that split, and its inverse.
 *
 * IT IS DELIBERATELY NOT AN M PARSER. It finds top-level `shared` bindings and slices the text
 * between them. Anything inside an expression - nested `let`, comments, strings containing the word
 * shared - is carried across verbatim, because the safest transformation of somebody's code is the
 * one that does not understand it.
 */

export interface MQuery {
	/** Query name as it appears after `shared`, unquoted. */
	name: string;
	/** The expression exactly as written, with no trailing semicolon or whitespace. */
	expression: string;
	/**
	 * Whitespace that sat between the expression and its `;`.
	 *
	 * Kept so a rebuild is lossless: real documents write `AddedDate
;` as often as
	 * `AddedDate;`, and a round trip that "tidies" somebody's formatting is drift by another name.
	 * It is deliberately NOT part of `expression`, because `expression` is what goes to Excel.
	 */
	terminator: string;
	/** True when the source wrote the name in #"quoted" form. */
	quoted: boolean;
	/**
	 * Everything between this binding's `;` and the next binding - or the end of the document.
	 *
	 * Usually a blank line. Sometimes a comment ABOUT the next query, which belongs to the document
	 * and not to either expression. Dropping it on rebuild would be silent drift in somebody's file,
	 * so it is carried verbatim. Absent when a section was built by hand rather than parsed.
	 */
	separator?: string;
}

export interface MSection {
	/** Text before the first `shared` binding - the `section` line and anything above it. */
	header: string;
	queries: MQuery[];
	/**
	 * Why this document must not be synced as it stands. Absent when every part was accounted for.
	 *
	 * PQ-37 made a query's ABSENCE from the document mean "delete it from the workbook", so a query
	 * this scanner failed to see would be deleted. That is why not understanding has to be reported
	 * rather than skipped over.
	 */
	problem?: SectionProblem;
	/**
	 * Queries that appear only inside a string, or inside a comment that opens twice. Usually just
	 * text. But an unclosed quote looks the same from here, so none of these may be DELETED.
	 */
	hidden?: HiddenQuery[];
}

export interface HiddenQuery {
	name: string;
	/** 1-based line where the string or comment around it opens. */
	line: number;
	inside: 'string' | 'comment';
}

export interface SectionProblem {
	/**
	 * `broken` - text Excel cannot read either. Measured on a closed workbook: stray text, a duplicate
	 * name, or a comment between `shared` and the name each leave EVERY query blank.
	 * `private` - a member without `shared`. Valid, and Excel evaluates it, but live sync has no way to
	 * write one, so only that has to refuse it.
	 */
	kind: 'broken' | 'private';
	/** 1-based, within the text that was parsed. */
	line: number;
	message: string;
}

/**
 * `shared Foo =` / `shared #"Foo Bar" =`, matched only where the scanner says we are in code.
 *
 * Sticky, because it is tried at one position rather than searched for. M allows any Unicode letter
 * in an unquoted name, so `shared Umsätze =` is ordinary and an ASCII-only pattern cannot see it.
 */
const IN_NAME = String.raw`\p{L}\p{Nl}\p{Nd}\p{Mn}\p{Mc}\p{Pc}\p{Cf}.`;
const IDENTIFIER = String.raw`[\p{L}\p{Nl}_][${IN_NAME}]*`;
const NAME = String.raw`(?:#"((?:[^"]|"")*)"|(${IDENTIFIER}))`;
const BINDING_AT = new RegExp(String.raw`shared\s+${NAME}\s*=`, 'uy');
/** The bare keyword: not `#shared`, `unshared`, `shared.Foo` or `sharedé`. `\b` only knows ASCII. */
const SHARED_AT = new RegExp(String.raw`(?<![#${IN_NAME}])shared(?![${IN_NAME}])`, 'uy');
/** The `section Section1;` line itself. */
const SECTION_AT = new RegExp(String.raw`section(?:\s+${NAME})?\s*;`, 'uy');
/** `Name = ...;` with no `shared`: a private member of the section. */
const PRIVATE_AT = new RegExp(String.raw`${NAME}\s*=(?!>)`, 'uy');
/** A line inside a string or comment that looks like the start of a query. */
const HIDDEN_BINDING_AT = new RegExp(String.raw`[ \t]*shared\s+${NAME}\s*=`, 'uy');
/**
 * What can follow a closing quote in valid M: nothing, punctuation or an operator, or one of these
 * keywords. Anything else means the quote did not close the text we thought it did.
 */
const AFTER_STRING_AT = /\s*(?:$|[,;)\]}(\[{&=<>+\-*/?.]|(?:in|then|else|and|or|as|is|meta|otherwise|catch)\b)/y;
const PLAIN_NAME = new RegExp(`^${IDENTIFIER}$`, 'u');

const RUNS_OVER = {
	string: 'the text that opens here runs over the query below it - a closing quote (") is probably missing',
	comment: 'the comment that opens here runs over the query below it - a closing */ is probably missing'
};

const ESCAPES = new Map([['cr', '\r'], ['lf', '\n'], ['tab', '\t'], ['#', '#']]);

/**
 * The name Excel knows a query by. Undefined when a `#(...)` escape is not one M defines.
 *
 * Inside #"..." a quote is written `""`, and `#(0020)`, `#(cr,lf)` or `#(#)` stand for characters.
 * Measured in Excel: `#"A#(0020)B"` is listed as `A B`. Taking it literally would delete `A B`.
 */
function nameFrom(m: RegExpExecArray): string | undefined {
	if (m[1] === undefined) { return m[2]; }
	let ok = true;
	const name = m[1].replace(/""/g, '"').replace(/#\(([^)]*)(\)?)/g, (_, list: string, close: string) => {
		if (!close) { ok = false; }
		return list.split(',').map(e => {
			const code = /^(?:[0-9a-f]{4}|[0-9a-f]{8})$/i.test(e) ? parseInt(e, 16) : NaN;
			const char = ESCAPES.get(e) ?? (code <= 0x10FFFF ? String.fromCodePoint(code) : undefined);
			if (char === undefined) { ok = false; }
			return char ?? '';
		}).join('');
	});
	return ok ? name : undefined;
}

interface FoundBinding {
	/** Start of the line the binding sits on, so leading indentation belongs to it. */
	start: number;
	/** Just past the `=`. */
	exprStart: number;
	/** The terminating `;`, or -1 if the document ends without one. */
	semi: number;
	name: string;
	quoted: boolean;
}

/**
 * Find top-level `shared` bindings, ignoring anything inside a string or a comment.
 *
 * THIS IS NOT AN M PARSER, AND IS NOT BECOMING ONE. It tracks four states - code, string, line
 * comment, block comment - and does nothing else. That is the minimum needed to stop mistaking an
 * expression's CONTENTS for the document's STRUCTURE, which a regex over lines cannot help doing:
 *
 *     shared Real = let
 *         x = 1,
 *         /*
 *     shared Fake = 666        <- starts a line, is not a binding
 *         *\/
 *         y = 2
 *     in y;
 *
 * The terminator is found the same way: the FIRST `;` seen in code after the expression begins.
 * Assuming instead that it is the last non-whitespace character before the next `shared` is wrong
 * the moment a comment sits between two bindings, and quietly folds that comment into the previous
 * expression.
 *
 * `#"quoted names"` are scanned as strings - they use the same `""` escape - so a `;` or the word
 * `shared` inside one cannot be mistaken for structure either.
 */
function scanBindings(document: string): { found: FoundBinding[]; problem?: SectionProblem; hidden: HiddenQuery[] } {
	const found: FoundBinding[] = [];
	let state: 'code' | 'string' | 'line' | 'block' = 'code';
	let lineStart = 0;
	let onlyBlankSoFar = true;
	let i = 0;

	// `open`: inside a binding's expression, which runs to the next `;` in code. Outside one, only
	// blank space, comments, `[attributes]` and the section line belong - anything else is a query we
	// are failing to read.
	let open = false;
	/** Whose expression it is. Undefined for a private member, which we step over. */
	let owner: FoundBinding | undefined;
	let depth = 0;
	let sawSection = false;
	let tokenStart = 0;
	let nestedOpener = false;
	/** Query-like lines inside the string or comment being scanned. */
	let inside: string[] = [];
	const hidden: HiddenQuery[] = [];

	let problem: SectionProblem | undefined;
	const lineOf = (at: number): number => document.slice(0, at).split('\n').length;
	const report = (kind: SectionProblem['kind'], at: number, message: string): void => {
		// First one wins, except that `broken` outranks `private`: it is refused by both writers.
		if (problem === undefined || (problem.kind === 'private' && kind === 'broken')) {
			problem = { kind, line: lineOf(at), message };
		}
	};
	const matchAt = (re: RegExp, at: number): RegExpExecArray | null => {
		re.lastIndex = at;
		return re.exec(document);
	};

	while (i < document.length) {
		const c = document[i];
		const next = document[i + 1];

		if (state === 'code') {
			if (c === '\n') { lineStart = i + 1; onlyBlankSoFar = true; i++; continue; }
			if (/\s/.test(c)) { i++; continue; }
			if (c === '/' && next === '/') { state = 'line'; i += 2; continue; }
			if (c === '/' && next === '*') {
				state = 'block'; tokenStart = i; nestedOpener = false; inside = []; i += 2; continue;
			}

			// A binding counts at the start of a line, or wherever a new one could begin - after the
			// previous `;`. Anywhere else, `shared` belongs to an expression.
			if (onlyBlankSoFar || (!open && depth === 0)) {
				const m = matchAt(BINDING_AT, i);
				if (m !== null) {
					const name = nameFrom(m);
					if (name === undefined) { report('broken', i, 'this query\'s name has a #(...) escape that could not be read'); }
					found.push({
						// A second binding on one line starts where it starts, not at the line.
						start: onlyBlankSoFar ? lineStart : i,
						exprStart: i + m[0].length,
						semi: -1,
						name: name ?? m[1],
						quoted: m[1] !== undefined
					});
					owner = found[found.length - 1];
					open = true; depth = 0; onlyBlankSoFar = false;
					i += m[0].length;
					continue;
				}
			}
			if (!open && depth === 0 && !sawSection && found.length === 0) {
				const m = matchAt(SECTION_AT, i);
				if (m !== null) { sawSection = true; onlyBlankSoFar = false; i += m[0].length; continue; }
			}
			if (!open && depth === 0) {
				const m = matchAt(PRIVATE_AT, i);
				if (m !== null) {
					report('private', i, `"${nameFrom(m) ?? m[1]}" is not a query without \`shared\` in front of it`);
					owner = undefined;
					open = true; onlyBlankSoFar = false; i += m[0].length; continue;
				}
			}
			onlyBlankSoFar = false;

			if (c === ';') {
				if (open && owner !== undefined) { owner.semi = i; }
				open = false; depth = 0; i++; continue;
			}

			// Outside an expression only an attribute may start. Inside one, a bare `shared` at the top
			// level can only be the next query, written in a way the pattern above does not match.
			if (!open && depth === 0 && c !== '[') {
				report('broken', i, 'there is text here that is not part of any query');
			} else if (open && depth === 0 && matchAt(SHARED_AT, i) !== null) {
				report('broken', i, 'a query starts here but could not be read');
			}

			if ((c === '#' && next === '"') || c === '"') {
				state = 'string'; tokenStart = i; inside = []; i += c === '#' ? 2 : 1; continue;
			}
			if (c === '[' || c === '(' || c === '{') { depth++; }
			if (c === ']' || c === ')' || c === '}') { depth = Math.max(0, depth - 1); }
			i++;
			continue;
		}

		if (c === '\n') {
			lineStart = i + 1;
			if (state === 'line') { state = 'code'; onlyBlankSoFar = true; i++; continue; }
			const m = matchAt(HIDDEN_BINDING_AT, i + 1);
			if (m !== null) { inside.push(nameFrom(m) ?? m[1]); }
		}

		if (state === 'string' && c === '"') {
			if (next === '"') { i += 2; continue; }   // escaped quote, still inside
			state = 'code';
			// A missing quote pairs up with the next one it meets and can balance again before the end
			// of the document. A query sitting inside the "string" is the hint, and what follows the
			// quote is the proof. Without proof it may be real text, so remember the names instead.
			if (inside.length > 0) {
				if (matchAt(AFTER_STRING_AT, i + 1) === null) { report('broken', tokenStart, RUNS_OVER.string); }
				hidden.push(...inside.map(name => ({ name, line: lineOf(tokenStart), inside: 'string' as const })));
			}
		} else if (state === 'block') {
			if (c === '/' && next === '*') { nestedOpener = true; i += 2; continue; }
			if (c === '*' && next === '/') {      // M's block comments do not nest
				state = 'code'; i += 2;
				// Commenting a query out is ordinary and must keep working. Two openers around it is an
				// unclosed comment that borrowed a later one's ending.
				if (nestedOpener) {
					hidden.push(...inside.map(name => ({ name, line: lineOf(tokenStart), inside: 'comment' as const })));
				}
				continue;
			}
		}
		i++;
	}

	if (state === 'string') { report('broken', tokenStart, 'the text that opens here is never closed with a "'); }
	if (state === 'block') { report('broken', tokenStart, 'the comment that opens here is never closed with */'); }

	const seen = new Set<string>();
	for (const b of found) {
		if (seen.has(b.name)) { report('broken', b.start, `"${b.name}" is defined more than once`); }
		seen.add(b.name);
	}

	return { found, problem, hidden };
}

/**
 * Split a section document into its queries.
 *
 * Returns `queries: []` for anything that has no `shared` bindings, which is the honest answer for
 * an empty or unrecognized document - the caller decides whether that is an error.
 */
export function parseSection(document: string): MSection {
	const { found, problem, hidden } = scanBindings(document);
	if (found.length === 0) {
		return { header: document, queries: [], problem, hidden };
	}

	const queries: MQuery[] = [];
	for (let i = 0; i < found.length; i++) {
		const b = found[i];
		const nextStart = i + 1 < found.length ? found[i + 1].start : document.length;
		const exprEnd = b.semi >= 0 ? b.semi : nextStart;

		const raw = document.slice(b.exprStart, exprEnd);
		const lead = /^[ \t]*\r?\n?/.exec(raw)![0];
		const body = raw.slice(lead.length);
		const expression = body.replace(/\s+$/, '');

		queries.push({
			name: b.name,
			expression,
			terminator: body.slice(expression.length),
			quoted: b.quoted,
			separator: b.semi >= 0 ? document.slice(b.semi + 1, nextStart) : ''
		});
	}

	return { header: document.slice(0, found[0].start), queries, problem, hidden };
}

/**
 * Should a sync of this document be refused, and why? `undefined` means go ahead.
 *
 * NO QUERIES is refused for both writers. Under full replace it means "empty the workbook", and a
 * blank or truncated file is a far likelier explanation than somebody wanting that.
 *
 * A `private` member is refused only for a live write, which can neither write one nor tell it from a
 * query that lost its `shared`. The on-disk writer stores the text as it is, and Excel evaluates it.
 *
 * `removing` is what the sync would delete. A query that is still in the file, but swallowed by a
 * string, is far likelier to be behind a missing quote than to be unwanted.
 */
export function explainUnsafeSection(
	section: MSection,
	target: 'live' | 'file',
	/** Lines stripped from the top of the user's file, so the number matches their editor. */
	linesAbove = 0,
	removing: string[] = []
): string | undefined {
	const p = section.problem;
	if (p !== undefined && (p.kind === 'broken' || target === 'live')) {
		return `line ${p.line + linesAbove}: ${p.message}`;
	}
	const swallowed = section.hidden?.find(h => removing.includes(h.name));
	if (swallowed !== undefined) {
		return `line ${swallowed.line + linesAbove}: ${RUNS_OVER[swallowed.inside]} ("${swallowed.name}" would be deleted)`;
	}
	if (section.queries.length === 0) {
		return 'it contains no queries, and syncing it would remove every query from the workbook';
	}
	return undefined;
}

/** Quote a name back the way M requires it. */
export function formatName(name: string, quoted: boolean): string {
	const needsQuoting = quoted || !PLAIN_NAME.test(name);
	return needsQuoting ? `#"${name.replace(/#\(/g, '#(#)(').replace(/"/g, '""')}"` : name;
}

/**
 * Rebuild a section document from its parts.
 *
 * `eol` defaults to CRLF because that is what Excel stores and what the on-disk writer produces;
 * passing the document's own line ending keeps a round trip honest.
 */
export function buildSection(section: MSection, eol: string = '\r\n'): string {
	// A parsed section carries the exact text that sat between its bindings, including any comments,
	// and replaying it is what makes the round trip byte-for-byte. A section assembled in code has
	// no separators, so fall back to the conventional blank line between queries.
	const parsed = section.queries.length > 0 && section.queries.every(q => q.separator !== undefined);

	if (parsed) {
		const header = section.header;
		const body = section.queries
			.map(q => `shared ${formatName(q.name, q.quoted)} = ${q.expression}${q.terminator};${q.separator}`)
			.join('');
		return header + body;
	}

	const header = section.header.replace(/\s+$/, '');
	const body = section.queries
		.map(q => `shared ${formatName(q.name, q.quoted)} = ${q.expression}${q.terminator};`)
		.join(eol + eol);
	return header + eol + eol + body + eol;
}

/** Whichever line ending the document actually uses. Ties go to CRLF, Excel's own. */
export function detectEol(document: string): string {
	const crlf = (document.match(/\r\n/g) ?? []).length;
	const lf = (document.match(/(?<!\r)\n/g) ?? []).length;
	return lf > crlf ? '\n' : '\r\n';
}

export interface QueryDiff {
	/** In the document and in the workbook - write the expression. */
	update: MQuery[];
	/** In the document but not the workbook - the user added a query. */
	add: MQuery[];
	/** In the workbook but not the document - PQ-37: these are DELETED. */
	missingFromDocument: string[];
}

/**
 * Work out what a live sync would have to do.
 *
 * `missingFromDocument` is **deleted** (PQ-37, 2026-11-17). The `.m` file is the queries in the
 * workbook, so a query the file does not contain is not wanted.
 *
 * This reversed an earlier decision, and the reasoning is worth keeping. The old comment here read
 * *"deleting somebody's query on a guess is not a trade this project makes"* - which sounds right
 * until you notice the closed-file path has deleted exactly these queries since 0.5.1, by rewriting
 * the whole DataMashup part, across 5,527 installs and with no report of lost work. So the restraint
 * was not protecting anyone; it was making the result depend on whether Excel happened to have the
 * workbook open, which nobody chose and nobody could have predicted.
 *
 * `PQ-22`-`PQ-27` proposed a `// Queries:` manifest so a document could declare itself partial.
 * Retired: the only feature 6,000 users have asked for is live sync, not à la carte selection.
 *
 * The caller still names every deletion in the log and the completion message - the file being
 * authoritative is a contract, not a licence to be quiet about it.
 */
export function diffQueries(document: MSection, workbookQueryNames: string[]): QueryDiff {
	const inWorkbook = new Set(workbookQueryNames);
	const inDocument = new Set(document.queries.map(q => q.name));

	return {
		update: document.queries.filter(q => inWorkbook.has(q.name)),
		add: document.queries.filter(q => !inWorkbook.has(q.name)),
		missingFromDocument: workbookQueryNames.filter(n => !inDocument.has(n))
	};
}
