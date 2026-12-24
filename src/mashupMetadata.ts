/**
 * Keep the query LIST in a DataMashup in step with the query CODE.
 *
 * A DataMashup holds two things that must agree: the section document (`Formulas/Section1.m`), and a
 * metadata file with one `<Item>` per query. `excel-datamashup` replaces the first and leaves the
 * second alone. Measured in Excel, 2026-12-24, on a workbook with two queries:
 *
 *   edit or rename   fine
 *   remove one       Excel cannot read ANY query in the workbook: count 2, no names, no formulas
 *   add one          Excel does not show it
 *
 * The code itself was always intact, so nothing was lost - but the workbook looked broken. Syncing it
 * again with this in place repairs it.
 *
 * Layout, from [MS-QDEFF]: version, then four length-prefixed blocks - package, permissions,
 * metadata, permission bindings. The bindings sign the first two only, so editing the metadata does
 * not invalidate them.
 */

interface Blocks {
	/** Everything up to the metadata block's length. */
	before: Buffer;
	metadataVersion: number;
	xml: string;
	/** The metadata block after its XML, carried across untouched. */
	metadataTail: Buffer;
	/** Permission bindings, carried across untouched. */
	after: Buffer;
}

function readBlocks(base64: string): Blocks | undefined {
	try {
		const data = Buffer.from(base64, 'base64');
		let at = 4;
		for (let i = 0; i < 2; i++) { at += 4 + data.readUInt32LE(at); }   // package, permissions
		const length = data.readUInt32LE(at);
		const start = at + 4;
		const end = start + length;
		const xmlLength = data.readUInt32LE(start + 4);
		const xmlEnd = start + 8 + xmlLength;
		if (end > data.length || xmlEnd > end) { return undefined; }
		const xml = data.subarray(start + 8, xmlEnd).toString('utf8');
		if (!/<Items\s*\/>|<\/Items>/.test(xml)) { return undefined; }
		return {
			before: data.subarray(0, at),
			metadataVersion: data.readUInt32LE(start),
			xml,
			metadataTail: data.subarray(xmlEnd, end),
			after: data.subarray(end)
		};
	} catch {
		return undefined;
	}
}

function writeBlocks(b: Blocks, xml: string): string {
	const u32 = (n: number): Buffer => { const x = Buffer.alloc(4); x.writeUInt32LE(n); return x; };
	const text = Buffer.from(xml, 'utf8');
	const metadata = Buffer.concat([u32(b.metadataVersion), u32(text.length), text, b.metadataTail]);
	return Buffer.concat([b.before, u32(metadata.length), metadata, b.after]).toString('base64');
}

/** Excel keeps every query in this one section. */
const SECTION = 'Section1';

const ITEM = /<Item>(?:(?!<\/Item>)[\s\S])*<\/Item>/g;

/** `Section1/My%20Query` or `Section1/My%20Query/Source` -> `My Query`. Undefined for anything else. */
function queryOf(item: string): string | undefined {
	const path = /<ItemType>Formula<\/ItemType>\s*<ItemPath>([^<]*)<\/ItemPath>/.exec(item)?.[1];
	if (!path) { return undefined; }
	const parts = path.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
		.replace(/&apos;/g, "'").replace(/&amp;/g, '&').split('/');
	if (parts[0] !== SECTION || !parts[1]) { return undefined; }
	try { return decodeURIComponent(parts[1]); } catch { return parts[1]; }
}

// Escaped the way .NET's Uri.EscapeDataString does it, which also covers these five.
const encode = (s: string): string => encodeURIComponent(s)
	.replace(/[!'()*]/g, c => '%' + c.charCodeAt(0).toString(16).toUpperCase());

export interface MetadataPlan {
	/** Listed in the metadata, absent from the code. */
	removed: string[];
	/** In the code, not listed in the metadata. */
	added: string[];
	/** The DataMashup with its list corrected. The input itself, unchanged, when nothing differs. */
	apply(): string;
}

/**
 * Compare a DataMashup's query list with the names now in its code.
 *
 * Returns undefined when the metadata cannot be read, so the caller can refuse a write that would need it.
 */
export function planMetadata(base64: string, names: string[]): MetadataPlan | undefined {
	const blocks = readBlocks(base64);
	if (blocks === undefined) { return undefined; }

	const listed = new Set<string>();
	for (const item of blocks.xml.match(ITEM) ?? []) {
		const name = queryOf(item);
		if (name !== undefined) { listed.add(name); }
	}
	const wanted = new Set(names);
	const removed = [...listed].filter(n => !wanted.has(n));
	const added = names.filter(n => !listed.has(n));

	return {
		removed,
		added,
		apply: () => {
			if (removed.length === 0 && added.length === 0) { return base64; }
			const gone = new Set(removed);
			const items = added.map(n =>
				`<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>${SECTION}/${encode(n)}`
				+ '</ItemPath></ItemLocation><StableEntries><Entry Type="IsPrivate" Value="l0" />'
				+ '<Entry Type="FillEnabled" Value="l0" /><Entry Type="FillToDataModelEnabled" Value="l0" />'
				+ '</StableEntries></Item>').join('');
			const xml = blocks.xml
				// The query and its steps go together.
				.replace(ITEM, item => {
					const name = queryOf(item);
					return name !== undefined && gone.has(name) ? '' : item;
				})
				.replace(/<Items\s*\/>/, '<Items></Items>')
				.replace('</Items>', () => `${items}</Items>`);
			return writeBlocks(blocks, xml);
		}
	};
}
