#!/usr/bin/env node
// Build the VSIX with its README links pinned to the release, then check that every one resolves.
//
// WHY PIN. The Marketplace and VS Code render the README of the PUBLISHED version, but vsce rewrites
// its relative links to the default branch as it is TODAY. Rename a document and every version already
// installed gets a dead link nobody can fix without shipping again: that was issue #10, where 0.5.1
// linked to docs/USER_GUIDE.md long after main had renamed it. A tag does not move.
//
//   node scripts/package-vsix.js [--ref vX.Y.Z] [any other vsce package arguments]

const { execFileSync } = require('child_process');
const fs = require('fs');
const path = require('path');
const JSZip = require('jszip');

const root = path.join(__dirname, '..');
const pkg = JSON.parse(fs.readFileSync(path.join(root, 'package.json'), 'utf8'));
const args = process.argv.slice(2);

const at = args.indexOf('--ref');
const ref = at >= 0 ? args.splice(at, 2)[1] : `v${pkg.version}`;
if (!/^v\d+\.\d+\.\d+(-[\w.]+)?$/.test(ref || '')) {
	console.error(`package-vsix: --ref must look like v1.2.3, not '${ref}'`);
	process.exit(1);
}
const outAt = args.indexOf('--out');
const out = outAt >= 0 ? args.splice(outAt, 2)[1] : 'dist/';
const vsix = path.resolve(root, /\.vsix$/.test(out) ? out : path.join(out, `${pkg.name}-${pkg.version}.vsix`));

const repo = String(pkg.repository.url || pkg.repository).replace(/^git\+/, '').replace(/\.git$/, '');

execFileSync(process.execPath, [
	require.resolve('@vscode/vsce/vsce'), 'package',
	'--out', vsix,
	'--baseContentUrl', `${repo}/blob/${ref}`,
	'--baseImagesUrl', `${repo}/raw/${ref}`,
	...args
], { cwd: root, stdio: 'inherit' });

(async () => {
	const zip = await JSZip.loadAsync(fs.readFileSync(vsix));
	const readme = Object.keys(zip.files).find(n => /^extension\/readme\.md$/i.test(n));
	if (!readme) { throw new Error('the package has no README'); }
	const text = await zip.file(readme).async('string');

	// git's own list, because Windows would happily call User_Guide.md and USER_GUIDE.md the same file.
	const tracked = new Set(execFileSync('git', ['ls-files'], { cwd: root, encoding: 'utf8' }).split(/\r?\n/));

	const escaped = repo.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
	const links = [...text.matchAll(new RegExp(`${escaped}/(?:blob|raw)/([^/\\s)"'>]+)/([^\\s)"'>#?]+)`, 'g'))];
	const bad = [];
	for (const [url, linkRef, file] of links) {
		if (linkRef !== ref) { bad.push(`${url}\n    points at '${linkRef}', not at ${ref}`); }
		else if (!tracked.has(decodeURIComponent(file))) { bad.push(`${url}\n    no such file (names are case-sensitive on GitHub)`); }
	}
	// A relative link left in the package is one vsce did not rewrite, and it goes nowhere.
	for (const m of text.matchAll(/\]\((?!https?:|#|mailto:)([^)\s]+)\)|^\[[^\]]+\]:\s+(?!https?:|#|mailto:)(\S+)|\b(?:src|href)="(?!https?:|#|mailto:)([^"]+)"/gm)) {
		bad.push(`${m[1] || m[2] || m[3]}\n    is still relative inside the package. vsce does not pin [text][label] links, `
			+ 'and docs:fix makes one of any link of 26 characters or more: link a shorter path');
	}
	if (!links.length) { bad.push('no repository links found at all - this check is not seeing the README it expects'); }

	if (bad.length) {
		console.error(`\n${bad.length} bad README link(s) in ${path.basename(vsix)}:\n  ${bad.join('\n  ')}`);
		process.exit(1);
	}
	console.log(`README links: ${links.length} checked, all pinned to ${ref} and present.`);
})().catch(e => { console.error(`package-vsix: ${e.message}`); process.exit(1); });
