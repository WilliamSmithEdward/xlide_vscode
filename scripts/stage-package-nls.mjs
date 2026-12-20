// Stages localized VS Code manifest bundles (`locales/nls/<lang>.json`) to the
// repository root (`package.nls.<lang>.json`) during `vscode:prepublish` so
// `@vscode/vsce package` includes them at `extension/package.nls.<lang>.json`
// inside the VSIX without keeping 23 loose files in the repository root.
//
// Pass `--clean` after local VSIX packaging to remove the staged root copies.

import * as fs from 'node:fs';
import * as path from 'node:path';
import { fileURLToPath } from 'node:url';

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const NLS_SOURCE_DIR = path.join(ROOT, 'locales', 'nls');

export function cleanStagedPackageNls(rootDir = ROOT) {
	let removed = 0;
	for (const entry of fs.readdirSync(rootDir, { withFileTypes: true })) {
		if (!entry.isFile()) {
			continue;
		}
		if (/^package\.nls\..+\.json$/i.test(entry.name)) {
			fs.unlinkSync(path.join(rootDir, entry.name));
			removed++;
		}
	}
	return removed;
}

export function stagePackageNls(rootDir = ROOT) {
	const sourceDir = path.join(rootDir, 'locales', 'nls');
	cleanStagedPackageNls(rootDir);
	let staged = 0;
	for (const entry of fs.readdirSync(sourceDir, { withFileTypes: true })) {
		if (!entry.isFile() || !entry.name.endsWith('.json')) {
			continue;
		}
		const lang = entry.name.slice(0, -'.json'.length);
		fs.copyFileSync(
			path.join(sourceDir, entry.name),
			path.join(rootDir, `package.nls.${lang}.json`),
		);
		staged++;
	}
	return staged;
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
	if (process.argv.includes('--clean')) {
		cleanStagedPackageNls(ROOT);
	} else {
		if (!fs.existsSync(NLS_SOURCE_DIR)) {
			throw new Error(`Missing NLS directory: ${NLS_SOURCE_DIR}`);
		}
		stagePackageNls(ROOT);
	}
}
