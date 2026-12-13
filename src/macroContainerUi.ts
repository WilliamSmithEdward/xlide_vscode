// UI-side container facts, decided from the file extension.
//
// The engine classifies containers from CONTENT (macroContainer.ts) and is
// the authority for every actual read and write; these helpers exist for the
// surfaces that must answer synchronously before any file is opened - tree
// context values, file-system stat permissions, discovery globs, and which
// host token an analysis request should carry.

import { hostTokenForFileName, type VbaHostToken } from './analyzer/host/hostRegistry';

/**
 * Every macro-container extension the engine reads, lowercase, no dot. The
 * VB6 project manifest is listed with them: it is not an Office container,
 * but it is a file the engine answers module questions for, and discovery
 * is where "the workspace's projects" is decided.
 */
export const MACRO_CONTAINER_EXTENSIONS = [
	'xlsm', 'xlsb', 'xlam', 'xltm', 'xls', 'xlt', 'xla',
	'docm', 'dotm', 'doc', 'dot',
	'pptm', 'potm', 'ppsm', 'ppam', 'ppt', 'pot', 'pps', 'ppa',
	'accdb', 'accda', 'mdb', 'mda',
	'vbp',
] as const;

/** Every macro container the engine reads, for workspace discovery. */
export const MACRO_CONTAINER_GLOB = `**/*.{${MACRO_CONTAINER_EXTENSIONS.join(',')}}`;

/** Alternation of the extensions, for building recognition regexes. */
export const MACRO_CONTAINER_EXTENSION_PATTERN = MACRO_CONTAINER_EXTENSIONS.join('|');

/** The host a container path belongs to ('excel' when unrecognized). */
export function containerHostForPath(fsPath: string): VbaHostToken {
	return hostTokenForFileName(fsPath) ?? 'excel';
}

/** A VB6 project: modules are the files on disk, not streams in a container. */
export function isVb6ProjectPath(fsPath: string): boolean {
	return containerHostForPath(fsPath) === 'vb6';
}

/** The application display name for user-facing messages about a container. */
export function containerAppNameForPath(fsPath: string): string {
	switch (containerHostForPath(fsPath)) {
		case 'word': return 'Word';
		case 'powerpoint': return 'PowerPoint';
		case 'access': return 'Access';
		case 'vb6': return 'Visual Basic 6';
		default: return 'Excel';
	}
}

/**
 * Whether XLIDE can put a VBA project into a file of this kind that has none:
 * the Office Open XML macro-enabled formats, the binary workbook among them,
 * whose project is a part of their package. A legacy file (.xls, .doc, .ppt
 * and their kin) keeps its project in records XLIDE does not write, and an
 * Access database always has one.
 */
export function canAddVbaProjectTo(fsPath: string): boolean {
	return /\.(xlsm|xlsb|xltm|xlam|docm|dotm|pptm|potm|ppsm|ppam)$/i.test(fsPath);
}

/**
 * The tree item context value that gates a project node's menu surface.
 *
 * An Access database is its own value: what it creates is a form or a report,
 * both database objects, where every other host creates a UserForm in the
 * project.
 */
export function containerContextValue(
	fsPath: string,
): 'xlsm' | 'xlsx' | 'macroDocument' | 'accessDatabase' | 'vb6Project' {
	if (isVb6ProjectPath(fsPath)) {
		return 'vb6Project';
	}
	if (/\.xlsx$/i.test(fsPath)) {
		return 'xlsx';
	}
	if (containerHostForPath(fsPath) === 'access') {
		return 'accessDatabase';
	}
	return containerHostForPath(fsPath) === 'excel' ? 'xlsm' : 'macroDocument';
}
