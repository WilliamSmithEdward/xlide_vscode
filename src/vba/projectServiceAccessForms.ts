// Access form and report design lookup, markup apply, and designer gesture helpers.

import { hostPlatform } from './hostPlatform';
import type { MarkupElement } from './oforms/markup';
import {
	AccessVbaWriter,
	accessDesignModuleName,
	type AccessDesignEntry,
} from './access/accessVbaWriter';
import {
	applyAccessDesignMarkup,
	setAccessDesignPropertyText,
} from './access/accessDesignMarkup';
import {
	addDesignControl,
	removeDesignControl,
	reparentDesignControl,
	setDesignProperty,
	setDesignTabOrder,
	setDesignZOrder,
} from './access/accessDesignEdit';
import { accessDesignObjectName, type AccessDesign } from './access/accessDesign';
import { isVb6ProjectPath } from './vb6/vb6Project';
import {
	atomicContainerWrite,
	containerOf,
	type WriteResult,
} from './projectServiceContainer';

/** One gesture the designer canvas makes, whatever host the form belongs to. */
export type FormDesignerOp =
	| { kind: 'geometry'; name: string; left?: number; top?: number; width?: number; height?: number }
	| { kind: 'add'; container: string; controlKind: string; left: number; top: number }
	| { kind: 'remove'; name: string }
	| { kind: 'reparent'; name: string; container: string; left: number; top: number }
	| { kind: 'setProp'; name: string; prop: string; value: string }
	| { kind: 'formSize'; width: number; height: number }
	| { kind: 'geometryBatch'; items: readonly { name: string; left?: number; top?: number; width?: number; height?: number }[] }
	| { kind: 'zOrder'; name: string; toFront: boolean }
	| { kind: 'tabOrder'; container: string; names: readonly string[] };

/**
 * The Access form or report a module name stands for, or undefined when the
 * container has none. An Access design is named `Form_<design>` in the module
 * list, which is what the VBE calls the module behind it.
 */
export function accessDesignFor(
	filePath: string,
	moduleName: string,
): { entry: AccessDesignEntry } | undefined {
	if (isVb6ProjectPath(filePath)) {
		return undefined;
	}
	const design = containerOf(filePath).designs?.().find(
		(entry) => entry.moduleName.toLowerCase() === moduleName.toLowerCase(),
	);
	if (!design) {
		return undefined;
	}
	const found = new AccessVbaWriter(hostPlatform().readFile(filePath)).designs().find(
		(entry) => entry.name === design.name && entry.kind === design.kind,
	);
	return found ? { entry: found } : undefined;
}

/**
 * The design name behind what the tree calls a module. A design is listed as
 * the module Access binds its code to, `Form_Orders`, so a new name typed with
 * or without that prefix means the same design: the prefix is Access's, not
 * the user's to drop.
 */
export function accessDesignRename(
	kind: 'form' | 'report',
	newName: string,
): { design: string; module: string } {
	const prefix = accessDesignModuleName(kind, '');
	const design = newName.toLowerCase().startsWith(prefix.toLowerCase())
		? newName.slice(prefix.length)
		: newName;
	return { design, module: accessDesignModuleName(kind, design) };
}

/** Apply markup to an Access design and write the database back. */
export function applyAccessMarkup(
	filePath: string,
	designName: string,
	kind: AccessDesignEntry['kind'],
	root: MarkupElement,
): WriteResult & { applied: string[] } {
	const writer = new AccessVbaWriter(hostPlatform().readFile(filePath));
	let applied: string[] = [];
	writer.editDesign(designName, (design) => {
		const outcome = applyAccessDesignMarkup(
			design,
			root,
			writer.designPrototypesFor(designName, kind),
			() => hostPlatform().randomBytes(16),
		);
		applied = outcome.applied;
		return outcome.design;
	}, new Map(), kind);
	// Through the one write that cannot forget to invalidate the cache.
	atomicContainerWrite(filePath, writer.toBuffer());
	return { ok: true, signatureDropped: false, applied };
}

/**
 * A designer gesture on an Access design.
 *
 * Every gesture the canvas makes lands here and the designer then re-reads the
 * markup, so a gesture is the design edit it stands for and takes the same
 * path a markup edit takes. The canvas measures in points and Access stores
 * twips, which is the twentyfold everywhere below.
 */
export function applyAccessDesignerOp(
	filePath: string,
	designName: string,
	kind: AccessDesignEntry['kind'],
	op: FormDesignerOp,
): WriteResult & { newName?: string } {
	const writer = new AccessVbaWriter(hostPlatform().readFile(filePath));
	let newName: string | undefined;
	writer.editDesign(designName, (design) => {
		switch (op.kind) {
			case 'geometry':
				return setAccessGeometry(design, op.name, op);
			case 'geometryBatch':
				return op.items.reduce(
					(next: AccessDesign, item) => setAccessGeometry(next, item.name, item), design,
				);
			case 'setProp':
				// The pane sends what a reader would type, so it lands the same
				// way the markup's own attribute does.
				return setAccessDesignPropertyText(design, op.name || undefined, op.prop, op.value);
			case 'zOrder':
				return setDesignZOrder(design, op.name, op.toFront);
			case 'tabOrder':
				return setDesignTabOrder(design, op.container, op.names);
			case 'reparent':
				return reparentDesignControl(
					design, op.name, op.container, twips(op.left), twips(op.top),
				);
			case 'formSize':
				// Access sizes a form by its sections rather than by one outer
				// box: the width is the design's, the height the detail band's.
				return setDesignProperty(
					setDesignProperty(design, undefined, 'Width', twips(op.width)),
					'Detail', 'Height', twips(op.height),
				);
			case 'remove':
				return removeDesignControl(design, op.name);
			case 'add': {
				newName = nextAccessControlName(design, op.controlKind);
				return addDesignControl(
					design, op.controlKind, newName, hostPlatform().randomBytes(16),
					writer.designPrototypesFor(designName, kind),
					{ left: twips(op.left), top: twips(op.top) },
				);
			}
		}
	}, new Map(), kind);
	atomicContainerWrite(filePath, writer.toBuffer());
	return newName === undefined
		? { ok: true, signatureDropped: false }
		: { ok: true, signatureDropped: false, newName };
}

function twips(points: number): number {
	return Math.max(0, Math.round(points * 20));
}

function setAccessGeometry(
	design: AccessDesign,
	name: string,
	box: { left?: number; top?: number; width?: number; height?: number },
): AccessDesign {
	let next = design;
	for (const [property, value] of [
		['Left', box.left], ['Top', box.top], ['Width', box.width], ['Height', box.height],
	] as Array<[string, number | undefined]>) {
		if (value !== undefined) {
			next = setDesignProperty(next, name, property, twips(value));
		}
	}
	return next;
}

/** The next free `TextBox0`-style name for a control the canvas just dropped. */
function nextAccessControlName(design: AccessDesign, controlKind: string): string {
	const taken = new Set(design.objects
		.map(accessDesignObjectName)
		.filter((name): name is string => name !== undefined)
		.map((name) => name.toLowerCase()));
	for (let n = 0; ; n += 1) {
		const candidate = `${controlKind}${n}`;
		if (!taken.has(candidate.toLowerCase())) {
			return candidate;
		}
	}
}
