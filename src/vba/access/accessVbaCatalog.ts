// System catalog (`MSysObjects`) and navigation-pane table updates for
// `AccessVbaWriter`.

import { decodeRowValues, type AccessValue } from './accessFormat';
import type { AccessPageStore } from './accessPageStore';
import { AccessTable } from './accessTableWriter';
import type { AccessScalar } from './accessValue';
import { readAccessCatalog } from './accessStorage';
import type { AccessDesignKind } from './accessDesignEdit';
import {
	AccessVbaWriteError,
	DESIGN_CONTAINERS,
	maxOrDefault,
	numberOf,
} from './accessVbaWriterHelpers';

/** `MSysObjects.Type` for a module, and the type a container row carries. */
const OBJECT_MODULE = -32761;
const OBJECT_CONTAINER = 3;
/** `MSysObjects.Type` for a form and for a report. */
const OBJECT_TYPES: Readonly<Record<AccessDesignKind, number>> = {
	form: -32768, report: -32764,
};
/** The navigation pane's own type for each. */
const NAV_DESIGN_TYPES: Readonly<Record<AccessDesignKind, number>> = {
	form: 32768, report: 32772,
};
/** The navigation pane's own type for a module, and the group it files under. */
const NAV_MODULE_TYPE = 32775;
const NAV_MODULE_GROUP = 8;
/**
 * A new object, module or design, takes the highest negative id in the
 * catalog plus one, and a freed id is never reused (issue #150, measured
 * against Access 16.0 over COM: a form added after modules takes the next id
 * after theirs, and a module added after a delete skips the freed one).
 */
const OBJECT_ID_STEP = 1;

export function openCatalogTable(store: AccessPageStore, name: string, data?: Buffer): AccessTable {
	const table = openOptionalCatalogTable(store, name, data);
	if (!table) {
		throw new AccessVbaWriteError(`This database has no ${name} table.`);
	}
	return table;
}

/**
 * A table that need not be there. Access creates the navigation-pane
 * tables the first time it shows the pane, so a database it has only ever
 * run has none, and a module that does not appear in a pane the database
 * does not have is not a problem to write around.
 */
function openOptionalCatalogTable(
	store: AccessPageStore,
	name: string,
	data?: Buffer,
): AccessTable | undefined {
	const catalog = readAccessCatalog(data ?? store.toBuffer())
		.find((entry) => entry.name.toLowerCase() === name.toLowerCase());
	return catalog ? new AccessTable(store, catalog.definitionPage) : undefined;
}

export function addDesignCatalogRows(
	store: AccessPageStore,
	name: string,
	kind: AccessDesignKind,
	when: number,
	properties: Buffer,
): void {
	const objects = openCatalogTable(store, 'MSysObjects');
	const catalog = objects.rows()
		.map((row) => decodeRowValues(row.bytes, objects.definition))
		.filter((values): values is Map<string, AccessValue> => values !== undefined);
	const container = catalog.find(
		(values) => values.get('Name') === DESIGN_CONTAINERS[kind]
			&& numberOf(values.get('Type')) === OBJECT_CONTAINER,
	);
	if (!container) {
		throw new AccessVbaWriteError(
			`The catalog has no ${DESIGN_CONTAINERS[kind]} container.`,
		);
	}
	const owner = catalog.find((values) => Buffer.isBuffer(values.get('Owner')))?.get('Owner');
	const negative = catalog
		.map((values) => numberOf(values.get('Id')) ?? 0)
		.filter((id) => id < 0);
	const objectId = maxOrDefault(negative, -(2 ** 31)) + OBJECT_ID_STEP;
	objects.insertNamedRow(new Map<string, AccessScalar>([
		['Id', objectId], ['ParentId', numberOf(container.get('Id'))!], ['Name', name],
		['Type', OBJECT_TYPES[kind]], ['Flags', 0],
		['Owner', Buffer.isBuffer(owner) ? owner : null],
		['LvProp', properties],
		['DateCreate', when], ['DateUpdate', when],
	]));
	openOptionalCatalogTable(store, 'MSysNavPaneObjectIDs')?.insertNamedRow(new Map<string, AccessScalar>([
		['Id', objectId], ['Name', name], ['Type', NAV_DESIGN_TYPES[kind]],
	]));
}

export function renameDesignCatalogRows(
	store: AccessPageStore,
	name: string,
	newName: string,
	kind: AccessDesignKind,
): void {
	const objects = openCatalogTable(store, 'MSysObjects');
	let objectId: number | undefined;
	for (const row of objects.rows()) {
		const values = decodeRowValues(row.bytes, objects.definition);
		if (numberOf(values?.get('Type')) === OBJECT_TYPES[kind]
			&& values?.get('Name') === name) {
			objectId = numberOf(values.get('Id'));
			objects.updateNamedRow(row.id, new Map<string, AccessScalar>([['Name', newName]]));
			break;
		}
	}
	if (objectId === undefined) {
		return;
	}
	const nav = openOptionalCatalogTable(store, 'MSysNavPaneObjectIDs');
	for (const row of nav?.rows() ?? []) {
		const values = decodeRowValues(row.bytes, nav!.definition);
		if (numberOf(values?.get('Id')) === objectId) {
			nav!.updateNamedRow(row.id, new Map<string, AccessScalar>([['Name', newName]]));
		}
	}
}

export function deleteDesignCatalogRows(
	store: AccessPageStore,
	name: string,
	kind: AccessDesignKind,
): void {
	const objects = openCatalogTable(store, 'MSysObjects');
	let objectId: number | undefined;
	for (const row of objects.rows()) {
		const values = decodeRowValues(row.bytes, objects.definition);
		if (numberOf(values?.get('Type')) === OBJECT_TYPES[kind]
			&& values?.get('Name') === name) {
			objectId = numberOf(values.get('Id'));
			objects.deleteRow(row.id, false);
			break;
		}
	}
	if (objectId === undefined) {
		return;
	}
	const nav = openOptionalCatalogTable(store, 'MSysNavPaneObjectIDs');
	for (const row of nav?.rows() ?? []) {
		const values = decodeRowValues(row.bytes, nav!.definition);
		if (numberOf(values?.get('Id')) === objectId) {
			nav!.deleteRow(row.id, false);
		}
	}
	const groups = openOptionalCatalogTable(store, 'MSysNavPaneGroupToObjects');
	for (const row of groups?.rows() ?? []) {
		const values = decodeRowValues(row.bytes, groups!.definition);
		if (numberOf(values?.get('ObjectID')) === objectId) {
			groups!.deleteRow(row.id, false);
		}
	}
}

export function addModuleCatalogRows(store: AccessPageStore, name: string, when: number): void {
	const objects = openCatalogTable(store, 'MSysObjects');
	const catalog = objects.rows()
		.map((row) => decodeRowValues(row.bytes, objects.definition))
		.filter((values): values is Map<string, AccessValue> => values !== undefined);
	const container = catalog.find((values) => values.get('Name') === 'Modules'
		&& numberOf(values.get('Type')) === OBJECT_CONTAINER);
	if (!container) {
		throw new AccessVbaWriteError('The catalog has no Modules container.');
	}
	// The security descriptor every catalog row carries. A module's own is
	// the closest match, but a database with no modules yet has none, and
	// a row without one is a row Access leaves out of AllModules.
	const owner = (catalog.find((values) => numberOf(values.get('Type')) === OBJECT_MODULE
		&& Buffer.isBuffer(values.get('Owner')))
		?? catalog.find((values) => Buffer.isBuffer(values.get('Owner'))))?.get('Owner');
	const negative = catalog
		.map((values) => numberOf(values.get('Id')) ?? 0)
		.filter((id) => id < 0);
	const objectId = maxOrDefault(negative, -(2 ** 31)) + OBJECT_ID_STEP;
	objects.insertNamedRow(new Map<string, AccessScalar>([
		['Id', objectId], ['ParentId', numberOf(container.get('Id'))!], ['Name', name],
		['Type', OBJECT_MODULE], ['Flags', 0],
		['Owner', Buffer.isBuffer(owner) ? owner : null],
		['DateCreate', when], ['DateUpdate', when],
	]));
	openOptionalCatalogTable(store, 'MSysNavPaneObjectIDs')?.insertNamedRow(new Map<string, AccessScalar>([
		['Id', objectId], ['Name', name], ['Type', NAV_MODULE_TYPE],
	]));
	const groups = openOptionalCatalogTable(store, 'MSysNavPaneGroupToObjects');
	if (!groups) {
		return;
	}
	const positions = groups.rows()
		.map((row) => decodeRowValues(row.bytes, groups.definition))
		.filter((values) => numberOf(values?.get('GroupID')) === NAV_MODULE_GROUP)
		.map((values) => numberOf(values?.get('Position')) ?? -1);
	groups.insertNamedRow(new Map<string, AccessScalar>([
		['GroupID', NAV_MODULE_GROUP], ['ObjectID', objectId], ['Flags', 0], ['Icon', 0],
		['Position', maxOrDefault(positions, -1) + 1],
	]));
}

export function renameModuleCatalogRows(
	store: AccessPageStore,
	name: string,
	newName: string,
): void {
	const objects = openCatalogTable(store, 'MSysObjects');
	let objectId: number | undefined;
	for (const row of objects.rows()) {
		const values = decodeRowValues(row.bytes, objects.definition);
		if (numberOf(values?.get('Type')) === OBJECT_MODULE && values?.get('Name') === name) {
			objectId = numberOf(values.get('Id'));
			objects.updateNamedRow(row.id, new Map<string, AccessScalar>([['Name', newName]]));
			break;
		}
	}
	if (objectId === undefined) {
		return;
	}
	const nav = openOptionalCatalogTable(store, 'MSysNavPaneObjectIDs');
	for (const row of nav?.rows() ?? []) {
		const values = decodeRowValues(row.bytes, nav!.definition);
		if (numberOf(values?.get('Id')) === objectId) {
			nav!.updateNamedRow(row.id, new Map<string, AccessScalar>([['Name', newName]]));
		}
	}
}

export function deleteModuleCatalogRows(store: AccessPageStore, name: string): void {
	const objects = openCatalogTable(store, 'MSysObjects');
	let objectId: number | undefined;
	for (const row of objects.rows()) {
		const values = decodeRowValues(row.bytes, objects.definition);
		if (numberOf(values?.get('Type')) === OBJECT_MODULE && values?.get('Name') === name) {
			objectId = numberOf(values.get('Id'));
			objects.deleteRow(row.id, false);
			break;
		}
	}
	if (objectId === undefined) {
		return;
	}
	const nav = openOptionalCatalogTable(store, 'MSysNavPaneObjectIDs');
	for (const row of nav?.rows() ?? []) {
		const values = decodeRowValues(row.bytes, nav!.definition);
		if (numberOf(values?.get('Id')) === objectId) {
			nav!.deleteRow(row.id, false);
		}
	}
	const groups = openOptionalCatalogTable(store, 'MSysNavPaneGroupToObjects');
	for (const row of groups?.rows() ?? []) {
		const values = decodeRowValues(row.bytes, groups!.definition);
		if (numberOf(values?.get('ObjectID')) === objectId) {
			groups!.deleteRow(row.id, false);
		}
	}
}
