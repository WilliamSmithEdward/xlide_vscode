// Sheets and shapes in the explorer, where each host keeps them.
//
// An Excel workbook's sheets are a Sheets folder under the project, in tab
// order. A sheet with a module is its module row, named the way the VBE
// names it: `Sheet1 (Budget)`. A sheet with shapes and no module is a row of
// its own. The sheets with neither sit last, in a folder of their own,
// Sheets With No Code or Shapes. A sheet's shapes are a Shapes folder
// under its row, drawn only when it has one or more. Word's shapes belong to
// the document, so they are a Shapes folder under ThisDocument, one row per
// story (the body, a header, a footer). A PowerPoint slide is no module at
// all, so the slides are a folder of their own under the project.
//
// The sheets come from the workbook's own sheet list (vba/workbookSheets.ts),
// which every Excel format answers, and the shapes from a listing read when
// a sheet row or a Shapes folder is drawn, which the OOXML formats answer.
// Excel gives a worksheet its module only once the workbook's VBA editor has
// been opened after the sheet was added, and a workbook saved before then
// carries sheets with no module - SheetsFixture has three.
//
// Both are kept per project until the file changes or the tree refreshes.
// After a change the sheet list, which is cheap, is read again with a stamp
// of the shape parts, and the Sheets folder is drawn again only when a sheet
// was added, removed, renamed or given a module, or the stamp moved. The
// shapes are otherwise read again only for a row someone has open. A file
// that changes on every keystroke's auto-save thus costs the tree no drawing
// parse while nobody is looking at shapes.

import './uiI18nViewsCatalog';
import { uiT } from './uiI18n';
import * as vscode from 'vscode';
import * as path from 'path';
import { containerHostForPath } from './macroContainerUi';
import type { ProjectEngine } from './projectEngine';
import type { XlideNode } from './projectExplorer';
import type { ShapeInfo, ShapeKind } from './vba/shapes';
import type { ShapeSurface } from './vba/projectService';
import { canRunMacro, type ShapeHost } from './vba/shapeCapabilities';
import type { WorkbookSheet } from './vba/workbookSheets';
import { projectIdentityKey } from './xlideFileSystem';

/**
 * The host whose shape tools read a file, from its extension; undefined for a
 * file they cannot. The binary formats (.xlsb, .xls, .doc, .ppt) keep shapes
 * in records the engine does not write, and an add-in presentation has no
 * slides.
 */
export function shapeHostForPath(filePath: string): ShapeHost | undefined {
	switch (/\.([a-z0-9]+)$/i.exec(filePath)?.[1]?.toLowerCase()) {
		case 'xlsm': case 'xltm': case 'xlam': return 'excel';
		case 'docm': case 'dotm': return 'word';
		case 'pptm': case 'potm': case 'ppsm': return 'powerpoint';
		default: return undefined;
	}
}

/** What each kind of shape is called on its row. */
const KIND_LABEL_KEYS: Record<ShapeKind, string> = {
	shape: 'ui.views.shapes.kindAutoShape',
	textBox: 'ui.views.shapes.kindTextBox',
	line: 'ui.views.shapes.kindLine',
	picture: 'ui.views.shapes.kindPicture',
	chart: 'ui.views.shapes.kindChart',
	group: 'ui.views.shapes.kindGroup',
	button: 'ui.views.shapes.kindButton',
	checkBox: 'ui.views.shapes.kindCheckBox',
	optionButton: 'ui.views.shapes.kindOptionButton',
	dropDown: 'ui.views.shapes.kindDropDown',
	listBox: 'ui.views.shapes.kindListBox',
	scrollBar: 'ui.views.shapes.kindScrollBar',
	spinner: 'ui.views.shapes.kindSpinner',
	label: 'ui.views.shapes.kindLabel',
	groupBox: 'ui.views.shapes.kindGroupBox',
	editBox: 'ui.views.shapes.kindEditBox',
	formControl: 'ui.views.shapes.kindFormControl',
	activeX: 'ui.views.shapes.kindActiveX',
	placeholder: 'ui.views.shapes.kindPlaceholder',
	table: 'ui.views.shapes.kindTable',
	canvas: 'ui.views.shapes.kindCanvas',
	other: 'ui.views.shapes.kindOther',
};

const KIND_ICONS: Record<ShapeKind, string> = {
	shape: 'primitive-square', textBox: 'symbol-text', line: 'symbol-ruler', picture: 'file-media',
	chart: 'pie-chart', group: 'layers', button: 'run', checkBox: 'checklist', optionButton: 'record',
	dropDown: 'list-unordered', listBox: 'list-unordered', scrollBar: 'symbol-ruler', spinner: 'symbol-ruler',
	label: 'symbol-text', groupBox: 'symbol-structure', editBox: 'symbol-text', formControl: 'symbol-structure',
	activeX: 'window', placeholder: 'layout', table: 'table', canvas: 'layers', other: 'symbol-misc',
};

export function shapeKindLabel(kind: ShapeKind): string {
	const key = KIND_LABEL_KEYS[kind];
	return key ? uiT(key) : kind;
}

/** Word's note stories hold one story per note, so nothing is added to one from here. */
export function takesNewShapes(host: ShapeHost, surface: string): boolean {
	return host !== 'word' || !['footnotes', 'endnotes', 'comments'].includes(surface.toLowerCase());
}

/** What the tree knows about the file behind a row, for the commands that act on one. */
export interface ShapeRowContext {
	host: ShapeHost;
	/** The surface as the engine names it: a sheet, a slide, a story. */
	surface: string;
	shape?: ShapeInfo;
	/** Whether the shape is inside a group or canvas. */
	inGroup?: boolean;
}

/** The label of the folder that leads a workbook's rows, and of the one that ends its sheets. */
export const SHEETS_FOLDER_LABEL = 'Sheets';
export const BARE_SHEETS_FOLDER_LABEL = 'Sheets With No Code or Shapes';

type ShapeFolderKind = NonNullable<XlideNode['shapeFolder']>;

/** What a sheet row calls each kind, Excel's way. */
const SHEET_KIND_LABEL_KEYS: Record<WorkbookSheet['kind'], string> = {
	worksheet: 'ui.views.shapes.sheetKindWorksheet',
	chartsheet: 'ui.views.shapes.sheetKindChartSheet',
	dialogsheet: 'ui.views.shapes.sheetKindDialogSheet',
	macrosheet: 'ui.views.shapes.sheetKindMacroSheet',
};

function sheetKindLabel(kind: WorkbookSheet['kind']): string {
	return uiT(SHEET_KIND_LABEL_KEYS[kind]);
}

/**
 * The sheet and shape rows of the explorer. The explorer owns the tree and
 * asks this for the rows under a project, a module or one of the rows made
 * here, and for their tree items.
 */
export class ShapeRows {
	private readonly listings = new Map<string, ShapeSurface[]>();
	private readonly stale = new Set<string>();
	private readonly loads = new Map<string, Promise<ShapeSurface[]>>();
	private readonly failures = new Map<string, string>();
	/** Each workbook's sheets, by project, while the tree shows them. */
	private readonly catalogs = new Map<string, WorkbookSheet[]>();
	/** The stamp of each workbook's shape parts, read with its sheets. */
	private readonly shapeStamps = new Map<string, string>();
	private readonly catalogLoads = new Map<string, Promise<WorkbookSheet[] | undefined>>();
	private readonly catalogFailures = new Set<string>();
	/** The reason last given for each project whose sheets could not be listed. */
	private readonly catalogFailureSaid = new Map<string, string>();
	/** The sheet list each Sheets folder was last drawn from, as one comparable value. */
	private readonly sheetsDrawn = new Map<string, string>();
	/** One node per folder and per surface, so a redraw finds the row VS Code has. */
	private readonly folders = new Map<string, XlideNode>();
	private readonly projectFolderKeys = new Map<string, Set<string>>();
	private readonly ownedRowKeys = new WeakMap<XlideNode, string>();
	/** The rows whose shapes were drawn, and so are drawn again when the file changes. */
	private readonly opened = new Map<string, Set<XlideNode>>();
	private readonly parents = new WeakMap<XlideNode, XlideNode>();
	private readonly modulePlacements = new WeakMap<XlideNode, {
		parent: XlideNode; hasCode: boolean | undefined; current: () => boolean;
	}>();
	private readonly contexts = new WeakMap<XlideNode, ShapeRowContext>();
	/** A shape's member snapshot is usable only until its project refreshes. */
	private readonly shapeRenders = new WeakMap<XlideNode, () => boolean>();
	private readonly shapeRoots = new WeakMap<XlideNode, XlideNode>();
	/** The workbook sheet a sheet row stands for. */
	private readonly sheetOfRow = new WeakMap<XlideNode, WorkbookSheet>();
	/** The rows under a workbook's folder of bare sheets: module rows for empty sheet modules, sheet rows for sheets with none. */
	private readonly bareRows = new WeakMap<XlideNode, { rows: XlideNode[]; current: () => boolean }>();
	private generation = 0;
	private readonly renderVersions = new Map<string, number>();
	private disposed = false;

	constructor(
		private readonly bridge: ProjectEngine,
		private readonly fire: (node?: XlideNode) => void,
		private readonly out?: vscode.OutputChannel,
	) {}

	dispose(): void {
		if (this.disposed) { return; }
		this.disposed = true;
		this.clear();
	}

	/** Forget every listing and row: the tree is being drawn again from the files. */
	clear(): void {
		this.generation++;
		this.renderVersions.clear();
		this.listings.clear();
		this.stale.clear();
		this.loads.clear();
		this.failures.clear();
		this.catalogs.clear();
		this.shapeStamps.clear();
		this.catalogLoads.clear();
		this.catalogFailures.clear();
		this.sheetsDrawn.clear();
		this.folders.clear();
		this.projectFolderKeys.clear();
		this.opened.clear();
	}

	/**
	 * A file changed, by a shape edit or a save from outside: its listing is
	 * read again when next asked for, and the shape rows someone opened are
	 * redrawn, which asks. The sheet list, which is cheap, is read again
	 * now, and the Sheets folder redrawn when it differs from what the
	 * folder shows: a sheet added, removed, renamed or given a module, or a
	 * change in the shape parts, which can move a sheet within the folder.
	 * Nothing else is read, since a file that changes on every keystroke's
	 * auto-save should cost the tree nothing while its shapes are not on
	 * screen.
	 */
	refresh(filePath: string, options: { shapesChanged?: boolean } = {}): void {
		if (this.disposed) { return; }
		const project = projectIdentityKey(filePath);
		this.renderVersions.set(project, (this.renderVersions.get(project) ?? 0) + 1);
		this.failures.delete(project);
		this.loads.delete(project);
		if (this.listings.has(project)) { this.stale.add(project); }
		this.catalogs.delete(project);
		this.catalogLoads.delete(project);
		this.catalogFailures.delete(project);
		for (const node of this.opened.get(project) ?? []) { this.fire(node); }
		const sheets = this.folders.get(folderKey(filePath, 'sheets', undefined));
		const drawn = this.sheetsDrawn.get(project);
		if (!sheets || drawn === undefined) {
			return;
		}
		if (options.shapesChanged) {
			// XLIDE's own shape edit: a sheet may have its first shape now, or
			// its last one gone, which moves it between the folder's rows.
			this.fire(sheets);
			return;
		}
		const generation = this.generation;
		void this.catalog(filePath).then((catalog) => {
			if (this.generation === generation && catalog && this.catalogs.get(project) === catalog
				&& this.sheetsSignature(project, catalog) !== drawn) {
				this.fire(sheets);
			}
		});
	}

	/** Code edits change sheet placement without changing the catalog or shapes. */
	moduleCodeChanged(filePath: string): void {
		if (this.disposed) { return; }
		const project = projectIdentityKey(filePath);
		this.renderVersions.set(project, (this.renderVersions.get(project) ?? 0) + 1);
		const sheets = this.folders.get(folderKey(filePath, 'sheets', undefined));
		if (sheets) { this.fire(sheets); }
	}

	/** A refresh revokes derived rows as well as the reads that populate caches. */
	private renderCurrent(filePath: string): () => boolean {
		const project = projectIdentityKey(filePath);
		const generation = this.generation;
		const version = this.renderVersions.get(project) ?? 0;
		return () => generation === this.generation && version === (this.renderVersions.get(project) ?? 0);
	}

	/** The surface and shape a row stands for, for the commands on it. */
	contextOf(node: XlideNode): ShapeRowContext | undefined {
		if (this.disposed || this.retired(node)
			|| (node.kind === 'shape' && !this.shapeRenders.get(node)?.())) { return undefined; }
		return this.contexts.get(node);
	}

	/** The row a row made here sits under, and the Sheets folder a sheet's module row sits under. */
	parentOf(node: XlideNode): XlideNode | undefined {
		return this.parents.get(node);
	}

	/** Whether Sheets has classified this module using the current shape listing. */
	moduleParentReady(module: XlideNode): boolean {
		const placement = this.modulePlacements.get(module);
		return !!placement && placement.current() && placement.hasCode === module.hasCode
			&& this.parents.get(module) === placement.parent;
	}

	/**
	 * The Shapes folder that goes first under a module row: a worksheet's,
	 * when the sheet has one or more shapes to show; a Word document's
	 * always, since that is where a shape is added.
	 */
	async moduleFolder(module: XlideNode): Promise<XlideNode | undefined> {
		if (this.disposed) { return undefined; }
		const current = this.renderCurrent(module.filePath);
		const host = shapeHostForPath(module.filePath);
		if (!module.moduleName || !host) {
			return undefined;
		}
		if (host === 'word') {
			if (module.documentType !== 'document') {
				return undefined;
			}
			const folder = this.folder(module.filePath, 'module', uiT('ui.views.shapes.shapesFolder'), { moduleName: module.moduleName });
			this.parents.set(folder, module);
			return folder;
		}
		if (host !== 'excel' || module.sheetName === undefined) {
			return undefined;
		}
		const surfaces = await this.surfacesIfAny(module.filePath);
		if (this.disposed) { return undefined; }
		if (!current()) { return this.moduleFolder(module); }
		const sheet = sheetOfModule(surfaces, module.moduleName);
		if (!sheet || sheet.shapes.length === 0) {
			return undefined;
		}
		const folder = this.folder(module.filePath, 'module', uiT('ui.views.shapes.shapesFolder'), { moduleName: module.moduleName });
		this.parents.set(folder, module);
		return folder;
	}

	/**
	 * The rows that lead a project's: a presentation's Slides folder, or a
	 * workbook's Sheets folder; and the module rows left for the project
	 * itself, since a sheet's module row is drawn under Sheets, named for
	 * its sheet. A workbook whose sheets cannot be listed keeps every module
	 * at the project, as before there was a Sheets folder.
	 */
	async projectRows(
		project: XlideNode,
		modules: readonly XlideNode[],
	): Promise<{ folders: XlideNode[]; modules: XlideNode[] }> {
		if (this.disposed) { return { folders: [], modules: [] }; }
		const current = this.renderCurrent(project.filePath);
		if (shapeHostForPath(project.filePath) === 'powerpoint') {
			const slides = this.folder(project.filePath, 'slides', uiT('ui.views.shapes.slidesFolder'));
			this.parents.set(slides, project);
			return { folders: [slides], modules: [...modules] };
		}
		const catalog = await this.catalog(project.filePath);
		if (this.disposed) { return { folders: [], modules: [] }; }
		if (!current()) { return this.projectRows(project, modules); }
		if (!catalog) {
			for (const module of modules) { this.unplaceModuleRow(module); }
			return { folders: [], modules: [...modules] };
		}
		const sheets = this.folder(project.filePath, 'sheets', uiT('ui.views.shapes.sheetsFolder'));
		sheets.itemCount = catalog.length;
		this.parents.set(sheets, project);
		const byCodeName = new Map<string, WorkbookSheet>();
		for (const sheet of catalog) {
			if (sheet.codeName) { byCodeName.set(sheet.codeName.toLowerCase(), sheet); }
		}
		const rest: XlideNode[] = [];
		for (const module of modules) {
			const sheet = module.kind === 'module' && module.moduleName
				? byCodeName.get(module.moduleName.toLowerCase())
				: undefined;
			if (sheet) {
				const placement = this.modulePlacements.get(module);
				this.placeModuleRow(module, sheet, this.moduleParentReady(module) ? placement!.parent : sheets);
			} else {
				this.unplaceModuleRow(module);
				rest.push(module);
			}
		}
		return { folders: [sheets], modules: rest };
	}

	/** A flat module must not retain a sheet's label or its old reveal path. */
	private unplaceModuleRow(module: XlideNode): void {
		if (module.kind !== 'module') { return; }
		this.parents.delete(module);
		this.modulePlacements.delete(module);
		module.sheetName = undefined;
		module.label = module.moduleName ?? module.label;
	}

	/** A sheet's module row: under the Sheets folder, named the way the VBE names it. */
	private placeModuleRow(module: XlideNode, sheet: WorkbookSheet, sheets: XlideNode): void {
		module.sheetName = sheet.name;
		module.label = `${module.moduleName} (${sheet.name})`;
		this.parents.set(module, sheets);
	}

	private confirmModuleRow(module: XlideNode, sheet: WorkbookSheet, parent: XlideNode, current: () => boolean): void {
		this.placeModuleRow(module, sheet, parent);
		this.modulePlacements.set(module, { parent, hasCode: module.hasCode, current });
	}

	/** The rows under a row made here. */
	async children(node: XlideNode, modulesOf: () => Promise<readonly XlideNode[]>): Promise<XlideNode[]> {
		if (this.disposed || this.retired(node)) { return []; }
		const current = this.renderCurrent(node.filePath);
		if (node.kind === 'shape') {
			const context = this.contexts.get(node);
			if (!context) { return []; }
			if (this.shapeRenders.get(node)?.()) {
				return (node.shape?.shapes ?? []).map((member) => this.shapeRow(node, context.host, context.surface, member, true));
			}
		}
		if (node.kind !== 'shapes' && node.kind !== 'surface' && node.kind !== 'shape') { return []; }
		if (node.shapeFolder === 'sheets') {
			const modules = await modulesOf();
			if (this.disposed) { return []; }
			if (!current()) { return this.children(node, modulesOf); }
			return this.sheetRows(node, modules, modulesOf);
		}
		if (node.shapeFolder === 'bareSheets') {
			const sheets = this.parents.get(node);
			// VS Code can expand a retained child before redrawing its parent.
			// Rebuild classification after refresh, but never revive cleared rows.
			if (!sheets || this.folders.get(folderKey(node.filePath, 'bareSheets', undefined)) !== node
				|| this.folders.get(folderKey(node.filePath, 'sheets', undefined)) !== sheets) { return []; }
			const cached = this.bareRows.get(node);
			if (cached?.current()) { return cached.rows; }
			await this.children(sheets, modulesOf);
			return this.children(node, modulesOf);
		}
		const host = shapeHostForPath(node.filePath);
		if (!host) { return []; }
		if (node.kind !== 'shape') {
			const project = projectIdentityKey(node.filePath);
			let opened = this.opened.get(project);
			if (!opened) { this.opened.set(project, opened = new Set()); }
			opened.add(node);
		}
		let surfaces: ShapeSurface[];
		try {
			surfaces = await this.surfaces(node.filePath);
		} catch (err) {
			if (this.disposed || this.retired(node)) { return []; }
			if (!current()) { return this.children(node, modulesOf); }
			return [this.infoRow(node, uiT('ui.views.shapes.couldNotBeRead'), err instanceof Error ? err.message : String(err))];
		}
		if (this.disposed || this.retired(node)) { return []; }
		if (!current()) { return this.children(node, modulesOf); }
		if (node.kind === 'shape') {
			let ancestor: XlideNode | undefined = this.parents.get(node);
			while (ancestor?.kind === 'shape') { ancestor = this.parents.get(ancestor); }
			if (ancestor && this.retired(ancestor)) { this.contexts.delete(node); return []; }
			const surface = host === 'excel' && ancestor?.shapeFolder === 'module'
				? sheetOfModule(surfaces, ancestor.moduleName ?? '')
				: surfaces.find(s => s.surface.toLowerCase() === node.surface?.toLowerCase());
			let level: readonly ShapeInfo[] = surface?.shapes ?? [];
			let shape: ShapeInfo | undefined;
			for (const name of node.shapePath ?? [node.label]) {
				shape = level.find(candidate => candidate.name.toLowerCase() === name.toLowerCase());
				level = shape?.shapes ?? [];
				if (!shape) { break; }
			}
			if (!shape || !surface) { this.contexts.delete(node); return []; }
			node.shape = shape;
			node.label = shape.name;
			node.surface = surface.surface;
			this.contexts.set(node, { ...this.contexts.get(node)!, host, surface: surface.surface, shape });
			this.shapeRenders.set(node, current);
			return level.map(member => this.shapeRow(node, host, surface.surface, member, true));
		}
		if (node.kind === 'surface') {
			const surface = surfaces.find((s) => s.surface.toLowerCase() === node.surface?.toLowerCase());
			if (surface) {
				node.label = node.surface = surface.surface;
				const context = this.contexts.get(node);
				if (context) { this.contexts.set(node, { ...context, surface: surface.surface }); }
			}
			if (host !== 'excel') {
				return this.shapeRowsOf(node, host, surface);
			}
			// A sheet's shapes sit in a Shapes folder under it, as a module's do.
			if (!surface || surface.shapes.length === 0) { return []; }
			const folder = this.folder(node.filePath, 'surface', uiT('ui.views.shapes.shapesFolder'), { surface: surface.surface });
			this.parents.set(folder, node);
			this.contexts.set(folder, { host, surface: surface.surface });
			return [folder];
		}
		switch (node.shapeFolder) {
			case 'module': {
				if (host === 'excel') {
					const sheet = sheetOfModule(surfaces, node.moduleName ?? '');
					if (sheet) { this.contexts.set(node, { host, surface: sheet.surface }); }
					return this.shapeRowsOf(node, host, sheet);
				}
				// Word: the body always, since it is where a shape is added,
				// and any other story that holds one.
				this.contexts.set(node, { host, surface: surfaces[0]?.surface ?? 'Document' });
				return surfaces
					.filter((s, index) => index === 0 || s.shapes.length > 0)
					.map((s) => this.surfaceRow(node, host, s));
			}
			case 'surface': {
				const surface = surfaces.find((s) => s.surface.toLowerCase() === node.surface?.toLowerCase());
				if (surface) {
					node.surface = surface.surface;
					this.contexts.set(node, { host, surface: surface.surface });
				}
				return this.shapeRowsOf(node, host, surface);
			}
			case 'slides':
				return surfaces.map((s) => this.surfaceRow(node, host, s));
			default:
				return [];
		}
	}

	/**
	 * The surface a folder or surface row adds a shape to: the row's own, or
	 * for a worksheet module's Shapes folder the sheet the module stands for.
	 * Sheet rows and their folders resolve the current worksheet catalog,
	 * including empty sheets that have no entry in the shape listing.
	 */
	async surfaceOf(node: XlideNode): Promise<ShapeRowContext | undefined> {
		if (this.disposed || this.retired(node)) { return undefined; }
		const host = shapeHostForPath(node.filePath);
		if (host === 'excel' && (node.kind === 'surface' || node.shapeFolder === 'surface')) {
			const current = this.renderCurrent(node.filePath);
			const catalog = await this.catalog(node.filePath);
			if (this.disposed || this.retired(node)) { return undefined; }
			if (!current()) { return this.surfaceOf(node); }
			const row = node.kind === 'surface' ? node : this.parents.get(node);
			const previous = row ? this.sheetOfRow.get(row) : undefined;
			const sheet = catalog?.find(candidate => previous?.codeName
				? candidate.codeName?.toLowerCase() === previous.codeName.toLowerCase()
				: candidate.name.toLowerCase() === node.surface?.toLowerCase());
			const context = sheet?.kind === 'worksheet' ? { host, surface: sheet.name } : undefined;
			if (context) { this.contexts.set(node, context); }
			else { this.contexts.delete(node); }
			return context;
		}
		if (!host || node.kind !== 'shapes' || node.shapeFolder !== 'module') { return this.contexts.get(node); }
		// A module folder survives a sheet rename. Its last drawn context is
		// only presentation state; commands resolve the current cached listing.
		const current = this.renderCurrent(node.filePath);
		let surfaces: ShapeSurface[];
		try {
			surfaces = await this.surfaces(node.filePath);
		} catch (err) {
			if (this.disposed || this.retired(node)) { return undefined; }
			if (!current()) { return this.surfaceOf(node); }
			throw err;
		}
		if (this.disposed || this.retired(node)) { return undefined; }
		if (!current()) { return this.surfaceOf(node); }
		const sheet = sheetOfModule(surfaces, node.moduleName ?? '');
		const context = host === 'word' ? { host, surface: surfaces[0]?.surface ?? 'Document' }
			: sheet ? { host, surface: sheet.surface } : undefined;
		if (context) { this.contexts.set(node, context); }
		else { this.contexts.delete(node); }
		return context;
	}

	/** The tree item for a row made here. */
	treeItem(node: XlideNode): vscode.TreeItem {
		const context = this.contexts.get(node);
		switch (node.kind) {
			case 'shapes': {
				const item = new vscode.TreeItem(node.label, vscode.TreeItemCollapsibleState.Collapsed);
				item.id = `sf::${folderKey(node.filePath, node.shapeFolder ?? '', node.moduleName ?? node.surface)}`;
				item.iconPath = new vscode.ThemeIcon(node.shapeFolder === 'sheets' ? 'table' : 'layers');
				if (node.shapeFolder === 'slides') {
					item.contextValue = 'shapeFolder';
					item.tooltip = uiT('ui.views.shapes.slidesFolderTooltip');
				} else if (node.shapeFolder === 'sheets') {
					item.contextValue = 'sheetsFolder';
					item.description = node.itemCount === 1
						? uiT('ui.views.shapes.oneSheet')
						: uiT('ui.views.shapes.manySheets', { count: node.itemCount ?? 0 });
					item.tooltip = uiT('ui.views.shapes.sheetsFolderTooltip');
				} else if (node.shapeFolder === 'bareSheets') {
					item.contextValue = 'shapeFolder';
					item.description = node.itemCount === 1
						? uiT('ui.views.shapes.oneSheet')
						: uiT('ui.views.shapes.manySheets', { count: node.itemCount ?? 0 });
					item.tooltip = uiT('ui.views.shapes.bareSheetsFolderTooltip');
				} else {
					item.contextValue = 'shapeFolder-add';
					item.tooltip = shapeHostForPath(node.filePath) === 'word'
						? uiT('ui.views.shapes.wordShapesFolderTooltip')
						: node.shapeFolder === 'surface'
							? uiT('ui.views.shapes.surfaceShapesFolderTooltip', { surface: node.surface ?? '' })
							: uiT('ui.views.shapes.moduleShapesFolderTooltip', { moduleName: node.moduleName ?? '' });
				}
				return item;
			}
			case 'surface': {
				const sheet = this.sheetOfRow.get(node);
				if (sheet) {
					return this.sheetItem(node, sheet, context);
				}
				const item = new vscode.TreeItem(node.label, vscode.TreeItemCollapsibleState.Collapsed);
				item.id = surfaceItemId(node);
				const host = context?.host;
				item.iconPath = new vscode.ThemeIcon(host === 'powerpoint' ? 'preview' : host === 'word' ? 'note' : 'table');
				item.description = node.itemCount === 1
					? uiT('ui.views.shapes.oneShape')
					: uiT('ui.views.shapes.manyShapes', { count: node.itemCount ?? 0 });
				item.contextValue = host && takesNewShapes(host, node.surface ?? '') ? 'shapeSurface-add' : 'shapeSurface';
				return item;
			}
			case 'shape':
				return this.shapeItem(node, context);
			default: {
				const item = new vscode.TreeItem(node.label, vscode.TreeItemCollapsibleState.None);
				item.id = `ns::${projectIdentityKey(node.filePath)}::${node.surface ?? node.moduleName ?? ''}::${node.label}`;
				item.iconPath = new vscode.ThemeIcon(node.errorMessage ? 'warning' : 'info');
				item.contextValue = 'noShapes';
				if (node.errorMessage) { item.tooltip = node.errorMessage; }
				return item;
			}
		}
	}

	/** Every surface of a file with its shapes, read once per project until it changes. */
	surfaces(filePath: string): Promise<ShapeSurface[]> {
		if (this.disposed) { return Promise.resolve([]); }
		const project = projectIdentityKey(filePath);
		const cached = this.listings.get(project);
		if (cached && !this.stale.has(project)) { return Promise.resolve(cached); }
		const failed = this.failures.get(project);
		if (failed !== undefined) { return Promise.reject(new Error(failed)); }
		let load = this.loads.get(project);
		if (!load) {
			const generation = this.generation;
			const started = this.bridge.call<{ surfaces?: ShapeSurface[] }>('listShapes', { path: filePath }).then(
				(result) => {
					if (this.disposed) { return []; }
					const surfaces = Array.isArray(result?.surfaces) ? result.surfaces : [];
					if (this.generation === generation && this.loads.get(project) === started) {
						this.listings.set(project, surfaces);
						this.stale.delete(project);
					}
					return surfaces;
				},
				(err: unknown) => {
					if (this.disposed) { return []; }
					const message = err instanceof Error ? err.message : String(err);
					if (this.generation === generation && this.loads.get(project) === started) {
						this.out?.appendLine(`[projectExplorer] The shapes of "${path.basename(filePath)}" could not be read: ${message}`);
						this.failures.set(project, message);
					}
					throw err;
				},
			);
			load = started;
			const settled = (): void => { if (this.loads.get(project) === started) { this.loads.delete(project); } };
			started.then(settled, settled);
			this.loads.set(project, started);
		}
		return load;
	}

	/**
	 * The workbook's sheets in tab order, read once per project; undefined
	 * for a file that is not a workbook, or whose sheets could not be read,
	 * which is said once in the output channel.
	 */
	catalog(filePath: string): Promise<WorkbookSheet[] | undefined> {
		if (this.disposed) { return Promise.resolve(undefined); }
		if (containerHostForPath(filePath) !== 'excel') { return Promise.resolve(undefined); }
		const project = projectIdentityKey(filePath);
		const cached = this.catalogs.get(project);
		if (cached) { return Promise.resolve(cached); }
		if (this.catalogFailures.has(project)) { return Promise.resolve(undefined); }
		let load = this.catalogLoads.get(project);
		if (!load) {
			const generation = this.generation;
			const started: Promise<WorkbookSheet[] | undefined> = this.bridge
				.call<{ sheets?: WorkbookSheet[]; shapePartsStamp?: string }>('listWorkbookSheets', { path: filePath })
				.then((result) => {
					if (this.disposed) { return undefined; }
					if (!Array.isArray(result?.sheets)) {
						throw new Error('The sheet list did not come back as one.');
					}
					if (this.generation === generation && this.catalogLoads.get(project) === started) {
						this.catalogs.set(project, result.sheets);
						this.shapeStamps.set(project, result.shapePartsStamp ?? '');
						this.pruneWorkbookRows(project, result.sheets);
					}
					return result.sheets;
				})
				.catch((err: unknown) => {
					// An answer that is not a sheet list fails the same way as
					// no answer: the workbook keeps its flat listing. Said once
					// per reason, not on every save of a file that never reads.
					const message = err instanceof Error ? err.message : String(err);
					if (this.generation === generation && this.catalogLoads.get(project) === started) {
						if (this.catalogFailureSaid.get(project) !== message) {
							this.catalogFailureSaid.set(project, message);
							this.out?.appendLine(`[projectExplorer] The sheets of "${path.basename(filePath)}" could not be listed: ${message}`);
						}
						this.catalogFailures.add(project);
					}
					return undefined;
				});
			load = started;
			const settled = (): void => { if (this.catalogLoads.get(project) === started) { this.catalogLoads.delete(project); } };
			started.then(settled, settled);
			this.catalogLoads.set(project, started);
		}
		return load;
	}

	/** What a redraw of a workbook's Sheets folder would change, as one comparable value. */
	private sheetsSignature(project: string, catalog: readonly WorkbookSheet[]): string {
		return `${catalogSignature(catalog)}\n${this.shapeStamps.get(project) ?? ''}`;
	}

	/** The shapes listing, or none: for a format the shape tools do not read, and for a listing that failed. */
	private async surfacesIfAny(filePath: string): Promise<ShapeSurface[]> {
		if (!shapeHostForPath(filePath)) { return []; }
		try {
			return await this.surfaces(filePath);
		} catch {
			return [];
		}
	}

	/**
	 * The rows of the Sheets folder, in tab order: a sheet's module row, or
	 * the sheet itself when it has shapes and no module; and, last, the
	 * folder of sheets with neither. What the shapes listing cannot say - a
	 * format it does not read, a drawing that would not parse - counts as no
	 * shapes, so the sheet is still listed, in that folder.
	 */
	private async sheetRows(folder: XlideNode, modules: readonly XlideNode[], modulesOf: () => Promise<readonly XlideNode[]>): Promise<XlideNode[]> {
		const current = this.renderCurrent(folder.filePath);
		const catalog = (await this.catalog(folder.filePath)) ?? [];
		if (this.disposed) { return []; }
		if (!current()) { return this.children(folder, modulesOf); }
		const surfaces = await this.surfacesIfAny(folder.filePath);
		if (this.disposed) { return []; }
		if (!current()) { return this.children(folder, modulesOf); }
		const project = projectIdentityKey(folder.filePath);
		this.sheetsDrawn.set(project, this.sheetsSignature(project, catalog));
		const bySurface = new Map<string, ShapeSurface>();
		for (const surface of surfaces) {
			const name = surface.surface;
			// Match Array.find: the first exact name wins, even without shapes.
			if (!bySurface.has(name)) { bySurface.set(name, surface); }
		}
		const byName = new Map<string, XlideNode>();
		for (const module of modules) {
			if (module.kind === 'module' && module.moduleName) { byName.set(module.moduleName.toLowerCase(), module); }
		}
		const rows: XlideNode[] = [];
		// Filled as the sheets are met, in tab order, and drawn under the
		// folder at the end. Every sheet has a module once the VBA project
		// exists, nearly all of them empty, so an empty module goes here with
		// the sheets that have none: its row still opens the module.
		const bare: Array<{ sheet: WorkbookSheet; module?: XlideNode }> = [];
		for (const sheet of catalog) {
			const module = sheet.codeName ? byName.get(sheet.codeName.toLowerCase()) : undefined;
			const surface = bySurface.get(sheet.name);
			const hasShapes = surface !== undefined && surface.shapes.length > 0;
			if (module && (module.hasCode !== false || hasShapes)) {
				// Named here as well: a Sheets folder drawn again on its own,
				// after a sheet was renamed, shows the new name.
				this.confirmModuleRow(module, sheet, folder, current);
				rows.push(module);
				continue;
			}
			if (!module && hasShapes) {
				rows.push(this.sheetRow(folder, sheet, surface));
			} else {
				bare.push({ sheet, module });
			}
		}
		if (bare.length > 0) {
			const none = this.folder(folder.filePath, 'bareSheets', uiT('ui.views.shapes.bareSheetsFolder'));
			none.itemCount = bare.length;
			this.parents.set(none, folder);
			this.bareRows.set(none, { current, rows: bare.map(({ sheet, module }) => {
				if (module) {
					this.confirmModuleRow(module, sheet, none, current);
					return module;
				}
				return this.sheetRow(none, sheet, undefined);
			}) });
			rows.push(none);
		} else {
			const none = this.folders.get(folderKey(folder.filePath, 'bareSheets', undefined));
			if (none) {
				none.itemCount = 0;
				this.bareRows.set(none, { rows: [], current });
			}
		}
		return rows;
	}

	private folder(
		filePath: string,
		kind: ShapeFolderKind,
		label: string,
		owner: { moduleName?: string; surface?: string } = {},
	): XlideNode {
		const key = folderKey(filePath, kind, owner.moduleName ?? owner.surface);
		let node = this.folders.get(key);
		if (!node) {
			node = {
				kind: 'shapes',
				label,
				filePath,
				shapeFolder: kind,
				...(owner.moduleName ? { moduleName: owner.moduleName } : {}),
				...(owner.surface ? { surface: owner.surface } : {}),
			};
			this.rememberRow(key, node);
		} else {
			node.label = label;
		}
		// Folder keys ignore case, but shape lookup needs the current surface name.
		if (owner.surface !== undefined) { node.surface = owner.surface; }
		return node;
	}

	/** A slide's or story's row: one object per surface, so a redraw finds the row VS Code has. */
	private surfaceRow(parent: XlideNode, host: ShapeHost, surface: ShapeSurface): XlideNode {
		const node = this.surfaceNode(parent.filePath, surface.surface);
		node.itemCount = surface.shapes.length;
		this.parents.set(node, parent);
		this.contexts.set(node, { host, surface: surface.surface });
		return node;
	}

	/**
	 * A sheet's own row, for a sheet with no module: with its shapes, under
	 * Sheets; with none, under Sheets With No Code or Shapes. A worksheet
	 * the shape tools can write takes a new shape from its row.
	 */
	private sheetRow(parent: XlideNode, sheet: WorkbookSheet, surface: ShapeSurface | undefined): XlideNode {
		const node = this.surfaceNode(parent.filePath, sheet.name);
		node.itemCount = surface?.shapes.length ?? 0;
		this.parents.set(node, parent);
		this.sheetOfRow.set(node, sheet);
		const host = shapeHostForPath(parent.filePath);
		if (host === 'excel' && sheet.kind === 'worksheet') {
			this.contexts.set(node, { host, surface: sheet.name });
		} else {
			this.contexts.delete(node);
		}
		return node;
	}

	private surfaceNode(filePath: string, surface: string): XlideNode {
		const key = `${projectIdentityKey(filePath)}::surface::${surface.toLowerCase()}`;
		let node = this.folders.get(key);
		if (!node) {
			node = { kind: 'surface', label: surface, filePath, surface };
			this.rememberRow(key, node);
		} else {
			node.label = surface;
			node.surface = surface;
		}
		return node;
	}

	private rememberRow(key: string, node: XlideNode): void {
		this.folders.set(key, node);
		this.ownedRowKeys.set(node, key);
		const project = projectIdentityKey(node.filePath);
		let keys = this.projectFolderKeys.get(project);
		if (!keys) { this.projectFolderKeys.set(project, keys = new Set()); }
		keys.add(key);
	}

	private retired(node: XlideNode): boolean {
		const owner = this.shapeRoots.get(node) ?? node;
		const key = this.ownedRowKeys.get(owner);
		return key !== undefined && this.folders.get(key) !== owner;
	}

	/** A successful current catalog retires deleted sheets without scanning other projects. */
	private pruneWorkbookRows(project: string, catalog: readonly WorkbookSheet[]): void {
		const names = new Set(catalog.map(sheet => sheet.name.toLowerCase()));
		const codes = new Set(catalog.flatMap(sheet => sheet.codeName ? [sheet.codeName.toLowerCase()] : []));
		const keys = this.projectFolderKeys.get(project);
		const opened = this.opened.get(project);
		for (const key of keys ?? []) {
			const node = this.folders.get(key)!;
			if (node.kind === 'surface' || node.shapeFolder === 'surface') {
				const row = node.kind === 'surface' ? node : this.parents.get(node);
				const code = row ? this.sheetOfRow.get(row)?.codeName : undefined;
				if (names.has(node.surface?.toLowerCase() ?? '') || (code && codes.has(code.toLowerCase()))) { continue; }
			} else if (node.shapeFolder === 'module') {
				if (codes.has(node.moduleName?.toLowerCase() ?? '')) { continue; }
			} else { continue; }
			this.folders.delete(key);
			keys!.delete(key);
			opened?.delete(node);
			this.contexts.delete(node);
			this.parents.delete(node);
			this.sheetOfRow.delete(node);
		}
		if (opened?.size === 0) { this.opened.delete(project); }
	}

	private shapeRowsOf(parent: XlideNode, host: ShapeHost, surface: ShapeSurface | undefined): XlideNode[] {
		if (!surface || surface.shapes.length === 0) {
			return [this.infoRow(parent, uiT('ui.views.shapes.noShapes'))];
		}
		return surface.shapes.map((shape) => this.shapeRow(parent, host, surface.surface, shape, false));
	}

	private shapeRow(parent: XlideNode, host: ShapeHost, surface: string, shape: ShapeInfo, inGroup: boolean): XlideNode {
		const node: XlideNode = {
			kind: 'shape',
			label: shape.name,
			filePath: parent.filePath,
			surface,
			shape,
			shapePath: [...(parent.kind === 'shape' ? parent.shapePath ?? [] : []), shape.name],
		};
		this.parents.set(node, parent);
		this.contexts.set(node, { host, surface, shape, inGroup });
		this.shapeRenders.set(node, this.renderCurrent(node.filePath));
		this.shapeRoots.set(node, this.shapeRoots.get(parent) ?? parent);
		return node;
	}

	private infoRow(parent: XlideNode, label: string, errorMessage?: string): XlideNode {
		const node: XlideNode = {
			kind: 'noShapes',
			label,
			filePath: parent.filePath,
			...(parent.surface ? { surface: parent.surface } : {}),
			...(parent.moduleName ? { moduleName: parent.moduleName } : {}),
			...(errorMessage ? { errorMessage } : {}),
		};
		this.parents.set(node, parent);
		return node;
	}

	/** The row of a sheet with no module: its name, its kind, whether it is hidden, and what it holds. */
	private sheetItem(node: XlideNode, sheet: WorkbookSheet, context: ShapeRowContext | undefined): vscode.TreeItem {
		const shapes = node.itemCount ?? 0;
		const item = new vscode.TreeItem(
			node.label,
			shapes > 0 ? vscode.TreeItemCollapsibleState.Collapsed : vscode.TreeItemCollapsibleState.None,
		);
		item.id = surfaceItemId(node);
		item.iconPath = new vscode.ThemeIcon(sheet.kind === 'chartsheet' ? 'graph' : 'table');
		const kind = sheetKindLabel(sheet.kind);
		const notes = [
			sheet.kind === 'worksheet' ? '' : kind,
			sheet.state === 'hidden'
				? uiT('ui.views.shapes.stateHidden')
				: sheet.state === 'veryHidden'
					? uiT('ui.views.shapes.stateVeryHidden')
					: '',
		].filter(Boolean);
		if (notes.length > 0) { item.description = notes.join(', '); }
		item.contextValue = context ? 'shapeSurface-add' : 'shapeSurface';
		item.tooltip = shapes === 0
			? uiT('ui.views.shapes.sheetNoModuleTooltip', { name: sheet.name, kind })
			: shapes === 1
				? uiT('ui.views.shapes.sheetNoModuleOneShapeTooltip', { name: sheet.name, kind })
				: uiT('ui.views.shapes.sheetNoModuleManyShapesTooltip', { name: sheet.name, kind, count: shapes });
		return item;
	}

	private shapeItem(node: XlideNode, context: ShapeRowContext | undefined): vscode.TreeItem {
		const shape = node.shape!;
		const members = shape.shapes?.length ?? 0;
		const item = new vscode.TreeItem(
			node.label,
			members > 0 ? vscode.TreeItemCollapsibleState.Collapsed : vscode.TreeItemCollapsibleState.None,
		);
		item.id = `sh::${JSON.stringify([projectIdentityKey(node.filePath), node.surface?.toLowerCase(),
			(node.shapePath ?? [node.label]).map(name => name.toLowerCase())])}`;
		const icon = shape.kind === 'shape' && shape.geometry === 'ellipse' ? 'circle-large-outline' : KIND_ICONS[shape.kind] ?? 'symbol-misc';
		item.iconPath = new vscode.ThemeIcon(icon);
		const parts = [shapeKindLabel(shape.kind)];
		if (shape.macro) { parts.push(uiT('ui.views.shapes.runsMacro', { macro: shape.macro })); }
		if (shape.hidden) { parts.push(uiT('ui.views.shapes.stateHidden')); }
		item.description = parts.join(', ');
		const host = context?.host;
		const flags = [
			shape.kind !== 'activeX' ? 'edit' : '',
			host && canRunMacro(host, shape.kind) ? 'link' : '',
			shape.macro ? 'macro' : '',
			!context?.inGroup && shape.kind !== 'activeX' ? 'delete' : '',
		].filter(Boolean);
		item.contextValue = ['shape', ...flags].join('-');
		const lines = [uiT('ui.views.shapes.shapeTooltipHeader', {
			name: shape.name,
			kind: shapeKindLabel(shape.kind),
			surface: node.surface ?? '',
		})];
		if (shape.macro) { lines.push(uiT('ui.views.shapes.shapeTooltipRunsMacro', { macro: shape.macro })); }
		const where = shape.range ?? (shape.width !== undefined
			? (shape.left !== undefined
				? uiT('ui.views.shapes.shapeSizeAndPos', {
					width: shape.width,
					height: shape.height,
					left: shape.left,
					top: shape.top,
				})
				: uiT('ui.views.shapes.shapeSizeOnly', {
					width: shape.width,
					height: shape.height,
				}))
			: undefined);
		if (where) { lines.push(where); }
		if (shape.text) { lines.push(`"${shape.text.length > 80 ? `${shape.text.slice(0, 80)}...` : shape.text}"`); }
		if (shape.kind === 'activeX') {
			lines.push(uiT('ui.views.shapes.activeXTooltipNote'));
		}
		item.tooltip = lines.join('\n');
		if (shape.kind !== 'activeX') {
			item.command = { command: 'xlide.editShape', title: uiT('ui.views.shapes.editShapeTitle'), arguments: [node] };
		}
		return item;
	}
}

/** Surface identity follows the case-insensitive row cache, independently of its display name. */
function surfaceItemId(node: XlideNode): string {
	return `su::${JSON.stringify([projectIdentityKey(node.filePath), node.surface?.toLowerCase()])}`;
}

/** The worksheet a module stands for, by its code name. */
function sheetOfModule(surfaces: readonly ShapeSurface[], moduleName: string): ShapeSurface | undefined {
	const wanted = moduleName.toLowerCase();
	return surfaces.find((s) => s.codeName?.toLowerCase() === wanted);
}

/** A sheet list as one comparable value. */
function catalogSignature(catalog: readonly WorkbookSheet[]): string {
	return catalog.map((sheet) => `${sheet.name}|${sheet.codeName ?? ''}|${sheet.kind}|${sheet.state ?? ''}`).join('\n');
}

/** A folder's key in the row map, apart from the surface rows' keys, which a sheet's own row uses. */
function folderKey(filePath: string, kind: string, owner: string | undefined): string {
	return `${projectIdentityKey(filePath)}::folder::${kind}::${(owner ?? '').toLowerCase()}`;
}
