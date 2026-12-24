// Native project service: every VBA/cell operation XLIDE needs, implemented
// directly against the OOXML package and the MS-OVBA VBA project. This replaces
// the external backend entirely.
//
// Writes are atomic: the updated package is written to a sibling temp file and
// renamed over the original, so a failure part-way through never leaves a
// truncated project.

// The module text helpers live in moduleSource.ts, shared with the VB6
// project reader; they are re-exported here so every caller keeps its import.
export { joinVbaSource, splitVbaSource } from './moduleSource';
/** @public */
export type { ProcedureEntry } from './moduleSource';

export {
	addVbaProject,
	assertProjectAccess,
	classifyDocumentType,
	classifyModuleType,
	createProject,
	hasVbaProject,
	isProjectAccessLocked,
	projectCacheStatsForTests,
	resetProjectCacheForTests,
	shareProjectAccess,
	unlockProject,
	type DocumentType,
	type ModuleEntry,
	type ModuleType,
} from './projectServiceContainer';
/** @public */
export type { ProtectionInfo, WriteResult } from './projectServiceContainer';

export {
	appendVb6Sidecar,
	applyVb6FormDesignerOp,
	readVb6FormHeaderForTests,
	readVb6FormPreview,
	vb6SidecarFileFor,
} from './projectServiceVb6';
/** @public */
export type { Vb6PendingSidecar, Vb6SidecarRecord } from './projectServiceVb6';

/** @public */
export type { FormDesignerOp } from './projectServiceAccessForms';

export {
	addFormModule,
	applyFormDesignerOp,
	applyFormMarkup,
	duplicateFormControls,
	readFormDesignerSnapshot,
	readFormExport,
	readFormMarkup,
	readFormPreview,
	removeFormControls,
	restoreFormDesignerSnapshot,
	writeFormDesigner,
} from './projectServiceForms';

export {
	addReference,
	deleteModule,
	getModulesAndProtectionInfo,
	getProjectInfo,
	getProtectionInfo,
	listModules,
	listReferences,
	listSubs,
	readModule,
	readModules,
	readModulesFromBuffer,
	removeReference,
	renameModule,
	validateProject,
	writeModule,
} from './projectServiceModules';

export {
	editShape,
	listShapes,
	listSheets,
	listWorkbookSheets,
	readCells,
	readFormulas,
	shapeMacros,
	writeCells,
	type ShapeMacro,
	type ShapeSurface,
} from './projectServiceSheetsShapes';
