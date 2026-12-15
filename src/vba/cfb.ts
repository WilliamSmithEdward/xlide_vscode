// Compound File Binary (CFB / OLE2) reader and writer - [MS-CFB].
//
// vbaProject.bin is a CFB container: a 512-byte header, then fixed-size
// sectors chained by a FAT (and a mini-FAT for streams under 4096 bytes),
// with a red-black directory tree naming the storages and streams.
//
// The writer does a full canonical rebuild rather than patching sectors in
// place: every stream is re-laid-out from scratch in a fresh
// [mini-stream][streams][directory][mini-FAT][FAT] layout. Rebuilding is much
// easier to get provably right than incremental sector surgery, and Excel only
// requires a spec-valid file, not a byte-identical one. Per-entry metadata
// (CLSID, state, colour, timestamps) is preserved verbatim from the original
// entry bytes so nothing outside our control changes.

const MAGIC = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);

export const FREESECT = 0xffffffff;
export const ENDOFCHAIN = 0xfffffffe;
const FATSECT = 0xfffffffd;
const DIFSECT = 0xfffffffc;
/** FAT sector numbers the header itself holds ([MS-CFB] 2.2). */
const DIFAT_HEADER_ENTRIES = 109;
/** FAT sector numbers per DIFAT sector; the last slot links to the next one ([MS-CFB] 2.5). */
const DIFAT_ENTRIES_PER_SECTOR = 127;
const NOSTREAM = 0xffffffff;

const OBJTYPE_EMPTY = 0;
const OBJTYPE_STORAGE = 1;
const OBJTYPE_STREAM = 2;
const OBJTYPE_ROOT = 5;

const HEADER_SIZE = 512;
const DIR_ENTRY_SIZE = 128;

/** Output geometry: v3 (512-byte sectors, 64-byte mini-sectors). */
const SECTOR = 512;
const MINI = 64;
const CUTOFF = 4096;
const ENTRIES_PER_SECTOR = SECTOR / 4;
const DIR_ENTRIES_PER_SECTOR = SECTOR / DIR_ENTRY_SIZE;

export class CfbError extends Error {}

interface DirEntry {
	name: string;
	objType: number;
	childId: number;
	leftSiblingId: number;
	rightSiblingId: number;
	startSector: number;
	size: number;
	/** Original 128-byte entry, preserved for round-trip fidelity. */
	raw: Buffer;
}

export class Cfb {
	private sectorSize = 512;
	private miniSectorSize = 64;
	private miniStreamCutoff = 4096;
	private fat: number[] = [];
	private minifat: number[] = [];
	private directory: DirEntry[] = [];
	private miniStream: Buffer = Buffer.alloc(0);
	/** The mini stream's sectors, by place in its chain, that a file cut short no longer holds. */
	private miniStreamGaps: ReadonlySet<number> = new Set();
	private readonly overrides = new Map<number, Buffer>();

	private constructor(private readonly data: Buffer) {}

	static fromBytes(data: Buffer): Cfb {
		const cfb = new Cfb(data);
		cfb.parse();
		return cfb;
	}

	/**
	 * An empty compound file: a root entry and nothing else. The seed for a
	 * container built from scratch, such as a form's `.frx` sidecar - streams
	 * are then added with {@link addStream} and serialized by {@link toBytes}.
	 */
	static createEmpty(rootClsid?: Buffer): Cfb {
		const bytes = Buffer.alloc(3 * 512);
		bytes.set(MAGIC, 0);
		bytes.writeUInt16LE(0x003e, 24); // minor version
		bytes.writeUInt16LE(3, 26);      // major version
		bytes.writeUInt16LE(0xfffe, 28); // little-endian BOM
		bytes.writeUInt16LE(9, 30);      // sector shift (512)
		bytes.writeUInt16LE(6, 32);      // mini-sector shift (64)
		bytes.writeUInt32LE(1, 44);      // one FAT sector
		bytes.writeUInt32LE(1, 48);      // directory starts at sector 1
		bytes.writeUInt32LE(4096, 56);   // mini-stream cutoff
		bytes.writeUInt32LE(ENDOFCHAIN, 60); // no minifat
		bytes.writeUInt32LE(ENDOFCHAIN, 68); // no difat chain
		bytes.fill(0xff, 76, 512);       // DIFAT: all FREESECT...
		bytes.writeUInt32LE(0, 76);      // ...except the one FAT sector
		// Sector 0, the FAT: itself, then the directory sector, then free.
		bytes.fill(0xff, 512, 1024);
		bytes.writeUInt32LE(FATSECT, 512);
		bytes.writeUInt32LE(ENDOFCHAIN, 516);
		// Sector 1, the directory: a lone root entry, three empties.
		const root = 'Root Entry';
		for (let i = 0; i < root.length; i++) {
			bytes.writeUInt16LE(root.charCodeAt(i), 1024 + i * 2);
		}
		bytes.writeUInt16LE((root.length + 1) * 2, 1024 + 64); // name length
		bytes.writeUInt8(OBJTYPE_ROOT, 1024 + 66);
		bytes.writeUInt8(1, 1024 + 67); // black
		bytes.writeUInt32LE(NOSTREAM, 1024 + 68); // left sibling
		bytes.writeUInt32LE(NOSTREAM, 1024 + 72); // right sibling
		bytes.writeUInt32LE(NOSTREAM, 1024 + 76); // child
		// The root CLSID names the class OLE binds when the container is
		// loaded as an object - a form's .frx root must say Forms.Form, or
		// the VBE's import fails to set OleObjectBlob (measured).
		if (rootClsid && rootClsid.length === 16) { rootClsid.copy(bytes, 1024 + 80); }
		bytes.writeUInt32LE(ENDOFCHAIN, 1024 + 116); // ministream start
		return Cfb.fromBytes(bytes);
	}

	// ---------------------------------------------------------------- read

	listStreams(): string[] {
		return this.directory.filter((e) => e.objType === OBJTYPE_STREAM).map((e) => e.name);
	}

	hasStream(name: string): boolean {
		return this.findStreamIndex(name) !== undefined;
	}

	getStream(name: string): Buffer {
		const idx = this.findStreamIndex(name);
		if (idx === undefined) {
			throw new CfbError(`Stream not found: ${name}`);
		}
		return this.readStream(idx);
	}

	/** Stream names that are children of the given storage, in directory order. */
	listStreamsInStorage(storage: string): string[] {
		return this.childNames(this.findStorageIndex(storage), OBJTYPE_STREAM);
	}

	/** Names of the storage's children of one object type, in directory order. */
	private childNames(parent: number, objType: number): string[] {
		return this.collectSubtree(this.directory[parent].childId)
			.filter((i) => this.directory[i].objType === objType)
			.sort((a, b) => a - b)
			.map((i) => this.directory[i].name);
	}

	/** Claims a slot for a new stream and links it under `parent`. */
	private linkNewStream(parent: number, name: string, data: Buffer): void {
		const target = this.claimSlot(name, OBJTYPE_STREAM);
		this.overrides.set(target, Buffer.from(data));
		const siblings = this.collectSubtree(this.directory[parent].childId);
		siblings.push(target);
		this.directory[parent].childId = this.rebuildBalancedSubtree(siblings);
	}

	/** Writes the stream under `parent`, creating it when there is none. */
	private setChildStream(parent: number, name: string, data: Buffer): void {
		const existing = this.findChildStreamIndex(parent, name);
		if (existing !== undefined) {
			this.overrides.set(existing, Buffer.from(data));
			return;
		}
		this.linkNewStream(parent, name, data);
	}

	/**
	 * The directory index a project's streams sit under: the storage of that
	 * name wherever it is in the tree, or the root when no name is given. A
	 * VBA project is usually in a `VBA` storage; a bare vbaProject.bin, and
	 * the synthetic file an Access database is read through, keep their
	 * streams at the root instead.
	 */
	private containerIndex(storage: string | undefined): number {
		if (storage !== undefined) {
			return this.findStorageIndex(storage);
		}
		const root = this.directory.findIndex((e) => e.objType === OBJTYPE_ROOT);
		if (root < 0) {
			throw new CfbError('compound file has no root entry');
		}
		return root;
	}

	private describeContainer(storage: string | undefined): string {
		return storage === undefined ? 'the root' : `storage ${storage}`;
	}

	getStreamIn(storage: string | undefined, name: string): Buffer {
		const parent = this.containerIndex(storage);
		const idx = this.findChildStreamIndex(parent, name);
		if (idx === undefined) {
			throw new CfbError(`Stream ${name} not found in ${this.describeContainer(storage)}`);
		}
		return this.readStream(idx);
	}

	/** Write the stream, creating it when the container does not hold one. */
	setStreamIn(storage: string | undefined, name: string, data: Buffer): void {
		if (!name) {
			throw new CfbError('stream name must be non-empty');
		}
		this.setChildStream(this.containerIndex(storage), name, data);
	}

	removeStreamIn(storage: string | undefined, name: string): void {
		const parent = this.containerIndex(storage);
		const target = this.findChildStreamIndex(parent, name);
		if (target === undefined) {
			throw new CfbError(`Stream ${name} not found in ${this.describeContainer(storage)}`);
		}
		this.unlinkAndClear(parent, target);
	}

	renameStreamIn(storage: string | undefined, oldName: string, newName: string): void {
		if (!newName) {
			throw new CfbError('new stream name must be non-empty');
		}
		const parent = this.containerIndex(storage);
		const target = this.findChildStreamIndex(parent, oldName);
		if (target === undefined) {
			throw new CfbError(`Stream ${oldName} not found in ${this.describeContainer(storage)}`);
		}
		if (oldName.toLowerCase() === newName.toLowerCase()) {
			this.directory[target].name = newName;
			return;
		}
		if (this.findChildStreamIndex(parent, newName) !== undefined) {
			throw new CfbError(
				`Stream ${newName} already exists in ${this.describeContainer(storage)}`,
			);
		}
		const siblings = this.collectSubtree(this.directory[parent].childId);
		this.directory[target].name = newName;
		this.directory[parent].childId = this.rebuildBalancedSubtree(siblings);
	}

	/** Remove every stream in the container whose name satisfies `predicate`. */
	dropStreamsIn(storage: string | undefined, predicate: (name: string) => boolean): string[] {
		const parent = storage === undefined
			? this.containerIndex(undefined)
			: this.findStorageIndexOrUndefined(storage);
		if (parent === undefined) {
			return [];
		}
		const removed = this.collectSubtree(this.directory[parent].childId)
			.filter((i) => this.directory[i].objType === OBJTYPE_STREAM
				&& predicate(this.directory[i].name))
			.map((i) => this.directory[i].name);
		for (const name of removed) {
			this.removeStreamIn(storage, name);
		}
		return removed;
	}

	getStreamInStorage(storage: string, name: string): Buffer {
		return this.getStreamIn(storage, name);
	}

	hasStreamInStorage(storage: string, name: string): boolean {
		const parent = this.findStorageIndexOrUndefined(storage);
		return parent !== undefined && this.findChildStreamIndex(parent, name) !== undefined;
	}

	// --------------------------------------------------------------- write

	writeStream(name: string, data: Buffer): void {
		const idx = this.findStreamIndex(name);
		if (idx === undefined) {
			throw new CfbError(`Stream not found: ${name}`);
		}
		this.overrides.set(idx, Buffer.from(data));
	}

	writeStreamInStorage(storage: string, name: string, data: Buffer): void {
		const parent = this.findStorageIndex(storage);
		const idx = this.findChildStreamIndex(parent, name);
		if (idx === undefined) {
			throw new CfbError(`Stream ${name} not found in storage ${storage}`);
		}
		this.overrides.set(idx, Buffer.from(data));
	}

	/** Adds a stream as a direct child of the root. */
	addStream(name: string, data: Buffer): void {
		if (!name) {
			throw new CfbError('stream name must be non-empty');
		}
		const root = this.directory.findIndex((e) => e.objType === OBJTYPE_ROOT);
		if (root < 0) {
			throw new CfbError('compound file has no root entry');
		}
		if (this.findChildStreamIndex(root, name) !== undefined) {
			throw new CfbError(`Stream ${name} already exists`);
		}
		const target = this.claimSlot(name, OBJTYPE_STREAM);
		this.overrides.set(target, Buffer.from(data));
		const siblings = this.collectSubtree(this.directory[root].childId);
		siblings.push(target);
		this.directory[root].childId = this.rebuildBalancedSubtree(siblings);
	}

	addStreamToStorage(storage: string, name: string, data: Buffer): void {
		if (!name) {
			throw new CfbError('stream name must be non-empty');
		}
		const parent = this.findStorageIndex(storage);
		if (this.findChildStreamIndex(parent, name) !== undefined) {
			throw new CfbError(`Stream ${name} already exists in storage ${storage}`);
		}
		this.linkNewStream(parent, name, data);
	}

	removeStreamInStorage(storage: string, name: string): void {
		this.removeStreamIn(storage, name);
	}

	renameStreamInStorage(storage: string, oldName: string, newName: string): void {
		this.renameStreamIn(storage, oldName, newName);
	}

	// ------------------------------------------------- nested storage paths
	//
	// A form's designer nests: a Frame or a MultiPage Page is a storage INSIDE
	// its parent's storage ([MS-OFORMS] 2.1.2.2.2), so flat name lookup cannot
	// address one unambiguously - two forms may both hold an `i06`. These walk
	// the directory tree from the root, one path segment per storage level.

	/** Directory index of the storage at `path`, walking from the root. */
	private resolveStoragePath(path: readonly string[]): number {
		let current = this.directory.findIndex((e) => e.objType === OBJTYPE_ROOT);
		if (current < 0) {
			throw new CfbError('compound file has no root entry');
		}
		const visited = new Set<number>([current]);
		for (const segment of path) {
			const next = this.collectSubtree(this.directory[current].childId).find(
				(i) => this.directory[i].objType === OBJTYPE_STORAGE
					&& this.directory[i].name.toLowerCase() === segment.toLowerCase(),
			);
			if (next === undefined) {
				throw new CfbError(`Storage not found: ${path.join('/')}`);
			}
			if (visited.has(next)) {
				throw new CfbError(`Cycle in storage path: ${path.join('/')}`);
			}
			visited.add(next);
			current = next;
		}
		return current;
	}

	hasStoragePath(path: readonly string[]): boolean {
		try { this.resolveStoragePath(path); return true; } catch { return false; }
	}

	listStreamsAtPath(path: readonly string[]): string[] {
		return this.childNames(this.resolveStoragePath(path), OBJTYPE_STREAM);
	}

	listStoragesAtPath(path: readonly string[]): string[] {
		return this.childNames(this.resolveStoragePath(path), OBJTYPE_STORAGE);
	}

	getStreamAtPath(path: readonly string[], name: string): Buffer {
		const parent = this.resolveStoragePath(path);
		const idx = this.findChildStreamIndex(parent, name);
		if (idx === undefined) {
			throw new CfbError(`Stream ${name} not found in ${path.join('/')}`);
		}
		return this.readStream(idx);
	}

	hasStreamAtPath(path: readonly string[], name: string): boolean {
		const parent = this.resolveStoragePath(path);
		return this.findChildStreamIndex(parent, name) !== undefined;
	}

	/** Writes the stream, creating it when the storage does not hold one yet. */
	setStreamAtPath(path: readonly string[], name: string, data: Buffer): void {
		this.setChildStream(this.resolveStoragePath(path), name, data);
	}

	addStorageAtPath(parentPath: readonly string[], name: string, clsid?: Buffer): void {
		const parent = this.resolveStoragePath(parentPath);
		const clash = this.collectSubtree(this.directory[parent].childId).some(
			(i) => this.directory[i].name.toLowerCase() === name.toLowerCase(),
		);
		if (clash) {
			throw new CfbError(`${name} already exists in ${parentPath.join('/') || 'root'}`);
		}
		const target = this.claimSlot(name, OBJTYPE_STORAGE);
		// A CLSID rides a raw-entry template the serializer copies misc bytes
		// from - the same mechanism that preserves parsed entries' CLSIDs. A
		// container storage without its class is dead to OLE (the .frx find).
		if (clsid && clsid.length === 16 && clsid.some((b) => b !== 0)) {
			const template = Buffer.alloc(DIR_ENTRY_SIZE);
			template.writeUInt8(0, 67); // colour: red
			clsid.copy(template, 80);
			// Match buildDirEntryBytes's FILETIME stamping for newly created
			// storages (issue #137: Word needs non-zero FILETIMEs on form storages).
			const now = fileTimeNow();
			now.copy(template, 100);
			now.copy(template, 108);
			this.directory[target].raw = template;
		}
		const siblings = this.collectSubtree(this.directory[parent].childId);
		siblings.push(target);
		this.directory[parent].childId = this.rebuildBalancedSubtree(siblings);
	}

	/** Renames the storage at `path`, keeping everything in it. */
	renameStorageAtPath(path: readonly string[], newName: string): void {
		if (path.length === 0) {
			throw new CfbError('cannot rename the root');
		}
		if (!newName) {
			throw new CfbError('new storage name must be non-empty');
		}
		const parentPath = path.slice(0, -1);
		const parent = this.resolveStoragePath(parentPath);
		const target = this.resolveStoragePath(path);
		const siblings = this.collectSubtree(this.directory[parent].childId);
		const clash = siblings.some((i) => i !== target
			&& this.directory[i].name.toLowerCase() === newName.toLowerCase());
		if (clash) {
			throw new CfbError(`${newName} already exists in ${parentPath.join('/') || 'root'}`);
		}
		// Siblings are ordered by name, so the tree is rebuilt around the new one.
		this.directory[target].name = newName;
		this.directory[parent].childId = this.rebuildBalancedSubtree(siblings);
	}

	/** Direct children of the storage at `path`, in directory order. */
	listChildrenAtPath(path: readonly string[]): Array<{ name: string; kind: 'stream' | 'storage' }> {
		const parent = this.resolveStoragePath(path);
		return this.collectSubtree(this.directory[parent].childId)
			.sort((a, b) => a - b)
			.filter((i) => this.directory[i].objType === OBJTYPE_STREAM || this.directory[i].objType === OBJTYPE_STORAGE)
			.map((i) => ({
				name: this.directory[i].name,
				kind: this.directory[i].objType === OBJTYPE_STREAM ? 'stream' as const : 'storage' as const,
			}));
	}

	/** The CLSID bytes of the entry at `path` (zeros when unset). */
	storageClsidAtPath(path: readonly string[]): Buffer {
		const idx = this.resolveStoragePath(path);
		const raw = this.directory[idx].raw;
		return raw.length === DIR_ENTRY_SIZE ? Buffer.from(raw.subarray(80, 96)) : Buffer.alloc(16);
	}

	/** Removes the storage at `path` and every descendant entry. */
	removeStorageAtPath(path: readonly string[]): void {
		if (path.length === 0) {
			throw new CfbError('cannot remove the root');
		}
		const parentIdx = this.resolveStoragePath(path.slice(0, -1));
		const targetIdx = this.resolveStoragePath(path);
		const visited = new Set<number>();
		const clearSubtree = (idx: number): void => {
			if (visited.has(idx) || idx < 0 || idx >= this.directory.length) {
				return;
			}
			visited.add(idx);
			for (const child of this.collectSubtree(this.directory[idx].childId)) {
				clearSubtree(child);
			}
			this.overrides.delete(idx);
			this.directory[idx] = {
				name: '', objType: OBJTYPE_EMPTY, childId: NOSTREAM,
				leftSiblingId: NOSTREAM, rightSiblingId: NOSTREAM,
				startSector: ENDOFCHAIN, size: 0, raw: Buffer.alloc(0),
			};
		};
		const siblings = this.collectSubtree(this.directory[parentIdx].childId)
			.filter((i) => i !== targetIdx);
		clearSubtree(targetIdx);
		this.directory[parentIdx].childId = this.rebuildBalancedSubtree(siblings);
	}

	// ------------------------------------------------------------ internal

	private parse(): void {
		const data = this.data;
		if (data.length < HEADER_SIZE) {
			throw new CfbError('File too small to be a valid CFB.');
		}
		if (!data.subarray(0, 8).equals(MAGIC)) {
			throw new CfbError('Not a Compound File Binary (magic bytes mismatch).');
		}
		const majorVer = data.readUInt16LE(26);
		if (majorVer !== 3 && majorVer !== 4) {
			throw new CfbError(`Unsupported CFB major version: ${majorVer}`);
		}
		// [MS-CFB] 2.2: 512-byte sectors (shift 9) in version 3, 4096 (shift 12)
		// in version 4, and 64-byte mini sectors in both. Any other shift is not
		// a compound file, and `1 << shift` of an arbitrary one can be 1 or
		// negative.
		const sectorShift = data.readUInt16LE(30);
		const miniSectorShift = data.readUInt16LE(32);
		if (sectorShift !== (majorVer === 3 ? 9 : 12) || miniSectorShift !== 6) {
			throw new CfbError(`Unsupported sector sizes for CFB version ${majorVer}: shift ${sectorShift}, mini shift ${miniSectorShift}.`);
		}
		this.sectorSize = 1 << sectorShift;
		this.miniSectorSize = 1 << miniSectorShift;
		const rootDirStart = data.readUInt32LE(48);
		this.miniStreamCutoff = data.readUInt32LE(56);
		const minifatStart = data.readUInt32LE(60);
		const difatStart = data.readUInt32LE(68);
		const numDifatSectors = data.readUInt32LE(72);

		// DIFAT: 109 entries in the header, then a chain of DIFAT sectors.
		const difat: number[] = [];
		for (let i = 0; i < 109; i++) {
			difat.push(data.readUInt32LE(76 + i * 4));
		}
		if (difatStart !== ENDOFCHAIN && numDifatSectors > 0) {
			// The header's count is only a bound: a chain that loops back on
			// itself would otherwise be followed up to four billion times,
			// collecting 127 entries a step until memory ran out.
			const seen = new Set<number>();
			let sector = difatStart;
			for (let n = 0; n < numDifatSectors; n++) {
				if (sector === ENDOFCHAIN || sector === FREESECT) {
					break;
				}
				if (seen.has(sector)) {
					throw new CfbError(`Cycle in the DIFAT chain at sector ${sector}.`);
				}
				seen.add(sector);
				// A file cut short ends its DIFAT where the bytes end (issue #340).
				if (!this.present(sector)) {
					break;
				}
				const sectorData = this.sector(sector);
				const perSector = this.sectorSize / 4 - 1;
				for (let i = 0; i < perSector; i++) {
					difat.push(sectorData.readUInt32LE(i * 4));
				}
				sector = sectorData.readUInt32LE(this.sectorSize - 4);
			}
		}

		const fatParts: Buffer[] = [];
		const seenFatSectors = new Set<number>();
		const totalFileSectors = Math.max(1, Math.ceil((this.data.length - this.sectorSize) / this.sectorSize));
		const maxFatSectors = Math.max(109, Math.ceil(totalFileSectors / (this.sectorSize / 4)) + 16);
		for (const sect of difat) {
			if (sect === FREESECT || sect === ENDOFCHAIN || sect === FATSECT || sect === 0xfffffffc) {
				break;
			}
			if (seenFatSectors.has(sect)) {
				throw new CfbError(`Duplicate FAT sector ${sect} in DIFAT.`);
			}
			seenFatSectors.add(sect);
			if (fatParts.length >= maxFatSectors) {
				throw new CfbError(`DIFAT references more FAT sectors (${fatParts.length + 1}) than file size allows.`);
			}
			// A FAT sector the file no longer holds frees the sectors it covers:
			// no chain runs through them, and nothing is invented (issue #340).
			fatParts.push(this.present(sect) ? this.sector(sect) : Buffer.alloc(this.sectorSize, 0xff));
		}
		this.fat = readUint32Array(Buffer.concat(fatParts));

		if (minifatStart !== ENDOFCHAIN) {
			this.minifat = readUint32Array(this.presentChain(minifatStart, 0xff).data);
		}

		const dirRaw = this.presentChain(rootDirStart, 0).data;
		this.directory = [];
		for (let i = 0; i < Math.floor(dirRaw.length / DIR_ENTRY_SIZE); i++) {
			this.directory.push(parseDirEntry(dirRaw, i));
		}

		const root = this.directory[0];
		if (root && root.startSector !== ENDOFCHAIN && root.startSector !== FREESECT) {
			const mini = this.presentChain(root.startSector, 0);
			this.miniStream = mini.data;
			this.miniStreamGaps = mini.gaps;
		}
	}

	/** Whether the file holds any of sector `index`. */
	private present(index: number): boolean {
		return (index + 1) * this.sectorSize < this.data.length;
	}

	/**
	 * A chain's sectors, each one a file cut short no longer holds filled
	 * with `fill` so the rest keep their offsets (issue #340): zeros read
	 * as unused directory entries, and 0xFF as free mini-FAT entries. The
	 * gaps are the places in the chain that were filled; a stream that
	 * crosses one is refused when it is read.
	 */
	private presentChain(start: number, fill: number): { data: Buffer; gaps: Set<number> } {
		const parts: Buffer[] = [];
		const gaps = new Set<number>();
		for (const s of this.chain(start)) {
			if (this.present(s)) {
				parts.push(this.sector(s));
			} else {
				gaps.add(parts.length);
				parts.push(Buffer.alloc(this.sectorSize, fill));
			}
		}
		return { data: Buffer.concat(parts), gaps };
	}

	private sector(index: number): Buffer {
		// The header takes the whole first sector: 512 bytes in version 3, and
		// 512 bytes padded to 4096 in version 4 ([MS-CFB] 2.2), so sector n
		// starts at (n + 1) * sectorSize, not after the 512 header bytes.
		const offset = (index + 1) * this.sectorSize;
		// A sector that starts past the end is not in the file. Padding it as
		// well would let every table that names one - DIFAT, FAT, a chain -
		// conjure zeroed sectors without limit.
		if (offset >= this.data.length) {
			throw new CfbError(`Sector ${index} is past the end of the file.`);
		}
		const out = this.data.subarray(offset, offset + this.sectorSize);
		// A truncated final sector still has to yield a full-size block.
		return out.length === this.sectorSize
			? out
			: Buffer.concat([out, Buffer.alloc(this.sectorSize - out.length)]);
	}

	private chain(start: number): number[] {
		const sectors: number[] = [];
		const seen = new Set<number>();
		let current = start;
		while (current !== ENDOFCHAIN && current !== FREESECT) {
			if (seen.has(current) || current >= this.fat.length) {
				throw new CfbError(`Cycle or out-of-range sector in FAT chain at ${current}.`);
			}
			seen.add(current);
			sectors.push(current);
			current = this.fat[current];
		}
		return sectors;
	}

	private miniChain(start: number): number[] {
		const sectors: number[] = [];
		const seen = new Set<number>();
		let current = start;
		while (current !== ENDOFCHAIN && current !== FREESECT) {
			if (seen.has(current) || current >= this.minifat.length) {
				throw new CfbError(`Cycle or out-of-range sector in mini-FAT chain at ${current}.`);
			}
			seen.add(current);
			sectors.push(current);
			current = this.minifat[current];
		}
		return sectors;
	}

	private readStream(index: number): Buffer {
		const override = this.overrides.get(index);
		if (override) {
			return override;
		}
		const entry = this.directory[index];
		if (entry.size === 0 && entry.objType !== OBJTYPE_ROOT) {
			return Buffer.alloc(0);
		}
		if (entry.size < this.miniStreamCutoff && entry.objType !== OBJTYPE_ROOT) {
			const sectors = this.miniChain(entry.startSector);
			const parts = sectors.map((s) =>
				this.miniStream.subarray(s * this.miniSectorSize, (s + 1) * this.miniSectorSize));
			const stream = Buffer.concat(parts).subarray(0, entry.size);
			const crossesGap = sectors.some((s) => this.miniStreamGaps.has(Math.floor(s * this.miniSectorSize / this.sectorSize)));
			if (stream.length < entry.size || crossesGap) {
				throw new CfbError(`Stream ${entry.name} runs past the end of the file.`);
			}
			return stream;
		}
		const parts = this.chain(entry.startSector).map((s) => this.sector(s));
		const stream = Buffer.concat(parts).subarray(0, entry.size);
		if (stream.length < entry.size) {
			throw new CfbError(`Stream ${entry.name} runs past the end of the file.`);
		}
		return stream;
	}

	private findStreamIndex(name: string): number | undefined {
		const needle = name.toLowerCase();
		for (let i = 0; i < this.directory.length; i++) {
			const e = this.directory[i];
			if (e.objType === OBJTYPE_STREAM && e.name.toLowerCase() === needle) {
				return i;
			}
		}
		return undefined;
	}

	private findStorageIndexOrUndefined(storage: string): number | undefined {
		const needle = storage.toLowerCase();
		for (let i = 0; i < this.directory.length; i++) {
			const e = this.directory[i];
			if (e.objType === OBJTYPE_STORAGE && e.name.toLowerCase() === needle) {
				return i;
			}
		}
		return undefined;
	}

	private findStorageIndex(storage: string): number {
		const idx = this.findStorageIndexOrUndefined(storage);
		if (idx === undefined) {
			throw new CfbError(`Storage not found: ${storage}`);
		}
		return idx;
	}

	private findChildStreamIndex(parentIdx: number, name: string): number | undefined {
		const needle = name.toLowerCase();
		for (const childIdx of this.collectSubtree(this.directory[parentIdx].childId)) {
			const e = this.directory[childIdx];
			if (e.objType === OBJTYPE_STREAM && e.name.toLowerCase() === needle) {
				return childIdx;
			}
		}
		return undefined;
	}

	private collectSubtree(rootId: number): number[] {
		const out: number[] = [];
		const seen = new Set<number>();
		const stack: number[] = [];
		if (rootId !== NOSTREAM && rootId < this.directory.length) {
			stack.push(rootId);
		}
		while (stack.length > 0) {
			const node = stack.pop()!;
			if (seen.has(node) || node === NOSTREAM || node >= this.directory.length) {
				continue;
			}
			seen.add(node);
			out.push(node);
			const entry = this.directory[node];
			if (entry.leftSiblingId !== NOSTREAM) { stack.push(entry.leftSiblingId); }
			if (entry.rightSiblingId !== NOSTREAM) { stack.push(entry.rightSiblingId); }
		}
		return out;
	}

	/** Reuse an EMPTY directory slot when one exists, else append. */
	private claimSlot(name: string, objType: number): number {
		const blank: DirEntry = {
			name,
			objType,
			childId: NOSTREAM,
			leftSiblingId: NOSTREAM,
			rightSiblingId: NOSTREAM,
			startSector: ENDOFCHAIN,
			size: 0,
			raw: Buffer.alloc(0),
		};
		for (let i = 0; i < this.directory.length; i++) {
			if (this.directory[i].objType === OBJTYPE_EMPTY) {
				this.directory[i] = blank;
				return i;
			}
		}
		this.directory.push(blank);
		return this.directory.length - 1;
	}

	/**
	 * Rebuild a sibling subtree as a balanced BST ordered by ([MS-CFB] 2.6.4)
	 * (name length, then upper-cased name).
	 */
	private rebuildBalancedSubtree(indices: number[]): number {
		if (indices.length === 0) {
			return NOSTREAM;
		}
		const ordered = [...indices].sort((a, b) => {
			const na = this.directory[a].name;
			const nb = this.directory[b].name;
			if (na.length !== nb.length) {
				return na.length - nb.length;
			}
			const ua = na.toUpperCase();
			const ub = nb.toUpperCase();
			return ua < ub ? -1 : ua > ub ? 1 : 0;
		});
		return this.buildFromSorted(ordered);
	}

	private buildFromSorted(ordered: number[]): number {
		if (ordered.length === 0) {
			return NOSTREAM;
		}
		const mid = Math.floor(ordered.length / 2);
		const root = ordered[mid];
		this.directory[root].leftSiblingId = this.buildFromSorted(ordered.slice(0, mid));
		this.directory[root].rightSiblingId = this.buildFromSorted(ordered.slice(mid + 1));
		return root;
	}

	private unlinkAndClear(parentIdx: number, targetIdx: number): void {
		const parent = this.directory[parentIdx];
		const siblings = this.collectSubtree(parent.childId).filter((i) => i !== targetIdx);
		parent.childId = this.rebuildBalancedSubtree(siblings);
		this.directory[targetIdx] = {
			name: '',
			objType: OBJTYPE_EMPTY,
			childId: NOSTREAM,
			leftSiblingId: NOSTREAM,
			rightSiblingId: NOSTREAM,
			startSector: FREESECT,
			size: 0,
			raw: Buffer.alloc(0),
		};
		this.overrides.delete(targetIdx);
	}

	// ---------------------------------------------------------- serializer

	/**
	 * Serialize to a fresh, canonical v3 CFB honouring pending overrides.
	 * Layout: [mini-stream][regular streams][directory][mini-FAT][FAT].
	 */
	toBytes(): Buffer {
		// 1. Snapshot every entry's stream bytes.
		const streamBytes: Buffer[] = this.directory.map((entry, i) =>
			entry.objType === OBJTYPE_STREAM ? this.readStream(i) : Buffer.alloc(0));

		// 2. Pack sub-cutoff streams into the mini-stream + mini-FAT.
		const minifat: number[] = [];
		const miniParts: Buffer[] = [];
		const miniStarts = new Map<number, number>();
		let miniLen = 0;
		for (let i = 0; i < this.directory.length; i++) {
			if (this.directory[i].objType !== OBJTYPE_STREAM) { continue; }
			const data = streamBytes[i];
			if (data.length === 0 || data.length >= CUTOFF) { continue; }
			const n = Math.ceil(data.length / MINI);
			const first = minifat.length;
			for (let k = 0; k < n; k++) {
				minifat.push(k + 1 < n ? first + k + 1 : ENDOFCHAIN);
			}
			miniParts.push(data);
			miniLen += data.length;
			const rem = data.length % MINI;
			if (rem !== 0) {
				miniParts.push(Buffer.alloc(MINI - rem));
				miniLen += MINI - rem;
			}
			miniStarts.set(i, first);
		}
		const miniStreamUsedBytes = minifat.length * MINI;
		if (miniLen % SECTOR !== 0) {
			miniParts.push(Buffer.alloc(SECTOR - (miniLen % SECTOR)));
			miniLen += SECTOR - (miniLen % SECTOR);
		}
		const miniStream = Buffer.concat(miniParts, miniLen);
		while (minifat.length % ENTRIES_PER_SECTOR !== 0) {
			minifat.push(FREESECT);
		}

		// 3. Assign sectors.
		const sectors: Buffer[] = [];
		const nMiniStreamSectors = miniStream.length / SECTOR;
		let miniStreamFirst = ENDOFCHAIN;
		if (nMiniStreamSectors > 0) {
			miniStreamFirst = sectors.length;
			for (let k = 0; k < nMiniStreamSectors; k++) {
				sectors.push(miniStream.subarray(k * SECTOR, (k + 1) * SECTOR));
			}
		}

		const regStarts = new Map<number, number>();
		for (let i = 0; i < this.directory.length; i++) {
			if (this.directory[i].objType !== OBJTYPE_STREAM) { continue; }
			const data = streamBytes[i];
			if (data.length < CUTOFF) { continue; }
			const n = Math.ceil(data.length / SECTOR);
			regStarts.set(i, sectors.length);
			const padded = Buffer.concat([data], n * SECTOR);
			for (let k = 0; k < n; k++) {
				sectors.push(padded.subarray(k * SECTOR, (k + 1) * SECTOR));
			}
		}

		const nDirSectors = Math.max(1, Math.ceil(this.directory.length / DIR_ENTRIES_PER_SECTOR));
		const dirParts: Buffer[] = this.directory.map((entry, i) => this.buildDirEntryBytes(
			entry, streamBytes[i].length, miniStarts, regStarts, miniStreamFirst, miniStreamUsedBytes, i));
		const dirBuf = Buffer.concat([
			...dirParts,
			...Array.from(
				{ length: nDirSectors * DIR_ENTRIES_PER_SECTOR - dirParts.length },
				() => emptyDirEntryBytes(),
			),
		], nDirSectors * SECTOR);
		const dirFirst = sectors.length;
		for (let k = 0; k < nDirSectors; k++) {
			sectors.push(dirBuf.subarray(k * SECTOR, (k + 1) * SECTOR));
		}

		let minifatFirst = ENDOFCHAIN;
		let nMinifatSectors = 0;
		if (minifat.length > 0) {
			minifatFirst = sectors.length;
			const minifatBytes = writeUint32Array(minifat);
			nMinifatSectors = minifatBytes.length / SECTOR;
			for (let k = 0; k < nMinifatSectors; k++) {
				sectors.push(minifatBytes.subarray(k * SECTOR, (k + 1) * SECTOR));
			}
		}

		// 4. Size the FAT (fixed point: FAT sectors and DIFAT sectors are
		// themselves in the FAT). The header names 109 FAT sectors; past that
		// the DIFAT continues in sectors of 127 entries plus a link to the next
		// ([MS-CFB] 2.5), which is what lets a container past about 7 MB be
		// written (issue #136).
		const nData = sectors.length;
		let nFat = 1;
		let nDifat = 0;
		for (;;) {
			const neededDifat = nFat > DIFAT_HEADER_ENTRIES
				? Math.ceil((nFat - DIFAT_HEADER_ENTRIES) / DIFAT_ENTRIES_PER_SECTOR)
				: 0;
			const neededFat = Math.ceil((nData + nFat + neededDifat) / ENTRIES_PER_SECTOR);
			if (neededFat <= nFat && neededDifat === nDifat) { break; }
			nFat = Math.max(nFat, neededFat);
			nDifat = neededDifat;
		}
		const fatFirst = nData;
		const difatFirst = fatFirst + nFat;

		// 5. Build the FAT.
		const fat = new Array<number>(nFat * ENTRIES_PER_SECTOR).fill(FREESECT);
		const chain = (start: number, n: number): void => {
			for (let k = 0; k < n; k++) {
				fat[start + k] = k + 1 < n ? start + k + 1 : ENDOFCHAIN;
			}
		};
		if (nMiniStreamSectors > 0) { chain(miniStreamFirst, nMiniStreamSectors); }
		for (let i = 0; i < this.directory.length; i++) {
			if (this.directory[i].objType !== OBJTYPE_STREAM) { continue; }
			const data = streamBytes[i];
			if (data.length >= CUTOFF) {
				chain(regStarts.get(i)!, Math.ceil(data.length / SECTOR));
			}
		}
		chain(dirFirst, nDirSectors);
		if (nMinifatSectors > 0) { chain(minifatFirst, nMinifatSectors); }
		for (let k = 0; k < nFat; k++) { fat[fatFirst + k] = FATSECT; }
		for (let k = 0; k < nDifat; k++) { fat[difatFirst + k] = DIFSECT; }
		const fatBytes = writeUint32Array(fat);
		for (let k = 0; k < nFat; k++) {
			sectors.push(fatBytes.subarray(k * SECTOR, (k + 1) * SECTOR));
		}
		// The DIFAT sectors: FAT sector numbers 109 onward, 127 per sector,
		// each ending with the next DIFAT sector or ENDOFCHAIN.
		for (let k = 0; k < nDifat; k++) {
			const entries = new Array<number>(ENTRIES_PER_SECTOR).fill(FREESECT);
			for (let j = 0; j < DIFAT_ENTRIES_PER_SECTOR; j++) {
				const fatIndex = DIFAT_HEADER_ENTRIES + k * DIFAT_ENTRIES_PER_SECTOR + j;
				if (fatIndex < nFat) { entries[j] = fatFirst + fatIndex; }
			}
			entries[DIFAT_ENTRIES_PER_SECTOR] = k + 1 < nDifat ? difatFirst + k + 1 : ENDOFCHAIN;
			sectors.push(writeUint32Array(entries));
		}

		// 6. Header.
		const header = Buffer.alloc(HEADER_SIZE);
		MAGIC.copy(header, 0);
		header.writeUInt16LE(0x003e, 24); // minor version
		header.writeUInt16LE(3, 26);      // major version
		header.writeUInt16LE(0xfffe, 28); // little-endian BOM
		header.writeUInt16LE(9, 30);      // sector shift (512)
		header.writeUInt16LE(6, 32);      // mini-sector shift (64)
		header.writeUInt32LE(0, 40);      // num dir sectors (0 for v3)
		header.writeUInt32LE(nFat, 44);
		header.writeUInt32LE(dirFirst, 48);
		header.writeUInt32LE(0, 52);      // transaction signature
		header.writeUInt32LE(CUTOFF, 56);
		header.writeUInt32LE(minifatFirst, 60);
		header.writeUInt32LE(nMinifatSectors, 64);
		header.writeUInt32LE(nDifat > 0 ? difatFirst : ENDOFCHAIN, 68); // first DIFAT sector
		header.writeUInt32LE(nDifat, 72);                                // num DIFAT sectors
		for (let i = 0; i < DIFAT_HEADER_ENTRIES; i++) {
			header.writeUInt32LE(i < nFat ? fatFirst + i : FREESECT, 76 + i * 4);
		}

		return Buffer.concat([header, ...sectors]);
	}

	private buildDirEntryBytes(
		entry: DirEntry,
		dataSize: number,
		miniStarts: Map<number, number>,
		regStarts: Map<number, number>,
		miniStreamFirst: number,
		miniStreamUsedBytes: number,
		idx: number,
	): Buffer {
		if (entry.objType === OBJTYPE_EMPTY) {
			return emptyDirEntryBytes();
		}
		let startSector: number;
		let size: number;
		if (entry.objType === OBJTYPE_ROOT) {
			startSector = miniStreamFirst;
			size = miniStreamUsedBytes;
		} else if (entry.objType === OBJTYPE_STREAM) {
			if (dataSize === 0) {
				startSector = ENDOFCHAIN;
				size = 0;
			} else if (dataSize < CUTOFF) {
				startSector = miniStarts.get(idx)!;
				size = dataSize;
			} else {
				startSector = regStarts.get(idx)!;
				size = dataSize;
			}
		} else {
			startSector = ENDOFCHAIN;
			size = 0;
		}

		const buf = entry.raw.length === DIR_ENTRY_SIZE
			? Buffer.from(entry.raw)
			: Buffer.alloc(DIR_ENTRY_SIZE);
		if (entry.raw.length !== DIR_ENTRY_SIZE) {
			buf.writeUInt8(0, 67); // colour: red
			// A storage the engine creates is stamped now, both times: Word
			// needs non-zero FILETIMEs on the form storages it opens (issue
			// #137, carried over from pyOpenVBA #31). A stream keeps zero, as
			// [MS-CFB] 2.6.1 allows, the way Office writes its own.
			if (entry.objType === OBJTYPE_STORAGE) {
				const now = fileTimeNow();
				now.copy(buf, 100);
				now.copy(buf, 108);
			}
		}
		const nameUtf16 = Buffer.concat([Buffer.from(entry.name, 'utf16le'), Buffer.alloc(2)]);
		if (nameUtf16.length > 64) {
			throw new CfbError(`Directory entry name too long: ${entry.name}`);
		}
		buf.fill(0, 0, 64);
		nameUtf16.copy(buf, 0);
		buf.writeUInt16LE(nameUtf16.length, 64);
		buf.writeUInt8(entry.objType, 66);
		buf.writeUInt32LE(entry.leftSiblingId >>> 0, 68);
		buf.writeUInt32LE(entry.rightSiblingId >>> 0, 72);
		buf.writeUInt32LE(entry.childId >>> 0, 76);
		buf.writeUInt32LE(startSector >>> 0, 116);
		buf.writeUInt32LE(size >>> 0, 120);
		buf.writeUInt32LE(Math.floor(size / 0x100000000) >>> 0, 124);
		return buf;
	}
}

function parseDirEntry(raw: Buffer, index: number): DirEntry {
	const offset = index * DIR_ENTRY_SIZE;
	const entryRaw = Buffer.from(raw.subarray(offset, offset + DIR_ENTRY_SIZE));
	const nameLen = Math.min(entryRaw.readUInt16LE(64), 64);
	const name = entryRaw.subarray(0, Math.max(0, nameLen - 2)).toString('utf16le');
	return {
		name,
		objType: entryRaw.readUInt8(66),
		leftSiblingId: entryRaw.readUInt32LE(68),
		rightSiblingId: entryRaw.readUInt32LE(72),
		childId: entryRaw.readUInt32LE(76),
		startSector: entryRaw.readUInt32LE(116),
		size: entryRaw.readUInt32LE(120),
		raw: entryRaw,
	};
}

/** The current time as a FILETIME: 100-nanosecond ticks since 1601-01-01 UTC, little-endian. */
function fileTimeNow(): Buffer {
	const ticks = (BigInt(Date.now()) + 11644473600000n) * 10000n;
	const out = Buffer.alloc(8);
	out.writeBigUInt64LE(ticks);
	return out;
}

function emptyDirEntryBytes(): Buffer {
	const buf = Buffer.alloc(DIR_ENTRY_SIZE);
	buf.writeUInt8(OBJTYPE_EMPTY, 66);
	buf.writeUInt32LE(NOSTREAM, 68);
	buf.writeUInt32LE(NOSTREAM, 72);
	buf.writeUInt32LE(NOSTREAM, 76);
	buf.writeUInt32LE(FREESECT, 116);
	return buf;
}

function readUint32Array(buf: Buffer): number[] {
	const out = new Array<number>(Math.floor(buf.length / 4));
	for (let i = 0; i < out.length; i++) {
		out[i] = buf.readUInt32LE(i * 4);
	}
	return out;
}

function writeUint32Array(values: readonly number[]): Buffer {
	const buf = Buffer.alloc(values.length * 4);
	for (let i = 0; i < values.length; i++) {
		buf.writeUInt32LE(values[i] >>> 0, i * 4);
	}
	return buf;
}
