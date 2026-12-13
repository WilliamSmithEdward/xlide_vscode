import * as path from 'path';
import { fileExists as platformFileExists } from './fsNode';
import { osPlatform } from './osPlatform';

/**
 * Whether a path exists.
 *
 * The answer comes from a leaf the browser build swaps (see webBuild.js):
 * github.dev has no node:fs, and its files live behind a virtual filesystem
 * only the editor can see. Kept behind this module so the four callers, and
 * the tests that exercise them, stay unchanged.
 */
export async function fileExists(filePath: string): Promise<boolean> {
    return platformFileExists(filePath);
}

export function isPathInside(baseDir: string, targetPath: string): boolean {
    const normalize = (p: string): string => {
        const resolved = path.resolve(p);
        return osPlatform() === 'win32' ? resolved.toLowerCase() : resolved;
    };
    const base = normalize(baseDir);
    const target = normalize(targetPath);
    const prefix = base.endsWith(path.sep) ? base : base + path.sep;
    return target === base || target.startsWith(prefix);
}
