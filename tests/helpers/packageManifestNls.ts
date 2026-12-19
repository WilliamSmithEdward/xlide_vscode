import { readFileSync } from 'node:fs';

const VSCE_NLS_PLACEHOLDER_RE = /^%([A-Za-z0-9_.]+)%$/;

export function patchValueWithNls<T>(value: T, nls: Readonly<Record<string, string>>): T {
    if (typeof value === 'string') {
        const match = VSCE_NLS_PLACEHOLDER_RE.exec(value);
        if (match && Object.prototype.hasOwnProperty.call(nls, match[1])) {
            return nls[match[1]] as unknown as T;
        }
        return value;
    }
    if (Array.isArray(value)) {
        return value.map((item) => patchValueWithNls(item, nls)) as unknown as T;
    }
    if (value && typeof value === 'object') {
        const out: Record<string, unknown> = {};
        for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
            out[k] = patchValueWithNls(v, nls);
        }
        return out as T;
    }
    return value;
}

export function loadPatchedPackageJson<T = unknown>(nlsPath = 'package.nls.json'): T {
    const raw = JSON.parse(readFileSync('package.json', 'utf8')) as T;
    const nls = JSON.parse(readFileSync(nlsPath, 'utf8')) as Record<string, string>;
    return patchValueWithNls(raw, nls);
}
