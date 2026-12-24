/** Escapes text for safe HTML body or attribute interpolation. */
export function escapeHtml(value: unknown): string {
    return String(value)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;')
        .replace(/'/g, '&#39;');
}

/** Alias of escapeHtml: the escaping covers attribute position (double or single quoted) too. */
export function escapeAttr(value: unknown): string {
    return escapeHtml(value);
}
