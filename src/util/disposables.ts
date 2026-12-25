/** Disposes every disposable in `items` in iteration order. */
export function disposeAll(items: Iterable<{ dispose(): unknown }>): void {
    for (const item of items) {
        item.dispose();
    }
}
