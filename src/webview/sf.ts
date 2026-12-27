import type { SfSlotFor, SfTemplateName, SfVariantFor } from './starfall-env';

type SfVariantToken<T extends SfTemplateName> = [SfVariantFor<T>] extends [never] ? never : SfVariantFor<T>;

/**
 * Strongly typed StarfallCSS `data-sf` value composer backed by the generated
 * `src/webview/starfall-env.d.ts` strict template and variant contract.
 *
 * Named `sf(...)` so StarfallCSS's static content extractor and tree-shaker
 * recognize every literal template and variant token natively.
 */
export function sf<T extends SfTemplateName>(
    template: T,
    ...variants: ReadonlyArray<SfVariantToken<T> | false | null | undefined>
): string {
    const parts: string[] = [template];
    for (const variant of variants) {
        if (typeof variant === 'string' && variant.length > 0) {
            parts.push(variant);
        }
    }
    return parts.join(' ');
}

/** Strongly typed `data-sf="@slot"` composer for a parent template's declared slots. */
export function sfSlot<T extends SfTemplateName>(slot: SfSlotFor<T>): string {
    return slot;
}
