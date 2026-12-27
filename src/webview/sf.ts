/**
 * Strongly typed StarfallCSS `data-sf` value and slot composers backed directly
 * by `starfallcss/helper` and augmented by `src/webview/starfall-env.d.ts`.
 *
 * `sfTemplate` is re-exported as `sf` so StarfallCSS's static content extractor
 * and tree-shaker recognize every literal template and variant token natively,
 * while `starfallcss` 1.8.3's dual ESM/CJS `"require"` export and `sideEffects`
 * metadata let TypeScript `Node16` resolve it natively and esbuild tree-shake
 * the unused DOM/motion/overlay helpers out of both Desktop and Web bundles.
 */
export { sfSlot, sfTemplate as sf } from 'starfallcss/helper';
