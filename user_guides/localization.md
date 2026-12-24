# Localization in XLIDE

XLIDE ships with **24 bundled languages** (including LTR and RTL scripts), covering the shared VBA and Power Query analyzer, the VS Code extension runtime UI, and the VS Code static manifest (`package.nls`).

## Changing Your Language

You can switch XLIDE's language at any time (open webviews and live diagnostics hot-reload in place without losing unsaved edits):

1. **XLIDE Sidebar:** Pick a language from the **Language** dropdown near the bottom of the XLIDE sidebar.
2. **Global Settings:** Run **XLIDE: Open Global Settings** and select **Language** (`xlide.language`).
3. **Command Palette:** Run **XLIDE: Select Language** to reopen the language picker popup.

On first launch, XLIDE automatically detects VS Code's display language (`vscode.env.language`, including regional tags such as `ar-EG`, `zh-Hant`, or `pt-BR`) and falls back to English when unmatched.

## Supported Languages (24, Sorted A to Z)

Bengali (`bn`), Egyptian Arabic (`arz`, RTL), English (`en`), French (`fr`), German (`de`), Hausa (`ha`), Hebrew (`he`, RTL), Hindi (`hi`), Indonesian (`id`), Italian (`it`), Japanese (`ja`), Korean (`ko`), Mandarin Chinese Simplified (`zh-cn`), Mandarin Chinese Traditional (`zh-tw`), Marathi (`mr`), Nigerian Pidgin (`pcm`), Portuguese (`pt-br`), Russian (`ru`), Spanish (`es`), Standard Arabic (`ar`, RTL), Swahili (`sw`), Telugu (`te`), Urdu (`ur`, RTL), and Vietnamese (`vi`).

## Contributing Translation Improvements

Non-English packs shipped with XLIDE are currently AI generated. To report a mistranslation or contribute improvements, see [locales/README.md](../locales/README.md).
