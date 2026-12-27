# Notes for agents

<!-- repo-standards:begin. Copied from WilliamSmithEdward/repo-standards, templates/agents/AGENTS-block.md. Change it there; the weekly rescan fails a copy that differs. -->
## Releases, CI and security

These rules are the same in every WilliamSmithEdward repository.

- **How a release happens here:** pushing a `vX.Y.Z` tag runs Publish, which builds the release files in CI and creates the GitHub release with them, their signed provenance and the security reports. Any other step, such as a marketplace upload, is described elsewhere in this file.
- **Starting a workflow by hand never releases anything.** Publish and every
  release report are dry runs when started with `gh workflow run` or the Run
  workflow button. They build, scan and assemble the release files exactly
  as a release would, and upload them as the `release-preview` artifact
  instead. Run one after changing anything on the release path:
  `gh workflow run <file> --ref main`, then
  `gh run download <run-id> -n release-preview`.
- **Do not create, publish, edit or delete a release or a `v*` tag** unless
  the owner asks for it. A `v*` tag cannot be moved or deleted once pushed.
- **Every change to `main` goes through a pull request** that passes CI
  passed, Security passed and Malware scan passed. No one can push to `main`
  directly or skip the checks, admins included. Push a branch, open a pull
  request, and let it merge itself: `gh pr merge --auto --squash <number>`.
- **Pins.** Actions by full commit SHA with the version as a comment. Images
  by digest, in `.github/security/<tool>/Dockerfile`. Python tools from the
  hash-locked `.github/requirements/<purpose>.txt`, compiled from the `.in`
  beside it with
  `uv pip compile <purpose>.in --universal --generate-hashes --python-version 3.12 -o <purpose>.txt`.
  Runners are named releases, never `-latest`.
- **Updates merge themselves.** Dependabot and the Update YARA rules workflow
  open pull requests that merge once the three checks pass, except a
  third-party major version, which waits for the owner. Leave them alone
  unless asked.
- **A scanner finding is fixed or accepted with a written reason** in the
  repository's accepted list. Never silence a scanner without one.
<!-- repo-standards:end -->

## Releasing

The version lives in `package.json`, and CHANGELOG.md needs a
`## [X.Y.Z] - YYYY-MM-DD` section for it: the release's notes are taken from
there, and Publish fails without one. With both merged to `main`, the owner
tags that commit:

```bash
git tag vX.Y.Z && git push origin vX.Y.Z
```

Publish builds the vsix from the tag, scans it, signs its build provenance,
creates the GitHub release, and publishes that exact vsix to the VS Code
Marketplace via OIDC Trusted Publishing (`environment: marketplace`, restricted
to `v*.*.*` tags) and to Open VSX (`environment: open-vsx`). Never publish a
local build; if a manual fallback upload to the VS Code Marketplace is ever
needed, download the vsix from the GitHub release and publish it with
`--packagePath`:

```bash
gh release download vX.Y.Z --pattern '*.vsix'
npx @vscode/vsce publish --packagePath xlide-X.Y.Z.vsix
```

### Open VSX

VSCodium, Gitpod, Theia and other VS Code builds install from
[Open VSX](https://open-vsx.org). The last job in Publish uploads the
release's vsix there with `ovsx`, installed from package-lock.json. It stores
no token: Open VSX exchanges the run's OIDC token for a short-lived one
(trusted publishing). The job uploads only on a `v*` tag and only while the
`OPEN_VSX_PUBLISH` repository variable is `true`; otherwise, and on every dry
run, it installs `ovsx` and finds the vsix and stops there.

It is on. The owner owns the `WilliamSmithE` namespace on Open VSX, and this
repository, `publish.yml` and the `open-vsx` environment are registered
there as the trusted publisher of `WilliamSmithE.xlide` (11.2.11 was the
first version, uploaded by hand: Open VSX registers a trusted publisher only
for an extension that has one). Issue #1693 has the setup.

- The `open-vsx` environment admits only `main` and `v*` tags, so a copy of
  the workflow on another branch cannot publish, and a dry run of Publish is
  started from `main`.
- Renaming `publish.yml` or the environment breaks the registration until
  the owner registers the new name on open-vsx.org.
- Never add an `OVSX_PAT` secret: `ovsx` would use it in place of trusted
  publishing.
- To stop the uploads, set `OPEN_VSX_PUBLISH` to anything but `true`. A
  release missed that way is uploaded by hand from the GitHub release:

  ```bash
  gh release download vX.Y.Z --pattern '*.vsix'
  npx ovsx publish --packagePath xlide-X.Y.Z.vsix -p <token>
  ```

## Every Office host

XLIDE supports four Office hosts: Excel, Word, PowerPoint and Access. A pull
request that adds or fixes something for one of them, whoever opens it, is
carried to all four before or alongside its merge. That holds for the test
harnesses too: the live Office suite (`npm run test:office`) and the VBE
oracle (`syntax_corpus/oracle/`, whose fixtures name their `host`). Route by
`src/officeHostApps.ts` rather than naming one application, and where the
hosts really differ, measure each one and record the difference.

## Tests that start processes

Starting PowerShell or git can take seconds on a slow, busy or freshly
installed Windows machine. A test that starts a process, or the hook that does
it for the test, sets a time limit above vitest's defaults (5 s for a test,
10 s for a hook) and above the total of any limits it puts on the processes:
see `tests/oracle/vbeOracleWorker.test.ts` (40 s) and
`tests/oracle/vbeOracleChanged.test.ts` (30 s).

## Editor responsiveness

The owner wants completion menus to update nearly instantaneously while typing
(including `ThisWorkbook.Sheets(1).`) and symbol hover to be as snappy as
possible. Treat typing latency, menu updates and mouse hover as product
priorities, including slow outliers and cold-start behavior.

- Return available cached/current-module results immediately. Do not wait for
  full-project loading before a completion update, or before returning a hover
  that can already be resolved.
- Do not introduce fixed sleeps or debounce delays on the response path to
  trade responsiveness for a more complete first result. Load additional facts
  in the background and keep incomplete completion lists refreshable.
- Keep background indexing from synchronously running ahead of an available
  response. Avoid module-sized scans/projections per keystroke or mouse move
  when a token, logical line or unchanged source snapshot suffices.
- Verify changes with meaningful work-count/scheduling regressions and the
  integration harness. Report both typical latency and slow samples, separate
  warm behavior from startup, and distinguish provider response from menu or
  tooltip painting. Fast analyzer averages alone do not establish a snappy UI.
- Continue performance hunting proactively within the requested editor
  surfaces. The owner authorizes using the integration harness and creating
  issues and pull requests; the release rules above still apply.

## Styling Rules (StarfallCSS)

- Style all webview UI via the single `data-sf` attribute (`data-sf="template variant | utilities | states"`). Do not use Tailwind `className` soup, `clsx`, `cva`, or `tailwind-merge`.
- Reuse and extend `@import "starfall:ui";` primitives (`ui-btn`, `ui-card`, `ui-spotlight`, `ui-badge`, `ui-input`, `ui-select`, `ui-textarea`, `ui-checkbox`, `ui-switch`, `ui-table`, `ui-progress`, `ui-accordion`, `ui-tabs`, `ui-alert`, `ui-avatar`, `ui-popover`, `ui-dialog`, `ui-toast-stack`, `ui-toast`, `ui-tooltip`, `ui-prose`, `ui-skeleton`, `ui-kbd`) in `.sf.css` files using Twig-style `extends`, `@block` (`@parent;`), sibling `@slot`s (`data-sf="@slotName"`), `@variant`, and `@state`.
- Group repeated modifiers cleanly (`@md:(hstack between pad:6)`, `hover:(lift border:primary/50)`), and bridge all `--vscode-*` / `--xlide-*` tokens through `src/webview/starfall/tokens.sf.css` (`@theme` and `@theme dark`) rather than scattering raw `var(--vscode-...)` across component files.
- Keep `.sf.css` / `.sf` files (and generated `starfall-env.d.ts`) out of CSS formatters and linters (`.prettierignore`, Stylelint `ignoreFiles`, ESLint `ignores`); format templates with `npx starfall format` (`npx starfall format --check` in CI) and lint with `npx starfall check --strict`.
- Preserve WCAG 2.1 AA contrast, `@motion-reduce` fallbacks, RTL logical properties, and desktop + VS Code Web compatibility (`localResourceRoots: []`, nonce-pinned inline `<style nonce="...">`).
- Always run `npx starfall context --compact` or `npx starfall schema --json` to discover project templates/variants/slots/tokens before authoring, `npx starfall find "<props>"` / `npx starfall impact <symbol>` / `npx starfall explain "<data-sf>" --computed` when refactoring (with `npx starfall refactor rename` for atomic cross-file renames), and `npm run check:starfall`, `npm run verify:starfall`, and `npm run audit:ui -- --require-browser` after editing `.sf.css` or `data-sf` attributes.

