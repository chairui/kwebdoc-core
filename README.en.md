<p align="center"><a href="https://github.com/chairui/kwebdoc-core/blob/main/README.md">简体中文</a> · <b>English</b></p>

<p align="center">
  <img src="https://raw.githubusercontent.com/chairui/kwebdoc-core/main/docs/screenshots/app-icon-rounded.png" alt="kwebdoc" width="132">
</p>

<h1 align="center">kwebdoc</h1>

<p align="center"><b>Write a properly formatted Word document, right in the browser.</b></p>

<p align="center">No backend required · Framework-agnostic engine · Page-by-page SVG rendering · Two-way DOCX conversion</p>

<p align="center"><a href="https://chairui.github.io/kwebdoc-vue/"><b>Live Demo</b></a> · static deployment, no server needed</p>

<p align="center">
  <a href="https://www.npmjs.com/package/@kwebdoc/core"><img src="https://img.shields.io/npm/v/@kwebdoc/core.svg" alt="npm version"></a>
  <a href="https://github.com/chairui/kwebdoc-core/actions/workflows/ci.yml"><img src="https://github.com/chairui/kwebdoc-core/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
  <a href="https://github.com/chairui/kwebdoc-core/blob/main/LICENSE"><img src="https://img.shields.io/badge/license-MIT-blue.svg" alt="license"></a>
  <img src="https://img.shields.io/badge/TypeScript-5.9-3178C6?logo=typescript&logoColor=white" alt="TypeScript">
  <img src="https://img.shields.io/badge/Vite-8.4-646CFF?logo=vite&logoColor=white" alt="Vite">
</p>

<p align="center">
  <a href="#why">Why kwebdoc</a> · <a href="#features">Features</a> · <a href="#quick-start">Quick Start</a> · <a href="#api">API</a> · <a href="https://github.com/chairui/kwebdoc-vue">Vue Demo</a> · <a href="https://github.com/chairui/kwebdoc-react">React Demo</a>
</p>

![kwebdoc editor main view](https://raw.githubusercontent.com/chairui/kwebdoc-core/main/docs/screenshots/demo.png)

> Screenshot from the `@kwebdoc/vue` demo, showing the core engine's page-by-page rendering and editing interaction.

kwebdoc is a browser-based Word editor comparable to Kdocs and Tencent Docs. The document model, page layout, per-page SVG rendering, editing interaction and DOCX import/export all run in the browser — no UI framework dependency and no backend service. It can be deployed as a static site and works out of the box; document content never has to be uploaded to a server, which makes it a good fit for on-premise and private deployments.

This repository provides only the engine and the instance API. Toolbars, menus, dialogs and other UI are supplied by the host packages [`@kwebdoc/vue`](https://github.com/chairui/kwebdoc-vue) / [`@kwebdoc/react`](https://github.com/chairui/kwebdoc-react), or you can build your own UI.

<a id="why"></a>
## Why kwebdoc

- **Zero backend dependency**: parsing, layout, rendering and editing all happen in the browser. Deployable as a static site, so document content is never uploaded.
- **Accurate page layout**: body content is drawn as SVG page by page, without `contenteditable`. Baselines, paragraph spacing, pagination and table row-splitting behave consistently with mainstream online document editors.
- **Two-way DOCX pipeline**: OOXML parsing and writing cover body text, tables, floating images, headers/footers, styles and numbering; import reports staged progress callbacks.
- **One engine, two UIs**: the Vue and React adapters only bridge the framework, and a fully custom UI is possible. JSZip is the core's only runtime dependency.
- **SSR safe**: the canvas used for text measurement is created lazily. The package can be imported directly in Node; DOM capabilities only activate after mounting.

<a id="features"></a>
## Features

**Editing experience**

- IME input, selection and caret positioning, undo/redo (stack depth 200), format painter, rich-text clipboard and keyboard shortcuts.
- Font family and size, bold / italic / underline / strikethrough, color and highlight, alignment, indentation, line spacing, headings, bullets and numbering.
- Find & replace: case-sensitive / whole-word / wildcard / ignore full-width-half-width options, exact and fuzzy modes, replace all.

**Document structure**

- Page breaks and section breaks, paper size and orientation, in-place header/footer editing, page number settings, outline and TOC navigation.

**Tables & images**

- Tables: insert / add or delete rows and columns, merge and split, alignment and shading, column width distribution, row/column selection, merged-cell semantics preserved across pages.
- Images: insert / replace / rotate / crop / compress, size and alignment, inline and square / top-and-bottom / behind-text wrapping.

**Files & integration**

- **Two-way DOCX conversion**: OOXML parsing and writing, with staged progress callbacks on import.
- **Document model**: paragraphs / runs / tables / cells / headers and footers / sections, serialized to JSON for saving, reloading and cross-platform transfer.
- **Configurable at runtime**: language (zh-CN / en-US), read-only mode, menu visibility and enablement rules, custom messages; the state subscription interface fits React `useSyncExternalStore`.

<a id="quick-start"></a>
## Quick Start

```bash
npm install @kwebdoc/core
```

```js
import { createKwebDoc, serialize } from '@kwebdoc/core'

const editor = createKwebDoc({ language: 'zh-CN' })

// Mount yourself: the engine creates .kwd-root / .kwd-viewport / .kwd-pages / .kwd-ime
editor.mount(document.getElementById('app'))

editor.exec('bold')                       // execute a command
const state = editor.getState()           // state snapshot (stable reference, works with useSyncExternalStore)
const unsub = editor.subscribe(s => {})   // subscribe to state changes; returns an unsubscribe function
editor.on('change', ({ doc }) => console.log(serialize(doc)))

const blob = await editor.exportDocx()    // export .docx
editor.destroy()
```

If the DOM is rendered by the host (React / custom UI), use `attach()` to take over existing nodes — it neither creates nor removes nodes:

```js
editor.attach({
  pages: pagesEl,       // required: container for pages
  ime: imeEl,           // required: hidden textarea for IME and keyboard input
  viewport: viewportEl, // optional: scroll container for positioning and navigation
  root: rootEl,         // optional
})
```

DOCX and image imports are supplied by the host via a file picker, so the engine never touches `<input type="file">` directly:

```js
editor.onRequestFile('docx', () => fileInput.files?.[0] ?? null)
editor.onRequestFile('image', () => imageInput.files?.[0] ?? null)
await editor.importDocx(file)
```

**Package structure**

```text
@kwebdoc/core   ← this package: model / layout / rendering / editing / IO / instance API (no UI)
   ├── @kwebdoc/vue      Vue 3 components and demo site
   └── @kwebdoc/react    Native React components and demo site
```

> Vue / React here refer to the host adapter packages and demos; the core does not depend on them at runtime. The engine itself is written in TypeScript and built with Vite 8.

<a id="api"></a>
## API Overview

### Instance methods

| Area | Methods |
|---|---|
| Lifecycle | `mount(target)`, `attach(refs)`, `unmount()`, `destroy()`, `version` (read-only property) |
| Document | `getDoc()`, `setDoc(json, opts)`, `getState()`, `subscribe(listener)` |
| Commands | `exec(command, arg?)`, `canExec(command)`, `getMenuRegistry()` |
| Find & replace | `setFindState(patch)`, `findRefresh(opts)`, `findGoto(i)`, `findNext(delta)`, `replaceCurrent()`, `replaceAll()` |
| Dialogs & menus | `setDialog(d)`, `updateDialog(patch)`, `confirmDialog()`, `closeContextMenu()` |
| Files | `importDocx(file)`, `importDocFromUrl(url)` / `openDocFromUrl(url)`, `exportDocx()`, `insertImageFile(file)`, `replaceImageFile(file)`, `save()` (manual, with callbacks), `loadLocal()`, `onRequestFile(kind, handler)` (`kind`: `docx` / `image` / `image-replace`) |
| Config | `setConfig(patch)`, `setLocale(lang)`, `setReadOnly(value)`, `t(key, params)` |
| Events | `on(name, listener)`, `off(name, listener)` |

Events include `change`, `selectionChange`, `save`, `saveCallbackStart` / `saveCallbackDone` / `saveCallbackError`, `importStart` / `importProgress` / `importDone` / `importError`, `exportDone` / `exportError`, `command`, `dialog`, `contextMenu`, `localeChange`, `configChange`, `error`. Full signatures are in `dist/index.d.ts`.

**Integration hooks**: setting `documentUrl` automatically opens a remote `.docx`; with `saveCallbackUrl` configured, only manual saves POST the full docx as a multipart attachment to the callback URL (auto-save does not trigger it). See the [integration guide](https://github.com/chairui/kwebdoc-core/blob/main/docs/集成接口-URL打开与保存回调-20261202.md) for config fields, the HTTP contract, events and examples.

### Module exports

Authoritative source: `src/index.ts`; full signatures in `dist/index.d.ts`:

- Instance: `createKwebDoc`
- Document model: `defaultDoc`, `newDoc`, `newPara`, `newRun`, `newTable`, `newCell`, `serialize`, `deserialize`, `cloneDoc`, `docStats`, `findPara`, `paraText`, `flatParas`, `isParaBlock`, `PAGE_PRESETS`
- Engine classes: `Editor`, `Renderer`, `layoutDocument`, `measureText`, `clearMeasureCache`, `hitTest`, `PAGE_W`, `PAGE_H`, `FONT_SIZE_STEPS`, `stepFontSizeValue`
- File IO: `importDocx`, `exportDocx`, `buildDocxBlob` (no download)
- Integration: `fetchDocxFile`, `postDocxAttachment`, `attachmentName`, `readIntegrationParams`, `DOCUMENT_URL_QUERY_KEYS`, `SAVE_CALLBACK_QUERY_KEY`
- Find & numbering: `findAll`, `FIND_OPTIONS_DEFAULT`, `NUMBERING_STYLES`, `NUMBERING_BY_ID`, `DEFAULT_NUMBERING`, `computeNumbering`
- Tables: `buildGrid`, `cellAt`, `mergeRange`, `splitCellAt`, `distributeColumns`
- State & config: `createInitialState`, `applyStatePatch`, `createEmitter`, `DEFAULT_CONFIG`, `READONLY_ALLOW`, `normalizeConfig`, `isMenuVisible`, `isMenuEnabled`, `isCommandAllowed`, `MENU_REGISTRY`, `MENU_BY_ID`
- Theme palette: `themeRows`, `STD_COLORS`, `DEFAULT_LINE_COLOR`
- i18n: `createI18n`, `BUILTIN_MESSAGES`
- Icon assets: `KD_BULLETS`, `KD_PAGE_BREAK`, `KD_SECTION_BREAK`, `KD_FONT_SIZE_INC`, `KD_FONT_SIZE_DEC`, `KD_TABLE_DISTRIBUTE_COL` and other original inline SVGs from Kdocs

### Read-only mode

For "open a document for viewing only" scenarios: keyboard input, formatting commands, table / image editing, header/footer editing and undo/redo are disabled; viewing, selection, find & replace, outline / page navigation, zoom, language switching, import and export remain available.

**At startup**

```js
// core instance
const editor = createKwebDoc({ readOnly: true })
```

```json
// public/config.json in both demos (read at demo startup; the library itself never fetches)
{
  "readOnly": true
}
```

**Switching at runtime (programmatic)**

| Layer | API |
|---|---|
| core | `editor.setReadOnly(true)` / `editor.getState().readOnly` |
| Vue | `<KwebDocEditor ref="editor" :read-only="true" />`, `editor.value.setReadOnly(true)`, `config.readOnly` |
| React | `<KwebDocEditor ref={ref} readOnly />`, `ref.current?.setReadOnly(true)`, `config.readOnly` |

All three point to the same state; an explicit `readOnly` prop takes precedence over `config.readOnly`. The host can still load a document via `setDoc()` / `importDocx()` — read-only constrains user editing interaction, not the host's ability to load documents.

## Demo & Development

| Demo | Online | Local dev | Docs |
|---|---|---|---|
| Vue 3 | **https://chairui.github.io/kwebdoc-vue/** (GitHub Pages, static, no backend) | http://127.0.0.1:5180 | [`@kwebdoc/vue` demo](https://github.com/chairui/kwebdoc-vue/blob/main/README.en.md#development) |
| React | Not published yet | http://127.0.0.1:5181 | [`@kwebdoc/react` demo](https://github.com/chairui/kwebdoc-react/blob/main/README.en.md#development) |

Both demos depend on this repository via `file:../../kwebdoc-core`, so keep the three repositories as siblings and **build core first**:

```bash
npm run build   # inside kwebdoc-core/
cd ../kwebdoc-vue && npm install && cd apps/demo-vue && npm run dev
```

On `dev` / `preview` startup, both demos print the package name, version, MIT license, author and `@kwebdoc/core` engine version to the terminal. When core is loaded in a browser, it also prints the program name, version, MIT license and author once to DevTools (no output in Node / SSR).

| Item | Requirement |
|---|---|
| Node.js | `^20.19.0 \|\| >=22.12.0` (determined by Vite 8.4.0; CI uses Node 22) |
| Package manager | npm or yarn — use one consistently per repository |
| Browser tests | Local Playwright Chromium (installed at the version pinned by `playwright-core`) |

```bash
npm install
npm run build       # outputs: dist/index.js (ESM) + dist/index.cjs (CJS) + dist/index.d.ts
npm run typecheck   # tsc --noEmit
npm test            # pure JS / Node tests (27)
npm run test:browser  # browser tests (8, requires Chromium)
npm run test:integration  # integration browser tests (7: URL open + save callback)
```

Equivalent yarn commands: `yarn`, `yarn build`, `yarn typecheck`, `yarn test`, `yarn test:browser`, `yarn test:integration`.

**Tech stack & dependencies**

| Layer | Tech | Version | Purpose |
|---|---|---|---|
| Engine | TypeScript | `^5.9.0` | Document model, layout, rendering and all instance APIs; ships `dist/index.d.ts` type declarations |
| Build | Vite | `^8.4.0` | Library-mode bundling into ESM / CJS / type declarations (sets the Node version requirement) |
| Runtime dependency | JSZip | `^3.10.2` | DOCX (OOXML zip) parsing and generation — the core's only runtime dependency |
| Host adapter | Vue | `^3.5.0` (peer of `@kwebdoc/vue`) | Vue 3 components and the `:5180` demo |
| Host adapter | React | `>=18` (peer of `@kwebdoc/react`) | Native React components and the `:5181` demo; uses `useSyncExternalStore` for core state subscription |
| Browser tests | Playwright Chromium | `playwright-core ^1.49.0` | 8 DOM / interaction tests + 7 integration tests |

Dev dependencies are `vite`, `typescript` and `playwright-core`; there is no dependency on Vue, React or any UI library. The engine does not initiate network requests by default — it downloads / uploads documents only when `documentUrl` / `saveCallbackUrl` are explicitly configured (or when `importDocFromUrl()` / `postDocxAttachment()` are called).

## Project Structure

```text
src/
├── createKwebDoc.ts   Instance factory (main public entry)
├── index.ts           Public exports
├── index.d.ts         Source of type declarations
├── state.ts / events.ts / config.ts / menu-registry.ts
├── colorPalette.ts    Theme palette (font color / header-footer divider)
├── integration.ts     URL-open document + save callback parsing and requests
├── meta.ts            Build-time package metadata and browser console banner
├── i18n/              Built-in messages and language switching
├── io.ts              docx / image / localStorage wrappers
├── data/kdocsIcons.ts Original inline SVGs from Kdocs
└── engine/
    ├── model.ts       Document model and serialization
    ├── editor.ts      Input, selection, undo/redo, command implementation
    ├── layout.ts      Pagination and text measurement
    ├── render.ts      Per-page SVG drawing and hit testing
    ├── docx-import.ts / docx-export.ts
    ├── find.ts        Find matching
    ├── numbering.ts   Numbering presets and counting
    └── table-ops.ts   Table grid, merge and split
test/
├── smoke.mjs              Node / SSR tests (27)
├── browser.mjs            Chromium DOM / interaction tests (8)
└── integration-browser.mjs  URL open + save callback tests (7)
```

## Appendix

### AI Collaboration & Token Usage

This project is generated and iterated with AI assistance; humans own requirements, design decisions, code review and regression verification. The table below is the **project-wide cumulative total as of 2026-12-05** (covering the core / vue / react repositories and the shared docs, not just this repository). Source: the local shared document `docs/修改历史与token统计-20261125.md`.

| Item | Value |
|---|---|
| Period | 2026-11-19 — 2026-12-05 |
| input tokens | 41,574,881 |
| output tokens | 190,902 |
| cache read tokens | 41,190,144 (cache hits, listed separately, not counted in the total) |
| **Total tokens (input + output)** | **41,765,783** |
| Turns / sessions | 391 / 6 |

> Figures keep growing as sessions continue; the latest breakdown and time statistics live in the local shared document `docs/修改历史与token统计-20261125.md`.

### Support the Project

If kwebdoc helps your project, you are welcome to support ongoing maintenance, documentation and new features via WeChat Pay. Any amount is appreciated; a donation does not constitute technical support or a service commitment. Issues, PRs and stars are even more welcome.

<p align="center">
  <img src="https://raw.githubusercontent.com/chairui/kwebdoc-core/main/docs/screenshots/wechat-pay.jpg" alt="WeChat Pay QR code" width="260">
</p>

<p align="center">Scan with WeChat to support</p>

### Disclaimer

The Software is provided "AS IS" under the [MIT License](https://github.com/chairui/kwebdoc-core/blob/main/LICENSE), without warranty of any kind, express or implied. **Commercial use is permitted, but users must evaluate suitability, test thoroughly, keep their own backups and assume all risk; the authors and contributors are not liable for any loss arising from commercial use (including but not limited to data loss, document conversion or layout errors, business interruption, lost profits, third-party claims and compliance liability).**

The full bilingual terms (Chinese & English) are in **[DISCLAIMER.md](https://github.com/chairui/kwebdoc-core/blob/main/DISCLAIMER.md)**; the "Disclaimer" link at the bottom of both demo landing pages points to the same document.

### License

[MIT](https://github.com/chairui/kwebdoc-core/blob/main/LICENSE) © 2026 chairui <10525379@qq.com>

Please also read the [bilingual disclaimer](https://github.com/chairui/kwebdoc-core/blob/main/DISCLAIMER.md) before use: commercial use is permitted, but the project accepts no liability for losses arising from commercial use.
