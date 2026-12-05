<p align="center"><b>简体中文</b> · <a href="https://github.com/chairui/kwebdoc-core/blob/main/README.en.md">English</a></p>

<p align="center">
  <img src="https://raw.githubusercontent.com/chairui/kwebdoc-core/main/docs/screenshots/app-icon-rounded.png" alt="kwebdoc" width="132">
</p>

<h1 align="center">kwebdoc</h1>

<p align="center"><b>在浏览器里，写一份真正规范的 Word 文档。</b></p>

<p align="center">无后台服务依赖 · 框架无关内核 · 逐页 SVG 渲染 · DOCX 双向转换</p>

<p align="center"><a href="https://chairui.github.io/kwebdoc-vue/"><b>在线 Demo</b></a> · 静态部署，无需后台</p>

<p align="center">
  <a href="https://www.npmjs.com/package/@kwebdoc/core"><img src="https://img.shields.io/npm/v/@kwebdoc/core.svg" alt="npm version"></a>
  <a href="https://github.com/chairui/kwebdoc-core/actions/workflows/ci.yml"><img src="https://github.com/chairui/kwebdoc-core/actions/workflows/ci.yml/badge.svg" alt="CI"></a>
  <a href="./LICENSE"><img src="https://img.shields.io/badge/license-MIT-blue.svg" alt="license"></a>
  <img src="https://img.shields.io/badge/TypeScript-5.9-3178C6?logo=typescript&logoColor=white" alt="TypeScript">
  <img src="https://img.shields.io/badge/Vite-8.4-646CFF?logo=vite&logoColor=white" alt="Vite">
</p>

<p align="center">
  <a href="#why">为什么选择</a> · <a href="#features">特性</a> · <a href="#quick-start">快速开始</a> · <a href="#api">API</a> · <a href="https://github.com/chairui/kwebdoc-vue">Vue Demo</a> · <a href="https://github.com/chairui/kwebdoc-react">React Demo</a>
</p>

![kwebdoc 编辑器主界面](https://raw.githubusercontent.com/chairui/kwebdoc-core/main/docs/screenshots/demo.png)

> 画面来自 `@kwebdoc/vue` demo，展示 core 引擎的逐页渲染与编辑交互。

kwebdoc 是一套对标 Kdocs、腾讯文档的在线 Word 编辑器。文档模型、分页排版、SVG 逐页渲染、编辑交互与 docx 导入导出全部在浏览器端完成，不依赖任何 UI 框架，也无需后台服务。可静态部署、开箱即用，文档内容不必上传服务端，适合本地化与私有化场景。

本仓库只提供引擎与实例 API；工具栏、菜单、对话框等界面由宿主包 [`@kwebdoc/vue`](https://github.com/chairui/kwebdoc-vue) / [`@kwebdoc/react`](https://github.com/chairui/kwebdoc-react) 提供，也可以接入自建 UI。

<a id="why"></a>
## 为什么选择 kwebdoc

- **零后台依赖**：解析、排版、渲染与编辑全在浏览器端完成，可静态部署，避免文档内容上传服务端。
- **按页精准排版**：正文按页绘制为 SVG，不使用 `contenteditable`；基线、段间距、分页与表格跨页行为与主流在线文档保持一致。
- **DOCX 双向闭环**：OOXML 解析与回写覆盖正文、表格、浮动图片、页眉页脚、样式与编号，导入带阶段进度回调。
- **一套内核，两种界面**：Vue 与 React 适配包只负责框架桥接，也可完全自建 UI；core 的唯一运行时依赖是 JSZip。
- **SSR 安全**：排版度量 canvas 惰性创建，Node 环境下可直接 `import`，DOM 能力在挂载后才生效。

<a id="features"></a>
## 特性

**编辑体验**

- IME 输入法、选区与光标定位、撤销重做（栈深 200）、格式刷、富文本剪贴板与快捷键。
- 字体字号、粗斜体下划线删除线、颜色与高亮、对齐、缩进、行距、标题、项目符号与编号。
- 查找替换：区分大小写 / 全字匹配 / 通配符 / 忽略全半角，精确与模糊两种模式，支持全部替换。

**文档结构**

- 分页符与分节符、纸张与方向设置、页眉页脚就地编辑、页码设置、大纲与目录跳转。

**表格与图片**

- 表格：插入 / 增删行列、合并拆分、对齐与底纹、列宽分配、选行选列、跨页保持合并语义。
- 图片：插入 / 替换 / 旋转 / 裁剪 / 压缩、尺寸与对齐、嵌入与四周型 / 上下型 / 衬于文字下方环绕。

**文件与集成**

- **docx 双向转换**：OOXML 解析与回写，导入带阶段进度回调。
- **文档模型**：段落 / Run / 表格 / 单元格 / 页眉页脚 / 分节，序列化为 JSON，可保存、回读与跨端传输。
- **运行时可配置**：语言（zh-CN / en-US）、只读模式、菜单显示与可用规则、自定义词条；状态订阅接口适配 React `useSyncExternalStore`。

<a id="quick-start"></a>
## 快速开始

```bash
npm install @kwebdoc/core
```

```js
import { createKwebDoc, serialize } from '@kwebdoc/core'

const editor = createKwebDoc({ language: 'zh-CN' })

// 自行挂载：引擎创建 .kwd-root / .kwd-viewport / .kwd-pages / .kwd-ime
editor.mount(document.getElementById('app'))

editor.exec('bold')                       // 执行命令
const state = editor.getState()           // 状态快照（引用稳定，可用于 useSyncExternalStore）
const unsub = editor.subscribe(s => {})   // 订阅状态变化，返回退订函数
editor.on('change', ({ doc }) => console.log(serialize(doc)))

const blob = await editor.exportDocx()    // 导出 .docx
editor.destroy()
```

如果 DOM 由宿主渲染（React / 自建 UI），用 `attach()` 接管已有节点，不创建也不移除节点：

```js
editor.attach({
  pages: pagesEl,      // 必填：承载页面的容器
  ime: imeEl,          // 必填：隐藏的 textarea，用于输入法与键盘
  viewport: viewportEl, // 可选：滚动容器，用于定位与跳转
  root: rootEl,        // 可选
})
```

导入 `.docx` 与图片由宿主提供文件选择，避免内核直接操作 `<input type="file">`：

```js
editor.onRequestFile('docx', () => fileInput.files?.[0] ?? null)
editor.onRequestFile('image', () => imageInput.files?.[0] ?? null)
await editor.importDocx(file)
```

**包结构**

```text
@kwebdoc/core   ← 本包：模型 / 排版 / 渲染 / 编辑 / IO / 实例 API（无 UI）
   ├── @kwebdoc/vue      Vue 3 组件与演示站
   └── @kwebdoc/react    原生 React 组件与演示站
```

> 标签中的 Vue / React 指宿主适配包与 demo，core 运行时不依赖它们；引擎自身由 TypeScript 编写、用 Vite 8 构建。

<a id="api"></a>
## API 概览

### 实例方法

| 能力 | 方法 |
|---|---|
| 生命周期 | `mount(target)`、`attach(refs)`、`unmount()`、`destroy()`、`version`（只读属性） |
| 文档 | `getDoc()`、`setDoc(json, opts)`、`getState()`、`subscribe(listener)` |
| 命令 | `exec(command, arg?)`、`canExec(command)`、`getMenuRegistry()` |
| 查找替换 | `setFindState(patch)`、`findRefresh(opts)`、`findGoto(i)`、`findNext(delta)`、`replaceCurrent()`、`replaceAll()` |
| 对话框与菜单 | `setDialog(d)`、`updateDialog(patch)`、`confirmDialog()`、`closeContextMenu()` |
| 文件 | `importDocx(file)`、`importDocFromUrl(url)` / `openDocFromUrl(url)`、`exportDocx()`、`insertImageFile(file)`、`replaceImageFile(file)`、`save()`（手动，含回调）、`loadLocal()`、`onRequestFile(kind, handler)`（`kind` 支持 `docx` / `image` / `image-replace`） |
| 配置 | `setConfig(patch)`、`setLocale(lang)`、`setReadOnly(value)`、`t(key, params)` |
| 事件 | `on(name, listener)`、`off(name, listener)` |

事件包括 `change`、`selectionChange`、`save`、`saveCallbackStart` / `saveCallbackDone` / `saveCallbackError`、`importStart` / `importProgress` / `importDone` / `importError`、`exportDone` / `exportError`、`command`、`dialog`、`contextMenu`、`localeChange`、`configChange`、`error`。完整签名见 `dist/index.d.ts`。

**集成接口**：配置 `documentUrl` 可自动打开远程 `.docx`；配置 `saveCallbackUrl` 后，仅手动保存会把完整 docx 作为 multipart 附件 POST 到回调地址（自动保存不触发）。配置字段、HTTP 契约、事件与示例见 [集成接口文档](docs/集成接口-URL打开与保存回调-20261202.md)。

### 模块导出

以 `src/index.ts` 为准，完整签名见 `dist/index.d.ts`：

- 实例：`createKwebDoc`
- 文档模型：`defaultDoc`、`newDoc`、`newPara`、`newRun`、`newTable`、`newCell`、`serialize`、`deserialize`、`cloneDoc`、`docStats`、`findPara`、`paraText`、`flatParas`、`isParaBlock`、`PAGE_PRESETS`
- 引擎类：`Editor`、`Renderer`、`layoutDocument`、`measureText`、`clearMeasureCache`、`hitTest`、`PAGE_W`、`PAGE_H`、`FONT_SIZE_STEPS`、`stepFontSizeValue`
- 文件 IO：`importDocx`、`exportDocx`、`buildDocxBlob`（不下载）
- 集成接口：`fetchDocxFile`、`postDocxAttachment`、`attachmentName`、`readIntegrationParams`、`DOCUMENT_URL_QUERY_KEYS`、`SAVE_CALLBACK_QUERY_KEY`
- 查找与编号：`findAll`、`FIND_OPTIONS_DEFAULT`、`NUMBERING_STYLES`、`NUMBERING_BY_ID`、`DEFAULT_NUMBERING`、`computeNumbering`
- 表格：`buildGrid`、`cellAt`、`mergeRange`、`splitCellAt`、`distributeColumns`
- 状态与配置：`createInitialState`、`applyStatePatch`、`createEmitter`、`DEFAULT_CONFIG`、`READONLY_ALLOW`、`normalizeConfig`、`isMenuVisible`、`isMenuEnabled`、`isCommandAllowed`、`MENU_REGISTRY`、`MENU_BY_ID`
- 主题色板：`themeRows`、`STD_COLORS`、`DEFAULT_LINE_COLOR`
- 国际化：`createI18n`、`BUILTIN_MESSAGES`
- 图标资源：`KD_BULLETS`、`KD_PAGE_BREAK`、`KD_SECTION_BREAK`、`KD_FONT_SIZE_INC`、`KD_FONT_SIZE_DEC`、`KD_TABLE_DISTRIBUTE_COL` 等 kdocs 原版内联 SVG

### 只读模式

用于「打开的文档仅供查看」的场景：禁止键盘输入、格式命令、表格 / 图片编辑、页眉页脚编辑与撤销重做；保留查看、选择、查找替换、大纲 / 页码跳转、缩放、语言切换、导入与导出。

**启动时配置**

```js
// core 实例
const editor = createKwebDoc({ readOnly: true })
```

```json
// 两个 demo 的 public/config.json（demo 启动时读取；库本身不 fetch）
{
  "readOnly": true
}
```

**运行时切换（程序接口）**

| 层 | 接口 |
|---|---|
| core | `editor.setReadOnly(true)` / `editor.getState().readOnly` |
| Vue | `<KwebDocEditor ref="editor" :read-only="true" />`、`editor.value.setReadOnly(true)`、`config.readOnly` |
| React | `<KwebDocEditor ref={ref} readOnly />`、`ref.current?.setReadOnly(true)`、`config.readOnly` |

三者指向同一状态，显式 `readOnly` prop 优先于 `config.readOnly`。宿主仍可通过 `setDoc()` / `importDocx()` 载入文档——只读约束的是用户编辑交互，而非宿主的文档装载能力。

## Demo 与开发

| Demo | 在线地址 | 本地启动 | 开发文档 |
|---|---|---|---|
| Vue 3 | **https://chairui.github.io/kwebdoc-vue/**（GitHub Pages 静态部署，无需后台） | http://127.0.0.1:5180 | 见 [`@kwebdoc/vue` 演示站](https://github.com/chairui/kwebdoc-vue#开发) |
| React | 暂未上线 | http://127.0.0.1:5181 | 见 [`@kwebdoc/react` 演示站](https://github.com/chairui/kwebdoc-react#开发) |

两个 demo 都通过 `file:../../kwebdoc-core` 依赖本仓库，因此开发者需要保持三仓库为兄弟目录，并**先构建 core**：

```bash
npm run build   # 在 kwebdoc-core/ 下
cd ../kwebdoc-vue && npm install && cd apps/demo-vue && npm run dev
```

两个 demo 的 `dev` / `preview` 启动时都会在终端打印包名、版本、MIT 协议、作者与 `@kwebdoc/core` 引擎版本；core 被浏览器加载时，也会在 DevTools 控制台输出一次程序名、版本、MIT 协议与作者信息（Node / SSR 环境不输出）。

| 项 | 要求 |
|---|---|
| Node.js | `^20.19.0 \|\| >=22.12.0`（由 Vite 8.4.0 决定；CI 使用 Node 22） |
| 包管理器 | npm 或 yarn，同一仓库内只用一种 |
| 浏览器测试 | 本地 Playwright Chromium（由 `playwright-core` 按锁定版本安装） |

```bash
npm install
npm run build       # 产物：dist/index.js (ESM) + dist/index.cjs (CJS) + dist/index.d.ts
npm run typecheck   # tsc --noEmit
npm test            # 纯 JS / Node 测试（27 项）
npm run test:browser  # 浏览器测试（8 项，需先安装 Chromium）
npm run test:integration  # 集成接口浏览器测试（7 项：URL 打开 + 保存回调）
```

yarn 命令一一对应：`yarn`、`yarn build`、`yarn typecheck`、`yarn test`、`yarn test:browser`、`yarn test:integration`。

**技术栈与依赖**

| 层 | 技术 | 版本 | 用途 |
|---|---|---|---|
| 引擎实现 | TypeScript | `^5.9.0` | 文档模型、排版、渲染与全部实例 API；随包发布 `dist/index.d.ts` 类型声明 |
| 构建工具 | Vite | `^8.4.0` | 库模式打包，产出 ESM / CJS / 类型声明（Node 版本要求由此决定） |
| 运行时依赖 | JSZip | `^3.10.2` | docx（OOXML zip）解析与生成，是 core 唯一运行时依赖 |
| 宿主适配 | Vue | `^3.5.0`（`@kwebdoc/vue` 的 peer） | `@kwebdoc/vue` 提供 Vue 3 组件与 `:5180` 演示站 |
| 宿主适配 | React | `>=18`（`@kwebdoc/react` 的 peer） | `@kwebdoc/react` 提供原生 React 组件与 `:5181` 演示站；用 `useSyncExternalStore` 对接 core 状态订阅 |
| 浏览器测试 | Playwright Chromium | `playwright-core ^1.49.0` | 8 项 DOM / 交互测试 + 7 项集成接口测试 |

开发时依赖 `vite`、`typescript`、`playwright-core`；不依赖 Vue、React 或任何 UI 库。内核默认不主动发起网络请求，仅在显式配置 `documentUrl` / `saveCallbackUrl`（或调用 `importDocFromUrl()` / `postDocxAttachment()`）时才会下载 / 上传文档。

## 目录结构

```text
src/
├── createKwebDoc.ts   实例工厂（对外主入口）
├── index.ts           公共导出
├── index.d.ts         类型声明源
├── state.ts / events.ts / config.ts / menu-registry.ts
├── colorPalette.ts    主题色板（字体颜色 / 页眉页脚分割线共用）
├── integration.ts     URL 打开文档 + 保存回调参数解析与请求
├── meta.ts            构建时注入的包元信息与浏览器控制台 banner
├── i18n/              内置词条与语言切换
├── io.ts              docx / 图片 / localStorage 封装
├── data/kdocsIcons.ts kdocs 原版内联 SVG
└── engine/
    ├── model.ts       文档模型与序列化
    ├── editor.ts      输入、选区、撤销重做、命令实现
    ├── layout.ts      分页与文本度量
    ├── render.ts      SVG 逐页绘制与命中测试
    ├── docx-import.ts / docx-export.ts
    ├── find.ts        查找匹配
    ├── numbering.ts   编号预设与计数
    └── table-ops.ts   表格网格与合并拆分
test/
├── smoke.mjs              Node / SSR 测试（27 项）
├── browser.mjs            Chromium DOM / 交互测试（8 项）
└── integration-browser.mjs  URL 打开 + 保存回调测试（7 项）
```

## 附录

### AI 协作与 Token 用量

本项目由 AI 辅助生成与迭代，人工负责需求定义、方案选择、代码 review 与回归验证。下表是**截至 2026-12-05 的项目整体累计**（含 core / vue / react 三仓库与公共文档，并非只统计本仓库），数据源为本地公共文档 `docs/修改历史与token统计-20261125.md`：

| 项 | 数值 |
|---|---|
| 统计区间 | 2026-11-19 — 2026-12-05 |
| input tokens | 41,574,881 |
| output tokens | 190,902 |
| cache 读 tokens | 41,190,144（命中缓存，单独列示，不计入总量） |
| **总 tokens（input + output）** | **41,765,783** |
| 轮次 / 会话数 | 391 / 6 |

> 数据随会话持续更新，最新明细与耗时见本地公共文档 `docs/修改历史与token统计-20261125.md`。

### 支持项目

如果 kwebdoc 对你的项目有帮助，欢迎通过微信打赏支持后续维护、文档完善与新功能开发。金额随意，打赏不构成任何形式的技术支持或服务承诺；更欢迎通过 issue、PR 与 star 参与共建。

<p align="center">
  <img src="https://raw.githubusercontent.com/chairui/kwebdoc-core/main/docs/screenshots/wechat-pay.jpg" alt="微信收款码" width="260">
</p>

<p align="center">微信扫码打赏</p>

### 免责声明 / Disclaimer

本软件按 [MIT License](./LICENSE) 以「现状」（AS IS）提供，不提供任何明示或暗示的保证。**允许用于商业项目，但使用者须自行评估适用性、充分测试、自行备份并承担全部风险；因商业项目使用引起的任何损失（包括但不限于数据丢失、文档转换或排版错误、业务中断、利润损失、第三方索赔与合规责任），作者与贡献者概不承担责任。**

完整条款（中英文版本）见 **[DISCLAIMER.md](./DISCLAIMER.md)**（[GitHub 在线阅读](https://github.com/chairui/kwebdoc-core/blob/main/DISCLAIMER.md)）；两个 demo 宣传页底部的「免责声明 / Disclaimer」链接指向同一份声明的网页版。

> The Software is provided "AS IS" under the MIT License. Commercial use is permitted at your own risk, and the authors and contributors are not liable for any loss arising from such use. See [DISCLAIMER.md](./DISCLAIMER.md) for the full bilingual disclaimer (Chinese & English).

### License

[MIT](./LICENSE) © 2026 chairui <10525379@qq.com>

使用前请一并阅读[免责声明（中英文）](./DISCLAIMER.md)：本项目允许商业使用，但不承担因商业项目使用引起的损失。
