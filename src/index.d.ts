// @kwebdoc/core 类型声明
export type Locale = string
export type MenuId = string
export type Command = string
export type DocJson = string

export interface MenuRule {
  visible?: boolean
  enabled?: boolean
  label?: string
}

export interface MenuDescriptor {
  id: MenuId
  labelKey: string
  icon?: string
  group: 'file' | 'history' | 'format' | 'insert' | 'view' | 'io' | 'table' | 'image'
  command?: Command
  enabled?: boolean
  label?: string
}

export interface ImportProgress {
  phase: 'read' | 'structure' | 'media' | 'style' | 'layout' | 'done'
  text: string
  percent?: number
}

/** 手动保存回调请求：multipart/form-data，file 字段为完整 docx 附件 */
export interface SaveCallbackResult {
  ok: boolean
  status: number
  text: string
}
export interface SaveCallbackStartPayload { url: string; at: string }
export interface SaveCallbackDonePayload extends SaveCallbackResult { url: string; at: string }
export interface SaveCallbackErrorPayload { url: string; at: string; error: Error }

export interface KwebDocConfig {
  /** 序列化文档 JSON；与 options.doc 等价（options.doc 优先） */
  doc?: DocJson | null
  /** 完整 .docx 文件 URL；挂载后自动下载并导入（不传则不加载） */
  documentUrl?: string | null
  /** 下载远程文档时 fetch 的 credentials，默认 same-origin */
  documentUrlCredentials?: 'same-origin' | 'include' | 'omit'
  /** 手动保存回调 URL；自动保存不会触发 */
  saveCallbackUrl?: string | null
  /** 附件字段名，默认 file */
  saveCallbackField?: string
  /** 回调请求 credentials，默认 same-origin；跨域需服务器显式允许 */
  saveCallbackCredentials?: 'same-origin' | 'include' | 'omit'
  language?: Locale
  readOnly?: boolean
  menus?: Record<MenuId, MenuRule | boolean>
  messages?: Partial<Record<Locale, Record<string, string>>>
  storageKey?: string | null
  portalTarget?: string | HTMLElement | null
  toolbar?: boolean | { compactBreakpoint?: number }
  titlebar?: boolean
  statusbar?: boolean
  outlineOffset?: number
  scrollTopOnImport?: boolean
  debugHook?: boolean
  onProgress?: (p: ImportProgress) => void
  onError?: (e: Error) => void
}

export interface KwebDocOptions extends KwebDocConfig {
  doc?: DocJson | null
}

export interface EditorState {
  title: string
  page: number
  pages: number
  chars: number
  selChars: number
  canUndo: boolean
  canRedo: boolean
  language: Locale
  readOnly: boolean
  importing: boolean
  importText: string
  zoom: number
  bold: boolean
  italic: boolean
  underline: boolean
  strike: boolean
  vertAlign: 'super' | 'sub' | null
  fontName: string | null
  fontSize: number | null
  heading: string
  align: 'left' | 'center' | 'right' | 'justify'
  bullet: string | null
  numbering: string | null
  autoNumbering: boolean
  lineSpacing: string
  fontColor: string | null
  hl: string | null
  saveLabel: string
  outlineOpen: boolean
  outline: Array<{ uid: string; level: number; text: string }>
  dialog: any
  tableActive: boolean
  tableAnchor: Record<string, number> | null
  tableRangeLabel: string
  ctxMenu: any
  imgActive: boolean
  imgAnchor: any
  imgCrop: boolean
  imgWrap: string | null
  pageOrient: 'portrait' | 'landscape'
  pageSizeName: string
  pageLabel: string
  pageScope: 'section' | 'all'
  hfHeader: any
  hfFooter: any
  hfEditing: string | null
  findOpen: boolean
  findTab: 'find' | 'replace'
  findQuery: string
  findReplace: string
  findOptions: any
  findMode: 'exact' | 'fuzzy'
  findMatches: any[]
  findIndex: number
  findResultsOpen: boolean
  formatPainter: boolean
  formatPainterContinuous: boolean
}

export type EventName =
  | 'change' | 'selectionChange' | 'save'
  | 'importStart' | 'importProgress' | 'importDone' | 'importError'
  | 'exportDone' | 'exportError' | 'command' | 'dialog'
  | 'contextMenu' | 'localeChange' | 'configChange' | 'error'
  | 'saveCallbackStart' | 'saveCallbackDone' | 'saveCallbackError'

export interface KwebDocInstance {
  readonly version: string
  mount(target: HTMLElement): KwebDocInstance
  attach(refs: { pages: HTMLElement; ime: HTMLTextAreaElement; viewport?: HTMLElement; root?: HTMLElement }): KwebDocInstance
  unmount(): void
  destroy(): void
  getDoc(): DocJson | null
  setDoc(doc: DocJson | string, opts?: { resetHistory?: boolean; scrollTop?: boolean }): void
  getState(): EditorState
  subscribe(listener: (s: EditorState) => void): () => void
  /** 内容区滚动 / 窗口缩放后重算表格、图片浮动菜单的视口锚点并通知订阅者 */
  refreshFloatingAnchors(): void
  setFindState(patch: Partial<EditorState>): void
  closeContextMenu(): void
  setDialog(dialog: any): void
  updateDialog(patch: object): void
  confirmDialog(): void
  findRefresh(opts?: { keepIndex?: boolean; jump?: boolean }): void
  findGoto(index: number): void
  findNext(delta: number): void
  replaceCurrent(): void
  replaceAll(): void
  exec(command: Command, arg?: unknown): boolean
  canExec(command: Command): boolean
  importDocx(file: File | Blob | ArrayBuffer): Promise<DocJson | null>
  /** 从完整 URL 下载并打开 .docx；与 documentUrl 配置走同一条链路 */
  importDocFromUrl(url: string): Promise<DocJson | null>
  /** importDocFromUrl 的别名 */
  openDocFromUrl(url: string): Promise<DocJson | null>
  insertImageFile(file: File | Blob): Promise<void>
  replaceImageFile(file: File | Blob): Promise<void>
  exportDocx(): Promise<Blob | null>
  /** 手动保存：写本地存储；若配置 saveCallbackUrl 则等待附件提交结果 */
  save(): Promise<SaveCallbackResult | null>
  loadLocal(): DocJson | null
  on(event: EventName, listener: (payload?: any) => void): () => void
  onRequestFile(kind: 'docx' | 'image' | 'image-replace', handler: () => File | null | Promise<File | null>): () => void
  setConfig(patch: Partial<KwebDocConfig>): void
  setLocale(lang: Locale): void
  setReadOnly(value: boolean): void
  getMenuRegistry(): MenuDescriptor[]
  t(key: string, params?: Record<string, string>): string
}

export function createKwebDoc(options?: KwebDocOptions): KwebDocInstance

export function defaultDoc(): any
export function serialize(doc: any): DocJson
export function deserialize(json: DocJson): any
export function cloneDoc(doc: any): any
export function docStats(doc: any): { chars: number; paras: number }
export function importDocx(file: File | Blob | ArrayBuffer, onProgress?: (text: string) => void): Promise<any>
export function exportDocx(doc: any, opts?: { download?: boolean }): Promise<Blob>
/** 只生成 Blob，不触发浏览器下载 */
export function buildDocxBlob(doc: any): Promise<Blob>

// ---- 集成接口辅助 ----
export const DOCUMENT_URL_QUERY_KEYS: string[]
export const SAVE_CALLBACK_QUERY_KEY: string
export function readIntegrationParams(search?: string, hash?: string): { documentUrl: string; saveCallbackUrl: string }
export function fetchDocxFile(url: string, opts?: { credentials?: 'same-origin' | 'include' | 'omit'; cache?: string }): Promise<{ file: File | Blob; blob: Blob; fileName: string }>
export function postDocxAttachment(url: string, blob: Blob, meta?: {
  fileName?: string
  title?: string
  doc?: string
  fieldName?: string
  source?: string
  credentials?: 'same-origin' | 'include' | 'omit'
}): Promise<SaveCallbackResult>
export function attachmentName(title: unknown): string
export const MENU_REGISTRY: MenuDescriptor[]
export const NUMBERING_STYLES: any[]
export const FONT_SIZE_STEPS: number[]
export const DEFAULT_CONFIG: KwebDocConfig
export function createInitialState(overrides?: Partial<EditorState>): EditorState
export function createI18n(language?: Locale, overrides?: object): { t(key: string, params?: object): string; setLocale(l: Locale): Locale; getLocale(): Locale }

// —— 引擎底层导出（供 @kwebdoc/vue / @kwebdoc/react 运行时使用）——
export class Editor {
  [key: string]: any
  constructor(container: any, imeInput?: any, onStateChange?: any)
}
export class Renderer {
  [key: string]: any
  constructor(container: any)
}
export function newDoc(): any
export function newPara(props?: any): any
export function newRun(text?: any, style?: any): any
export function newTable(props?: any): any
export function newCell(colSpan?: any, rowSpan?: any): any
export function findPara(doc: any, pid: string): any
export function paraText(para: any): string
export function flatParas(doc?: any, includeHF?: any): any[]
export function isParaBlock(b: any): boolean
export const PAGE_PRESETS: Record<string, { w: number; h: number; label?: string }>
export const themeRows: any[]
export const STD_COLORS: string[]
export const DEFAULT_LINE_COLOR: string
export const KD_BULLETS: any
export const KD_PAGE_BREAK: any
export const KD_SECTION_BREAK: any
export const KD_FONT_SIZE_INC: any
export const KD_FONT_SIZE_DEC: any
export const KD_TABLE_DISTRIBUTE_COL: any
export const PAGE_W: number
export const PAGE_H: number
export function hitTest(...args: any[]): any
export function layoutDocument(doc?: any, pageSize?: any): any
export function measureText(text?: any, fontPx?: any, bold?: any, italic?: any, fontFamily?: any, charPx?: any): number
export function clearMeasureCache(): void
export function stepFontSizeValue(...args: any[]): number
export interface FindOptions {
  caseSensitive?: boolean
  wholeWord?: boolean
  wildcard?: boolean
  ignoreWidth?: boolean
}
export const FIND_OPTIONS_DEFAULT: FindOptions
export function findAll(doc: any, query: string, opts?: FindOptions, mode?: 'exact' | 'fuzzy'): any[]
export const NUMBERING_BY_ID: Record<string, any>
export const DEFAULT_NUMBERING: string
export function computeNumbering(...args: any[]): any
export function buildGrid(...args: any[]): any
export function cellAt(...args: any[]): any
export function mergeRange(...args: any[]): any
export function splitCellAt(...args: any[]): any
export function splitCellInto(...args: any[]): any
export function distributeColumns(...args: any[]): any
export function applyStatePatch(state: any, patch: any): any
export function createEmitter(): any
export const READONLY_ALLOW: Command[]
export function normalizeConfig(config?: any): KwebDocConfig
export function isMenuVisible(config: any, id: MenuId): boolean
export function isMenuEnabled(config: any, id: MenuId): boolean
export const MENU_BY_ID: Record<MenuId, MenuDescriptor>
export const BUILTIN_MESSAGES: Record<Locale, Record<string, string>>
