// 框架无关编辑器状态：与现有 Vue ui 字段一一对应，但不含任何 Vue 类型。
import { FIND_OPTIONS_DEFAULT } from './engine/find.ts'

export function createInitialState(overrides = {}) {
  return {
    title: '未命名文档',
    page: 1,
    pages: 1,
    chars: 0,
    selChars: 0,
    canUndo: false,   // 撤销栈是否非空（工具栏按钮禁用态）
    canRedo: false,   // 重做栈是否非空（工具栏按钮禁用态）
    language: 'zh-CN',
    readOnly: false,
    importing: false,
    importText: '',
    zoom: 1,
    bold: false,
    italic: false,
    underline: false,
    strike: false,
    vertAlign: null,   // super | sub | null：供工具栏上标/下标按钮高亮
    fontName: null,
    fontSize: null,
    heading: 'p',
    align: 'left',
    bullet: null,
    numbering: null,
    autoNumbering: true,
    lineSpacing: 'auto:1',
    fontColor: null,
    hl: null,
    saveLabel: '',
    outlineOpen: false,
    outline: [],
    dialog: null,
    tableActive: false,
    tableAnchor: null,
    tableRangeLabel: '',
    ctxMenu: null,
    imgActive: false,
    imgAnchor: null,
    imgCrop: false,
    imgWrap: null,
    pageOrient: 'portrait',
    pageSizeName: 'A4',
    pageLabel: 'A4 · 纵向',
    pageScope: 'section',
    hfHeader: null,
    hfFooter: null,
    hfEditing: null,
    findOpen: false,
    findTab: 'find',
    findQuery: '',
    findReplace: '',
    findOptions: { ...FIND_OPTIONS_DEFAULT },
    findMode: 'exact',
    findMatches: [],
    findIndex: -1,
    findResultsOpen: true,
    formatPainter: false,
    formatPainterContinuous: false,
    ...overrides,
  }
}

// 浅比较更新；返回是否发生变化，便于订阅方做节流。
export function applyStatePatch(state, patch) {
  let changed = false
  for (const [key, value] of Object.entries(patch || {})) {
    if (!(key in state)) continue
    if (state[key] === value) continue
    state[key] = value
    changed = true
  }
  return changed
}
