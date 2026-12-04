// kwebdoc core 实例工厂：不依赖 Vue / React，一个实例对应一个编辑器。
import * as M from './engine/model.ts'
import { Editor } from './engine/editor.ts'
import { findAll, FIND_OPTIONS_DEFAULT } from './engine/find.ts'
import { createEmitter } from './events.ts'
import { createInitialState, applyStatePatch } from './state.ts'
import { normalizeConfig, isCommandAllowed, isMenuVisible, isMenuEnabled } from './config.ts'
import { createI18n } from './i18n/index.ts'
import { MENU_REGISTRY } from './menu-registry.ts'
import {
  createStorage, nextPaint, readImageFile,
  importDocx as engineImportDocx, exportDocx as engineExportDocx, buildDocxBlob,
  serializeDoc, deserializeDoc,
} from './io.ts'
import { CORE_META } from './meta.ts'
import { fetchDocxFile, postDocxAttachment, attachmentName } from './integration.ts'

const ALIASES = {
  paraType: 'heading',
  hl: 'highlight',
  table: 'insert-table',
  image: 'insert-image',
  lineSpacing: 'line-spacing',
  // 'linespacing-dialog' 不是 line-spacing 的别名：前者打开自定义行距对话框，
  // 后者直接套用行距值。此前别名化导致 React「其他(M)…」点击无反应。
  'toc-jump': 'toc-jump',
}

const HEADING_PRESET = {
  heading1: { size: 16, align: 'center' },
  heading2: { size: 14, align: 'left' },
  heading3: { size: 13, align: 'left' },
  heading4: { size: 12, align: 'left' },
  heading5: { size: 12, align: 'left' },
}

function phaseOf(text) {
  const s = String(text || '')
  if (/读取/.test(s)) return 'read'
  if (/结构/.test(s)) return 'structure'
  if (/图片|资源/.test(s)) return 'media'
  if (/样式/.test(s)) return 'style'
  if (/排版/.test(s)) return 'layout'
  return 'read'
}

export function createKwebDoc(options: any = {}) {
  let config = normalizeConfig(options)
  const emitter = createEmitter()
  const i18n = createI18n(config.language, config.messages)
  const state = createInitialState({ language: config.language, readOnly: config.readOnly })
  const storage = createStorage(config.storageKey)
  const fileHandlers = Object.create(null)

  let ed = null
  let root = null
  let viewport = null
  let pagesEl = null
  let ime = null
  let pageTimer = null
  let destroyed = false
  let externalDom = false // attach() 模式下 DOM 由宿主（React）管理，unmount 不得移除
  let loadedDocumentUrl = null // 已自动加载过的 documentUrl，避免重复 setConfig 导致反复导入
  let saveSequence = 0 // 手动保存回调的序号：只让最后一次提交更新状态
  // useSyncExternalStore 要求 getSnapshot 返回稳定引用：缓存一份快照，仅在状态变化时替换。
  let stateSnapshot = null
  function getSnapshot() {
    if (!stateSnapshot) stateSnapshot = { ...state }
    return stateSnapshot
  }
  function invalidateSnapshot() { stateSnapshot = { ...state } }
  // 统一状态写入口：应用 patch 并使 React 快照失效
  function setState(obj, p2) {
    const changed = applyStatePatch(obj, p2)
    if (changed && obj === state) invalidateSnapshot()
    return changed
  }

  function emitError(error, context) {
    const err = error instanceof Error ? error : new Error(String(error))
    emitter.emit('error', { error: err, context })
    if (typeof config.onError === 'function') config.onError(err)
  }

  // saveLabel 等纯 UI 字段不经过 syncState：更新后必须显式通知订阅者，
  // 否则 React 的 useSyncExternalStore 读到的仍是旧快照（状态栏停在「已保存」）。
  function setSaveLabel(label) {
    if (setState(state, { saveLabel: label })) emitter.emit('stateChange', state)
  }

  function syncState(selectionOnly = false) {
    if (!ed || !ed.doc) return
    const patch: Record<string, any> = {
      pages: ed.layout ? ed.layout.pages.length : 1,
      zoom: ed.zoom,
      selChars: typeof ed.selectionCharCount === 'function' ? ed.selectionCharCount() : 0,
      canUndo: typeof ed.canUndo === 'function' ? ed.canUndo() : false,
      canRedo: typeof ed.canRedo === 'function' ? ed.canRedo() : false,
      hfEditing: ed._hfEdit ? ed._hfEdit.kind : null,
      formatPainter: !!ed._formatPainter,
      formatPainterContinuous: !!(ed._formatPainter && ed._formatPainter.continuous),
    }
    if (!selectionOnly) {
      patch.chars = M.docStats(ed.doc).chars
      const outline = []
      for (const b of ed.doc.body) {
        if (!M.isParaBlock(b) || !String(b.type).startsWith('heading')) continue
        const level = parseInt(String(b.type).slice(-1), 10) || 1
        outline.push({ uid: b.uid, level, text: M.paraText(b) || '（空标题）' })
      }
      patch.outline = outline
    }
    const baseSt = ed._hfEdit
      ? (typeof ed.hfCurrentStyle === 'function' ? ed.hfCurrentStyle() : {})
      : (typeof ed.currentStyle === 'function' ? ed.currentStyle() : {})
    const hasSel = typeof ed.hasSelection === 'function' && ed.hasSelection()
    const st = (ed._hfEdit || hasSel) ? baseSt : { ...baseSt, ...(ed.typingStyle || {}) }
    patch.bold = !!st.bold
    patch.italic = !!st.italic
    patch.underline = !!st.underline
    patch.strike = !!st.strike
    patch.vertAlign = st.vertAlign || null
    patch.fontName = st.font || null
    patch.fontSize = st.size || null
    patch.fontColor = st.color || null
    patch.hl = st.hl || null

    const pid = hasSel ? ed.sel.anchorPid : ed.caret.pid
    const curPara = M.findPara(ed.doc, pid)?.para
    patch.heading = curPara ? (curPara.type || 'p') : 'p'
    patch.align = (curPara && curPara.align) || 'left'
    patch.bullet = curPara ? (curPara.bullet || null) : null
    patch.numbering = curPara && curPara.numPr ? (curPara.numPr.style || null) : null
    patch.autoNumbering = ed.autoNumbering !== false
    if (ed._hfEdit) {
      const h = ed.hfConfig(ed._hfEdit.kind)
      patch.lineSpacing = h.lineRule === 'exact' && h.linePitchPt
        ? 'exact:' + h.linePitchPt : 'auto:' + (h.lineSpacing || 1)
    } else {
      patch.lineSpacing = curPara
        ? (curPara.lineRule === 'exact' && curPara.linePitchPt ? 'exact:' + curPara.linePitchPt : 'auto:' + (curPara.lineSpacing || 1))
        : 'auto:1'
    }

    const tctx = typeof ed.tableContext === 'function' ? ed.tableContext() : null
    patch.tableActive = !!tctx
    patch.tableAnchor = tctx && typeof ed.tableAnchor === 'function' ? ed.tableAnchor() : null
    const cr = typeof ed.cellRange === 'function' ? ed.cellRange() : null
    patch.tableRangeLabel = cr ? `${cr.r1 - cr.r0 + 1}×${cr.c1 - cr.c0 + 1}` : ''
    patch.imgActive = !!ed.imgSel
    patch.imgAnchor = ed.imgSel && typeof ed.imgAnchor === 'function' ? ed.imgAnchor() : null
    patch.imgCrop = !!ed.imgCrop
    patch.imgWrap = ed.imgSel ? (ed.imgSel.run.wrap || 'inline') : null

    const sec = typeof ed.sectionOfCaret === 'function' ? ed.sectionOfCaret() : null
    patch.pageOrient = (sec && sec.page && sec.page.orient) || 'portrait'
    patch.pageSizeName = (sec && sec.page && sec.page.name) || 'A4'
    patch.pageLabel = `${patch.pageSizeName} · ${patch.pageOrient === 'landscape' ? '横向' : '纵向'}`
    if (typeof ed.hfConfig === 'function') {
      patch.hfHeader = ed.hfConfig('header')
      patch.hfFooter = ed.hfConfig('footer')
    }
    if (setState(state, patch)) emitter.emit('stateChange', state)
  }

  // 内容区滚动 / 窗口缩放后重算「表格、图片浮动菜单」的视口锚点。
  // 锚点来自 pageEl.getBoundingClientRect()，是视口坐标；position:fixed 的菜单
  // 若不重算就会停在旧位置。Vue 版在组件内自行 refreshTableAnchor()，React 版
  // 没有 runtime 层，只能经本方法触发 stateChange 让 useSyncExternalStore 重渲染。
  function refreshFloatingAnchors() {
    if (!ed || !ed.doc) return
    if (!state.tableActive && !state.imgActive) return
    const patch: Record<string, any> = {
      tableAnchor: state.tableActive && typeof ed.tableAnchor === 'function' ? ed.tableAnchor() : null,
      imgAnchor: state.imgActive && typeof ed.imgAnchor === 'function' ? ed.imgAnchor() : null,
    }
    // anchor 每次都是新对象，setState 必然判定 changed。为避免「滚到边界」或
    // resize 但坐标未变时也触发整棵 React 树重渲染，先按数值比较一次。
    const same = (a: any, b: any) => {
      if (a === b) return true
      if (!a || !b) return false
      return a.left === b.left && a.top === b.top && a.right === b.right &&
        a.bottom === b.bottom && a.width === b.width && a.height === b.height
    }
    if (same(patch.tableAnchor, state.tableAnchor) && same(patch.imgAnchor, state.imgAnchor)) return
    if (setState(state, patch)) emitter.emit('stateChange', state)
  }

  function onEngineState(ev) {
    if (ev && ev.action === 'contextmenu') {
      setState(state, { ctxMenu: { x: ev.x, y: ev.y, items: ev.items } })
      emitter.emit('contextMenu', state.ctxMenu)
      return
    }
    if (ev && ev.action === 'contextmenu-close') {
      setState(state, { ctxMenu: null })
      return
    }
  syncState(!!(ev && ev.selectionOnly))
  if (!ev || ev.action === 'autosave') save(false)
  // 引擎里的 Ctrl/Cmd+S 走 onStateChange({action:'save'})，等同用户手动点击保存：
  // 需要触发保存回调；autosave 仍只写本地存储。
  else if (ev.action === 'save') save(true)
  emitter.emit('change', { doc: serializeDoc(ed.doc), source: ev && ev.action === 'autosave' ? 'api' : 'user' })
  }

  function applyHeadingPreset(type) {
    if (typeof type !== 'string') return
    if (type.startsWith('heading')) {
      const p = HEADING_PRESET[type] || HEADING_PRESET.heading3
      ed.setStyleProp('size', p.size)
      ed.setStyleProp('bold', true)
      ed.setParaProp('align', p.align)
    } else {
      ed.setStyleProp('bold', false)
      ed.setParaProp('align', 'left')
    }
  }

  function applyPageGeometry(name, orient) {
    const preset = M.PAGE_PRESETS[name] || M.PAGE_PRESETS.A4
    const shortSide = Math.min(preset.w, preset.h)
    const longSide = Math.max(preset.w, preset.h)
    const landscape = orient === 'landscape'
    ed.setPageSetup({
      page: {
        name: preset.name,
        w: landscape ? longSide : shortSide,
        h: landscape ? shortSide : longSide,
        orient: landscape ? 'landscape' : 'portrait',
      },
    }, state.pageScope)
  }

  function setLineSpacing(mode, value) {
    const apply = (para) => {
      if (mode === 'exact') {
        para.lineRule = 'exact'
        para.linePitchPt = value
      } else {
        delete para.lineRule
        para.lineSpacing = value
        delete para.linePitchPt
      }
    }
    ed.pushUndo(ed.snapshotOp('行距'))
    if (ed.hasSelection()) {
      for (const p of ed.selectionPieces()) apply(p.para)
    } else {
      const para = M.findPara(ed.doc, ed.caret.pid)?.para
      if (para) apply(para)
    }
    ed.flatCache = null
    ed.relayout()
    ed.autoSave()
  }

  function runFind(keepIndex = false) {
    if (!ed || !state.findQuery) {
      setState(state, { findMatches: [], findIndex: -1 })
      return
    }
    const matches = findAll(ed.doc, state.findQuery, state.findOptions, state.findMode)
    const index = keepIndex && state.findIndex >= 0 ? Math.min(state.findIndex, matches.length - 1) : (matches.length ? 0 : -1)
    setState(state, { findMatches: matches, findIndex: index })
  }

  function gotoMatch(index) {
    const list = state.findMatches
    if (!list.length) return
    const i = ((index % list.length) + list.length) % list.length
    const m = list[i]
    ed.setSel({ pid: m.pid, off: m.start }, { pid: m.pid, off: m.end })
    ed.relayout()
    setState(state, { findIndex: i })
  }

  // ---------- 查找替换（供 React 等宿主直接调用） ----------
  function scrollToPara(pid) {
    if (!viewport || !ed || !ed.layout) return
    for (let i = 0; i < ed.layout.pages.length; i++) {
      const pg = ed.layout.pages[i]
      for (const it of pg.body) {
        if ((it.kind === 'line' || it.kind === 'tableline') && it.para && it.para.uid === pid) {
          let top = 24
          for (let k = 0; k < i; k++) top += (ed.layout.pages[k].h || 1123) + 16
          viewport.scrollTop = Math.max(0, top + (it.y || 0) - viewport.clientHeight * 0.35)
          return
        }
      }
    }
  }

  function findRefresh(opts: any = {}) {
    if (!ed) return
    const matches = findAll(ed.doc, state.findQuery, state.findOptions, state.findMode)
    ed.findHighlights = matches
    if (matches.length) {
      let idx = opts.keepIndex ? state.findIndex : 0
      if (idx < 0 || idx >= matches.length) idx = 0
      setState(state, { findMatches: matches, findIndex: idx })
      ed.relayout()
      if (opts.jump !== false) findGoto(idx)
    } else {
      setState(state, { findMatches: matches, findIndex: -1 })
      ed.relayout()
    }
  }

  function findGoto(i) {
    if (!ed || !state.findMatches.length) return
    const n = state.findMatches.length
    const idx = ((i % n) + n) % n
    const m = state.findMatches[idx]
    ed.setSel({ pid: m.pid, off: m.start }, { pid: m.pid, off: m.end })
    ed.relayout()
    setState(state, { findIndex: idx })
    scrollToPara(m.pid)
  }

  function findNext(delta) { if (state.findMatches.length) findGoto(state.findIndex + delta) }

  function replaceOne(m?: any, noUndo?: any) {
    if (config.readOnly || !isCommandAllowed(config, 'replace')) return false
    const found = M.findPara(ed.doc, m.pid)
    if (!found) return false
    const para = found.para
    const raw = M.paraText(para)
    if (m.start < 0 || m.end > raw.length) return false
    let off = 0, style = null
    for (const r of para.runs) {
      const rl = r.t === 'text' ? r.text.length : 1
      if (off <= m.start && m.start < off + rl) {
        style = { ...r }
        delete style.t; delete style.text
        break
      }
      off += rl
    }
    if (!noUndo) ed.pushUndo(ed.snapshotOp('替换'))
    ed.deleteInPara(para, m.start, m.end)
    ed.insertTextAt({ pid: m.pid, off: m.start }, state.findReplace, style)
    return true
  }

  function replaceCurrent() {
    if (config.readOnly || !isCommandAllowed(config, 'replace')) return
    if (!ed || state.findIndex < 0 || !state.findMatches[state.findIndex]) return
    replaceOne(state.findMatches[state.findIndex])
    ed.flatCache = null
    ed.autoSave()
    findRefresh({ keepIndex: true, jump: false })
  }

  function replaceAll() {
    if (config.readOnly || !isCommandAllowed(config, 'replace')) return
    if (!ed || !state.findMatches.length) return
    ed.pushUndo(ed.snapshotOp('全部替换'))
    for (let i = state.findMatches.length - 1; i >= 0; i--) replaceOne(state.findMatches[i], true)
    ed.flatCache = null
    ed.autoSave()
    findRefresh({ jump: false })
    if (state.findMatches.length) findGoto(0)
  }

  function setFindState(patch) {
    setState(state, patch)
    // 查询词 / 四个选项 / 精确-模糊模式任一变化都要立即重查。
    // 之前只认 findQuery，导致 React 勾选「区分大小写」等选项后计数不变，
    // 必须再点一次「查找全部」才刷新（与 Vue 版 setFindOption 行为不一致）。
    if ('findQuery' in (patch || {}) || 'findOptions' in (patch || {}) || 'findMode' in (patch || {})) {
      findRefresh({ keepIndex: true })
    } else {
      emitter.emit('stateChange', state)
    }
  }

  function closeContextMenu() {
    setState(state, { ctxMenu: null })
    emitter.emit('stateChange', state)
  }

  // ---------- 对话框（供 React 等宿主直接驱动） ----------
  function setDialog(dialog) {
    setState(state, { dialog: dialog || null })
    emitter.emit('dialog', { kind: dialog && dialog.kind, open: !!dialog })
    emitter.emit('stateChange', state)
  }

  function updateDialog(patch) {
    if (!state.dialog) return
    Object.assign(state.dialog, patch || {})
    invalidateSnapshot()
    emitter.emit('stateChange', state)
  }

  function confirmDialog() {
    const d = state.dialog
    if (!d || !ed) return
    if (d.kind === 'table') {
      const r = parseInt(d.value || '0', 10), c = parseInt(d.extra || '0', 10)
      if (r > 0 && c > 0 && r < 50 && c < 20) ed.insertTable(r, c)
    } else if (d.kind === 'splitcell') {
      const r = parseInt(d.value || '0', 10), c = parseInt(d.extra || '0', 10)
      if (r > 0 && c > 0 && r <= 9 && c <= 9) ed.splitCellInto(r, c)
    } else if (d.kind === 'imgsize') {
      const w = parseInt(d.value || '0', 10), h = parseInt(d.extra || '0', 10)
      if (w > 0 && h > 0) ed.imgSetSize(w, h)
    } else if (d.kind === 'linespacing') {
      const v = parseFloat(d.value)
      if (v > 0) {
        if (ed._hfEdit) ed.hfSetLineSpacing(d.extra === 'exact' ? 'exact' : 'auto', v)
        else setLineSpacing(d.extra === 'exact' ? 'exact' : 'auto', v)
      }
    } else if (d.kind === 'pagenum') {
      const c = d.cfg || {}
      const kind = d.target || 'footer'
      const hfSt = ed._hfEdit ? { kind: ed._hfEdit.kind, pageIdx: ed._hfEdit.pageIdx } : null
      if (hfSt) ed.endHFInline(false)
      ed.setHFConfig(kind, {
        show: true,
        pageNum: c.enabled !== false,
        pageNumStyle: c.pageNumStyle || 'decimal',
        pageNumPos: c.pageNumPos || 'center',
        pageNumScope: c.pageNumScope || 'all',
        pageNumStart: Math.max(1, parseInt(c.pageNumStart, 10) || 1),
        pageNumStartPage: c.pageNumScope === 'fromHere' && d.pageIdx != null ? d.pageIdx + 1 : 1,
        differentFirst: !!c.differentFirst,
        differentOddEven: !!c.differentOddEven,
      })
      if (hfSt) ed.beginHFInline(hfSt.kind, hfSt.pageIdx)
    }
    setDialog(null)
    syncState()
  }

  async function save(manual = false) {
    if (!ed) return null
    const json = serializeDoc(ed.doc)
    const ok = storage.set(json)
    const time = new Date().toLocaleTimeString(i18n.getLocale() === 'zh-CN' ? 'zh-CN' : 'en-US', { hour12: false })
    setSaveLabel(ok
      ? (manual ? '已保存 ' : '自动保存 ') + time
      : '保存失败（容量超限）')
    emitter.emit('save', { at: time, manual })
    syncState(true)

    // 自动保存（含编辑时的 autosave）绝不触发外部回调；只有手动保存按钮 / Ctrl+S /
    // 实例 save() 才在配置了 saveCallbackUrl 时把完整 docx 作为附件 POST 给宿主系统。
    if (!manual || !config.saveCallbackUrl) return null
    const seq = ++saveSequence
    const url = config.saveCallbackUrl
    emitter.emit('saveCallbackStart', { url, at: time })
    try {
      const blob = await buildDocxBlob(ed.doc)
      const result = await postDocxAttachment(url, blob, {
        fileName: attachmentName(state.title || ed.doc.title),
        title: state.title || ed.doc.title || '',
        doc: json,
        fieldName: config.saveCallbackField,
        credentials: config.saveCallbackCredentials,
      })
      if (seq === saveSequence) setSaveLabel('已提交 ' + time)
      emitter.emit('saveCallbackDone', { url, at: time, ...result })
      return result
    } catch (err) {
      if (seq === saveSequence) setSaveLabel('保存回调失败')
      emitter.emit('saveCallbackError', { url, at: time, error: err })
      emitError(err, 'saveCallback')
      return null
    }
  }

  function requestFile(kind) {
    const handler = fileHandlers[kind]
    if (typeof handler !== 'function') {
      emitError(new Error(`No file handler registered for "${kind}"`), 'requestFile')
      return Promise.resolve(null)
    }
    return Promise.resolve(handler())
  }

  async function replaceImageFromFile(file) {
    if (!file || !ed || !ed.imgSel) return
    try {
      const { src, w, h }: any = await readImageFile(file)
      ed.imgReplaceSrc(src, w, h)
      syncState()
    } catch (err) {
      emitError(err, 'imgReplace')
    }
  }

  async function insertImageFromFile(file) {
    if (!file || !ed) return
    try {
      const { src, w, h }: any = await readImageFile(file)
      if (ed._hfEdit && typeof ed.hfInsertImage === 'function') ed.hfInsertImage(src, w, h)
      else ed.insertImage(src, w, h)
      syncState()
    } catch (err) {
      emitError(err, 'insertImage')
    }
  }

  async function importFile(file, opts: any = {}) {
    if (!ed || !file) return null
    setState(state, { importing: true, importText: '正在读取文档…' })
    emitter.emit('importStart', { name: file.name || 'document.docx', url: opts.url || null })
    await nextPaint()
    try {
      const doc = await engineImportDocx(file, (text) => {
        setState(state, { importText: String(text) })
        emitter.emit('importProgress', { phase: phaseOf(text), text: String(text) })
      })
      ed.loadDoc(doc)
      setState(state, { title: doc.title || opts.fallbackTitle || '导入文档' })
      ed.doc.title = state.title
      if (config.scrollTopOnImport && viewport) viewport.scrollTop = 0
      save(false)
      setSaveLabel('导入成功')
      emitter.emit('importDone', { doc: serializeDoc(ed.doc), url: opts.url || null })
      syncState()
      return serializeDoc(ed.doc)
    } catch (err) {
      emitter.emit('importError', { error: err })
      emitError(err, 'importDocx')
      return null
    } finally {
      setState(state, { importing: false, importText: '' })
    }
  }

  // 从完整文件 URL 打开文档：下载 → 复用 docx 导入链路（进度、标题、事件一致）。
  async function importDocFromUrl(url: string) {
    if (!ed) return null
    if (!url || typeof url !== 'string') {
      emitError(new Error('documentUrl 不能为空'), 'importDocFromUrl')
      return null
    }
    setState(state, { importing: true, importText: '正在下载文档…' })
    try {
      const { file, fileName } = await fetchDocxFile(url, { credentials: config.documentUrlCredentials })
      return await importFile(file, { url, fallbackTitle: fileName.replace(/\.docx$/i, '') })
    } catch (err) {
      setState(state, { importing: false, importText: '' })
      emitter.emit('importError', { error: err, url })
      emitError(err, 'importDocFromUrl')
      return null
    }
  }

  async function exportFile() {
    if (!ed) return null
    try {
      const blob = await engineExportDocx(ed.doc)
      emitter.emit('exportDone', { blob })
      return blob
    } catch (err) {
      emitter.emit('exportError', { error: err })
      emitError(err, 'exportDocx')
      return null
    }
  }

  function exec(rawCommand, arg) {
    const command = ALIASES[rawCommand] || rawCommand
    const allowed = isCommandAllowed(config, command)
    emitter.emit('command', { command, arg, allowed })
    if (!allowed || !ed) return false

    switch (command) {
      case 'undo': ed.undo(); break
      case 'redo': ed.relayout(); ed.redo(); break
      case 'bold':
      case 'italic':
      case 'underline':
      case 'strike':
        ed.toggleStyle(command); break
      case 'align-left': ed.setParaProp('align', 'left'); break
      case 'align-center': ed.setParaProp('align', 'center'); break
      case 'align-right': ed.setParaProp('align', 'right'); break
      case 'align-justify': ed.setParaProp('align', 'justify'); break
      case 'indent-inc': ed.adjustIndent(1); break
      case 'indent-dec': ed.adjustIndent(-1); break
      case 'bullet':
        ed.setBullet(arg !== undefined ? (arg || null) : (state.bullet ? null : 'disc')); break
      case 'numbering':
        ed.setNumbering(arg !== undefined ? (arg || null) : (state.numbering ? null : 'mixed')); break
      case 'auto-numbering': ed.setAutoNumbering(!!arg); break
      case 'format-painter':
        if (ed._formatPainter) ed.exitFormatPainter()
        else ed.startFormatPainter(!!(arg && arg.continuous))
        break
      case 'clear-format': ed.clearFormat(); break
      case 'font': ed.setStyleProp('font', arg || null); break
      case 'size': if (parseFloat(arg)) ed.setStyleProp('size', parseFloat(arg)); break
      case 'fontsize-inc': ed.applyFontSizeStep(1); break
      case 'fontsize-dec': ed.applyFontSizeStep(-1); break
      case 'color': ed.setStyleProp('color', arg); break
      case 'highlight': ed.setStyleProp('hl', arg || null); break
      // 上标/下标：与加粗一样按当前状态 toggle；再次点同一项恢复正文。
      // 内核已有 vertAlign 的导入/排版/渲染/导出链路，这里只补命令入口。
      case 'superscript':
      case 'subscript': {
        const va = command === 'superscript' ? 'super' : 'sub'
        ed.setStyleProp('vertAlign', state.vertAlign === va ? null : va)
        break
      }
      case 'heading': {
        const type = arg || 'p'
        if (type === 'p') { ed.clearCharStyles(); ed.setParaProp('align', 'left') }
        ed.setParaProp('type', type)
        applyHeadingPreset(type)
        break
      }
      case 'line-spacing': {
        let mode = 'auto'
        let value = 1
        if (arg && typeof arg === 'object') { mode = arg.rule || 'auto'; value = Number(arg.value) || 1 }
        else { const parts = String(arg || 'auto:1').split(':'); mode = parts[0]; value = parseFloat(parts[1]) }
        setLineSpacing(mode, value)
        break
      }
      case 'linespacing-dialog': {
        // 与 Vue runCmd('linespacing-dialog') 一致：打开自定义行距对话框。
        // 若正在编辑页眉/页脚，按其现有行距回填，否则用默认「倍数 1.5」。
        const hf = ed._hfEdit
        const cfg = hf ? ed.hfConfig(hf.kind) : null
        setState(state, {
          dialog: {
            kind: 'linespacing',
            value: cfg
              ? String(cfg.lineRule === 'exact' && cfg.linePitchPt ? cfg.linePitchPt : (cfg.lineSpacing || 1))
              : '1.5',
            extra: cfg && cfg.lineRule === 'exact' ? 'exact' : 'multiple',
          },
        })
        break
      }
      case 'insert-table': {
        const [r, c] = String(arg || '3,3').split(',').map((n) => parseInt(n, 10))
        if (r > 0 && c > 0 && r < 50 && c < 20) ed.insertTable(r, c)
        else { const obj = arg || {}; if (obj.rows && obj.cols) ed.insertTable(obj.rows, obj.cols) }
        break
      }
      case 'table-row-above': ed.insertTableRow('above'); break
      case 'table-row-below': ed.insertTableRow('below'); break
      case 'table-col-left': ed.insertTableCol('left'); break
      case 'table-col-right': ed.insertTableCol('right'); break
      case 'table-del-row': ed.deleteTableRow(); break
      case 'table-del-col': ed.deleteTableCol(); break
      case 'table-merge': ed.mergeCells(); break
      case 'table-split': {
        // kdocs：弹出「拆分单元格」对话框，输入行/列数后真正拆分网格
        setState(state, { dialog: { kind: 'splitcell', value: '2', extra: '2' } })
        emitter.emit('dialog', { kind: 'splitcell', open: true })
        break
      }
      case 'table-del': ed.deleteTable(); break
      case 'table-align': ed.setCellAlign(arg || 'left'); break
      case 'table-valign': ed.setCellAlign(null, arg || null); break
      case 'table-shade': ed.setCellShade(arg); break
      case 'table-distribute': ed.distributeColumns(); break
      case 'table-fit': ed.fitTableToPage(); break
      case 'table-select-row': ed.selectTableRow(); break
      case 'table-select-col': ed.selectTableColumn(); break
      case 'table-select-all': ed.selectTable(); break
      case 'table-clear-sel': ed.clearCellSel(); break
      case 'insert-image': requestFile('image').then((f) => insertImageFromFile(f)); break
      case 'img-replace': requestFile('image-replace').then((f) => {
        if (f && ed.imgSel) readImageFile(f).then(({ src, w, h }) => ed.imgReplaceSrc(src, w, h)).catch((e) => emitError(e, 'imgReplace'))
      }); break
      case 'img-rotate': ed.imgRotate(); break
      case 'img-delete': ed.imgDelete(); break
      case 'img-align': ed.imgAlign(arg || 'center'); break
      case 'img-wrap': ed.imgSetWrap(arg || 'inline'); break
      case 'img-compress': ed.imgCompress(); break
      case 'img-crop-start': ed.imgCropStart(); break
      case 'img-crop-apply': ed.imgCropApply(); break
      case 'img-crop-cancel': ed.imgCropCancel(); break
      case 'img-size': {
        const a = ed.imgAnchor()
        setState(state, { dialog: a ? { kind: 'imgsize', value: String(a.w), extra: String(a.h) } : { kind: 'imgsize' } })
        emitter.emit('dialog', { kind: 'imgsize', open: true })
        break
      }
      case 'pagebreak': ed.insertPageBreak(); break
      case 'sectbreak': ed.insertSectionBreak(); break
      case 'header': {
        const cur = ed.doc.header && ed.doc.header.show ? M.paraText({ runs: ed.doc.header.runs }) : ''
        setState(state, { dialog: { kind: 'header', value: cur } })
        emitter.emit('dialog', { kind: 'header', open: true })
        break
      }
      case 'footer': {
        const cur = ed.doc.footer && ed.doc.footer.show ? M.paraText({ runs: ed.doc.footer.runs }) : ''
        setState(state, { dialog: { kind: 'footer', value: cur } })
        emitter.emit('dialog', { kind: 'footer', open: true })
        break
      }
      case 'hf-header': ed.hfBeginFromToolbar('header'); break
      case 'hf-footer': ed.hfBeginFromToolbar('footer'); break
      case 'pagenum':
        setState(state, { dialog: { kind: 'pagenum', value: null, extra: null } })
        emitter.emit('dialog', { kind: 'pagenum', open: true })
        break
      case 'page-orient': applyPageGeometry(state.pageSizeName, arg === 'landscape' ? 'landscape' : 'portrait'); break
      case 'page-size': if (M.PAGE_PRESETS[arg]) applyPageGeometry(arg, state.pageOrient); break
      case 'page-scope': setState(state, { pageScope: arg === 'all' ? 'all' : 'section' }); break
      case 'find':
      case 'replace':
        setState(state, { findOpen: true, findTab: command === 'replace' ? 'replace' : 'find' })
        runFind()
        break
      case 'find-next': gotoMatch(state.findIndex + 1); break
      case 'find-prev': gotoMatch(state.findIndex - 1); break
      case 'toggle-outline': setState(state, { outlineOpen: !state.outlineOpen }); break
      case 'zoom-in': ed.setZoom(ed.zoom + 0.1); break
      case 'zoom-out': ed.setZoom(ed.zoom - 0.1); break
      case 'toc-jump': {
        const uid = typeof arg === 'object' ? arg.uid : arg
        let found = false
        ed.layout?.pages.forEach((pg, pi) => {
          for (const it of pg.body) {
            if (it.kind !== 'line' || !it.para || it.para.uid !== uid) continue
            ed.setSel({ pid: uid, off: 0 }, { pid: uid, off: 0 })
            ed.relayout()
            const pageEl = ed.renderer?.pageEls?.[pi]
            if (viewport && pageEl) {
              const vr = viewport.getBoundingClientRect()
              const pageTop = pageEl.getBoundingClientRect().top - vr.top + viewport.scrollTop
              viewport.scrollTop = Math.max(0, pageTop + (it.y || 0) * ed.zoom - config.outlineOffset)
            }
            found = true
            break
          }
        })
        if (!found) setState(state, { page: Number(arg) || state.page })
        break
      }
      case 'goto-page': {
        const n = Number(arg)
        if (viewport && n > 0) {
          const pageEl = ed.renderer?.pageEls?.[n - 1]
          if (pageEl) {
            const vr = viewport.getBoundingClientRect()
            viewport.scrollTop = Math.max(0, pageEl.getBoundingClientRect().top - vr.top + viewport.scrollTop - 24)
          }
        }
        break
      }
      case 'close-dialog':
      case 'cancel-dialog':
        setState(state, { dialog: null })
        emitter.emit('dialog', { kind: null, open: false })
        break
      case 'save': save(true); break
      case 'export': exportFile(); break
      case 'import': requestFile('docx').then((f) => importFile(f)); break
      default:
        emitter.emit('command', { command, arg, allowed: false, unknown: true })
        return false
    }
    syncState()
    return true
  }

  function mount(target) {
    if (destroyed) throw new Error('This kwebdoc instance has been destroyed')
    if (!target || typeof target.appendChild !== 'function') throw new Error('mount() requires a DOM element')
    if (ed) return instance

    root = document.createElement('div')
    root.className = 'kwd-root'
    viewport = document.createElement('div')
    viewport.className = 'kwd-viewport'
    pagesEl = document.createElement('div')
    pagesEl.className = 'kwd-pages'
    ime = document.createElement('textarea')
    ime.className = 'kwd-ime'
    ime.setAttribute('autocorrect', 'off')
    ime.setAttribute('autocapitalize', 'off')
    ime.setAttribute('spellcheck', 'false')
    viewport.append(pagesEl, ime)
    root.appendChild(viewport)
    target.appendChild(root)
    externalDom = false

    bootEngine()
    return instance
  }

  // 用宿主提供的 DOM 接入引擎（React / 自定义 UI 用）：不创建、不移除节点。
  // refs: { pages, ime, viewport, root } —— pages 与 ime 必填。
  function attach(refs: any = {}) {
    if (destroyed) throw new Error('This kwebdoc instance has been destroyed')
    if (ed) return instance
    const pages = refs.pages || refs.pagesEl
    const imeInput = refs.ime || refs.imeEl
    if (!pages || !imeInput) throw new Error('attach() requires { pages, ime } elements')
    pagesEl = pages
    ime = imeInput
    viewport = refs.viewport || null
    root = refs.root || null
    externalDom = true

    bootEngine()
    return instance
  }

  // 引擎启动：mount() 与 attach() 共用。仅创建 Editor、加载文档、启动页码轮询与状态同步。
  function bootEngine() {
    ed = new Editor(pagesEl, ime, onEngineState)
    ed.readOnly = config.readOnly
    ime.readOnly = config.readOnly
    if (config.debugHook && typeof window !== 'undefined') (window as any).__kwebEd = ed

    let doc = null
    const explicitDoc = options.doc || config.doc
    // documentUrl 优先级最高：远程文件覆盖显式 doc 与本地快照，避免空白 doc prop 遮蔽 URL。
    const loadFromUrl = !!config.documentUrl
    try {
      const json = explicitDoc || (loadFromUrl ? null : storage.get())
      if (json) doc = deserializeDoc(json)
    } catch (err) {
      emitError(err, 'loadLocal')
    }
    if (!doc) doc = loadFromUrl ? M.newDoc() : M.defaultDoc()
    ed.loadDoc(doc)
    setState(state, { title: doc.title || state.title })
    syncState()
    if (loadFromUrl) {
      loadedDocumentUrl = config.documentUrl
      importDocFromUrl(config.documentUrl)
    }

    pageTimer = setInterval(() => {
      if (!ed || !ed.layout) return
      for (let i = 0; i < ed.layout.pages.length; i++) {
        const pg = ed.layout.pages[i]
        for (const it of pg.body) {
          if ((it.kind === 'line' || it.kind === 'tableline') && it.para && it.para.uid === ed.caret.pid) {
            setState(state, { page: i + 1 })
            return
          }
        }
      }
    }, 500)
  }

  function unmount() {
    if (pageTimer) { clearInterval(pageTimer); pageTimer = null }
    if (!externalDom && root && root.parentNode) root.parentNode.removeChild(root)
    root = viewport = pagesEl = ime = null
    ed = null
    externalDom = false
  }

  function destroy() {
    if (destroyed) return
    unmount()
    emitter.clear()
    destroyed = true
  }

  function setLocale(lang) {
    const next = i18n.setLocale(lang)
    setState(state, { language: next })
    config = normalizeConfig({ ...config, language: next }, config)
    emitter.emit('localeChange', { language: next })
    return next
  }

  function setReadOnly(value) {
    const next = !!value
    config = normalizeConfig({ ...config, readOnly: next }, config)
    setState(state, next && state.findTab === 'replace' ? { readOnly: next, findTab: 'find' } : { readOnly: next })
    if (ed) {
      ed.readOnly = next
      if (ime) ime.readOnly = next
    }
    emitter.emit('configChange', { config })
  }

  function setConfig(patch = {}) {
    const previousUrl = config.documentUrl
    config = normalizeConfig(patch, config)
    setState(state, config.readOnly && state.findTab === 'replace'
      ? { language: config.language, readOnly: true, findTab: 'find' }
      : { language: config.language, readOnly: config.readOnly })
    if (ed) {
      ed.readOnly = config.readOnly
      if (ime) ime.readOnly = config.readOnly
    }
    emitter.emit('configChange', { config })
    // 宿主运行时切换 documentUrl 时重新打开；同值重复 setConfig 不重复导入。
    if (config.documentUrl && config.documentUrl !== previousUrl && config.documentUrl !== loadedDocumentUrl) {
      loadedDocumentUrl = config.documentUrl
      importDocFromUrl(config.documentUrl)
    }
  }

  const instance = {
    version: CORE_META.version,
    mount,
    attach,
    unmount,
    destroy,
    getDoc: () => (ed ? serializeDoc(ed.doc) : null),
    setDoc(json: any, opts: any = {}) {
      if (!ed) return
      const doc = typeof json === 'string' ? deserializeDoc(json) : json
      ed.loadDoc(doc)
      setState(state, { title: doc.title || '未命名文档' })
      if (opts.resetHistory) { ed.undoStack = []; ed.redoStack = [] }
      if (opts.scrollTop !== false && viewport) viewport.scrollTop = 0
      syncState()
      emitter.emit('change', { doc: serializeDoc(ed.doc), source: 'api' })
    },
    getState: getSnapshot,
    subscribe(listener) { return emitter.on('stateChange', listener) },
    refreshFloatingAnchors,
    setFindState,
    closeContextMenu,
    setDialog,
    updateDialog,
    confirmDialog,
    findRefresh,
    findGoto,
    findNext,
    replaceCurrent,
    replaceAll,
    exec,
    canExec: (command) => isCommandAllowed(config, ALIASES[command] || command),
    importDocx: importFile,
    importDocFromUrl,
    openDocFromUrl: importDocFromUrl,
    insertImageFile: insertImageFromFile,
    replaceImageFile: replaceImageFromFile,
    exportDocx: exportFile,
    save: () => save(true),
    loadLocal: () => storage.get(),
    on: emitter.on,
    off: emitter.off,
    onRequestFile(kind, handler) {
      fileHandlers[kind] = handler
      return () => { delete fileHandlers[kind] }
    },
    setConfig,
    setLocale,
    setReadOnly,
    getMenuRegistry: () => MENU_REGISTRY.filter((item) => isMenuVisible(config, item.id)).map((item) => ({
      ...item,
      enabled: isMenuEnabled(config, item.id),
      label: item.labelKey ? i18n.t(item.labelKey as string) : '',
    })),
    t: i18n.t,
  }

  return instance
}
