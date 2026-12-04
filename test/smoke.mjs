import assert from 'node:assert/strict'
import {
  createKwebDoc, createInitialState, applyStatePatch, createEmitter,
  normalizeConfig, isCommandAllowed, isMenuVisible, isMenuEnabled,
  createI18n, MENU_REGISTRY, MENU_BY_ID, FONT_SIZE_STEPS,
  defaultDoc, newPara, newRun, serialize, deserialize, docStats, layoutDocument,
} from '../src/index.ts'
import { fitTableWidth } from '../src/engine/table-ops.ts'

let passed = 0
function ok(name, condition, detail = '') {
  if (!condition) throw new Error(`FAIL: ${name} ${detail}`)
  passed++
  console.log(`ok ${passed} - ${name}`)
}

const instance = createKwebDoc({ language: 'en-US', menus: { save: false }, readOnly: true })
const required = [
  'mount', 'unmount', 'destroy', 'getDoc', 'setDoc', 'getState', 'subscribe',
  'exec', 'canExec', 'importDocx', 'exportDocx', 'save', 'loadLocal',
  'on', 'off', 'onRequestFile', 'setConfig', 'setLocale', 'setReadOnly',
  'getMenuRegistry', 't',
]
ok('实例暴露完整 API', required.every((k) => typeof instance[k] === 'function'))
ok('默认未挂载时 getDoc 为 null', instance.getDoc() === null)

const state = createInitialState({ language: 'zh-CN' })
ok('初始状态含语言与只读字段', state.language === 'zh-CN' && state.readOnly === false)
ok('状态补丁只更新变化字段', applyStatePatch(state, { page: 2, bold: true }) === true && state.page === 2 && state.bold)
ok('状态补丁忽略未知字段', applyStatePatch(state, { unknown: 1 }) === false && !('unknown' in state))

const cfg = normalizeConfig({ menus: { save: false, italic: { enabled: false } }, readOnly: true })
ok('菜单可见性配置生效', isMenuVisible(cfg, 'save') === false && isMenuVisible(cfg, 'bold') === true)
ok('菜单可用性配置生效', isMenuEnabled(cfg, 'italic') === false)
ok('只读模式拦截编辑命令', isCommandAllowed(cfg, 'bold') === false && isCommandAllowed(cfg, 'export') === true)
ok('只读模式允许查找与大纲但禁止替换', isCommandAllowed(cfg, 'find') === true && isCommandAllowed(cfg, 'toggle-outline') === true && isCommandAllowed(cfg, 'replace') === false)
ok('canExec 与配置一致', instance.canExec('bold') === false && instance.canExec('export') === true && instance.canExec('replace') === false)

const i18n = createI18n('zh-CN', { 'zh-CN': { 'custom.key': '自定义 {name}' } })
ok('中文词条回退为原 key', i18n.t('menu.bold') === '加粗' && i18n.t('unknown.key') === 'unknown.key')
ok('英文词条生效', createI18n('en-US').t('menu.bold') === 'Bold')
ok('占位符替换生效', i18n.t('custom.key', { name: '文档' }) === '自定义 文档')

const emitter = createEmitter()
let hit = 0
const off = emitter.on('x', () => { hit++ })
emitter.emit('x')
off()
emitter.emit('x')
ok('事件订阅与取消订阅正常', hit === 1)

ok('菜单注册表含核心菜单', !!MENU_BY_ID.bold && !!MENU_BY_ID['insert-table'] && MENU_REGISTRY.length > 50)
const visible = instance.getMenuRegistry()
ok('隐藏菜单不出现在注册表结果中', !visible.some((m) => m.id === 'save'))
ok('注册表带 i18n 文案', visible.find((m) => m.id === 'bold').label === 'Bold')

ok('字号阶梯为 14 级', FONT_SIZE_STEPS.length === 14)
const doc = defaultDoc()
const json = serialize(doc)
const restored = deserialize(json)
ok('文档序列化可往返', json.length > 0 && restored.body.length === doc.body.length)
ok('字数统计可用', typeof docStats(doc).chars === 'number')
const layout = layoutDocument(doc, { w: 794, h: 1123, margin: { left: 72, right: 72, top: 72, bottom: 72 } })
ok('无 DOM 环境可完成排版', Array.isArray(layout.pages) && layout.pages.length > 0)

// 段落边框：文字垂直居中后，装饰盒必须包含 textDy，避免下边框穿过文字。
const borderedDoc = defaultDoc()
const borderedPara = newPara({
  runs: [newRun('Demonstration of DOCX support in calibre', { size: 26 })],
  borders: { bottom: { w: 4 / 3, color: '#4F81BD', space: 16 / 3 } },
})
borderedDoc.body = [borderedPara]
const borderedLayout = layoutDocument(borderedDoc, { w: 794, h: 1123, margin: { left: 72, right: 72, top: 72, bottom: 72 } })
const borderedBody = borderedLayout.pages[0].body
const decor = borderedBody.find(it => it.kind === 'parabg')
const borderedLines = borderedBody.filter(it => it.kind === 'line' && it.para === borderedPara)
const lineBoxH = borderedLines.reduce((sum, it) => sum + it.height, 0)
const inkDy = Math.max(0, ...borderedLines.map(it => it.textDy || 0))
ok('段落边框装饰盒跟随文字垂直居中', !!decor && Math.abs(decor.h - lineBoxH - inkDy) < 0.01,
  JSON.stringify({ decorH: decor?.h, lineBoxH, inkDy }))
ok('段落边框保留 OOXML space 间距', decor?.borders?.bottom?.space === 16 / 3,
  JSON.stringify(decor?.borders?.bottom))

// 表格宽度适应版心：docx tblInd 落为 tb.indLeftPx，适配时需清除并等比缩放列宽
const fitTb = { colWidths: [120, 200, 280], indLeftPx: 45 }
ok('适应版心前带左缩进', fitTb.indLeftPx === 45 && fitTb.colWidths.reduce((a, b) => a + b, 0) === 600)
fitTableWidth(fitTb, 800)
ok('适应版心清除左缩进', fitTb.indLeftPx === 0)
ok('适应版心列宽总和等于版心宽', fitTb.colWidths.reduce((a, b) => a + b, 0) === 800)
ok('适应版心保持列宽比例', Math.abs(fitTb.colWidths[0] / fitTb.colWidths[1] - 120 / 200) < 0.02)

instance.destroy()
console.log(`ALL PASS ${passed}`)
