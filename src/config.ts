// 运行时配置：默认全部菜单可见可用、文档可编辑、语言为中文。
// 与旧版 config.js 的区别：不 fetch 文件、不扫描 DOM、不按 title 文案猜菜单 ID。
export const READONLY_ALLOW = new Set([
  'save', 'export', 'import', 'find', 'outline', 'toggle-outline',
  'zoom-in', 'zoom-out', 'language', 'close-dialog', 'cancel-dialog',
  'page-scope', 'goto-page', 'toc-jump', 'find-next', 'find-prev',
])

export const DEFAULT_CONFIG = {
  // 也允许通过 config.doc 传序列化文档；独立 options.doc 优先。
  doc: null,
  language: 'zh-CN',
  readOnly: false,
  menus: {},
  messages: {},
  toolbar: true,
  titlebar: true,
  statusbar: true,
  portalTarget: null,
  storageKey: null,
  outlineOffset: 80,
  scrollTopOnImport: true,
  debugHook: false,
  // 集成接口：远程文档 URL（打开时自动加载）与手动保存回调 URL。
  // 两者都不由库主动从 window.location 读取，宿主显式传入即可。
  documentUrl: null,
  documentUrlCredentials: 'same-origin',
  saveCallbackUrl: null,
  saveCallbackField: 'file',
  saveCallbackCredentials: 'same-origin',
  onProgress: null,
  onError: null,
}

function normalizeRule(value) {
  if (value === true) return { visible: true, enabled: true }
  if (value === false) return { visible: false, enabled: false }
  if (!value || typeof value !== 'object') return {}
  return {
    visible: value.visible !== false,
    enabled: value.enabled !== false,
    ...(value.label ? { label: value.label } : {}),
  }
}

export function normalizeConfig(raw = {}, base = DEFAULT_CONFIG) {
  const cfg = { ...DEFAULT_CONFIG, ...base }
  const input: any = raw && typeof raw === 'object' ? raw : {}
  for (const key of Object.keys(DEFAULT_CONFIG)) {
    if (input[key] !== undefined) cfg[key] = input[key]
  }
  cfg.menus = {}
  for (const [id, value] of Object.entries(input.menus || {})) {
    cfg.menus[id] = normalizeRule(value)
  }
  cfg.messages = (input.messages && typeof input.messages === 'object') ? input.messages : {}
  cfg.readOnly = !!cfg.readOnly
  return cfg
}

export function isMenuVisible(config, id) {
  const rule = config.menus && config.menus[id]
  return !rule || rule.visible !== false
}

export function isMenuEnabled(config, id) {
  const rule = config.menus && config.menus[id]
  if (rule && rule.enabled === false) return false
  if (config.readOnly && id && !READONLY_ALLOW.has(id)) return false
  return true
}

export function isCommandAllowed(config, command) {
  if (!command) return true
  const rule = config.menus && config.menus[command]
  if (rule && (rule.enabled === false || rule.visible === false)) return false
  return !config.readOnly || READONLY_ALLOW.has(command)
}
