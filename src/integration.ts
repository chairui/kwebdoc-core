// ============================================================
// 集成接口：通过文件 URL 打开文档 + 手动保存时把 docx 作为附件回调给宿主系统。
// 这里只放框架无关的纯浏览器能力，Vue / React 两端共用。
// 注意：库默认不主动读取 window.location；demo / 宿主可按 readIntegrationParams()
// 解析出参数后再显式传给组件。
// ============================================================

// 文档 URL 的查询参数别名：canonical 是 documentUrl，其余为兼容别名。
export const DOCUMENT_URL_QUERY_KEYS = ['documentUrl', 'fileUrl', 'docUrl', 'file']
export const SAVE_CALLBACK_QUERY_KEY = 'saveCallbackUrl'

function queryOf(input: any): URLSearchParams | null {
  if (!input || typeof input !== 'string') return null
  const s = input.trim()
  try {
    if (/^https?:\/\//i.test(s)) return new URL(s).searchParams
  } catch { /* 非法完整 URL 时退回字符串解析 */ }
  const clean = s.replace(/^#/, '')
  const idx = clean.indexOf('?')
  return idx >= 0 ? new URLSearchParams(clean.slice(idx + 1)) : null
}

/**
 * 从地址栏的 search 与 hash 中解析集成参数。
 * 兼容两种写法：
 *   https://host/app?documentUrl=https%3A%2F%2F...#/editor
 *   https://host/app#/editor?documentUrl=https%3A%2F%2F...
 * 返回中 documentUrl / saveCallbackUrl 为空字符串表示未提供。
 */
export function readIntegrationParams(search: any = '', hash: any = ''): { documentUrl: string; saveCallbackUrl: string } {
  const out = { documentUrl: '', saveCallbackUrl: '' }
  for (const source of [search, hash]) {
    const params = queryOf(source)
    if (!params) continue
    for (const key of DOCUMENT_URL_QUERY_KEYS) {
      const value = params.get(key)
      if (value && !out.documentUrl) out.documentUrl = value
    }
    const cb = params.get(SAVE_CALLBACK_QUERY_KEY)
    if (cb && !out.saveCallbackUrl) out.saveCallbackUrl = cb
  }
  return out
}

function safeFileName(name: any, fallback = 'document.docx') {
  let s = String(name || '').trim().replace(/[\\/:*?"<>|\r\n]/g, '_')
  if (!s) s = fallback
  if (!/\.docx$/i.test(s)) s = s.replace(/\.[^.]+$/, '') + '.docx'
  return s
}

function nameFromUrl(url: string) {
  try {
    const path = new URL(url, typeof location !== 'undefined' ? location.href : undefined).pathname
    return decodeURIComponent(path.split('/').pop() || '')
  } catch {
    return String(url || '').split('?')[0].split('/').pop() || ''
  }
}

/**
 * 下载远程 .docx 并包装成 File，可直接传给 importDocx() / instance.importDocx()。
 * 跨域时由宿主保证目标服务器允许 CORS；credentials 默认 same-origin。
 */
export async function fetchDocxFile(url: string, opts: any = {}) {
  if (!url || typeof url !== 'string') throw new Error('documentUrl 不能为空')
  const res = await fetch(url, {
    credentials: opts.credentials || 'same-origin',
    cache: opts.cache || 'no-store',
  })
  if (!res.ok) throw new Error(`下载文档失败：HTTP ${res.status} ${res.statusText || ''}`.trim())
  const blob = await res.blob()
  if (!blob || !blob.size) throw new Error('下载文档失败：文件为空')
  const disposition = res.headers && typeof res.headers.get === 'function' ? res.headers.get('content-disposition') : null
  const matched = disposition && /filename\*?=(?:UTF-8'')?([^;]+)/i.exec(disposition)
  let fileName = matched ? decodeURIComponent(matched[1].replace(/^["']|["']$/g, '')) : nameFromUrl(url)
  fileName = safeFileName(fileName)
  const mime = blob.type || 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
  let file: any
  if (typeof File !== 'undefined') file = new File([blob], fileName, { type: mime })
  else file = Object.assign(blob, { name: fileName })
  return { file, blob, fileName }
}

export interface SaveCallbackResult {
  ok: boolean
  status: number
  text: string
}

/**
 * 手动保存回调：multipart/form-data 提交完整 docx 附件。
 * 字段：file（附件本体）、fileName、title、doc（序列化 JSON）、source=kwebdoc。
 * 只有 2xx 视为成功；非 2xx 抛错并带 status / responseText 供上层记录。
 */
export async function postDocxAttachment(url: string, blob: Blob, meta: any = {}): Promise<SaveCallbackResult> {
  if (!url || typeof url !== 'string') throw new Error('saveCallbackUrl 不能为空')
  const form = new FormData()
  const field = meta.fieldName || 'file'
  const fileName = safeFileName(meta.fileName, 'document.docx')
  form.append(field, blob, fileName)
  form.append('fileName', fileName)
  if (meta.title) form.append('title', String(meta.title))
  if (meta.doc) form.append('doc', String(meta.doc))
  form.append('source', meta.source || 'kwebdoc')
  const res = await fetch(url, {
    method: 'POST',
    body: form,
    credentials: meta.credentials || 'same-origin',
  })
  const text = (await res.text().catch(() => '')) || ''
  if (!res.ok) {
    const err: any = new Error(`保存回调失败：HTTP ${res.status} ${res.statusText || ''}`.trim())
    err.status = res.status
    err.responseText = text
    throw err
  }
  return { ok: true, status: res.status, text }
}

/** 把文档标题转成用于附件名的安全文件名 */
export function attachmentName(title: any) {
  return safeFileName(title || 'document', 'document.docx')
}
