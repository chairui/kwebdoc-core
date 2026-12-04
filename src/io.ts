import * as M from './engine/model.ts'
import { importDocx as engineImportDocx } from './engine/docx-import.ts'
import { exportDocx as engineExportDocx, buildDocxBlob as engineBuildDocxBlob } from './engine/docx-export.ts'

export function serializeDoc(doc) { return M.serialize(doc) }
export function deserializeDoc(json) { return M.deserialize(json) }
export function cloneDoc(doc) { return M.cloneDoc(doc) }

export async function importDocx(file, onProgress) {
  return engineImportDocx(file, onProgress)
}
export async function exportDocx(doc) {
  return engineExportDocx(doc)
}
// 生成 docx Blob 但不触发浏览器下载：保存回调等上传场景使用。
export async function buildDocxBlob(doc) {
  return engineBuildDocxBlob(doc)
}

// storageKey 为 null 时完全禁用本地存储（库中默认行为）。
export function createStorage(key) {
  if (!key || typeof localStorage === 'undefined') {
    // 禁用本地存储不算失败：集成场景常用 storageKey=null，状态栏不应显示「保存失败」。
    return { get: () => null, set: () => true, remove: () => {} }
  }
  return {
    get() {
      try { return localStorage.getItem(key) } catch (e) { return null }
    },
    set(value) {
      try { localStorage.setItem(key, value) } catch (e) { return false }
      return true
    },
    remove() {
      try { localStorage.removeItem(key) } catch (e) { /* ignore */ }
    },
  }
}

export function nextPaint() {
  if (typeof requestAnimationFrame !== 'function') return new Promise((r) => setTimeout(r, 16))
  return new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve)))
}

export function readImageFile(file) {
  return new Promise((resolve, reject) => {
    if (typeof FileReader === 'undefined' || typeof Image === 'undefined') {
      reject(new Error('Image reading requires a browser environment'))
      return
    }
    const reader = new FileReader()
    reader.onerror = () => reject(reader.error || new Error('Failed to read image'))
    reader.onload = () => {
      const img = new Image()
      img.onerror = () => reject(new Error('Failed to decode image'))
      img.onload = () => resolve({ src: reader.result, w: img.naturalWidth, h: img.naturalHeight })
      img.src = String(reader.result)
    }
    reader.readAsDataURL(file)
  })
}
