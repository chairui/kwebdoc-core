// core 浏览器挂载测试：验证实例可独立于任何 UI 框架使用。
// 自包含：内置一个最小静态服务器服务本仓库，不依赖外部 demo。
import { chromium } from 'playwright-core'
import http from 'node:http'
import fs from 'node:fs'
import { readFile } from 'node:fs/promises'
import { fileURLToPath, URL } from 'node:url'
import path from 'node:path'
import os from 'node:os'

const root = fileURLToPath(new URL('..', import.meta.url))

// 跨平台 Chromium：环境变量 > Playwright 默认 > 本机缓存扫描
function resolveChromium() {
  if (process.env.CHROMIUM_PATH) return process.env.CHROMIUM_PATH
  const def = chromium.executablePath()
  if (def && fs.existsSync(def)) return def
  const cacheDirs = [
    path.join(os.homedir(), 'Library/Caches/ms-playwright'),
    path.join(os.homedir(), '.cache/ms-playwright'),
    process.env.PLAYWRIGHT_BROWSERS_PATH,
  ].filter(Boolean)
  for (const cache of cacheDirs) {
    if (!fs.existsSync(cache)) continue
    for (const dir of fs.readdirSync(cache).filter(d => /^chromium-\d+$/.test(d)).sort().reverse()) {
      const cand = [
        path.join(cache, dir, 'chrome-mac-arm64/Google Chrome for Testing.app/Contents/MacOS/Google Chrome for Testing'),
        path.join(cache, dir, 'chrome-mac/Chromium.app/Contents/MacOS/Chromium'),
        path.join(cache, dir, 'chrome-linux/chrome'),
        path.join(cache, dir, 'chrome-linux64/chrome'),
        path.join(cache, dir, 'chrome-win/chrome.exe'),
      ].find(p => fs.existsSync(p))
      if (cand) return cand
    }
  }
  throw new Error('未找到 Chromium：请设置 CHROMIUM_PATH 或运行 npx playwright install chromium')
}

const exe = resolveChromium()

// 最小静态服务器：只服务本仓库内的文件，供页面 import core 构建产物
const MIME = { '.html': 'text/html', '.js': 'text/javascript', '.mjs': 'text/javascript', '.json': 'application/json', '.css': 'text/css' }
const server = http.createServer(async (req, res) => {
  try {
    let p = decodeURIComponent(new URL(req.url, 'http://x').pathname)
    if (p === '/') {
      // importmap 把裸模块 jszip 指向本地 ESM shim（jszip 自身仅提供 UMD）
      const html = `<!DOCTYPE html><html><head><script type="importmap">
{"imports":{"jszip":"/jszip-shim.js"}}
</script></head><body></body></html>`
      res.writeHead(200, { 'Content-Type': 'text/html' })
      res.end(html)
      return
    }
    if (p === '/jszip-shim.js') {
      const umd = await readFile(path.join(root, 'node_modules/jszip/dist/jszip.min.js'), 'utf-8')
      res.writeHead(200, { 'Content-Type': 'text/javascript' })
      res.end(umd + '\nexport default JSZip;')
      return
    }
    const full = path.join(root, p)
    if (!full.startsWith(root)) { res.writeHead(403); res.end(); return }
    const data = await readFile(full)
    res.writeHead(200, { 'Content-Type': MIME[path.extname(full)] || 'application/octet-stream' })
    res.end(data)
  } catch {
    res.writeHead(404); res.end()
  }
})
await new Promise(r => server.listen(0, '127.0.0.1', r))
const port = server.address().port

const browser = await chromium.launch({ executablePath: exe })
const page = await browser.newPage({ viewport: { width: 1200, height: 900 } })
const errors = []
page.on('pageerror', (e) => errors.push(String(e)))
page.on('console', (m) => { if (m.type() === 'error' && !/404/.test(m.text())) errors.push(m.text()) })

let pass = 0
let fail = 0
function ok(name, cond, extra = '') {
  if (cond) { pass++; console.log('PASS', name, extra) }
  else { fail++; console.log('FAIL', name, extra) }
}

try {
  await page.goto(`http://127.0.0.1:${port}/`, { waitUntil: 'networkidle' })
  const result = await page.evaluate(async () => {
    const { createKwebDoc } = await import('/dist/index.js')
    const host = document.createElement('div')
    host.style.cssText = 'position:absolute;left:0;top:0;width:800px;height:600px;'
    document.body.appendChild(host)

    const inst = createKwebDoc({ language: 'zh-CN', storageKey: null, debugHook: false })
    inst.mount(host)
    const mounted = {
      hasDoc: !!inst.getDoc(),
      pages: inst.getState().pages,
      root: !!host.querySelector('.kwd-root'),
      pagesEl: !!host.querySelector('.kwd-pages'),
      ime: !!host.querySelector('.kwd-ime'),
    }

    const execOk = inst.exec('bold')
    const json = inst.getDoc()
    let setError = ''
    try { inst.setDoc(json) } catch (e) { setError = String(e) }
    const after = inst.getDoc()
    const roundtrip = !!after && !!json && JSON.parse(after).body.length === JSON.parse(json).body.length

    inst.setLocale('en-US')
    const locale = inst.getState().language
    const translated = inst.t('menu.bold')

    inst.setReadOnly(true)
    const blocked = inst.exec('italic') === false && inst.canExec('italic') === false
    const viewAllowed = inst.canExec('export') === true

    let events = 0
    const off = inst.on('command', () => { events++ })
    inst.exec('zoom-in')
    off()
    inst.exec('zoom-out')

    inst.destroy()
    const removed = !host.querySelector('.kwd-root')
    host.remove()
    return { mounted, execOk, roundtrip, setError, jsonLen: json && json.length,
      afterType: typeof after, afterLen: after && after.length,
      locale, translated, blocked, viewAllowed, events, removed }
  })

  ok('core 可挂载并生成文档', result.mounted.hasDoc && result.mounted.pages > 0, JSON.stringify(result.mounted))
  ok('core 渲染根节点与 IME', result.mounted.root && result.mounted.pagesEl && result.mounted.ime)
  ok('exec / setDoc 往返正常', result.execOk && result.roundtrip,
    `exec=${result.execOk} roundtrip=${result.roundtrip} len=${result.jsonLen}/${result.afterLen} type=${result.afterType} err=${result.setError}`)
  ok('语言切换与词条翻译生效', result.locale === 'en-US' && result.translated === 'Bold')
  ok('只读拦截编辑命令但放行查看命令', result.blocked && result.viewAllowed)
  ok('事件订阅可被取消', result.events === 1, `events=${result.events}`)
  ok('destroy 移除 DOM', result.removed)
  ok('无页面错误', errors.length === 0, errors.slice(0, 2).join(' | '))
} catch (err) {
  fail++
  console.log('FAIL 测试异常', String(err))
} finally {
  await browser.close()
  await new Promise(r => server.close(r))
}

console.log(`RESULT ${pass}/${pass + fail} passed`)
process.exit(fail ? 1 : 0)
