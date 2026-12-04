// 集成接口浏览器回归：documentUrl 打开远程 docx + 手动保存回调提交附件 + 自动保存不回调。
// 自包含：内置静态服务器、样例 docx 与回调端点，不依赖外部 demo。
import { chromium } from 'playwright-core'
import JSZip from 'jszip'
import http from 'node:http'
import fs from 'node:fs'
import { readFile } from 'node:fs/promises'
import { fileURLToPath, URL } from 'node:url'
import path from 'node:path'
import os from 'node:os'

const root = fileURLToPath(new URL('..', import.meta.url))
function resolveChromium() {
  if (process.env.CHROMIUM_PATH) return process.env.CHROMIUM_PATH
  const def = chromium.executablePath()
  if (def && fs.existsSync(def)) return def
  const dirs = [path.join(os.homedir(), 'Library/Caches/ms-playwright'), path.join(os.homedir(), '.cache/ms-playwright')].filter(fs.existsSync)
  for (const dir of dirs) {
    for (const d of fs.readdirSync(dir).filter(x => /^chromium-\d+$/.test(x)).sort().reverse()) {
      const exe = [
        path.join(dir, d, 'chrome-mac-arm64/Google Chrome for Testing.app/Contents/MacOS/Google Chrome for Testing'),
        path.join(dir, d, 'chrome-mac/Chromium.app/Contents/MacOS/Chromium'),
        path.join(dir, d, 'chrome-linux/chrome'),
      ].find(p => fs.existsSync(p))
      if (exe) return exe
    }
  }
  throw new Error('未找到 Chromium')
}

// 生成一个最小但可被 importDocx 解析的 docx。
async function makeDocx() {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`)
  zip.file('_rels/.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`)
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
<w:p><w:r><w:t>远程文档已打开</w:t></w:r></w:p>
<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>
</w:body></w:document>`)
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>`)
  return Buffer.from(await zip.generateAsync({ type: 'nodebuffer' }))
}

const docx = await makeDocx()
const callbacks = []
const server = http.createServer(async (req, res) => {
  const p = new URL(req.url, 'http://x').pathname
  if (req.method === 'POST' && p === '/save-callback') {
    const chunks = []
    for await (const c of req) chunks.push(c)
    const body = Buffer.concat(chunks)
    callbacks.push({
      contentType: req.headers['content-type'] || '',
      filename: (/filename="([^"]+)"/.exec(body.toString('latin1')) || [])[1] || '',
      hasFileField: body.includes(Buffer.from('name="file"')),
      isZip: body.includes(Buffer.from([0x50, 0x4b, 0x03, 0x04])),
      size: body.length,
      hasDocField: body.includes(Buffer.from('name="doc"')),
    })
    res.writeHead(200, { 'Content-Type': 'application/json' })
    res.end('{"ok":true}')
    return
  }
  if (p === '/') {
    res.writeHead(200, { 'Content-Type': 'text/html' })
    res.end(`<!DOCTYPE html><html><head><script type="importmap">
{"imports":{"jszip":"/jszip-shim.js"}}
</script></head><body></body></html>`)
    return
  }
  if (p === '/fixture.docx') {
    res.writeHead(200, { 'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' })
    res.end(docx)
    return
  }
  if (p === '/jszip-shim.js') {
    const umd = await readFile(path.join(root, 'node_modules/jszip/dist/jszip.min.js'), 'utf-8')
    res.writeHead(200, { 'Content-Type': 'text/javascript' })
    res.end(umd + '\nexport default JSZip;')
    return
  }
  try {
    const full = path.join(root, decodeURIComponent(p))
    if (!full.startsWith(root)) throw new Error('forbidden')
    const data = await readFile(full)
    res.writeHead(200, { 'Content-Type': p.endsWith('.js') ? 'text/javascript' : 'application/octet-stream' })
    res.end(data)
  } catch { res.writeHead(404); res.end() }
})
await new Promise(r => server.listen(0, '127.0.0.1', r))
const port = server.address().port

const browser = await chromium.launch({ executablePath: resolveChromium() })
const page = await browser.newPage({ viewport: { width: 1000, height: 800 } })
const downloads = []
page.on('download', () => downloads.push(1))
const errors = []
page.on('pageerror', e => errors.push(String(e)))
let pass = 0, fail = 0
function ok(name, cond, extra = '') {
  if (cond) { pass++; console.log('PASS', name, extra) }
  else { fail++; console.log('FAIL', name, extra) }
}
try {
  await page.goto(`http://127.0.0.1:${port}/`, { waitUntil: 'networkidle' })
  const result = await page.evaluate(async () => {
    const { createKwebDoc } = await import('/dist/index.js')
    const host = document.createElement('div')
    host.style.cssText = 'position:absolute;left:0;top:0;width:800px;height:600px'
    document.body.appendChild(host)
    const inst = createKwebDoc({
      storageKey: null,
      documentUrl: '/fixture.docx',
      saveCallbackUrl: '/save-callback',
    })
    inst.mount(host)
    for (let i = 0; i < 100 && !document.body.textContent.includes('远程文档已打开'); i++) {
      await new Promise(r => setTimeout(r, 50))
    }
    const opened = document.body.textContent.includes('远程文档已打开')
    const manual = await inst.save()
    const labelAfterManual = inst.getState().saveLabel
    inst.exec('bold') // 触发引擎 autosave（不得回调）
    await new Promise(r => setTimeout(r, 400))
    return { opened, manualOk: !!manual && manual.ok === true, label: labelAfterManual }
  })
  ok('documentUrl 打开远程 docx', result.opened, result.label)
  ok('手动 save() 返回回调结果', result.manualOk, JSON.stringify(result))
  ok('回调收到 multipart 附件', callbacks.length === 1 && callbacks[0].hasFileField && callbacks[0].isZip,
    JSON.stringify(callbacks))
  ok('附件字段包含 JSON 文档', callbacks.length === 1 && callbacks[0].hasDocField)
  ok('自动保存未触发回调', callbacks.length === 1, `callbacks=${callbacks.length}`)
  ok('手动保存不额外触发浏览器下载', downloads.length === 0, `downloads=${downloads.length}`)
  ok('无页面错误', errors.length === 0, errors.join(' | '))
} finally {
  await browser.close()
  server.close()
}
console.log(`RESULT ${pass}/${pass + fail} passed`)
if (fail) process.exit(1)
