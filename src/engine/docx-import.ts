// ============================================================
// kwebdoc docx 导入（JSZip 解析 OOXML）
// 支持：段落样式/对齐/缩进/行距、加粗斜体下划线删除线/字号/颜色/字体、
//       标题(pStyle Heading1-3)、表格(gridSpan/列宽)、内嵌图片、页眉页脚、脚注、分页符
// ============================================================
import * as M from './model.ts';
import { inferNumberingStyle } from './numbering.ts';
import { clearMeasureCache } from './layout.ts';
import JSZip from 'jszip';

const WNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const ANSI = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WPD = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const EMU_PX = 9525; // 1px = 9525 EMU

// Word w:highlight 标准色名 → hex
const HL_HEX = {
  yellow: '#ffff00', green: '#00ff00', darkgreen: '#008000', cyan: '#00ffff',
  magenta: '#ff00ff', blue: '#0000ff', red: '#ff0000', darkblue: '#000080',
  darkcyan: '#008080', darkgray: '#808080', lightgray: '#c0c0c0', black: '#000000',
  white: '#ffffff', darkmagenta: '#800080', darkred: '#800000', darkyellow: '#808000',
};

// 边框边的统一解析（段落 pBdr / 单元格 tcBorders / 表格 tblBorders 共用）
function borderSide(el) {
  if (!el) return undefined;
  const v = getAttr(el, 'val') || el.getAttribute('w:val') || 'single';
  if (v === 'none' || v === 'nil') return null;
  const sz = parseInt(getAttr(el, 'sz') || el.getAttribute('w:sz') || '4');
  const col = getAttr(el, 'color') || el.getAttribute('w:color');
  const spacePt = parseFloat(getAttr(el, 'space') || el.getAttribute('w:space') || '0');
  return { w: Math.max(0.5, sz / 8 * 4 / 3), color: col && col !== 'auto' ? '#' + col : null,
           space: Number.isFinite(spacePt) ? Math.max(0, spacePt * 4 / 3) : 0 };
}

// 表格样式 pPr 的 spacing 覆盖 docDefaults/Normal：Word 表格样式普遍写 line=240（单倍），
// 不套用会让单元格行高被正文 1.15 倍行距撑大（实测 kdocs 行高 27px、我们 35px）。
function applyParaSpacing(para, pPr) {
  if (!pPr) return;
  const sp = getChild(pPr, 'spacing');
  if (!sp) return;
  const line = getAttr(sp, 'line');
  if (line) {
    const rule = getAttr(sp, 'lineRule');
    if (rule === 'auto') { para.lineSpacing = parseInt(line) / 240; para.lineRule = 'auto'; }
    else { para.lineRule = 'exact'; para.linePitchPt = parseInt(line) / 20; }
    para._lsExplicit = true;
  }
  const sb = getAttr(sp, 'before');
  if (sb) para.spaceBefore = parseInt(sb) / 20;
  const sa = getAttr(sp, 'after');
  if (sa) para.spaceAfter = parseInt(sa) / 20;
  const jc = getChild(pPr, 'jc');
  if (jc) {
    const jv = getAttr(jc, 'val');
    if (jv === 'both' || jv === 'distribute') para.align = 'justify';
    else if (jv) para.align = jv;
  }
}

// 段落底纹 w:shd 与段落边框 w:pBdr：kdocs 会把它们画在整段文字其后（满版心宽）。
function readParaDecor(pp, entry) {
  if (!pp) return;
  const shd = getChild(pp, 'shd');
  const fill = shd && (getAttr(shd, 'fill') || shd.getAttribute('w:fill'));
  if (fill && fill !== 'auto') entry.shade = '#' + fill;
  const pbdr = getChild(pp, 'pBdr');
  if (pbdr) {
    entry.borders = {};
    for (const s of ['top', 'left', 'bottom', 'right']) {
      const b = borderSide(getChild(pbdr, s));
      if (b) entry.borders[s] = b;
    }
  }
}

// 当前导入的样式表（styleId → {name, sz, font, bold, jc, spacing...}），importDocx 期间有效
let styleMap = {};
// numId → 项目符号，兼容两种形态：
// - string：整个 numId 共用一个符号（旧行为/简单列表）
// - { [level]: glyph }：多级列表按 ilvl 分别取符号（sample.docx 的四级混用 Wingdings/Symbol/图片）
let numIdToBullet = {};
let numIdToNumber = {};
// numId → 各级缩进（px）：{ [level]: { left, hanging } }，来自 numbering.xml 的 w:ind。
let numIdToInd = {};
// 正文脚注/尾注引用的显示编号计数器（每次 importDocx 重置）。
// DOCX 的 w:id 是内部编号（sample.docx 中脚注和尾注都叫 2），kdocs/Word 显示的是
// 按类型分别累计的序号：脚注 1,2,3…，尾注 i,ii,iii…（小写罗马）。
let referenceCounters = { foot: 0, end: 0 };
// 正文引用 fid → 显示编号（脚注 1,2…；尾注 i,ii…），脚注正文里的 w:footnoteRef 自引用复用。
let referenceMarks = {} as Record<string, string>;
function toRoman(n: number) {
  const table: Array<[number, string]> = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'],
    [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
  let out = '';
  for (const [v, s] of table) while (n >= v) { out += s; n -= v; }
  return out;
}

// 解析 styles.xml：styleId → 样式默认值（标题层级/字号/字体/加粗/对齐/行距）
async function parseStyles(zip, parser) {
  const map = {};
  const stFile = zip.file('word/styles.xml');
  if (!stFile) return map;
  try {
    const sdom = parser.parseFromString(await stFile.async('string'), 'application/xml');
    // 段落属性解析（样式与 docDefaults 共用）：间距、缩进、段前分页
    const readPPr = (pp, entry) => {
      if (!pp) return;
      const jc = getChild(pp, 'jc');
      if (jc) {
        const jv = jc.getAttributeNS(WNS, 'val') || jc.getAttribute('w:val');
        entry.jc = (jv === 'both' || jv === 'distribute') ? 'justify' : jv;
      }
      const sp = getChild(pp, 'spacing');
      if (sp) {
        const line = getAttr(sp, 'line');
        if (line) {
          const rule = getAttr(sp, 'lineRule');
          if (rule === 'auto') entry.lineSpacing = parseInt(line) / 240;
          else { entry.lineRule = 'exact'; entry.linePitchPt = parseInt(line) / 20; }
        }
        const sb = getAttr(sp, 'before');
        if (sb) entry.spaceBefore = parseInt(sb) / 20;
        const sa = getAttr(sp, 'after');
        if (sa) entry.spaceAfter = parseInt(sa) / 20;
      }
      const ind = getChild(pp, 'ind');
      if (ind) {
        const fl = getAttr(ind, 'firstLine');
        if (fl) entry.indFirstPx = parseInt(fl) / 15;
        const il = getAttr(ind, 'left');
        if (il) entry.indLeftPx = parseInt(il) / 15;
        const ir = getAttr(ind, 'right');
        if (ir) entry.indRightPx = parseInt(ir) / 15;
        const hg = getAttr(ind, 'hanging');
        if (hg) entry.indHangPx = parseInt(hg) / 15;
      }
      const pbb = getChild(pp, 'pageBreakBefore');
      if (pbb) {
        const v = getAttr(pbb, 'val');
        entry.breakBefore = v === null || v === '' || v === '1' || v === 'true';
      }
      readParaDecor(pp, entry);
    };
    // w:docDefaults 是全篇样式的基线：本例 line=276(1.15)，kdocs 即按此排版
    const ddEntry: any = {};
    const dd = getChild(sdom.documentElement, 'docDefaults');
    if (dd) {
      const pd = getChild(dd, 'pPrDefault');
      readPPr(pd && getChild(pd, 'pPr'), ddEntry);
    }
    for (const st of sdom.getElementsByTagNameNS(WNS, 'style')) {
      const id = st.getAttributeNS(WNS, 'styleId') || st.getAttribute('w:styleId');
      if (!id) continue;
      const entry: any = {};
      const nameEl = getChild(st, 'name');
      const nm = nameEl && (nameEl.getAttributeNS(WNS, 'val') || nameEl.getAttribute('w:val'));
      if (nm) entry.name = nm;
      const basedOn = getChild(st, 'basedOn');
      if (basedOn) entry.basedOn = getAttr(basedOn, 'val');
      const rpr = getChild(st, 'rPr');
      if (rpr) {
        const sz = getChild(rpr, 'sz');
        if (sz) entry.sz = parseInt(getAttr(sz, 'val')) / 2; // 半磅→磅
        const b = getChild(rpr, 'b');
        if (b) {
          const bv = getAttr(b, 'val');
          entry.bold = bv === null || bv === '' || bv === '1' || bv === 'true';
        }
        const fonts = getChild(rpr, 'rFonts');
        if (fonts) {
          // Word 英文字体写在 hAnsi/ascii，中文字体常写在 eastAsia；优先 eastAsia，
          // 但像 Ubuntu 这类纯西文字体必须从 hAnsi/ascii 取，否则会错误回退到宋体。
          entry.font = fonts.getAttributeNS(WNS, 'eastAsia') || fonts.getAttribute('w:eastAsia') ||
                       fonts.getAttributeNS(WNS, 'hAnsi') || fonts.getAttribute('w:hAnsi') ||
                       fonts.getAttributeNS(WNS, 'ascii') || fonts.getAttribute('w:ascii') || null;
        }
        const it = getChild(rpr, 'i');
        if (it) { const iv = getAttr(it, 'val'); entry.italic = iv === null || iv === '' || iv === '1' || iv === 'true'; }
        const u = getChild(rpr, 'u');
        if (u && (getAttr(u, 'val') || 'single') !== 'none') entry.underline = true;
        const sk = getChild(rpr, 'strike');
        // w:strike/@w:val=0|false|off 是显式关闭：WPS 导出常把它写在带下划线的
        // 空格 run 上，旧实现只看元素存在就置 strike，导致下划线旁多一条删除线。
        if (sk) { const sv = getAttr(sk, 'val'); entry.strike = sv === null || sv === '' || sv === '1' || sv === 'true' || sv === 'on'; }
        const va = getChild(rpr, 'vertAlign');
        if (va) { const vv = getAttr(va, 'val') || va.getAttribute('w:val'); if (vv === 'superscript' || vv === 'subscript') entry.vertAlign = vv === 'superscript' ? 'super' : 'sub'; }
        const col = getChild(rpr, 'color');
        const cv = col && getAttr(col, 'val');
        if (cv && cv !== 'auto') entry.color = '#' + cv.replace('#', '');
      }
      readPPr(getChild(st, 'pPr'), entry);
      const stType = st.getAttributeNS(WNS, 'type') || st.getAttribute('w:type');
      if (stType === 'table') entry._tableEl = st; // 表格样式：条件格式在 parseTable 中展开
      map[id] = entry;
      // 记录默认段落样式（Normal，w:default="1"）——无 pStyle 的段落也要套它的字号/对齐
      if (st.getAttribute('w:default') === '1' && (st.getAttribute('w:type') || st.getAttributeNS(WNS, 'type')) === 'paragraph') {
        (map as any).__defaultId = id;
      }
    }
    // 解析 basedOn 继承链：Title/Heading1 等样式未写 hAnsi 时，应继承 Normal 的 Ubuntu。
    const resolve = (id, seen = new Set()) => {
      const e: any = map[id];
      if (!e || seen.has(id)) return {};
      seen.add(id);
      const out: any = { ...ddEntry };
      if (e.basedOn && map[e.basedOn]) Object.assign(out, resolve(e.basedOn, seen));
      for (const k of Object.keys(e)) {
        // 子样式里 null 只是“没写”，不能覆盖父样式继承来的值（尤其 font）。
        if (e[k] !== null && e[k] !== undefined) out[k] = e[k];
      }
      return out;
    };
    for (const id of Object.keys(map)) {
      if (id.startsWith('__')) continue; // __defaultId 是内部键，不参与样式解析
      map[id] = resolve(id);
    }
    if ((map as any).__defaultId) (map as any).__default = map[(map as any).__defaultId];
  } catch (e) { /* styles.xml 可选 */ }
  return map;
}

// docx 可内嵌字体（word/fonts/*.odttf）。kdocs / 腾讯文档会加载这些字体，
// 我们必须把同一份字形注册到 document.fonts，否则 Ubuntu / Ubuntu Mono
// 会回退成 serif，导致换行、行高和分页都与在线平台不一致。
function odttfKey(fontKey) {
  const hex = String(fontKey || '').replace(/[^0-9a-fA-F]/g, '');
  if (hex.length !== 32) return null;
  const out = new Uint8Array(16);
  for (let i = 0; i < 16; i++) out[i] = parseInt(hex.slice((15 - i) * 2, (15 - i) * 2 + 2), 16);
  return out;
}

async function loadEmbeddedFonts(zip, parser) {
  if (typeof document === 'undefined' || !(document as any).fonts || typeof (globalThis as any).FontFace === 'undefined') return 0;
  const ftFile = zip.file('word/fontTable.xml');
  if (!ftFile) return 0;
  const relsFile = zip.file('word/_rels/fontTable.xml.rels');
  const relMap = {};
  if (relsFile) {
    const rdom = parser.parseFromString(await relsFile.async('string'), 'application/xml');
    for (const rel of rdom.getElementsByTagName('Relationship')) {
      const id = rel.getAttribute('Id');
      const target = (rel.getAttribute('Target') || '').replace(/^\//, '');
      if (id && target) relMap[id] = target.startsWith('word/') ? target : 'word/' + target;
    }
  }
  const fdom = parser.parseFromString(await ftFile.async('string'), 'application/xml');
  const variants = [
    ['embedRegular', '400', 'normal'],
    ['embedBold', '700', 'normal'],
    ['embedItalic', '400', 'italic'],
    ['embedBoldItalic', '700', 'italic'],
  ];
  let loaded = 0;
  for (const f of fdom.getElementsByTagNameNS(WNS, 'font')) {
    const family = f.getAttributeNS(WNS, 'name') || f.getAttribute('w:name');
    if (!family) continue;
    for (const [tag, weight, style] of variants) {
      const el = getChild(f, tag);
      if (!el) continue;
      const rid = el.getAttributeNS(RNS, 'id') || el.getAttribute('r:id');
      const target = relMap[rid];
      const entry = target && zip.file(target);
      if (!entry) continue;
      const key = odttfKey(el.getAttributeNS(WNS, 'fontKey') || el.getAttribute('w:fontKey'));
      if (!key) continue;
      try {
        const buf = new Uint8Array(await entry.async('arraybuffer'));
        // ODTTF = TTF 前 32 字节与 16 字节 fontKey 循环异或
        for (let i = 0; i < Math.min(32, buf.length); i++) buf[i] ^= key[i % 16];
        for (const old of Array.from((document as any).fonts) as any[]) {
          if (old.__kwebEmbedded && old.family === family && old.weight === weight && old.style === style) {
            (document as any).fonts.delete(old);
          }
        }
        const face = new (globalThis as any).FontFace(family, buf.buffer, { weight, style });
        (face as any).__kwebEmbedded = true;
        (document as any).fonts.add(face);
        await face.load();
        loaded++;
      } catch (_) { /* 单个嵌入字体失败不影响导入 */ }
    }
  }
  if (loaded) clearMeasureCache(); // 新字形生效后重新度量（canvas 宽度缓存必须失效）
  return loaded;
}

// 把样式默认值套到段落（仅填充未显式设置的字段，pPr 直接属性优先）
function applyParaStyle(para, st) {
  if (!st) return;
  if (st.name) {
    const hm = st.name.match(/^heading\s*(\d)/i);
    if (hm && para.type === 'p') para.type = 'heading' + parseInt(hm[1]);
    else if (/^title$/i.test(st.name) && para.type === 'p') para.type = 'heading1';
  }
  for (const r of para.runs) {
    if (r.t !== 'text') continue;
    if (st.sz && !r.size) r.size = st.sz;
    if (st.font && !r.font) r.font = st.font;
    if (st.color && !r.color) r.color = st.color;
    if (st.bold && !r.bold) r.bold = true;
    // 段落样式的斜体同样要套到 run：TOC2 样式定义了 w:i（二级目录项斜体），
    // 旧实现只套 bold，导致 kdocs 里斜体的 Inline formatting / Fun with fonts /
    // Paragraph level formatting 三项在我们的目录里变成正体。显式 w:i val=0 优先。
    if (st.italic && !(r as any)._iExplicit) r.italic = true;
  }
  if (st.jc && (!para.align || para.align === 'left')) para.align = st.jc;
  if (st.lineRule === 'exact' && st.linePitchPt && !para.lineRule) { para.lineRule = 'exact'; para.linePitchPt = st.linePitchPt; }
  // 样式表派生的倍数行距标记 lineRule='auto'（行高按紧凑基准计，与 kdocs 一致）
  if (st.lineSpacing !== undefined && para.lineSpacing === 1.0 && !para.lineRule && !para._lsExplicit) {
    para.lineSpacing = st.lineSpacing; para.lineRule = 'auto';
  }
  if (st.spaceBefore !== undefined && !para.spaceBefore) para.spaceBefore = st.spaceBefore;
  if (st.spaceAfter !== undefined && !para.spaceAfter) para.spaceAfter = st.spaceAfter;
  // 样式级缩进：Normal 的 firstLine=432tw 是正文首行缩进，kdocs/腾讯都会应用。
  if (st.indFirstPx !== undefined && para.indFirstPx === undefined && !para.indent) para.indFirstPx = st.indFirstPx;
  if (st.indLeftPx !== undefined && para.indLeftPx === undefined) para.indLeftPx = st.indLeftPx;
  if (st.indRightPx !== undefined && para.indRightPx === undefined) para.indRightPx = st.indRightPx;
  if (st.indHangPx !== undefined && para.indHangPx === undefined) para.indHangPx = st.indHangPx;
  // 样式级 pageBreakBefore（如 Heading1）：kdocs/腾讯都会在段落前分页。
  // 段落自身显式写 false 时优先，避免样式强制覆盖。
  if (st.breakBefore && para.breakBefore !== false) para.breakBefore = true;
  // 样式级底纹/边框（段落 pPr 自身的字段优先）
  if (st.shade && !para.shade) para.shade = st.shade;
  if (st.borders && !para.borders) para.borders = st.borders;
}

export async function importDocx(file, onProgress) {
  const progress = typeof onProgress === 'function' ? onProgress : () => {};
  const zip = await JSZip.loadAsync(file);
  progress('正在解析文档结构…');
  const parser = new DOMParser();
  const docXml = zip.file('word/document.xml');
  if (!docXml) throw new Error('不是有效的 docx（缺少 word/document.xml）');
  const dom = parser.parseFromString(await docXml.async('string'), 'application/xml');

  // 媒体文件 → dataURL
  progress('正在处理图片资源…');
  const media = {};
  for (const name of Object.keys(zip.files)) {
    if (name.startsWith('word/media/')) {
      const mime = name.endsWith('.png') ? 'image/png' : name.endsWith('.gif') ? 'image/gif' :
                   name.endsWith('.jpg') || name.endsWith('.jpeg') ? 'image/jpeg' : 'image/png';
      const b64 = await zip.files[name].async('base64');
      media[name.replace('word/', '')] = `data:${mime};base64,${b64}`;
    }
  }
  // 关系文件: rId → media 路径 / 页眉页脚 part 路径
  const rels = {};
  const hfParts = {};   // rId → 'word/header1.xml'
  const relsFile = zip.file('word/_rels/document.xml.rels');
  if (relsFile) {
    const rdom = parser.parseFromString(await relsFile.async('string'), 'application/xml');
    for (const rel of rdom.getElementsByTagName('Relationship')) {
      const type = rel.getAttribute('Type') || '';
      const target = (rel.getAttribute('Target') || '').replace(/^\//, '');
      if (type.includes('/image')) {
        rels[rel.getAttribute('Id')] = target.replace(/^\//, '').replace('media/', 'media/');
      } else if (type.includes('/header') || type.includes('/footer')) {
        hfParts[rel.getAttribute('Id')] = 'word/' + target;
      } else if (type.includes('/hyperlink')) {
        // w:hyperlink r:id → 目标 URL；sample.docx「calibre download page」靠它保留蓝色下划线
        rels[rel.getAttribute('Id')] = target;
      }
    }
  }

  const doc = M.newDoc();
  doc.title = file.name.replace(/\.docx$/i, '');
  doc.body = [];
  referenceCounters = { foot: 0, end: 0 };
  referenceMarks = {};

  // 样式表：styleId → 标题层级/字号/行距默认值
  progress('正在解析样式…');
  styleMap = await parseStyles(zip, parser);
  await loadEmbeddedFonts(zip, parser);
  numIdToBullet = await parseNumbering(zip, parser);

  // （页眉页脚在正文解析后按节解析，见 resolveHF / parseHFPart）

  // 解析一个 sectPr → 页面属性（尺寸/边距/起始页码/页眉页脚引用）
  const parseSect = (sectPr) => {
    const d2p = (v) => Math.round(parseInt(v || '0') / 15);
    const page = M.defaultPage();
    const margins = M.defaultMargins();
    const pgSz = getChild(sectPr, 'pgSz');
    if (pgSz) {
      const w = parseInt(pgSz.getAttributeNS(WNS, 'w') || pgSz.getAttribute('w:w') || '0');
      const h = parseInt(pgSz.getAttributeNS(WNS, 'h') || pgSz.getAttribute('w:h') || '0');
      if (w > 0 && h > 0) {
        page.w = Math.round(w / 15);
        page.h = Math.round(h / 15);
        page.orient = page.w > page.h ? 'landscape' : 'portrait';
        page.name = nearestPreset(page.w, page.h);
      }
    }
    const pgMar = getChild(sectPr, 'pgMar');
    if (pgMar) {
      const g = (k) => parseInt(pgMar.getAttributeNS(WNS, k) || pgMar.getAttribute('w:' + k) || '0');
      if (g('top') > 0) margins.top = d2p(g('top'));
      if (g('bottom') > 0) margins.bottom = d2p(g('bottom'));
      if (g('left') > 0) margins.left = d2p(g('left'));
      if (g('right') > 0) margins.right = d2p(g('right'));
      if (g('header') > 0) margins.header = d2p(g('header'));
      if (g('footer') > 0) margins.footer = d2p(g('footer'));
    }
    if (margins.top < 40) margins.top = 96;
    if (margins.bottom < 40) margins.bottom = 96;
    const pgNum = getChild(sectPr, 'pgNumType');
    const startPage = pgNum ? parseInt(pgNum.getAttributeNS(WNS, 'start') || pgNum.getAttribute('w:start') || '0') : 0;
    const refs = { header: {}, footer: {} };
    for (const tagName of ['headerReference', 'footerReference']) {
      for (const ref of getChildren(sectPr, tagName)) {
        const type = ref.getAttributeNS(WNS, 'type') || ref.getAttribute('w:type') || 'default';
        const rid = ref.getAttributeNS(RNS, 'id') || ref.getAttribute('r:id');
        if (rid) refs[tagName === 'headerReference' ? 'header' : 'footer'][type] = rid;
      }
    }
    const titlePg = !!getChild(sectPr, 'titlePg');
    return { page, margins, startPage: startPage > 0 ? startPage : null, refs, titlePg };
  };

  // 正文：逐块解析；段落内 sectPr = 该节结束（Word 语义）；sdt 内容控件（目录 TOC）递归展开
  const bodyEl = dom.getElementsByTagNameNS(WNS, 'body')[0];
  const secEntries = [];   // [{holder, props}] 按文档序（holder: sectbreak 块或 doc.sectPr）
  const addBlock = (child) => {
    const tag = child.localName;
    if (tag === 'p') {
      const para = parseParagraph(child, media, rels, doc);
      const pPr = getChild(child, 'pPr');
      const sp = pPr && getChild(pPr, 'sectPr');
      // kdocs/Word 在表格后的首个正文段与表格底边之间留一段空白（cloud-form
      // 的「备注：」），即使该段本身没有 w:spacing/@w:before。标记后由布局层
      // 补一个默认间距；仅对直接跟在 table 之后、且未显式设置 before 的段生效。
      if (para && doc.body.length && doc.body[doc.body.length - 1].type === 'table' && !para.spaceBefore) {
        (para as any)._afterTable = true;
      }
      if (para) doc.body.push(para);
      if (sp) {
        if (para) para._sectCarrier = true;  // 该段是分节符载体（排版时折叠）
        const props = parseSect(sp);
        const sb = M.newSectionBreak(props.page, props.margins, props.startPage);
        doc.body.push(sb);
        secEntries.push({ holder: sb, props });
      }
    } else if (tag === 'tbl') {
      const tb = parseTable(child, media, rels, doc);
      if (tb) doc.body.push(tb);
    } else if (tag === 'sectPr') {
      const props = parseSect(child);
      doc.sectPr = { page: props.page, margins: props.margins, startPage: props.startPage };
      secEntries.push({ holder: doc.sectPr, props });
    } else if (tag === 'sdt') {
      // 结构化文档标签（自动目录等）：内容递归当普通块处理
      const content = [...child.children].find(c => c.localName === 'sdtContent');
      if (content) for (const sc of content.children) addBlock(sc);
    }
  };
  for (const child of bodyEl.children) addBlock(child);
  if (!doc.body.length) doc.body.push(M.newPara());

  // 文档级页面 = 第一节（兼容旧字段）
  const baseSect = secEntries.length ? secEntries[0].props : null;
  if (baseSect) {
    doc.page = { ...baseSect.page };
    doc.margins = { ...baseSect.margins };
  }

  // 表格超宽处理：kdocs 保留 tblGrid 的绝对列宽，允许表格右缘超出版心
  // （cloud-form.docx：tblGrid 9579tw≈640px，版心仅 582px，右缘超出约 56px）。
  // 旧实现把所有超宽表等比压到版心，细碎的 30 列表格每个单元格都变窄，
  // 让「年 月 日」这类用前导空格定位的内容被挤断行。这里只对「无绝对网格
  // 宽度依据」的表格（列数少、仅靠自动布局）做版心收敛；有 tblGrid 的按原宽。
  //
  // 版心必须按「表格所属分节」取，不能用 doc.page：HOT/AT 表首页目录是 A4 纵向
  // （版心 604px），后续表格全部在 A4 横向分节（版心 933px）。旧实现统一按首节
  // 纵向版心收敛，把 932px 的表格压成 604px，在横向页面上只占左侧一窄条，
  // 与 kdocs「表格左右都贴页边距」的渲染不符。
  for (const sec of M.splitSections(doc)) {
    const geom = M.sectionGeom(doc, sec);
    const contentW = Math.max(120, (geom.page.w || 794) - (geom.margins.left || 0) - (geom.margins.right || 0));
    for (const b of sec.blocks) {
      if (!b || b.type !== 'table') continue;
      // w:tblpPr 声明了左右绕排间距，但 kdocs 只在表格旁仍有可读宽度时才真正绕排。
      // HOT/AT 表 9.3-2/9.3-3 的列宽已占满版心且 left/rightFromText=12px，
      // 旁侧剩余宽度为 0：kdocs 把表格当普通整行表，备注段落排在表下；旧实现无论
      // 剩余空间都按 square 浮动表处理，备注被挤到表格右侧并溢出页面。
      if ((b as any).float && b.colWidths?.length) {
        const tableW = b.colWidths.reduce((s, w) => s + w, 0);
        const f = (b as any).float;
        if (tableW + (f.leftFromText || 0) + (f.rightFromText || 0) >= contentW - 60) delete (b as any).float;
      }
      if (!b.colWidths || !b.colWidths.length) continue;
      const total = b.colWidths.reduce((s, w) => s + w, 0);
      const avail = Math.max(60, contentW - (b.indLeftPx || 0));
      if (!total || total <= avail) continue;
      // WPS 导出的细碎多列表（如 cloud-form 的 30 列公文表，tblGrid 9579tw≈640px
      // 明确大于版心 582px），kdocs 按绝对列宽渲染、允许右缘超出版心；压到版心会让
      // 「年 月 日」这类前导空格定位内容挤断行。仅对此类表保留原宽，0 宽列补 1px。
      // 普通表（sample.docx 的 14 列宽表等）仍收敛到版心，保持既有渲染。
      if (b._hasTblGrid && b.colWidths.length >= 20) {
        b.colWidths = b.colWidths.map(w => Math.max(1, w));
        continue;
      }
      const k = avail / total;
      let acc = 0;
      b.colWidths = b.colWidths.map((w, i) => {
        if (i === b.colWidths.length - 1) return Math.max(1, Math.round(avail - acc));
        const nw = Math.max(1, Math.round(w * k));
        acc += nw;
        return nw;
      });
    }
  }

  // ---- 页眉页脚：结构化解析 + 按节解析（无引用的节继承前一节） ----
  try {
    // settings.xml 的 evenAndOddHeaders（奇偶页不同是否生效）
    let evenOdd = false;
    const setFile = zip.file('word/settings.xml');
    if (setFile) {
      const sdom = parser.parseFromString(await setFile.async('string'), 'application/xml');
      evenOdd = sdom.getElementsByTagNameNS(WNS, 'evenAndOddHeaders').length > 0;
    }
    let prev = { header: null, footer: null };
    for (const { holder, props } of secEntries) {
      const cfg = await resolveHF(zip, parser, hfParts, media, rels, props.refs || { header: {}, footer: {} }, props.titlePg, evenOdd, prev);
      holder.hf = cfg;
      prev = cfg;
    }
    // doc 级 header/footer = 第一节的解析结果（编辑器 UI / 回落默认）
    const firstHF = secEntries.length ? secEntries[0].holder.hf : (secEntries.length === 0 ? prev : null);
    const firstCfg = secEntries.length ? firstHF : prev;
    if (firstCfg && (firstCfg.header || firstCfg.footer)) {
      if (firstCfg.header) doc.header = firstCfg.header;
      if (firstCfg.footer) doc.footer = firstCfg.footer;
    }
    delete (doc.header as any).imported; delete (doc.footer as any).imported;
  } catch (e) { /* 页眉页脚导入失败不致命 */ }

  // 脚注
  try {
    const fnFile = zip.file('word/footnotes.xml');
    if (fnFile) {
      const fdom = parser.parseFromString(await fnFile.async('string'), 'application/xml');
      for (const fn of fdom.getElementsByTagNameNS(WNS, 'footnote')) {
        const id = fn.getAttributeNS(WNS, 'id') || fn.getAttribute('w:id');
        if (id === '-1' || id === '0' || id === 'separator' || id === 'continuationSeparator') continue;
        const runs = parseRuns(fn, media, rels, doc, 'fn' + id);
        if (runs.some(r => r.t === 'text' && r.text.trim())) {
          // FootnoteText 段落样式在 styles.xml 里是 w:sz=20（10pt），字体继承自
          // docDefaults 的 minorHAnsi（本例 Ubuntu）。旧实现只 parseRuns、不套段落样式，
          // 脚注沿用正文 12pt + 默认宋体，渲染字号偏大 20% 且字体变衬线。
          // 这里给没显式字号/字体的 run 补齐，布局与渲染口径即与 kdocs 一致。
          const defaultFont = (styleMap as any).__default?.font || null;
          for (const r of runs) {
            if (r.size == null) r.size = 10;
            if (r.font == null && defaultFont) r.font = defaultFont;
          }
          doc.footnotes['fn' + id] = { runs };
        }
      }
    }
    // 尾注内容同样入库（键名 en+id），导出时写回 endnotes.xml。
    // 但正文里的 endnoteReference 不进页脚（collectFootnotes 按 kind 过滤），
    // 保持 kdocs「尾注留在文末、不混进页脚脚注」的行为。
    const enFile = zip.file('word/endnotes.xml');
    if (enFile) {
      const edom = parser.parseFromString(await enFile.async('string'), 'application/xml');
      for (const en of edom.getElementsByTagNameNS(WNS, 'endnote')) {
        const id = en.getAttributeNS(WNS, 'id') || en.getAttribute('w:id');
        if (id === '-1' || id === '0' || id === 'separator' || id === 'continuationSeparator') continue;
        const runs = parseRuns(en, media, rels, doc, 'en' + id);
        if (runs.some(r => r.t === 'text' && r.text.trim())) {
          const defaultFont = (styleMap as any).__default?.font || null;
          for (const r of runs) {
            if (r.size == null) r.size = 10;
            if (r.font == null && defaultFont) r.font = defaultFont;
          }
          doc.footnotes['en' + id] = { runs };
        }
      }
    }
  } catch (e) { /* 脚注/尾注可选 */ }

  // 正文已在上方逐块解析（含分节符）
  if (!doc.body.length) doc.body.push(M.newPara());
  // 文档级来源标记：docx 导入的段落保持「墨迹贴行盒顶」基线（与 kdocs 导入渲染一致）；
  // 默认空白文档（未经导入）的文字按 kdocs 实测做「墨迹中心对齐光标中心」的垂直居中。
  progress('正在排版…');
  return doc;
}

// 按短边/长边就近匹配纸张预设名
function nearestPreset(w, h) {
  const short = Math.min(w, h), long = Math.max(w, h);
  let best = 'A4', bestD = 1e9;
  for (const k of Object.keys(M.PAGE_PRESETS)) {
    const p = M.PAGE_PRESETS[k];
    const ps = Math.min(p.w, p.h), pl = Math.max(p.w, p.h);
    const d = Math.abs(ps - short) + Math.abs(pl - long);
    if (d < bestD) { bestD = d; best = k; }
  }
  return bestD <= 60 ? best : '自定义';
}

// ============================================================
// 页眉页脚结构化解析
// ============================================================
// 解析一个 header/footer part：
// 返回 { paras: [runs[]], align, border, hasPage }
//   runs 支持：文本(带样式) / {t:'ptab',align} 定位制表 / {t:'pagefield'|'totalfield'} 页码字段 /
//   {t:'img',src,width,height,hfFloat:{x,y}}（hfFloat = 锚定浮动图，x 相对版心左缘、y 相对段顶，px）
async function parseHFPart(zip, parser, hfParts, media, docRels, rid) {
  const path = hfParts[rid];
  if (!path || !zip.file(path)) return null;
  const xml = await zip.file(path).async('string');
  const dom = parser.parseFromString(xml, 'application/xml');
  const root = dom.documentElement;
  // part 自己的关系文件（页眉里的图片 rId → media）
  const partRels = {};
  const relFile = zip.file('word/_rels/' + path.split('/').pop() + '.rels');
  if (relFile) {
    const rdom = parser.parseFromString(await relFile.async('string'), 'application/xml');
    for (const rel of rdom.getElementsByTagName('Relationship')) {
      const type = rel.getAttribute('Type') || '';
      if (type.includes('/image')) {
        partRels[rel.getAttribute('Id')] = (rel.getAttribute('Target') || '').replace(/^\//, '').replace(/^word\//, '').replace(/^\.\.\//, '');
      }
    }
  }

  let align = null, border = null, hasPage = false;
  let borderStyle = null, borderColor = null, borderWidth = null;
  let lineSpacing = null, linePitchPt = null;

  // 单个 w:drawing → img run（锚定浮动 or 内联）
  const drawingRun = (rc) => {
    const blips = rc.getElementsByTagNameNS(ANSI, 'blip');
    if (!blips.length) return null;
    const rid2 = blips[0].getAttributeNS(RNS, 'embed') || blips[0].getAttribute('r:embed');
    const src = media[partRels[rid2] || ''] || media[docRels[rid2] || ''] || null;
    if (!src) return null;
    // 尺寸：优先 wp:extent（wordprocessingDrawing 命名空间），回退 a:ext（带 cx 属性者）
    const WPD = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
    let w = 80, h = 30;
    const wpExt = rc.getElementsByTagNameNS(WPD, 'extent')[0];
    if (wpExt) {
      w = Math.round(parseInt(wpExt.getAttribute('cx') || 0) / EMU_PX);
      h = Math.round(parseInt(wpExt.getAttribute('cy') || 0) / EMU_PX);
    } else {
      for (const e of rc.getElementsByTagNameNS(ANSI, 'ext')) {
        const cx = parseInt(e.getAttribute('cx') || '0');
        if (cx > 0) { w = Math.round(cx / EMU_PX); h = Math.round(parseInt(e.getAttribute('cy') || 0) / EMU_PX); break; }
      }
    }
    const run: any = { t: 'img', src, width: w, height: h };
    const anchor = [...rc.children].find(c => c.localName === 'anchor');
    if (anchor) {
      const pH = [...anchor.children].find(c => c.localName === 'positionH');
      const pV = [...anchor.children].find(c => c.localName === 'positionV');
      const off = (pEl) => {
        if (!pEl) return null;
        const rel = pEl.getAttribute('relativeFrom');
        const o = [...pEl.children].find(c => c.localName === 'posOffset');
        return { rel, px: o ? Math.round(parseInt(o.textContent || '0') / EMU_PX) : 0 };
      };
      const hOff = off(pH), vOff = off(pV);
      if (hOff && (hOff.rel === 'column' || hOff.rel === 'character')) run.hfFloat = { x: hOff.px, y: vOff ? vOff.px : 0 };
      else if (hOff && hOff.rel === 'page') run.hfFloat = { x: hOff.px, y: vOff ? vOff.px : 0, pageAbs: true };
      // margin 定位：从版心左缘（含左边距）起算
      else if (hOff && hOff.rel === 'margin') run.hfFloat = { x: hOff.px, y: vOff ? vOff.px : 0, marginAbs: true };
    }
    return run;
  };

  // 一个 run 元素（w:r）→ 0..n 个 run
  const emitRun = (rEl, out) => {
    const style = parseRunStyle(getChild(rEl, 'rPr'));
    for (const rc of rEl.children) {
      const ln = rc.localName;
      if (ln === 't') {
        const text = rc.textContent;
        if (text) out.push(M.newRun(text, style));
      } else if (ln === 'tab') {
        out.push(M.newRun('    ', style));
      } else if (ln === 'br') {
        out.push(M.newRun('\n', style));
      } else if (ln === 'ptab') {
        const rel = getAttr(rc, 'relativeTo') || 'margin';
        const al = getAttr(rc, 'alignment') || 'left';
        if (rel === 'margin') out.push({ t: 'ptab', align: al });
      } else if (ln === 'drawing' || ln === 'pict') {
        const img = drawingRun(rc);
        if (img) out.push(img);
      } else if (ln === 'fldChar') {
        const ft = getAttr(rc, 'fldCharType') || rc.getAttribute('w:fldCharType');
        out.push({ t: '_fld', ft, style });
      } else if (ln === 'instrText') {
        out.push({ t: '_instr', text: rc.textContent || '' });
      }
    }
  };

  // 顶层段落（w:tbl 里的段落拍平追加，少见但兼容）
  const paraEls = [];
  const walkTop = (el) => {
    for (const child of el.children) {
      if (child.localName === 'p') paraEls.push(child);
      else if (child.localName === 'tbl') {
        for (const p of child.getElementsByTagNameNS(WNS, 'p')) paraEls.push(p);
      }
    }
  };
  walkTop(root);

  const fieldState = { inField: false, instr: '', page: false, total: false };
  const toRuns = (pEl) => {
    const raw = [];
    const walk = (el) => {
      for (const child of el.children) {
        if (child.localName === 'r') emitRun(child, raw);
        else if (child.localName === 'hyperlink' || child.localName === 'ins' || child.localName === 'smartTag') walk(child);
      }
    };
    walk(pEl);
    // 字段整理：fldChar/instrText → pagefield / totalfield；字段内缓存文本丢弃
    const out = [];
    fieldState.inField = false; fieldState.instr = ''; fieldState.page = false; fieldState.total = false;
    let pending = null;
    for (const r of raw) {
      if (r.t === '_fld') {
        if (r.ft === 'begin') { fieldState.inField = true; fieldState.instr = ''; fieldState.page = false; fieldState.total = false; pending = { style: r.style }; }
        else if (r.ft === 'separate') {
          // 缓存值开始（可忽略，end 时统一按 instr 判定）
        } else if (r.ft === 'end') {
          const up = fieldState.instr.toUpperCase();
          if (up.includes('PAGE') && !up.includes('NUMPAGES')) { out.push({ t: 'pagefield', style: pending.style || M.defStyle() }); hasPage = true; }
          else if (up.includes('NUMPAGES')) { out.push({ t: 'totalfield', style: pending.style || M.defStyle() }); hasPage = true; }
          fieldState.inField = false;
        }
      } else if (r.t === '_instr') {
        fieldState.instr += r.text;
      } else if (r.t === 'text' && fieldState.inField) {
        continue; // 字段缓存值，运行时重新计算
      } else {
        out.push(r);
      }
    }
    return out;
  };

  const outParas = [];
  const paraInds = [];
  for (const pEl of paraEls) {
    const pPr = getChild(pEl, 'pPr');
    // 框线：页眉取 bottom，页脚取 top
    const pBdr = pPr && getChild(pPr, 'pBdr');
    if (pBdr) {
      const side = getChild(pBdr, 'bottom') || getChild(pBdr, 'top');
      if (side) {
        border = getChild(pBdr, 'bottom') ? 'bottom' : 'top';
        const gv = (n) => getAttr(side, n) || side.getAttribute('w:' + n);
        borderStyle = gv('val') || 'single';
        const cv = gv('color');
        // Word「auto」= 黑色（kdocs 同样渲染为黑色细线），不能回落到默认灰
        borderColor = cv && cv !== 'auto' ? '#' + cv : '#000000';
        const sv = parseInt(gv('sz'), 10);
        if (!isNaN(sv) && sv > 0) borderWidth = Math.round((sv / 8 * (96 / 72)) * 10) / 10;
      }
    }
    // 行距（w:spacing/@line）：auto=倍数(line/240)，exact=固定值(line/20 磅)。
    // 这里统一按「用户倍数行距」口径（不写 lineRule='auto'），与导出公式 fontPx*1.45 对齐，保证往返一致。
    const spEl = pPr && getChild(pPr, 'spacing');
    if (spEl) {
      const ln = getAttr(spEl, 'line') || spEl.getAttribute('w:line');
      const rule = getAttr(spEl, 'lineRule') || spEl.getAttribute('w:lineRule');
      const v = ln ? parseInt(ln, 10) : 0;
      if (v > 0) {
        if (rule === 'exact') linePitchPt = v / 20;
        else lineSpacing = Math.max(0.5, Math.min(3, v / 240));
      }
    }
    const jc = pPr && getChild(pPr, 'jc');
    if (jc) {
      const jv = getAttr(jc, 'val') || jc.getAttribute('w:val');
      if (jv) align = jv === 'both' ? 'justify' : jv;
    }
    // 段落缩进（页脚页码常用 ind left 推到右侧）
    let ind = null;
    const indEl = pPr && getChild(pPr, 'ind');
    if (indEl) {
      const g = (n) => { const v = getAttr(indEl, n) || indEl.getAttribute('w:' + n); const num = v ? parseInt(v) : 0; return isNaN(num) ? 0 : num; };
      const left = g('left') / 15, right = g('right') / 15, hang = g('hanging') / 15, first = g('firstLine') / 15;
      if (left || right || hang || first) ind = { left, right, hang, first };
    }
    paraInds.push(ind);
    outParas.push(toRuns(pEl));
  }
  return { paras: outParas, paraInds, align, border, borderStyle, borderColor, borderWidth, lineSpacing, linePitchPt, hasPage };
}

// part 解析结果 → HF 配置对象（与 defaultHF 同构）
function buildHfCfg(part, kind) {
  const isFooter = kind === 'footer';
  // 未显式给字号的文字 run 继承文档默认字号（Word Normal/docDefaults，如五号 10.5pt）。
  // 否则排版层回落到新建页眉的小五 9pt，与 kdocs/Word 显示差异明显
  const defPt = ((styleMap as any).__default && (styleMap as any).__default.sz) || null;
  const stampDef = (rs) => rs.map(r => (r.t === 'text' && r.size == null && defPt) ? { ...r, size: defPt } : r);
  const runs = [];
  part.paras.forEach((rs, i) => {
    if (i > 0) runs.push(M.newRun('\n'));
    runs.push(...stampDef(rs));
  });
  const cfg = {
    show: true,
    runs: runs.length ? runs : [M.newRun('')],
    paraInds: part.paraInds || null,   // 每段缩进（与 runs 按 \n 分段对齐）
    align: (part.align === 'center' || part.align === 'right' || part.align === 'justify') ? part.align : 'left',
    border: part.border ? true : false,   // 页眉=下框线，页脚=上框线
    borderStyle: part.borderStyle || 'single',
    borderColor: part.borderColor || '#999999',
    borderWidth: part.borderWidth || 0.7,
    lineSpacing: part.lineSpacing || 1.0,
    lineRule: part.linePitchPt ? 'exact' : null,
    linePitchPt: part.linePitchPt || null,
    differentFirst: false,
    firstRuns: [M.newRun('')],
    differentOddEven: false,
    evenRuns: [M.newRun('')],
    pageNum: false,            // 页码在 runs 里内联（pagefield）
    pageNumFormat: 'x',
  };
  return cfg;
}

// 解析某节的页眉页脚引用（无引用的 kind 继承 prev）
async function resolveHF(zip, parser, hfParts, media, docRels, refs, titlePg, evenOdd, prev) {
  const cfg = {
    header: refs.header && refs.header.default ? null : (prev && prev.header),
    footer: refs.footer && refs.footer.default ? null : (prev && prev.footer),
  };
  if (refs.header && refs.header.default) {
    const part = await parseHFPart(zip, parser, hfParts, media, docRels, refs.header.default);
    if (part) cfg.header = buildHfCfg(part, 'header');
  }
  if (refs.footer && refs.footer.default) {
    const part = await parseHFPart(zip, parser, hfParts, media, docRels, refs.footer.default);
    if (part) cfg.footer = buildHfCfg(part, 'footer');
  }
  // 首页不同（titlePg 时 first 引用才生效；首页引用缺失 = 首页空白）
  if (titlePg) {
    if (cfg.header) {
      cfg.header.differentFirst = true;
      if (refs.header && refs.header.first) {
        const p = await parseHFPart(zip, parser, hfParts, media, docRels, refs.header.first);
        if (p) cfg.header.firstRuns = buildHfCfg(p, 'header').runs;
      }
    }
    if (cfg.footer) {
      cfg.footer.differentFirst = true;
      if (refs.footer && refs.footer.first) {
        const p = await parseHFPart(zip, parser, hfParts, media, docRels, refs.footer.first);
        if (p) cfg.footer.firstRuns = buildHfCfg(p, 'footer').runs;
      }
    }
  }
  // 奇偶页不同
  if (evenOdd) {
    if (cfg.header) {
      cfg.header.differentOddEven = true;
      if (refs.header && refs.header.even) {
        const p = await parseHFPart(zip, parser, hfParts, media, docRels, refs.header.even);
        if (p) cfg.header.evenRuns = buildHfCfg(p, 'header').runs;
      }
    }
    if (cfg.footer) {
      cfg.footer.differentOddEven = true;
      if (refs.footer && refs.footer.even) {
        const p = await parseHFPart(zip, parser, hfParts, media, docRels, refs.footer.even);
        if (p) cfg.footer.evenRuns = buildHfCfg(p, 'footer').runs;
      }
    }
  }
  return cfg;
}

function getChildren(el, name) {
  return [...el.children].filter(c => c.localName === name);
}
function getChild(el, name) {
  return getChildren(el, name)[0] || null;
}
function getAttr(el, name) {
  if (!el) return null;
  const v = el.getAttributeNS(WNS, name);
  if (v !== null && v !== undefined) return v;
  return el.getAttribute('w:' + name);
}

function collectText(el) {
  let s = '';
  const walk = (n) => {
    if (n.localName === 't') s += n.textContent;
    [...n.children].forEach(walk);
  };
  walk(el);
  return s;
}

// word/numbering.xml → numId → 项目符号枚举（同时兼容自有导出与常见 Word 符号）
async function parseNumbering(zip, parser) {
  const out = {};
  numIdToNumber = {};
  numIdToInd = {};
  const file = zip.file('word/numbering.xml');
  if (!file) return out;
  const dom = parser.parseFromString(await file.async('string'), 'application/xml');
  const glyphMap = { '●': 'disc', '•': 'disc', '○': 'circle', '◦': 'circle', '■': 'square', '▪': 'square',
    '◆': 'diamond', '◇': 'diamondOutline', '❖': 'diamondDot', '▸': 'arrow', '➢': 'arrow', '✓': 'check', '✔': 'check', '▣': 'squareBold',
    // Word 2007 示例文档（sample.docx）用 Wingdings 私有码位表示实心圆/方块，
    // 字体信息在 rPr/rFonts 的 ascii="Wingdings" 上；按码位兜底映射，否则项目符号整章丢失。
    '\uf0b7': 'disc', '\uf0a7': 'square', '\uf0d8': 'check', '\uf0fc': 'square' };
  const bulletAbstract = {}, numberAbstract = {};
  const abstractInd = {};
  for (const an of dom.getElementsByTagNameNS('*', 'abstractNum')) {
    const id = getAttr(an, 'abstractNumId');
    const levels = [...an.children]
      .filter(c => c.localName === 'lvl')
      .sort((a, b) => (parseInt(getAttr(a, 'ilvl') || '0') - parseInt(getAttr(b, 'ilvl') || '0')))
      .map(l => {
        const fmt = getChild(l, 'numFmt'), txt = getChild(l, 'lvlText'), suff = getChild(l, 'suff');
        // w:ind 位于 lvl 的 w:pPr 子元素内（不是 lvl 直接子元素）
        const lvlPPr = getChild(l, 'pPr');
        const indEl = lvlPPr && getChild(lvlPPr, 'ind');
        const lv = parseInt(getAttr(l, 'ilvl') || '0', 10) || 0;
        const lvlFmt = fmt && getAttr(fmt, 'val');
        // 列表级缩进：dxa→px（/15），与段落 ind 同口径。hanging 是首行相对 left 的左突出量。
        if (indEl) {
          const il = getAttr(indEl, 'left') || indEl.getAttribute('w:left');
          const ih = getAttr(indEl, 'hanging') || indEl.getAttribute('w:hanging');
          const indByNum = abstractInd[id] || (abstractInd[id] = {});
          indByNum[lv] = {
            left: il != null ? Math.max(0, parseInt(il) / 15) : undefined,
            hanging: ih != null ? Math.max(0, parseInt(ih) / 15) : undefined,
          };
        }
        return {
          fmt: lvlFmt,
          // 只去 ASCII 空白：lvlText 末尾的全角空格（decimalMulti 的后缀）是格式的一部分，
          // 用 String.trim() 会把它吃掉，导致导入后样式被误判为 decimalMultiAlt。
          text: txt && (getAttr(txt, 'val') || '').replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, ''),
          suff: suff && getAttr(suff, 'val'),
          level: lv,
          // 带 lvlPicBulletId 的级别是图片项目符号；kdocs 对 sample.docx 的 12x12 蓝色小图
          // 实际按 lvlText（Symbol 私有码位）渲染为实心圆，这里继承 lvlText 的符号映射。
          pic: !!getChild(l, 'lvlPicBulletId'),
        };
      });
    // 多级列表各级别的符号可能来自不同字体（Wingdings 方块 / Symbol 圆点 / Courier o），
    // 必须按 ilvl 逐级记录；旧逻辑只取 levels[0] 导致整列表都渲染成第一种符号。
    const byLevel = {};
    for (const lv of levels) {
      if (lv.fmt !== 'bullet') continue;
      const g = lv.text && (glyphMap[lv.text] || (lv.text === 'o' ? 'circle' : glyphMap[lv.text]));
      if (g) byLevel[lv.level] = g;
    }
    const keys = Object.keys(byLevel);
    if (id && keys.length) bulletAbstract[id] = keys.length === 1 && keys[0] === '0'
      ? byLevel[0] : byLevel;
    const style = inferNumberingStyle(levels);
    if (id && style) numberAbstract[id] = style;
  }
  for (const num of dom.getElementsByTagNameNS('*', 'num')) {
    const id = getAttr(num, 'numId');
    const ref = getChild(num, 'abstractNumId');
    const refId = ref && getAttr(ref, 'val');
    if (id && refId && bulletAbstract[refId]) out[id] = bulletAbstract[refId];
    if (id && refId && numberAbstract[refId]) numIdToNumber[id] = numberAbstract[refId];
    if (id && refId && abstractInd[refId]) numIdToInd[id] = abstractInd[refId];
  }
  return out;
}

function parseParagraph(pEl?: any, media?: any, rels?: any, doc?: any, inCell?: any) {
  const runs = parseRuns(pEl, media, rels, doc);
  const para = M.newPara();
  // 文档内链接 / 书签：目录项 w:hyperlink w:anchor → tocAnchor（点击跳转），
  // 目标标题段 w:bookmarkStart w:name → bookmarks（按锚点反查）。原来这两类节点被丢弃，
  // 导致 docx 里的可点击目录在编辑器中变成纯文字。
  const bms = [...pEl.children].filter(c => c.localName === 'bookmarkStart')
    .map(c => getAttr(c, 'name')).filter(Boolean);
  if (bms.length) para.bookmarks = bms;
  // 区分「整个段落都是目录锚点」与「正文里的内联锚点链接」：
  // 只有前者才清掉 Hyperlink 字符样式的蓝色/下划线并标记 tocAnchor。
  // sample.docx 的 Links 段同时含外部超链接和内联锚点链接，旧实现只看
  // anchors.length===1 就把整段当目录，两个链接都被清成黑色纯文本。
  const hyperlinks = [...pEl.children].filter(c => c.localName === 'hyperlink');
  const anchorHls = hyperlinks.filter(c => getAttr(c, 'anchor'));
  const anchor = anchorHls.length === 1 ? getAttr(anchorHls[0], 'anchor') : null;
  const wholeText = collectText(pEl).trim();
  const isTocEntry = !!(anchor && hyperlinks.length === 1 &&
    collectText(anchorHls[0]).trim() === wholeText && wholeText.length);
  if (isTocEntry) {
    para.tocAnchor = anchor;
    // kdocs 对整段是 w:anchor 的目录项不套 Hyperlink 蓝色/下划线，按正文黑色渲染；
    // 正文内联锚点和外部 r:id 超链接都保留 rStyle=Hyperlink 的蓝色下划线。
    for (const r of runs) {
      if (r._fromHyperlink && r._hyperlinkAnchor === anchor) {
        if (!r._colorExplicit) r.color = null;
        if (!r._underlineExplicit) r.underline = false;
      }
    }
  }
  for (const r of runs) {
    delete r._fromHyperlink;
    delete r._colorExplicit;
    delete r._underlineExplicit;
    delete r._hyperlinkAnchor;
  }
  if (runs.length) para.runs = runs;
  else {
    // 空段落：占位 run 需继承段落标记的 rPr（w:pPr/w:rPr），否则行高按默认字号计算
    const pPrEl = getChild(pEl, 'pPr');
    const markRPr = pPrEl && getChild(pPrEl, 'rPr');
    para.runs = [M.newRun('', markRPr ? parseRunStyle(markRPr) : undefined)];
  }

  const pPr = getChild(pEl, 'pPr');
  if (pPr) {
    readParaDecor(pPr, para);
    const style = getChild(pPr, 'pStyle');
    const sv = style && getAttr(style, 'val');
    if (sv && /^heading(\d)/i.test(sv)) para.type = 'heading' + parseInt(sv.match(/^heading(\d)/i)[1]);
    else if (sv && /^Title$/i.test(sv)) para.type = 'heading1';
    const numPr = getChild(pPr, 'numPr');
    const numIdEl = numPr && getChild(numPr, 'numId');
    const nv = numIdEl && getAttr(numIdEl, 'val');
    const lvEl = numPr && getChild(numPr, 'ilvl');
    const rawLv = parseInt((lvEl && getAttr(lvEl, 'val')) || '0', 10);
    const level = Math.max(0, Math.min(4, isNaN(rawLv) ? 0 : rawLv));
    // 列表级缩进（numbering.xml w:ind）：存到临时字段，在样式继承之后应用——
    // ListParagraph 样式自带 w:left=720，会抢占编号缩进，kdocs 是按 numbering
    // 的级别缩进生效。段落自身显式 w:ind（下方 ind 解析）仍优先于 numbering。
    if (nv && numIdToInd[nv] && numIdToInd[nv][level]) {
      (para as any)._numInd = numIdToInd[nv][level];
    }
    if (nv && numIdToNumber[nv]) {
      para.numPr = { style: numIdToNumber[nv], level: Math.min(2, level) };
    } else if (nv && numIdToBullet[nv]) {
      const b = numIdToBullet[nv];
      // 多级列表按 ilvl 取各自符号；没有该级时用 0 级或首个可用符号兜底。
      para.bullet = typeof b === 'string' ? b
        : (b[level] || b[0] || Object.values(b)[0]);
    }
    // w:framePr dropCap：首字下沉（Word 2008 示例文档用「D 独占一段 + 下一段接续」
    // 的形式表达）。记录行数与包裹方式，排版层把 D 作为绕排体让下一段文字环绕。
    const fp = getChild(pPr, 'framePr');
    if (fp && getAttr(fp, 'dropCap') === 'drop') {
      const lines = parseInt(getAttr(fp, 'lines') || '3');
      (para as any).dropCap = {
        lines: Math.max(1, Math.min(10, isNaN(lines) ? 3 : lines)),
        wrap: getAttr(fp, 'wrap') || 'around',
        // w:rPr/w:sz=117（58.5pt）决定 D 的真实占高；kdocs 按字形高度环绕，
        // 比 w:lines 语义行数多一行，布局层据此算绕排高度。
        sz: (para.runs[0] && para.runs[0].size) || null,
        // w:framePr/@w:position 是相对段落顶边的带符号偏移（twips）。
        // sample.docx 未写该属性，Word/kdocs 使用默认首字下沉基线；旧实现忽略
        // 垂直定位并套正文居中偏移，D 被压到正文第 2~4 行。
        positionPt: getAttr(fp, 'position') != null ? parseInt(getAttr(fp, 'position'), 10) / 20 : null,
      };
    }
    const jc = getChild(pPr, 'jc');
    const jv = jc && (getAttr(jc, 'val') || jc.getAttribute('w:val'));
    if (jv) {
      if (jv === 'center') para.align = 'center';
      else if (jv === 'right' || jv === 'end') para.align = 'right';
      else if (jv === 'both' || jv === 'distribute') para.align = 'justify';
    }
    const ind = getChild(pPr, 'ind');
    if (ind) {
      const iAttr = (n) => getAttr(ind, n) || ind.getAttribute('w:' + n);
      // 段落级左/右缩进（dxa→px），hanging = 悬挂缩进（首行向左突出）
      const il = iAttr('left'), ir = iAttr('right'), ih = iAttr('hanging');
      if (il) { para.indLeftPx = Math.max(0, parseInt(il) / 15); (para as any)._indLeftExplicit = true; }
      if (ih) {
        (para as any)._indHangExplicit = true;
        para.indHangPx = Math.max(0, parseInt(ih) / 15);
        // hanging 与 firstLine 互斥：显式悬挂缩进的首行 = left − hanging，
        // 不能继承 Normal 样式的 firstLine（sample.docx 为 432tw=28.8px）。
        // kdocs/Word 该段首行与版心左缘齐平，后续行才从 left 起。
        para.indFirstPx = 0;
        (para as any)._indFirstExplicit = true;
      }
      // 表格单元格内右缩进：kdocs/腾讯实测按 pt 口径生效（tw/20 当 px，不再 ×4/3）。
      // 科目表 34 行「应收地方政府债券转贷款 应收主权外债转贷款」（1321tw→66px）与
      // 35 行「应付短期政府债券 应付长期政府债券 借入款项」（1631tw→82px）配合
      // layoutParagraph 的「行内溢出优先空格断行」，断行点均落在科目间空格处，
      // 与 kdocs/腾讯渲染一致（/15 口径会把科目字折断）
      if (ir) para.indRightPx = Math.max(0, parseInt(ir) / (inCell ? 20 : 15));
      // firstLineChars（1/100 字符）优先，字符宽随字号自适应（与 hanging 互斥）
      const fc = iAttr('firstLineChars');
      if (fc) para.indent = Math.max(0, parseInt(fc) / 100);
      else {
        const fi = iAttr('firstLine');
        // firstLine dxa→px 保留精确值（kdocs/Word 按精确 dxa 排版；舍入成字符数会因
        // 字号差异漂移：同一 790dxa 在不同 run 字号下会舍入成 2 或 3 字符）
        if (fi && !ih) {
          para.indFirstPx = Math.max(0, parseInt(fi) / 15);
          (para as any)._indFirstExplicit = true;
        }
      }
    }
    const spacing = getChild(pPr, 'spacing');
    if (spacing) {
      const line = getAttr(spacing, 'line');
      if (line) {
        // lineRule=auto → 240分之一行倍数；缺省/exact/atLeast → 磅（line/20），与 WPS/kdocs 行为一致
        const rule = getAttr(spacing, 'lineRule');
        if (rule === 'auto') { para.lineSpacing = Math.max(0.5, Math.min(3, parseInt(line) / 240)); para.lineRule = 'auto'; }
        else { para.lineRule = 'exact'; para.linePitchPt = Math.max(1, parseInt(line) / 20); }
        para._lsExplicit = true;
      }
      const sb = getAttr(spacing, 'before');
      if (sb) para.spaceBefore = Math.round(parseInt(sb) / 20); // dxa→pt
      const sa = getAttr(spacing, 'after');
      if (sa) para.spaceAfter = Math.round(parseInt(sa) / 20);
    }
  }
  // 段落级 pageBreakBefore 优先于样式表；w:val="0"/"false" 可显式关闭样式继承。
  if (pPr) {
    const pbb = getChild(pPr, 'pageBreakBefore');
    if (pbb) {
      const v = getAttr(pbb, 'val');
      para.breakBefore = v === null || v === '' || v === '1' || v === 'true';
    }
  }
  // styles.xml 样式默认值（标题层级/字号/字体/行距兜底）；无 pStyle 时套 Normal 默认样式
  const pStyleEl = pPr && getChild(pPr, 'pStyle');
  const sid = pStyleEl && getAttr(pStyleEl, 'val');
  if (sid) applyParaStyle(para, styleMap[sid]);
  else applyParaStyle(para, (styleMap as any).__default);
  // 列表级缩进在样式继承之后覆盖：ListParagraph 样式的 w:left=720 不应压过
  // numbering.xml 的级别缩进（kdocs 按级别缩进渲染多级列表）。段落显式 w:ind 仍优先。
  if ((para as any)._numInd) {
    const ni = (para as any)._numInd;
    if (!(para as any)._indLeftExplicit && ni.left !== undefined) para.indLeftPx = ni.left;
    if (!(para as any)._indHangExplicit && ni.hanging !== undefined) para.indHangPx = ni.hanging;
    // 列表段落不应继承 Normal 样式的 firstLine（sample.docx 的 Normal=432tw=28.8px）。
    // kdocs 的列表符号从 numbering 的 left-hanging 起；若保留样式首行缩进，
    // 符号与文字会整体右移一个 firstLine，导致「A Multi-level list with bullets:」
    // 标题行（left=360tw）与下一行列表符号无法在同一垂线上对齐。
    if (!(para as any)._indFirstExplicit) para.indFirstPx = 0;
    delete (para as any)._numInd;
    delete (para as any)._indLeftExplicit;
    delete (para as any)._indHangExplicit;
    delete (para as any)._indFirstExplicit;
  }
  // 分页符检测
  if (runs.some(r => r.t === 'pagebreak')) return { uid: M.nextUid(), type: 'pagebreak' };
  // 段落内图片 run 已合入 runs
  return para;
}

function parseRuns(scopeEl?: any, media?: any, rels?: any, doc?: any, inFootnote?: any) {
  const out = [];
  // 段落级制表位：存在右对齐 stop → run 内 tab 转定位制表符（目录条目"标题…页码"）
  let rightTab = null;
  if (scopeEl.localName === 'p') {
    const pPr = getChild(scopeEl, 'pPr');
    const tabsEl = pPr && getChild(pPr, 'tabs');
    if (tabsEl) {
      for (const st of tabsEl.children) {
        if (st.localName !== 'tab') continue;
        const v = getAttr(st, 'val') || st.getAttribute('w:val');
        if (v === 'right') {
          rightTab = { leader: getAttr(st, 'leader') || st.getAttribute('w:leader') || 'none' };
          break;
        }
      }
    }
  }
  const walk = (el, linkCtx?: any) => {
    for (const child of el.children) {
      if (child.localName === 'r') {
        const rPr = getChild(child, 'rPr');
        const style = parseRunStyle(rPr);
        if (linkCtx && linkCtx.anchor) {
          (style as any)._hyperlinkAnchor = linkCtx.anchor;
          (style as any).linkAnchor = linkCtx.anchor;
        } else if (linkCtx && linkCtx.href) {
          (style as any).href = linkCtx.href;
        }
        for (const rc of child.children) {
          if (rc.localName === 't') {
            const text = rc.textContent;
            if (text) out.push(M.newRun(text, style));
          } else if (rc.localName === 'tab') {
            // 段落定义了右对齐制表位（典型：目录条目"标题...页码"）→ 定位制表符
            if (rightTab) out.push({ t: 'ptab', align: 'right', leader: rightTab.leader });
            else out.push(M.newRun('    ', style));
          } else if (rc.localName === 'br') {
            const bt = getAttr(rc, 'type') || rc.getAttribute('w:type');
            if (bt === 'page') out.push({ t: 'pagebreak' });
            else out.push(M.newRun(' ', style));
          } else if (rc.localName === 'footnoteReference' || rc.localName === 'endnoteReference') {
            // kdocs 的红框差异：脚注/尾注引用是「黑色小号上标数字」，不是蓝色 serif ①。
            // 旧实现只认 footnoteReference，endnoteReference 整个 run 被丢弃，
            // 且渲染层把脚注号画成 #1a5fb4 的 ①（字体/颜色/字符全错）。
            // 这里同时识别两类引用，按类型累计显示编号（脚注 1,2…；尾注 i,ii…），
            // 并沿用 run 的字符样式（正文字体/黑色），上标效果在渲染层统一处理。
            const id = getAttr(rc, 'id') || rc.getAttribute('w:id');
            if (id) {
              const isEnd = rc.localName === 'endnoteReference';
              const mark = isEnd ? toRoman(++referenceCounters.end) : String(++referenceCounters.foot);
              const st = parseRunStyle(rPr);
              // rStyle FootnoteReference/EndnoteReference 在 styles.xml 里写了 vertAlign=superscript，
              // 但 runSizePx 已对 super 缩小一次；这里清掉，避免布局/渲染再缩一遍。
              st.vertAlign = null;
              const fid = (isEnd ? 'en' : 'fn') + id;
              // 正文引用同时登记 fid→mark，供脚注/尾注正文里的 w:footnoteRef 自引用
              // 复用同一个显示编号（kdocs：页脚脚注正文开头的 ¹ 与正文上标 1 一致）。
              referenceMarks[fid] = mark;
              out.push(Object.assign(st, {
                t: 'fnref', fid,
                kind: isEnd ? 'endnote' : 'footnote', mark,
              }));
            }
          } else if ((rc.localName === 'footnoteRef' || rc.localName === 'endnoteRef') && inFootnote) {
            // 脚注/尾注正文开头的自引用标记 w:footnoteRef / w:endnoteRef（无 id）。
            // 旧实现完全丢弃它，导致页脚脚注正文前没有上标 ¹，与 kdocs 不一致。
            // 编号复用正文引用登记的 mark；解析顺序上正文先于脚注，故此处已可直接取到。
            const st = parseRunStyle(rPr);
            st.vertAlign = null;
            const fid = inFootnote as string;
            out.push(Object.assign(st, {
              t: 'fnref', fid,
              kind: fid.startsWith('en') ? 'endnote' : 'footnote',
              mark: referenceMarks[fid] || (fid.startsWith('en') ? toRoman(referenceCounters.end || 1) : String(referenceCounters.foot || 1)),
            }));
          } else if (rc.localName === 'drawing' || rc.localName === 'pict') {
            // 图片
            const blips = rc.getElementsByTagNameNS(ANSI, 'blip');
            if (blips.length) {
              const rid = blips[0].getAttributeNS(RNS, 'embed') || blips[0].getAttribute('r:embed');
              const src = media[rels[rid] || ''] || (rels[rid] ? media[rels[rid].replace('word/', '')] : null);
              const extents = rc.getElementsByTagNameNS(ANSI, 'ext');
              let w = 200, h = 150;
              if (extents.length) {
                w = Math.round(parseInt(extents[0].getAttribute('cx') || 0) / EMU_PX);
                h = Math.round(parseInt(extents[0].getAttribute('cy') || 0) / EMU_PX);
              }
              if (src) {
                // 尺寸完全取自 wp:extent/a:ext（EMU→px）。旧实现硬钳 width≤554px、height≤800px，
                // 把 16.3cm 的通栏横线图（616.6px）截成 554px，渲染后横线不贯穿版心。
                if (!w || w <= 0) w = 200;
                if (!h || h <= 0) h = 150;
                const run: any = { t: 'img', src, width: w, height: h };
                // 浮动锚定图（wp:anchor，如公文印章）：解析环绕类型与偏移，
                // layout 对 wrap≠inline 的图不占内联流，锚定所在段由 addPara 落位
                const wpAnchor = rc.getElementsByTagNameNS(WPD, 'anchor')[0];
                if (wpAnchor) {
                  const behind = wpAnchor.getAttribute('behindDoc') === '1';
                  let wrap = 'none';
                  for (const c of wpAnchor.children) {
                    if (c.localName === 'wrapSquare') wrap = 'square';
                    else if (c.localName === 'wrapTopAndBottom') wrap = 'topBottom';
                  }
                  if (behind) wrap = 'behind';
                  const off = (tag) => {
                    const el = [...wpAnchor.children].find(c => c.localName === tag);
                    if (!el) return null;
                    const o = [...el.children].find(c => c.localName === 'posOffset');
                    const a = [...el.children].find(c => c.localName === 'align');
                    return { rel: el.getAttribute('relativeFrom'),
                      px: o ? Math.round(parseInt(o.textContent || '0') / EMU_PX) : 0,
                      align: a ? (a.textContent || '').trim() : null };
                  };
                  const pH = off('positionH'), pV = off('positionV');
                  if (pH && pV) {
                    // align（left/right/center/inside/outside）是 Word 2008 示例及常见
                    // 浮动图定位方式；此前只读 posOffset 会把 align 图全部落到 (0,0)。
                    // wp:anchor distL/distR 是环绕文字与图片的间距（EMU→px），
                    // 旧实现固定 8px 会把 sample.docx 的窄栏文字多放一个词。
                    const dist = (n) => Math.round((parseInt(wpAnchor.getAttribute(n) || '0') || 0) / EMU_PX);
                    run.float = { dx: pH.px, dy: pV.px, relH: pH.rel, relV: pV.rel,
                      hAlign: pH.align, vAlign: pV.align,
                      gap: Math.max(8, dist('distL'), dist('distR')) };
                    run.wrap = wrap;
                  }
                }
                out.push(run);
              }
            }
          }
        }
      } else if (child.localName === 'hyperlink') {
        // 外部 r:id（rels → URL）与文档内 anchor 都作为链接 run 导入；
        // 内联锚点保留 Hyperlink 蓝色下划线，整段目录锚点由 parseParagraph 清理。
        const rid = child.getAttributeNS(RNS, 'id') || child.getAttribute('r:id');
        const hpAnchor = getAttr(child, 'anchor');
        const href = rid ? rels[rid] : null;
        walk(child, hpAnchor ? { anchor: hpAnchor } : href ? { href } : null);
      } else if (child.localName === 'smartTag' || child.localName === 'ins' || child.localName === 'p') {
        walk(child, linkCtx);
      }
    }
  };
  walk(scopeEl);
  return out;
}

function parseRunStyle(rPr) {
  const st = M.defStyle();
  if (!rPr) return st;
  // rStyle 字符样式（如"标题 3 Char"→加粗）：作为基底层，直接 rPr 属性优先
  const rs = getChild(rPr, 'rStyle');
  const rid = rs && (getAttr(rs, 'val') || rs.getAttribute('w:val'));
  const cs = rid && styleMap[rid];
  if (cs) {
    if (cs.bold) st.bold = true;
    if (cs.italic) st.italic = true;
    if (cs.underline) st.underline = true;
    if (cs.strike) st.strike = true;
    if ((cs as any).vertAlign) st.vertAlign = (cs as any).vertAlign;
    if (cs.sz) st.size = cs.sz; // parseStyles 存的字段名是 sz（磅）
    if (cs.font) st.font = cs.font;
    if (cs.color) st.color = cs.color;
    // Hyperlink 字符样式的蓝色/下划线只应用于外部超链接；kdocs 对文档内部锚点
    // 链接（TOC 目录项）不套这个样式，文字按正文黑色渲染。
    if (rid === 'Hyperlink') (st as any)._fromHyperlink = true;
    if ((cs as any).charSpacePt) (st as any).charSpacePt = (cs as any).charSpacePt;
  }
  const b = getChild(rPr, 'b');
  if (b) { const v = getAttr(b, 'val'); st.bold = v === null ? true : v !== '0' && v !== 'false'; }
  const bc = getChild(rPr, 'bCs');
  if (bc && !st.bold) st.bold = true;
  const i = getChild(rPr, 'i');
  if (i) {
    const v = getAttr(i, 'val');
    st.italic = v === null ? true : v !== '0' && v !== 'false';
    // run 自己显式写了 w:i（含 val=0 关闭）：段落样式的斜体不能覆盖它。
    // newRun 默认 italic=false，无法用 null 区分「显式关闭」与「未设置」。
    (st as any)._iExplicit = true;
  }
  const u = getChild(rPr, 'u');
  if (u && (getAttr(u, 'val') || 'single') !== 'none') { st.underline = true; (st as any)._underlineExplicit = true; }
  const strike = getChild(rPr, 'strike');
  // 与段落样式一致：显式 val=0/false/off 表示不删除，避免 cloud-form 的
  // 「□NAT网关___个」下划线空格被误加删除线、出现双横线。
  if (strike) { const sv = getAttr(strike, 'val'); st.strike = sv === null || sv === '' || sv === '1' || sv === 'true' || sv === 'on'; }
  // 上标/下标：w:vertAlign val=superscript|subscript，渲染时缩小字号并抬升/下沉基线。
  const va = getChild(rPr, 'vertAlign');
  if (va) {
    const vv = getAttr(va, 'val') || va.getAttribute('w:val');
    if (vv === 'superscript' || vv === 'subscript') st.vertAlign = vv === 'superscript' ? 'super' : 'sub';
    else if (vv === 'baseline') st.vertAlign = null;
  }
  const color = getChild(rPr, 'color');
  const cv = color && getAttr(color, 'val');
  if (cv && cv !== 'auto') { st.color = '#' + cv.replace('#', ''); (st as any)._colorExplicit = true; }
  // 突出显示：优先 w:highlight（标准名→hex），其次 w:shd 填充（白色跳过）
  const hlEl = getChild(rPr, 'highlight');
  const hv = hlEl && (getAttr(hlEl, 'val') || hlEl.getAttribute('w:val'));
  if (hv && hv !== 'none' && HL_HEX[hv.toLowerCase()]) st.hl = HL_HEX[hv.toLowerCase()];
  const shdEl = getChild(rPr, 'shd');
  const sf = shdEl && (getAttr(shdEl, 'fill') || shdEl.getAttribute('w:fill'));
  if (sf && sf !== 'auto' && sf.toLowerCase() !== 'ffffff' && !st.hl) st.hl = '#' + sf.replace('#', '');
  const sz = getChild(rPr, 'sz');
  const szv = sz && (getAttr(sz, 'val') || sz.getAttribute('w:val'));
  if (szv) st.size = parseInt(szv) / 2; // half-point → pt
  // 字符间距（w:spacing，1/20 磅，可负=紧缩）
  const spc = getChild(rPr, 'spacing');
  if (spc) {
    const sv = getAttr(spc, 'val') || spc.getAttribute('w:val');
    if (sv) (st as any).charSpacePt = parseInt(sv) / 20;
  }
  const fonts = getChild(rPr, 'rFonts');
  if (fonts) {
    const ea = getAttr(fonts, 'eastAsia') || fonts.getAttribute('w:eastAsia');
    const ascii = getAttr(fonts, 'ascii') || fonts.getAttribute('w:ascii');
    st.font = ea || ascii || null;
    if (st.font && /,/.test(st.font) === false && !/serif|sans/i.test(st.font)) st.font = st.font;
  }
  return st;
}

function parseTable(tblEl, media, rels, doc) {
  // 边框模型：tblPr/tblBorders 为表级默认，tcPr/tcBorders 逐边覆盖。
  // sz 单位 = 1/8 磅 → px = sz/8×4/3。无边框模型（旧文档无 tblBorders）回落全网格。
  const tblPrEl = getChild(tblEl, 'tblPr');
  const styleIdEl = tblPrEl && getChild(tblPrEl, 'tblStyle');
  const styleId = styleIdEl && (getAttr(styleIdEl, 'val') || styleIdEl.getAttribute('w:val'));
  const styleEl = styleId && styleMap[styleId] && (styleMap[styleId] as any)._tableEl;
  const styleTblPr = styleEl && getChild(styleEl, 'tblPr');
  const stylePPr = styleEl && getChild(styleEl, 'pPr');
  const tblBordersEl = (tblPrEl && getChild(tblPrEl, 'tblBorders')) || (styleTblPr && getChild(styleTblPr, 'tblBorders'));
  const sideVal = (el) => {
    if (!el) return undefined;
    const v = getAttr(el, 'val') || el.getAttribute('w:val') || 'single';
    if (v === 'none' || v === 'nil') return null;
    const sz = parseInt(getAttr(el, 'sz') || el.getAttribute('w:sz') || '4');
    const col = getAttr(el, 'color') || el.getAttribute('w:color');
    return { w: Math.max(0.5, sz / 8 * 4 / 3), color: col && col !== 'auto' ? '#' + col : null };
  };
  let tblDef = null;   // 有 tblBorders 元素才启用边框模型
  if (tblBordersEl) {
    tblDef = {};
    for (const s of ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']) {
      tblDef[s] = sideVal(getChild(tblBordersEl, s));
    }
  }
  const grid = getChild(tblEl, 'tblGrid');
  const colWidths = [];
  if (grid) {
    for (const gc of getChildren(grid, 'gridCol')) {
      const w = gc.getAttributeNS(WNS, 'w') || gc.getAttribute('w:w') || '960';
      colWidths.push(Math.round(parseInt(w) / 15));
    }
  }
  // 表格整体左缩进 tblInd（tw → px = /15），如公文科目表 tblInd=680tw≈45px。
  // 负值表示表格左缘伸出页边距（WPS 常见），导入时钳为 0：kdocs 表格不得越出版心左缘。
  let tblIndPx = 0;
  if (tblPrEl) {
    const indEl = getChild(tblPrEl, 'tblInd');
    const iv = indEl && (getAttr(indEl, 'w') || indEl.getAttribute('w:w'));
    if (iv) tblIndPx = Math.max(0, parseInt(iv) / 15);
  }
  // 表格整体水平对齐 w:tblPr/w:jc：sample.docx 的嵌套表与日历表都是 center，
  // kdocs 会把整张表放到版心中央；旧实现只读段落 jc，导致整表顶在版心左缘。
  // start/end 分别按 left/right 处理。
  let tblAlign = null;
  {
    const jcEl = (tblPrEl && getChild(tblPrEl, 'jc')) || (styleTblPr && getChild(styleTblPr, 'jc'));
    const jv = jcEl && (getAttr(jcEl, 'val') || jcEl.getAttribute('w:val'));
    if (jv === 'center') tblAlign = 'center';
    else if (jv === 'right' || jv === 'end') tblAlign = 'right';
  }
  // 单元格左右内边距 tblCellMar：默认 Word 108tw≈7.2px/边，
  // 与旧代码固定 4px/边不同。窄列（如备注列 26px）扣掉真实边距后只剩 12px，
  // 这正是 kdocs 在备注列逐字折行的原因，必须保留，否则长英文越过单元格右边框。
  let cellMar = null;
  {
    const marEl = (tblPrEl && getChild(tblPrEl, 'tblCellMar')) || (styleTblPr && getChild(styleTblPr, 'tblCellMar'));
    if (marEl) {
      const readMar = (side) => {
        const e = getChild(marEl, side);
        if (!e) return null;
        const type = getAttr(e, 'type') || e.getAttribute('w:type') || 'dxa';
        const v = getAttr(e, 'w') || e.getAttribute('w:w');
        if (!v || type !== 'dxa') return null;
        return Math.max(0, parseInt(v) / 15);
      };
      const left = readMar('left'), right = readMar('right');
      if (left !== null || right !== null) cellMar = { left: left ?? 7.2, right: right ?? 7.2 };
    }
  }
  // 表格样式的条件格式（firstRow / band1Horz / firstCol ...）：kdocs 会完整应用，
  // 包括底纹、文字颜色、粗体与边框；不解析则表格全部退化为黑白网格。
  const condStyles = [];
  if (styleEl) {
    for (const sp of getChildren(styleEl, 'tblStylePr')) {
      const type = (getAttr(sp, 'type') || sp.getAttribute('w:type') || '').toLowerCase();
      if (!type) continue;
        const item: any = { type };
        item.pPr = getChild(sp, 'pPr');
        const tcPr = getChild(sp, 'tcPr');
      if (tcPr) {
        const shd = getChild(tcPr, 'shd');
        const fill = shd && (getAttr(shd, 'fill') || shd.getAttribute('w:fill'));
        // 显式 white (FFFFFF) 也是有效底纹：firstRow/lastRow 用白色盖掉横带底色，
        // 旧实现把 FFFFFF 当成「无底色」丢弃，导致 MediumList2 的表头被 band1Horz
        // 的浅蓝占据，与 kdocs 截图相反。
        if (fill && fill !== 'auto') item.shade = '#' + fill;
        const tcB = getChild(tcPr, 'tcBorders');
        if (tcB) {
          item.borders = {};
          for (const s of ['top', 'left', 'bottom', 'right']) item.borders[s] = sideVal(getChild(tcB, s));
        }
      }
      const rPr = getChild(sp, 'rPr');
      if (rPr) {
        const col = getChild(rPr, 'color');
        const cv = col && (getAttr(col, 'val') || col.getAttribute('w:val'));
        if (cv && cv !== 'auto') item.color = '#' + cv;
        if (getChild(rPr, 'b')) item.bold = true;
        const sz = getChild(rPr, 'sz');
        if (sz) item.size = parseInt(getAttr(sz, 'val') || sz.getAttribute('w:val')) / 2;
      }
      condStyles.push(item);
    }
  }
  // w:tblLook（ECMA-376 §17.4.65）是条件格式的总开关，kdocs 严格按位生效：
  //   0x0020 firstRow | 0x0040 lastRow | 0x0080 firstCol | 0x0100 lastCol
  //   0x0200 noHBand（关闭横带） | 0x0400 noVBand（关闭纵带）
  // 例：College 表 tblLook=0660 只开 firstRow+lastRow，故首列/末列不着青色、
  // 也无交替灰带，与 kdocs 截图一致；City or Town 表 04A0 则开 firstRow+firstCol
  // 且允许横带。旧实现忽略 tblLook，把样式里定义的所有条件格式无条件套用，
  // 于是 College 表多出青色首列/末列和灰带，且行显得比 kdocs 更高。
  let tblLook = 0x04A0; // Word 缺省值
  const lookEl = tblPrEl && getChild(tblPrEl, 'tblLook');
  if (lookEl) {
    const lv = getAttr(lookEl, 'val') || lookEl.getAttribute('w:val');
    if (lv) tblLook = parseInt(lv, 16) || 0x04A0;
  }
  const lookEnabled = (type: string) => {
    if (type === 'firstrow') return !!(tblLook & 0x0020);
    if (type === 'lastrow') return !!(tblLook & 0x0040);
    if (type === 'firstcol') return !!(tblLook & 0x0080);
    if (type === 'lastcol') return !!(tblLook & 0x0100);
    if (type.includes('horz')) return !(tblLook & 0x0200);
    if (type.includes('vert')) return !(tblLook & 0x0400);
    return true;
  };
  const activeCondStyles = condStyles.filter(x => lookEnabled(x.type));
  const totalRows = getChildren(tblEl, 'tr').length;
  const condFor = (ri, c0, span) => {
    const out: any = {};
    const names = [];
    // 条件格式的应用优先级（后写覆盖先写），按 kdocs 实测定标：
    //   lastCol < 横带 < firstCol < firstRow / lastRow
    // 因此 City or Town 表（MediumList2-Accent1）里：
    //   表头白（firstRow）、数据行浅蓝/白交替（band）、首列白（firstCol），
    //   而最后一列仍随横带走浅蓝——旧口径把 lastCol 放在横带之后，
    //   最后一列被额外盖白，与截图不符。
    if (c0 + span >= colWidths.length) names.push('lastCol');
    // Word/WPS 的 band1Horz 相位：首行（ri=0）若由 firstRow 条件格式单独着色，
    // 横带从「第一条数据行」开始算 band1，即 ri=1→band1、ri=2→band2…
    // 旧口径 ri=0→band1 会把表头染成浅蓝、Point A 留白，与 kdocs 截图完全相反。
    const hasFirstRow = activeCondStyles.some(x => x.type === 'firstrow');
    const bandRi = hasFirstRow ? ri - 1 : ri;
    names.push(bandRi % 2 === 0 ? 'band1Horz' : 'band2Horz');
    // kdocs/WPS 只按行交替着色：有横向带状样式时忽略纵向带状样式，
    // 否则两个 D3DFEE 条件同时命中会得到棋盘格（实测与原站不一致）。
    const hasHorzBand = activeCondStyles.some(x => x.type === 'band1horz' || x.type === 'band2horz');
    if (!hasHorzBand) names.push(c0 % 2 === 0 ? 'band1Vert' : 'band2Vert');
    if (c0 === 0) names.push('firstCol');
    if (ri === 0) names.push('firstRow');
    if (ri === totalRows - 1) names.push('lastRow');
    for (const name of names) {
      // type 已归一化为小写，这里必须同口径比较（firstRow→firstrow）
      const cs = activeCondStyles.find((x) => x.type === name.toLowerCase());
      if (cs) Object.assign(out, cs);
    }
    return out;
  };

  // 先收集原始行（含 vMerge 标记），再按网格列号处理跨行合并
  const rawRows = [];
  let maxCols = 0;
  let anyCellBorders = false;   // 单元格自带 tcBorders（如 Calendar3）也要启用逐边边框模型
  for (const tr of getChildren(tblEl, 'tr')) {
    // 行高 trHeight：hRule=exact → 固定行高；atLeast → 最小行高（内容可撑开，Word/kdocs 一致）
    let minHPx = null, hRule = null;
    const trPr = getChild(tr, 'trPr');
    const trH = trPr && getChild(trPr, 'trHeight');
    if (trH) {
      const v = getAttr(trH, 'val') || trH.getAttribute('w:val');
      hRule = getAttr(trH, 'hRule') || trH.getAttribute('w:hRule') || 'atLeast';
      if (v) minHPx = parseInt(v) / 15;   // tw → px
      if (hRule === 'exact') minHPx = parseInt(v) / 15;
    }
    const rawCells = [];
    let c = 0;
    for (const tc of getChildren(tr, 'tc')) {
      const tcPr = getChild(tc, 'tcPr');
      let span = 1, vMerge = null, valign = null;
      if (tcPr) {
        const gs = getChild(tcPr, 'gridSpan');
        const gv = gs && (getAttr(gs, 'val') || gs.getAttribute('w:val'));
        if (gv) span = parseInt(gv);
        const vm = getChild(tcPr, 'vMerge');
        if (vm) vMerge = getAttr(vm, 'val') || vm.getAttribute('w:val') || 'continue';
        // w:vAlign：单元格垂直对齐。kdocs 会真正落地（Calendar3 表头为 bottom），
        // 旧实现完全没有读取，导致表头文字贴在格顶而非贴下边框。
        const vaEl = getChild(tcPr, 'vAlign');
        const vv = vaEl && (getAttr(vaEl, 'val') || vaEl.getAttribute('w:val'));
        if (vv === 'top' || vv === 'center' || vv === 'bottom') valign = vv === 'center' ? 'middle' : vv;
      }
      // 条件格式先给默认值，单元格自身 tcPr 再覆盖
      const cond = condFor(rawRows.length, c, span);
      // w:cnfStyle 是单元格级「哪些条件格式生效」的位掩码（12 位，第 0 位 firstRow）。
      // kdocs 以单元格声明为准：Calendar3 标题格显式写 001000000000（只启 firstCol），
      // 因此首行的 22pt 条件字号不适用，标题按正文 12pt 渲染。旧实现仅按行号套 firstRow，
      // 把标题放大到 22pt（约为 kdocs 的 1.9 倍）。这里只收紧「首行跨列合并格」的条件字号，
      // 不影响颜色/底纹，也不误伤普通首行格（如 MediumList2 首列仍有 11pt 直接格式）。
      const cnfEl = tcPr && getChild(tcPr, 'cnfStyle');
      const cnfV = cnfEl && (getAttr(cnfEl, 'val') || cnfEl.getAttribute('w:val'));
      if (rawRows.length === 0 && span > 1 && cnfV && cnfV[0] === '0' && cond.size !== undefined) delete cond.size;
      let shade = cond.shade || null;
      let borders = cond.borders ? { ...cond.borders } : null;
      if (tcPr) {
        const shd = getChild(tcPr, 'shd');
        if (shd) {
          const fill = getAttr(shd, 'fill') || shd.getAttribute('w:fill');
          if (fill && fill !== 'auto' && fill !== 'FFFFFF') shade = '#' + fill;
        }
        const tcB = getChild(tcPr, 'tcBorders');
        if (tcB) {
          borders = {};
          for (const s of ['top', 'left', 'bottom', 'right']) borders[s] = sideVal(getChild(tcB, s));
          if (Object.values(borders).some(v => v !== null && v !== undefined)) anyCellBorders = true;
        }
      }
      // 嵌套表格：Word 允许 tc 内直接放 tbl（本例左侧单元格）。
      // 解析成独立 table 模型挂到单元格上，由渲染层在本格区域内绘制。
      const nested = [];
      for (const sub of getChildren(tc, 'tbl')) {
        const subTb = parseTable(sub, media, rels, doc);
        if (subTb) nested.push(subTb);
      }
      const paras = [];
      for (const pEl of getChildren(tc, 'p')) {
        const para = parseParagraph(pEl, media, rels, doc, true);
        if (para) {
          applyParaSpacing(para, stylePPr);
          if (cond.pPr) applyParaSpacing(para, cond.pPr);
          for (const r of para.runs || []) {
            if (r.t !== 'text') continue;
            // 条件格式优先于段落样式继承（但仍是 run 直接格式之下的一层；
            // 这里统一覆盖，Word 的 tblStylePr 语义即高于 Normal/Heading 继承值）
            if (cond.color) r.color = cond.color;
            if (cond.bold) r.bold = true;
            if (cond.size) r.size = cond.size;
          }
          paras.push(para);
        }
      }
      if (!paras.length) paras.push(M.newPara());
      rawCells.push({ colSpan: span, vMerge, valign, paras, colStart: c, shade, borders, nested });
      c += span;
    }
    maxCols = Math.max(maxCols, c);
    rawRows.push({ cells: rawCells, minHPx, hRule });
  }
  // 网格处理：continue 单元格并入上方 restart 单元格（rowSpan+1），不进入模型
  const nCols = colWidths.length || maxCols;
  const startRef = Array(nCols).fill(null);   // 各列当前未闭合的 vMerge 起始单元格
  const rows = [];
  for (let ri = 0; ri < rawRows.length; ri++) {
    const rawCells = rawRows[ri].cells;
    const cells = [];
    for (const rc of rawCells) {
      const c0 = Math.min(rc.colStart, nCols - 1);
      if (rc.vMerge === 'continue') {
        const start = startRef[c0];
        if (start) {
          start.rowSpan = (start.rowSpan || 1) + 1;
          // 纵向合并格的底边框由合并区「最后一行」的延续格决定（OOXML 语义）。
          // cloud-form「IP地址/带宽」跨 4 行，起始格没写 bottom、末行 continue 格
          // 写了 black bottom；旧实现丢弃 continue 格后底边消失，下一行
          // 「负载均衡/应用实例·月」的上方横线就没了。只补起始格缺失的底边，
          // 其余边仍按起始格自身 tcBorders 走，避免影响普通表格。
          if (start.borders && rc.borders && rc.borders.bottom && !start.borders.bottom) {
            start.borders.bottom = rc.borders.bottom;
          }
        }
        continue;   // 延续单元格不保留
      }
      const cell: any = { colSpan: rc.colSpan, paras: rc.paras, colStart: c0 };
      if ((rc as any).valign) cell.valign = (rc as any).valign;
      if ((rc as any).shade) cell.shade = (rc as any).shade;
      if ((rc as any).nested && (rc as any).nested.length) cell.nestedTables = (rc as any).nested;
      // 有效边框：tcBorders 逐边覆盖 tblBorders；内边用 insideH/insideV
      // 没有表级 tblBorders、但单元格自带 tcBorders 时（Calendar3），也要按逐边绘制，
      // 否则会退化成全黑网格（kdocs 实际只画细灰分隔线与蓝色下划线）。
      if (tblDef || rc.borders) {
        const rb = rc.borders || {};
        const eff = {};
        for (const s of ['top', 'left', 'bottom', 'right']) {
          if (rb[s] !== undefined) { eff[s] = rb[s]; continue; }
          const outer = { top: ri === 0, bottom: ri === rawRows.length - 1, left: c0 === 0, right: c0 + (rc.colSpan || 1) >= nCols }[s];
          const d = tblDef || {};
          eff[s] = outer ? d[s] : d[s === 'top' || s === 'bottom' ? 'insideH' : 'insideV'];
        }
        cell.borders = eff;
      }
      if (rc.vMerge === 'restart') {
        cell.rowSpan = 1;
        for (let k = 0; k < rc.colSpan && c0 + k < nCols; k++) startRef[c0 + k] = cell;
      } else {
        for (let k = 0; k < rc.colSpan && c0 + k < nCols; k++) startRef[c0 + k] = null; // 该列合并结束
      }
      cells.push(cell);
    }
    if (cells.length) rows.push({ cells, minHPx: rawRows[ri].minHPx, hRule: rawRows[ri].hRule });
  }
  if (!rows.length) return null;
  while (colWidths.length < nCols) colWidths.push(80);
  const tb = M.newTable(colWidths.slice(0, Math.max(nCols, 1)));
  const twEl = tblPrEl && getChild(tblPrEl, 'tblW');
  const twVal = twEl && (getAttr(twEl, 'w') || twEl.getAttribute('w:w'));
  const twType = twEl && (getAttr(twEl, 'type') || twEl.getAttribute('w:type'));
  if (twType === 'pct' && twVal) (tb as any).widthPct = parseInt(twVal) / 50;
  // 有明确 tblGrid（尤其 WPS 导出的细碎多列）时，kdocs 按绝对列宽渲染，
  // 允许右缘超出版心；导入阶段据此决定是否把超宽表收敛到版心。
  if (grid) (tb as any)._hasTblGrid = true;
  (tb as any).hasBorderModel = !!(tblDef || anyCellBorders);
  tb.rows = rows;
  if (tblIndPx) (tb as any).indLeftPx = tblIndPx;
  if (tblAlign) (tb as any).align = tblAlign;
  if (cellMar) (tb as any).cellMar = cellMar;
  // w:tblpPr：浮动表格（文字环绕）。kdocs/Word 对带此属性的表格不做块级顺序排版，
  // 而是锚定到段落、由文字绕排。仅识别 square 环绕；从 tblpPr 推导水平/垂直锚点
  // 与间距（twips → px = /15），具体落位在 layout.addFloatTable 中完成。
  const tblpPrEl = tblPrEl && getChild(tblPrEl, 'tblpPr');
  if (tblpPrEl) {
    const a = (n: string) => getAttr(tblpPrEl, n) || tblpPrEl.getAttribute('w:' + n);
    const num = (n: string, d: number) => { const v = a(n); return v != null && v !== '' ? parseInt(v) : d; };
    (tb as any).float = {
      wrap: 'square',
      vertAnchor: a('vertAnchor') || 'text',
      horzAnchor: a('horzAnchor') || 'column',
      tblpX: num('tblpX', 0),
      tblpY: num('tblpY', 0),
      leftFromText: num('leftFromText', 0) / 15,
      rightFromText: num('rightFromText', 0) / 15,
      topFromText: num('topFromText', 0) / 15,
      bottomFromText: num('bottomFromText', 0) / 15,
    };
  }
  return tb;
}
