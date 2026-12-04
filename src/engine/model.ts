// ============================================================
// kwebdoc 文档模型层
// 自研实现：Doc → Block(para/table/pagebreak) → Paragraph → Run
// 位置体系：Position = {pid: 段落运行时 uid, off: 段内字符偏移}
// ============================================================

let UID = 1;
export function nextUid() { return UID++; }

// 默认字符样式
export function defStyle() {
  return { bold: false, italic: false, underline: false, strike: false,
           color: null, size: null, font: null, hl: null, vertAlign: null }; // null = 继承段落/全局默认；vertAlign = super|sub
}

export function newRun(text?: any, style?: any) {
  return Object.assign({ t: 'text', text: String(text) }, defStyle(), style || {});
}

export function newPara(props?: any) {
  return Object.assign({
    uid: nextUid(),
    type: 'p',            // 'p' | 'heading1' | 'heading2' | 'heading3'
    align: 'left',        // left|center|right|justify
    bullet: null,         // 项目符号：null|disc|arrow|check|diamond|square|diamondOutline|diamondDot（旧值兼容）
    indent: 0,            // 首行缩进（字符数）
    lineSpacing: 1.0,     // 行距倍数
    spaceBefore: 0, spaceAfter: 0, // pt
    runs: [newRun('')]
  }, props || {});
}

export function newTable(colWidths) {
  return {
    uid: nextUid(),
    type: 'table',
    colWidths: colWidths.slice(),   // px
    rows: []                        // [{height(auto), cells:[{colSpan, paras:[Para]}]}]
  };
}

export function newCell(colSpan?: any, rowSpan?: any) {
  const c: any = { colSpan: colSpan || 1, paras: [newPara()] };
  if (rowSpan && rowSpan > 1) c.rowSpan = rowSpan;
  return c;
}

// 纸张预设（px @96dpi）
export const PAGE_PRESETS = {
  A4: { name: 'A4', w: 794, h: 1123 },      // 210×297mm
  A3: { name: 'A3', w: 1123, h: 1587 },     // 297×420mm
  A5: { name: 'A5', w: 559, h: 794 },       // 148×210mm
  B5: { name: 'B5', w: 665, h: 945 },       // 176×250mm
  Letter: { name: 'Letter', w: 816, h: 1056 }, // 8.5×11in
};

export function defaultPage() {
  return { name: 'A4', w: PAGE_PRESETS.A4.w, h: PAGE_PRESETS.A4.h, orient: 'portrait' };
}
// 空白文档默认分节几何：
//   header2Top = 851 twips（1.5cm）、footer2Bottom = 992 twips（1.75cm），
//   pageMargin = { top/bottom: 1440tw=96px, left/right: 1800tw=120px }。
// twips 转 px 统一按 /15 计算；页眉/页脚编辑区分别约为 39px 和 30px。
export const KDOCS_HEADER2TOP_TW = 851;
export const KDOCS_FOOTER2BOTTOM_TW = 992;
export const TW2PX = 1 / 15;

export function defaultMargins() {
  return { top: 96, bottom: 96, left: 120, right: 120,
           header: KDOCS_HEADER2TOP_TW * TW2PX,   // 56.733…px
           footer: KDOCS_FOOTER2BOTTOM_TW * TW2PX }; // 66.133…px
}

// 页眉/页脚配置：show + 变体内容（默认 / 首页 / 偶数页）+ 对齐 + 框线 + 页码
export function defaultHF(kind) {
  const isFooter = kind === 'footer';
  return {
    show: isFooter,
    runs: [newRun('')],
    align: 'center',
    border: false,                // 默认无分割线（kdocs：页眉/页脚都不自动画横线，需用户显式设置）
    // 分割线样式/颜色/粗细（kdocs「页眉设置」）：val 取 OOXML 线型，color 为 #rrggbb
    borderStyle: 'single',        // single/double/dashed/dotted/dashDot/wavy/thick.../none
    borderColor: '#999999',
    borderWidth: 0.7,             // px（stroke-width）
    // 行间距（顶部大菜单栏「行间距」在页眉/页脚编辑态下写回这里）
    lineSpacing: 1.0,             // 倍数（lineRule=null 时生效）
    lineRule: null,               // 'exact' 固定值
    linePitchPt: null,            // 固定值磅数
    differentFirst: false,
    firstRuns: [newRun('')],
    differentOddEven: false,
    evenRuns: [newRun('')],
    pageNum: isFooter,
    pageNumFormat: 'x/y',         // 'x' | 'x/y' | '第x页共y页'
    // kdocs「页码设置」面板字段
    pageNumStyle: 'decimal',      // decimal/upperRoman/lowerRoman/upperLetter/lowerLetter/cn/cnFormal/dash/brackets
    pageNumPos: 'center',         // left/center/right/mirrorOuter/mirrorInner
    pageNumScope: 'all',          // all | fromHere | section
    pageNumStart: 1,              // 重设页码：起始编号
    pageNumStartPage: 1,          // 应用范围=本页及以后 时的起始页
  };
}

export function newDoc() {
  const page = defaultPage();
  const margins = defaultMargins();
  return {
    title: '未命名文档',
    page,
    margins,
    // 末节属性（Word 语义：每个 sectPr 描述它之前的那一节）
    sectPr: { page: { ...page }, margins: { ...margins }, startPage: null },
    header: defaultHF('header'),
    footer: defaultHF('footer'),
    body: [],                  // Block[]（含 type:'pagebreak' / 'sectbreak'）
    footnotes: {}              // fid -> {runs: Run[]}
  };
}

// 分节符块：props 描述它之前那一节的页面属性（Word 语义）
// hf: {header, footer} 该节自己的页眉页脚配置（导入时按节写入；缺省回落 doc 级）
export function newSectionBreak(page?: any, margins?: any, startPage?: any, hf?: any) {
  const p = page || defaultPage();
  const m = margins || defaultMargins();
  const b: any = { uid: nextUid(), type: 'sectbreak', page: { ...p }, margins: { ...m }, startPage: startPage || null };
  if (hf) b.hf = hf;
  return b;
}

// 某节生效的页眉页脚配置（节级优先，回落 doc 级）
export function sectionHF(doc, s) {
  const props = (s && s.props) || {};
  if (props.hf && (props.hf.header || props.hf.footer)) {
    return { header: props.hf.header || doc.header, footer: props.hf.footer || doc.footer };
  }
  return { header: doc.header, footer: doc.footer };
}

// 分节：body 按 sectbreak 切段，每节 props 取自「结束它的 sectPr」（最后一段取 doc.sectPr）
export function splitSections(doc) {
  const secs = [];
  let blocks = [];
  for (const b of doc.body || []) {
    if (b.type === 'sectbreak') {
      secs.push({ blocks, props: b, startBlock: 0 });
      blocks = [];
    } else {
      blocks.push(b);
    }
  }
  secs.push({ blocks, props: doc.sectPr || { page: doc.page, margins: doc.margins } });
  // 记录每节首块全局索引（用于由段落定位所属节）
  let off = 0;
  for (const s of secs) { s.startBlock = off; off += s.blocks.length + 1; }
  return secs;
}

// 某段落所属的节序号（找不到时返回 0）
export function sectionIndexPara(doc, pid) {
  const secs = splitSections(doc);
  for (let i = 0; i < secs.length; i++) {
    const has = secs[i].blocks.some(b =>
      isParaBlock(b) ? b.uid === pid
        : b.type === 'table' && b.rows.some(r => r.cells.some(c => c.paras.some(p => p.uid === pid))));
    if (has) return i;
  }
  return secs.length ? secs.length - 1 : 0;
}

// 节的页面几何（含 margin 兜底）
export function sectionGeom(doc, s) {
  const props = (s && s.props) || {};
  const page = { ...defaultPage(), ...(props.page || doc.page || {}) };
  const margins = { ...defaultMargins(), ...(props.margins || doc.margins || {}) };
  return { page, margins, startPage: props.startPage || null };
}

export function defaultDoc() {
  const d = newDoc();
  d.body.push(newPara({ type: 'heading1', align: 'center', runs: [newRun('欢迎使用 kwebdoc', { bold: true, size: 16 })] }));
  const p = newPara({ align: 'justify', indent: 2, runs: [newRun(
    '这是一个自研的在线 Word 编辑器，采用与主流云文档相同的技术路线：SVG 矢量渲染、逐字符排版定位、段落级文档模型。你可以直接开始输入文字，或从工具栏导入 .docx 文件。')] });
  d.body.push(p);
  d.body.push(newPara());
  return d;
}

// ---------- 段落纯文本 ----------
// 段落块判断（正文段落 + 标题段落）
export function isParaBlock(b) {
  return b && (b.type === 'p' || b.type === 'para' || (typeof b.type === 'string' && b.type.startsWith('heading')));
}

export function paraText(para) {
  let s = '';
  for (const r of para.runs) {
    if (r.t === 'text') s += r.text;
    else if (r.t === 'img') s += '\uFFFC';
    else if (r.t === 'fnref') s += '\u200B';
  }
  return s;
}

// ---------- 平坦段落序（线性导航/统计用）----------
// 返回 [{para, container}] container: {kind:'body'|'cell', block, row, cell} | {kind:'header'|'footer'}
export function flatParas(doc?: any, includeHF?: any) {
  const out = [];
  for (const b of doc.body) {
    if (isParaBlock(b)) out.push({ para: b, container: { kind: 'body', block: b } });
    else if (b.type === 'table') {
      for (const row of b.rows) for (const cell of row.cells)
        for (const p of cell.paras) out.push({ para: p, container: { kind: 'cell', block: b, row, cell } });
    }
  }
  if (includeHF) {
    if (doc.header.show) out.unshift({ para: { uid: -1, runs: doc.header.runs }, container: { kind: 'header' } });
    if (doc.footer.show) out.push({ para: { uid: -2, runs: doc.footer.runs }, container: { kind: 'footer' } });
  }
  return out;
}

export function findPara(doc, pid) {
  for (const b of doc.body) {
    if (isParaBlock(b) && b.uid === pid) return { para: b, container: { kind: 'body', block: b } };
    if (b.type === 'table') {
      for (const row of b.rows) for (const cell of row.cells)
        for (const p of cell.paras)
          if (p.uid === pid) return { para: p, container: { kind: 'cell', block: b, row, cell } };
    }
  }
  return null;
}

// ---------- JSON 持久化 ----------
export function serialize(doc) { return JSON.stringify(doc); }
export function deserialize(json) {
  const doc = JSON.parse(json);
  reassignUids(doc);
  return doc;
}
export function cloneDoc(doc) { return deserialize(serialize(doc)); }

export function reassignUids(doc) {
  UID = 1;
  const walk = (p) => { p.uid = nextUid(); };
  for (const b of doc.body) {
    if (isParaBlock(b)) walk(b);
    else if (b.type === 'table') for (const row of b.rows) for (const cell of row.cells) cell.paras.forEach(walk);
  }
}

// 同步全局 UID 计数器到文档最大 uid（loadDoc 外部文档时防新对象撞 uid）
export function syncUidCounter(doc) {
  let max = 0;
  const walk = (p) => { if (p && typeof p.uid === 'number' && p.uid > max) max = p.uid; };
  for (const b of doc.body || []) {
    walk(b);
    if (b.type === 'table') for (const row of b.rows) for (const cell of row.cells) cell.paras.forEach(walk);
  }
  if (max >= UID) UID = max + 1;
}

// ---------- 统计 ----------
export function docStats(doc) {
  let chars = 0, paras = 0;
  for (const b of doc.body) {
    if (isParaBlock(b)) { chars += paraText(b).replace(/\uFFFC|\u200B/g, '').length; paras++; }
    else if (b.type === 'table') for (const row of b.rows) for (const cell of row.cells)
      for (const p of cell.paras) { chars += paraText(p).replace(/\uFFFC|\u200B/g, '').length; paras++; }
  }
  return { chars, paras };
}

// ---- 页码数字样式（kdocs「页码样式」）----
// 放在模型层：layout.js（inline pagefield 逐页替换）与 render.js（旧式独立页码）共用，
// 避免 render → layout 的循环依赖。
export function pageNumDigits(n, style) {
  const v = Math.max(1, n | 0);
  switch (style) {
    case 'upperRoman': return toRoman(v).toUpperCase();
    case 'lowerRoman': return toRoman(v);
    case 'upperLetter': return toLetters(v).toUpperCase();
    case 'lowerLetter': return toLetters(v);
    case 'cn': return toCnNum(v, false);
    case 'cnFormal': return toCnNum(v, true);
    case 'dash': return '- ' + v + ' -';
    case 'brackets': return '(' + v + ')';
    default: return String(v);                       // 1,2,3...
  }
}
function toRoman(n) {
  const map = [[1000,'m'],[900,'cm'],[500,'d'],[400,'cd'],[100,'c'],[90,'xc'],[50,'l'],[40,'xl'],[10,'x'],[9,'ix'],[5,'v'],[4,'iv'],[1,'i']];
  let s = '';
  for (const [v, sym] of map) while (n >= Number(v)) { s += sym; n -= Number(v); }
  return s;
}
function toLetters(n) {
  let s = '';
  while (n > 0) { n--; s = String.fromCharCode(97 + (n % 26)) + s; n = Math.floor(n / 26); }
  return s || 'a';
}
function toCnNum(n, formal) {
  const d = formal ? '零壹贰叁肆伍陆柒捌玖' : '〇一二三四五六七八九';
  const u = formal ? ['', '拾', '佰', '仟'] : ['', '十', '百', '千'];
  const s = String(n);
  let out = '';
  for (let i = 0; i < s.length; i++) {
    const digit = +s[i], pos = s.length - i - 1;
    out += d[digit] + (digit ? u[pos] : '');
  }
  return out.replace(/零+/g, '零').replace(/零$/, '') || '零';
}
