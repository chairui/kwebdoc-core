// ============================================================
// kwebdoc docx 导出（手写 OOXML 包）
// 生成标准 [Content_Types].xml / document.xml / styles.xml / header / footer / footnotes / media
// 用 Word/WPS 打开可直接编辑
// ============================================================
import * as M from './model.ts';
import * as TO from './table-ops.ts';
import { NUMBERING_STYLES, NUMBERING_BY_ID } from './numbering.ts';
import JSZip from 'jszip';
const isParaBlock = M.isParaBlock;

const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const WNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const RNS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const ANSI = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const RPR_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const PX_EMU = 9525;
const PX_DXA = 15; // 1px = 15 dxa (twips)
// 项目符号 → w:numId（与 word/numbering.xml 中的 abstractNum 一一对应）
const BULLET_NUMS = { disc: 1, arrow: 2, check: 3, diamond: 4, square: 5, circle: 6, squareBold: 7, diamondOutline: 8, diamondDot: 9 };
const BULLET_GLYPHS = ['●', '▸', '✓', '◆', '■', '○', '▣', '◇', '❖'];
// 预设编号 → w:numId（10 起，与项目符号 1..9 区分）
const NUMBER_NUMS = Object.fromEntries(NUMBERING_STYLES.map((s, i) => [s.id, 10 + i]));

// 导出侧列表分组：与 numbering.js 的 computeNumbering 同口径——
// 连续同 key（样式 + listId）的段落属于同一个列表；非编号段、换样式、换 listId、
// 分节与表格边界都会断开分组。每组分配独立 numId 实例（仍指向同一 abstractNum），
// 于是 kdocs / 腾讯文档 / Word 在列表中断后都会从 1 重新计数，与编辑器内渲染一致。
// 固定 NUMBER_NUMS 保留作无映射时的兼容兜底。
const LIST_NUM_BASE = 100;
function assignListNumIds(doc) {
  const byPara = new Map();
  const groups = [];
  let lastKey = null, curId = null, next = LIST_NUM_BASE;
  const visit = (para) => {
    if (!isParaBlock(para)) return;
    const np = para.numPr;
    const style = np && NUMBERING_BY_ID[np.style] ? np.style : null;
    if (!style) { lastKey = null; curId = null; return; }
    const key = style + '|' + (np.listId || '');
    if (key !== lastKey) {
      curId = next++;
      groups.push({ numId: curId, style });
      lastKey = key;
    }
    byPara.set(para, curId);
  };
  for (const b of doc.body || []) {
    if (isParaBlock(b)) visit(b);
    else if (b.type === 'table') {
      // 表格内的列表与正文相互独立：进入 / 离开表格都断开分组
      lastKey = null; curId = null;
      for (const row of b.rows || []) for (const cell of row.cells || []) for (const p of cell.paras || []) visit(p);
      lastKey = null; curId = null;
    } else { lastKey = null; curId = null; }
  }
  return { byPara, groups };
}

function esc(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&apos;')
    .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '');
}

const headingPt = { heading1: 16, heading2: 14, heading3: 13 };

// ---------- 分节 / 页眉页脚 OOXML ----------
// props: { page:{w,h,orient}, margins:{...}, startPage }  refsXml: 该节的 header/footer 引用
function sectPrXml(doc, props, refsXml) {
  const p = (props && props.page) || doc.page || M.defaultPage();
  const m = (props && props.margins) || doc.margins || M.defaultMargins();
  const orient = p.orient === 'landscape' ? ' w:orient="landscape"' : '';
  const sz = `<w:pgSz w:w="${Math.round(p.w * PX_DXA)}" w:h="${Math.round(p.h * PX_DXA)}"${orient}/>`;
  // 缺省页眉/页脚距边界取 kdocs/WPS 空白文档值（851/992 twips），而非旧的 48px(720tw)。
  const defM = M.defaultMargins();
  const mar = `<w:pgMar w:top="${Math.round(m.top * PX_DXA)}" w:right="${Math.round(m.right * PX_DXA)}" w:bottom="${Math.round(m.bottom * PX_DXA)}" w:left="${Math.round(m.left * PX_DXA)}" w:header="${Math.round((m.header || defM.header) * PX_DXA)}" w:footer="${Math.round((m.footer || defM.footer) * PX_DXA)}" w:gutter="0"/>`;
  const start = props && props.startPage ? `<w:pgNumType w:start="${props.startPage}"/>` : '';
  return `<w:sectPr>${sz}${mar}${start}${refsXml || ''}</w:sectPr>`;
}

const HFR_ALIGN = { left: 'left', center: 'center', right: 'right', justify: 'both' };

// HF run 样式 → w:rPr
function hfRprXml(r) {
  const props = [];
  if (r.bold) props.push('<w:b/>');
  if (r.italic) props.push('<w:i/>');
  if (r.underline) props.push('<w:u w:val="single"/>');
  if (r.color) props.push(`<w:color w:val="${esc(String(r.color).replace('#', ''))}"/>`);
  if (r.size) props.push(`<w:sz w:val="${Math.round(r.size * 2)}"/><w:szCs w:val="${Math.round(r.size * 2)}"/>`);
  if (r.charSpacePt) props.push(`<w:spacing w:val="${Math.round(r.charSpacePt * 20)}"/>`);
  if (r.font) props.push(`<w:rFonts w:ascii="${esc(r.font)}" w:eastAsia="${esc(r.font)}" w:hAnsi="${esc(r.font)}"/>`);
  return props.length ? `<w:rPr>${props.join('')}</w:rPr>` : '';
}

// HF runs → 多个 w:p（'\n' 分段；ptab/pagefield/img 全量还原）
function hfParasXml(runs, cfg, kind, regImg) {
  const align = (cfg && cfg.align) || 'left';
  const border = !!(cfg && cfg.border);
  const paras = [[]];
  for (const r of runs || []) {
    if (r.t === 'text' && String(r.text).includes('\n')) {
      const parts = String(r.text).split('\n');
      parts.forEach((part, i) => {
        if (i > 0) paras.push([]);
        if (part) paras[paras.length - 1].push({ ...r, text: part });
      });
    } else paras[paras.length - 1].push(r);
  }
  let parasXml = paras.map((rs, i) => {
    let pPr = '';
    if (i === 0 && border) {
      const bd = kind === 'header' ? 'bottom' : 'top';
      const style = (cfg && cfg.borderStyle) || 'single';
      const color = ((cfg && cfg.borderColor) || '#999999').replace('#', '');
      const sz = Math.max(2, Math.min(96, Math.round((cfg && cfg.borderWidth ? cfg.borderWidth : 0.7) / (96 / 72) * 8)));
      pPr += `<w:pBdr><w:${bd} w:val="${esc(style)}" w:color="${esc(color)}" w:sz="${sz}" w:space="1"/></w:pBdr>`;
    }
    // 行距往返：倍数 → w:line=倍数*240 w:lineRule=auto；固定值 → w:line=磅*20 w:lineRule=exact
    const sp = [];
    if (cfg && cfg.lineRule === 'exact' && cfg.linePitchPt) {
      sp.push(`w:line="${Math.round(cfg.linePitchPt * 20)}" w:lineRule="exact"`);
    } else if (cfg && cfg.lineSpacing && cfg.lineSpacing !== 1) {
      sp.push(`w:line="${Math.round(cfg.lineSpacing * 240)}" w:lineRule="auto"`);
    }
    sp.push('w:before="0"', 'w:after="0"');
    pPr += `<w:spacing ${sp.join(' ')}/>`;
    // 段落缩进还原（paraInds 与分段对齐）
    const ind = cfg && cfg.paraInds && cfg.paraInds[i];
    if (ind && (ind.left || ind.right || ind.hang || ind.first)) {
      let attrs = '';
      if (ind.left) attrs += ` w:left="${Math.round(ind.left * 15)}"`;
      if (ind.right) attrs += ` w:right="${Math.round(ind.right * 15)}"`;
      if (ind.hang) attrs += ` w:hanging="${Math.round(ind.hang * 15)}"`;
      if (ind.first) attrs += ` w:firstLine="${Math.round(ind.first * 15)}"`;
      pPr += `<w:ind${attrs}/>`;
    }
    const j = HFR_ALIGN[align] || 'left';
    if (j !== 'left') pPr += `<w:jc w:val="${j}"/>`;
    const runsXml = rs.map(r => hfRunXml(r, regImg)).join('');
    return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runsXml}</w:p>`;
  }).join('');
  // 旧式独立页码配置（页码不在正文 runs 里）：补一个页码段落
  if (kind === 'footer' && cfg && cfg.pageNum && !(runs || []).some(r => r.t === 'pagefield' || r.t === 'totalfield')) {
    const j = HFR_ALIGN[align] || 'center';
    // 页码样式即格式：新样式键直接映射导出模板；旧文档残留的 pageNumFormat 仍生效
    const pnFmt = cfg.pageNumFormat || ({ pageNum: 'x', pageNumTotal: '第x页共y页' }[cfg.pageNumStyle] || 'x/y');
    parasXml += `<w:p><w:pPr><w:jc w:val="${j}"/></w:pPr>${pageNumXml(pnFmt)}</w:p>`;
  }
  return parasXml;
}

function hfRunXml(r, regImg) {
  if (r.t === 'ptab') return `<w:r><w:ptab w:relativeTo="margin" w:alignment="${esc(r.align || 'left')}" w:leader="none"/></w:r>`;
  if (r.t === 'pagefield' || r.t === 'totalfield') {
    const instr = r.t === 'pagefield' ? ' PAGE ' : ' NUMPAGES ';
    const rpr = hfRprXml(r.style || r);
    return `<w:r>${rpr}<w:fldChar w:fldCharType="begin"/></w:r><w:r>${rpr}<w:instrText xml:space="preserve">${instr}</w:instrText></w:r><w:r>${rpr}<w:fldChar w:fldCharType="end"/></w:r>`;
  }
  if (r.t === 'img') {
    const rid = regImg(r);
    if (!rid) return '';
    const cx = Math.round(r.width * PX_EMU), cy = Math.round(r.height * PX_EMU);
    const pic = `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="image"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>`;
    const rpr = hfRprXml(r);
    if (r.hfFloat) {
      const xOff = Math.round(r.hfFloat.x * PX_EMU), yOff = Math.round((r.hfFloat.y || 0) * PX_EMU);
      return `<w:r>${rpr}<w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>${xOff}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>${yOff}</wp:posOffset></wp:positionV><wp:extent cx="${cx}" cy="${cy}"/><wp:wrapNone/><wp:docPr id="1" name="Picture"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">${pic}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
    }
    return `<w:r>${rpr}<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="1" name="Picture"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">${pic}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  }
  if (r.t === 'text') return runToXml(r);
  return '';
}

// HF 变体 runs 取值
function hfRunsOf(cfg, variant) {
  if (!cfg) return [];
  if (variant === 'first') return cfg.firstRuns || [];
  if (variant === 'even') return cfg.evenRuns || [];
  return cfg.runs || [];
}

function pageNumXml(fmt) {
  const page = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
  const total = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';
  if (fmt === 'x') return page;
  if (fmt === '第x页共y页') return `<w:r><w:t xml:space="preserve">第 </w:t></w:r>${page}<w:r><w:t xml:space="preserve"> 页 共 </w:t></w:r>${total}<w:r><w:t xml:space="preserve"> 页</w:t></w:r>`;
  return `${page}<w:r><w:t xml:space="preserve"> / </w:t></w:r>${total}`;
}
// 突出显示色 → Word w:highlight 标准名（不在表内的色值走 w:shd 填充）
const HL_NAME = {
  'FFFF00': 'yellow', '00FF00': 'green', '008000': 'darkGreen', '00FFFF': 'cyan', 'FF00FF': 'magenta',
  '0000FF': 'blue', 'FF0000': 'red', '000080': 'darkBlue', '008080': 'darkCyan',
  '808080': 'darkGray', 'C0C0C0': 'lightGray', '000000': 'black', 'FFFFFF': 'white',
  '800080': 'darkMagenta', '800000': 'darkRed', '808000': 'darkYellow',
};
const headingAlignDefault = { heading1: 'center', heading2: 'left', heading3: 'left' };

// ---------- run → w:r ----------
function runToXml(r) {
  if (r.t === 'pagebreak') return '<w:r><w:br w:type="page"/></w:r>';
  if (r.t === 'ptab') return `<w:r><w:ptab w:relativeTo="margin" w:alignment="${esc(r.align || 'left')}" w:leader="${esc(r.leader || 'none')}"/></w:r>`;
  if (r.t === 'img') return ''; // 图片在段落层处理
  if (r.t === 'fnref') {
    // 往返时按 kind 写回正确元素：尾注引用必须是 w:endnoteReference，
    // 否则 Word/kdocs 会把尾注误认成脚注（旧实现两类都写成 footnoteReference）。
    const kind = r.kind === 'endnote' ? 'endnote' : 'footnote';
    const tag = kind === 'endnote' ? 'endnoteReference' : 'footnoteReference';
    const id = parseInt(String(r.fid || '').replace(/^(fn|en)/, '')) || 1;
    return `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${tag} w:id="${id}"/></w:r>`;
  }
  if (!r.text) return '';
  const props = [];
  if (r.bold) props.push('<w:b/>');
  if (r.italic) props.push('<w:i/>');
  if (r.underline) props.push('<w:u w:val="single"/>');
  if (r.strike) props.push('<w:strike/>');
  if (r.vertAlign === 'super') props.push('<w:vertAlign w:val="superscript"/>');
  else if (r.vertAlign === 'sub') props.push('<w:vertAlign w:val="subscript"/>');
  if (r.color) props.push(`<w:color w:val="${esc(r.color.replace('#', ''))}"/>`);
  if (r.hl) {
    const hname = HL_NAME[String(r.hl).toUpperCase()];
    if (hname) props.push(`<w:highlight w:val="${hname}"/>`);
    else props.push(`<w:shd w:val="clear" w:color="auto" w:fill="${String(r.hl).replace('#', '').toUpperCase()}"/>`);
  }
  if (r.size) props.push(`<w:sz w:val="${Math.round(r.size * 2)}"/><w:szCs w:val="${Math.round(r.size * 2)}"/>`);
  if (r.charSpacePt) props.push(`<w:spacing w:val="${Math.round(r.charSpacePt * 20)}"/>`);
  if (r.font) props.push(`<w:rFonts w:ascii="${esc(r.font)}" w:eastAsia="${esc(r.font)}" w:hAnsi="${esc(r.font)}"/>`);
  const rpr = props.length ? `<w:rPr>${props.join('')}</w:rPr>` : '';
  let out = '';
  // 按 \n 拆成多段 w:t
  const parts = String(r.text).split('\n');
  parts.forEach((p, idx) => {
    out += `<w:r>${rpr}<w:t xml:space="preserve">${esc(p)}</w:t></w:r>`;
    if (idx < parts.length - 1) out += '<w:r><w:br/></w:r>';
  });
  return out;
}

// ---------- 段落 → w:p ----------
function paraToXml(para, doc, listNumIds) {
  const pPr = [];
  if (para.type && para.type.startsWith('heading')) {
    pPr.push(`<w:pStyle w:val="Heading${para.type.slice(-1)}"/>`);
  }
  if (para.numPr && NUMBERING_BY_ID[para.numPr.style]) {
    const lv = Math.max(0, Math.min(para.numPr.level || 0, 2));
    const nid = (listNumIds && listNumIds.get(para)) || NUMBER_NUMS[para.numPr.style];
    pPr.push(`<w:numPr><w:ilvl w:val="${lv}"/><w:numId w:val="${nid}"/></w:numPr>`);
  } else if (para.bullet && BULLET_NUMS[para.bullet]) {
    pPr.push(`<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${BULLET_NUMS[para.bullet]}"/></w:numPr>`);
  }
  if (para.breakBefore) pPr.push('<w:pageBreakBefore/>');
  // 段落底纹与边框（导入→再导出时保留 kdocs 的灰底右边框段落）
  if (para.shade) pPr.push(`<w:shd w:val="clear" w:color="auto" w:fill="${String(para.shade).replace('#', '').toUpperCase()}"/>`);
  if (para.borders) {
    const edges = [];
    for (const side of ['top', 'left', 'bottom', 'right']) {
      const b = para.borders[side];
      if (!b) continue;
      const space = b.space != null ? Math.round(b.space * 0.75) : 4;
      edges.push(`<w:${side} w:val="single" w:sz="${Math.round((b.w || 0.75) * 6)}" w:space="${space}" w:color="${b.color ? String(b.color).replace('#', '') : 'auto'}"/>`);
    }
    if (edges.length) pPr.push(`<w:pBdr>${edges.join('')}</w:pBdr>`);
  }
  const j = para.align === 'justify' ? 'both' : para.align;
  if (j && j !== 'left') pPr.push(`<w:jc w:val="${esc(j)}"/>`);
  {
    // 缩进：字符缩进 + 段级左/右缩进 + 悬挂（px→dxa）
    const indAttrs = [];
    const pxToDxa = (v) => Math.round(v * PX_DXA);
    if (para.indLeftPx) indAttrs.push(`w:left="${pxToDxa(para.indLeftPx)}"`);
    if (para.indRightPx) indAttrs.push(`w:right="${pxToDxa(para.indRightPx)}"`);
    if (para.indHangPx) indAttrs.push(`w:hanging="${pxToDxa(para.indHangPx)}"`);
    if (para.indFirstPx) indAttrs.push(`w:firstLine="${pxToDxa(para.indFirstPx)}"`);
    else if (para.indent) indAttrs.push(`w:firstLine="${Math.round(para.indent * 16 * PX_DXA)}"`);
    if (indAttrs.length) pPr.push(`<w:ind ${indAttrs.join(' ')}/>`);
  }
  const spacing = [];
  if (para.lineRule === 'exact' && para.linePitchPt) spacing.push(`w:line="${Math.round(para.linePitchPt * 20)}" w:lineRule="exact"`);
  else if (para.lineSpacing && para.lineSpacing !== 1) spacing.push(`w:line="${Math.round(para.lineSpacing * 240)}" w:lineRule="auto"`);
  if (para.spaceBefore) spacing.push(`w:before="${Math.round(para.spaceBefore * 20)}"`);
  if (para.spaceAfter) spacing.push(`w:after="${Math.round(para.spaceAfter * 20)}"`);
  if (spacing.length) pPr.push(`<w:spacing ${spacing.join(' ')}/>`);

  let runsXml = '';
  for (const r of para.runs) {
    if (r.t === 'text') {
      // 标题默认加粗
      const r2 = Object.assign({}, r);
      if (para.type && para.type.startsWith('heading')) r2.bold = true;
      runsXml += runToXml(r2);
    } else {
      runsXml += runToXml(r);
    }
  }
  const bm = bookmarkXmlOf(para);
  return `<w:p>${pPr.length ? `<w:pPr>${pPr.join('')}</w:pPr>` : ''}${bm.start}${tocRunsXmlOf(para, runsXml)}${bm.end}</w:p>`;
}

// 目录往返：目录项的文档内链接锚点用 w:hyperlink w:anchor 包住 runs；
// 目标标题段用 w:bookmarkStart/End 保留书签，否则导出后目录跳转失效。
// 两条导出路径（普通 / 含图）都要用，paraWithImages 重建 <w:p> 时最容易漏。
function bookmarkXmlOf(para) {
  return {
    start: (para.bookmarks || []).map((n, i) =>
      `<w:bookmarkStart w:id="${para.uid + i}" w:name="${esc(n)}"/>`).join(''),
    end: (para.bookmarks || []).map((_, i) =>
      `<w:bookmarkEnd w:id="${para.uid + i}"/>`).join(''),
  };
}
function tocRunsXmlOf(para, runsXml) {
  return para.tocAnchor
    ? `<w:hyperlink w:anchor="${esc(para.tocAnchor)}">${runsXml}</w:hyperlink>`
    : runsXml;
}

// ---------- 表格 → w:tbl ----------
// 按网格生成一行 tc：跨行合并的起始格带 vMerge restart，其余行补 vMerge 延续格
function rowCellsXml(tb, rowIdx, cellXmlOf) {
  const grid = TO.buildGrid(tb);
  const r = grid[rowIdx] || [];
  const nCols = tb.colWidths.length;
  let out = '';
  for (let c = 0; c < nCols; ) {
    const g = r[c];
    if (!g) { c++; continue; }
    const cell = g.cell;
    const cs = cell.colSpan || 1, rs = cell.rowSpan || 1;
    if (g.startRow === rowIdx) {
      let w = 0;
      for (let k = 0; k < cs; k++) w += tb.colWidths[c + k] || 80;
      let tcPr = '';
      if (cs > 1) tcPr += `<w:gridSpan w:val="${cs}"/>`;
      if (rs > 1) tcPr += '<w:vMerge w:val="restart"/>';
      if (cell.valign === 'middle') tcPr += '<w:vAlign w:val="center"/>';
      else if (cell.valign === 'bottom' || cell.valign === 'top') tcPr += `<w:vAlign w:val="${cell.valign}"/>`;
      tcPr += `<w:tcW w:w="${Math.round(w * PX_DXA)}" w:type="dxa"/>`;
      if (cell.shade) tcPr += `<w:shd w:val="clear" w:color="auto" w:fill="${String(cell.shade).replace('#', '').toUpperCase()}"/>`;
      out += `<w:tc><w:tcPr>${tcPr}</w:tcPr>${cellXmlOf(cell) || '<w:p/>'}</w:tc>`;
    } else {
      // 跨行合并延续格（被上方 restart 覆盖）
      out += `<w:tc><w:tcPr>${cs > 1 ? `<w:gridSpan w:val="${cs}"/>` : ''}<w:vMerge/><w:tcW w:w="0" w:type="dxa"/></w:tcPr><w:p/></w:tc>`;
    }
    c += cs;
  }
  return out;
}

// 表格整体对齐（导入自 w:tblPr/w:jc）导出时写回，避免导入→导出往返丢失居中。
function tblAlignXmlOf(tb) {
  const a = (tb as any).align;
  return a === 'center' || a === 'right' ? `<w:jc w:val="${a}"/>` : '';
}

function tableToXml(tb, listNumIds) {
  const grid = tb.colWidths.map(w => `<w:gridCol w:w="${Math.round(w * PX_DXA)}"/>`).join('');
  const borders = '<w:tblBorders>' +
    ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(s => `<w:${s} w:val="single" w:sz="4" w:color="000000"/>`).join('') +
    '</w:tblBorders>';
  let rowsXml = '';
  for (let ri = 0; ri < tb.rows.length; ri++) {
    const cellsXml = rowCellsXml(tb, ri, (cell) => {
      const parasXml = cell.paras.map(p => paraToXml(p, null, listNumIds)).join('');
      return parasXml;
    });
    rowsXml += `<w:tr>${cellsXml}</w:tr>`;
  }
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>${tblAlignXmlOf(tb)}${borders}</w:tblPr><w:tblGrid>${grid}</w:tblGrid>${rowsXml}</w:tbl>`;
}

function cellWidthOf(tb, cells, cell) {
  let start = 0;
  for (const c of cells) {
    if (c === cell) break;
    start += c.colSpan || 1;
  }
  let w = 0;
  for (let i = start; i < start + (cell.colSpan || 1); i++) w += tb.colWidths[i] || 80;
  return w;
}

// ---------- 主导出 ----------
// 只生成 Blob，不触发下载；供保存回调、外部系统上传等场景复用。
export async function buildDocxBlob(doc) {
  const zip = new JSZip();
  const images = []; // {src(dataURL), rid, ext}
  let fnId = 1;
  const fnXmlList = [];
  let enId = 1;
  const enXmlList = [];

  // 收集图片 + 脚注
  const walkParas = (paras) => {
    for (const p of paras) {
      for (let i = 0; i < p.runs.length; i++) {
        const r = p.runs[i];
        if (r.t === 'img') {
          const ext = (r.src.match(/data:image\/(\w+)/) || [])[1] || 'png';
          const rid = `rIdImg${images.length + 1}`;
          images.push({ src: r.src, rid, ext });
          r._rid = rid;
          r._ext = ext;
        }
      }
    }
  };
  for (const b of doc.body) {
    if (isParaBlock(b)) walkParas([b]);
    else if (b.type === 'table') for (const row of b.rows) for (const cell of row.cells) walkParas(cell.paras);
  }
  for (const [fid, fn] of Object.entries(doc.footnotes)) {
    if (fid.startsWith('en')) {
      const n = parseInt(fid.replace('en', '')) || enId;
      enId = Math.max(enId, n) + 1;
      enXmlList.push({ id: n, runs: (fn as any).runs });
      continue;
    }
    const n = parseInt(fid.replace('fn', '')) || fnId;
    fnId = Math.max(fnId, n) + 1;
    fnXmlList.push({ id: n, runs: (fn as any).runs });
  }

  // document.xml
  // —— 按节解析生效的页眉页脚，去重后生成 part 文件与 sectPr 引用 ——
  const secs = M.splitSections(doc);
  const hfResolved = secs.map(s => M.sectionHF(doc, s));
  const sectIdxOf = new Map();
  {
    let bi = 0;
    for (const b of doc.body) if (b.type === 'sectbreak') sectIdxOf.set(b.uid, bi++);
  }
  // HF 图片注册（与正文图片共用 media 表）
  const regHFImg = (r) => {
    if (!r._rid) {
      const ext = (r.src.match(/data:image\/(\w+)/) || [])[1] || 'png';
      const rid = `rIdImg${images.length + 1}`;
      images.push({ src: r.src, rid, ext });
      r._rid = rid;
    }
    return r._rid;
  };
  // part 注册：相同 (kind/align/border/runs) 复用同一 part 文件
  const hfPartKeys = new Map();
  const hfPartsOut = [];
  const hfRefPart = (cfg, kind, variant) => {
    if (!cfg || !cfg.show) return null;
    const runs = hfRunsOf(cfg, variant);
    const key = JSON.stringify([kind, cfg.align || 'left', !!cfg.border, runs]);
    if (hfPartKeys.has(key)) return hfPartKeys.get(key);
    const seq = hfPartsOut.length + 1;
    const file = `${kind}${seq}.xml`;
    const rid = 'rId' + (kind === 'header' ? 'H' : 'F') + seq;
    const root = kind === 'header' ? 'hdr' : 'ftr';
    const imgRids = new Set();
    for (const r of runs) if (r.t === 'img') { const rid2 = regHFImg(r); if (rid2) imgRids.add(rid2); }
    const xml = XML_HEAD + `<w:${root} xmlns:w="${WNS}" xmlns:r="${RNS}" xmlns:a="${ANSI}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">${hfParasXml(runs, cfg, kind, regHFImg)}</w:${root}>`;
    const entry = { kind, file, rid, xml, imgRids };
    hfPartKeys.set(key, entry);
    hfPartsOut.push(entry);
    return entry;
  };
  const refsFor = (hf, kind) => {
    const cfg = hf && hf[kind];
    const base = hfRefPart(cfg, kind, 'default');
    if (!base) return '';
    let xml = `<w:${kind}Reference w:type="default" r:id="${base.rid}"/>`;
    if (cfg.differentFirst) {
      const p = hfRefPart(cfg, kind, 'first');
      if (p) xml += `<w:${kind}Reference w:type="first" r:id="${p.rid}"/>`;
    }
    if (cfg.differentOddEven) {
      const p = hfRefPart(cfg, kind, 'even');
      if (p) xml += `<w:${kind}Reference w:type="even" r:id="${p.rid}"/>`;
    }
    return xml;
  };
  const secRefsXml = (secIdx) => {
    const hf = hfResolved[secIdx] || {};
    return refsFor(hf, 'header') + refsFor(hf, 'footer');
  };

  const blockXml = (b, paraFn, tableFn) => {
    if (isParaBlock(b)) return paraFn(b);
    if (b.type === 'table') return tableFn(b);
    if (b.type === 'pagebreak') return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
    if (b.type === 'sectbreak') {
      const idx = sectIdxOf.get(b.uid);
      return `<w:p><w:pPr>${sectPrXml(doc, b, secRefsXml(idx))}</w:pPr></w:p>`;
    }
    return '';
  };
  // 列表段 → 独立 numId（与编辑器 computeNumbering 同口径，中断后从 1 重启）
  const { byPara: listNumIds, groups: listGroups } = assignListNumIds(doc);
  const bodyXml = doc.body.map(b => blockXml(b, (p) => paraToXml(p, doc, listNumIds), (t) => tableToXml(t, listNumIds))).join('');

  const sectPr = sectPrXml(doc, doc.sectPr || { page: doc.page, margins: doc.margins }, secRefsXml(secs.length - 1));

  const documentXml = XML_HEAD +
`<w:document xmlns:w="${WNS}" xmlns:r="${RNS}" xmlns:a="${ANSI}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body>${bodyXml}${sectPr}</w:body></w:document>`;
  zip.file('word/document.xml', documentXml);

  // styles.xml（标题样式）
  const headingStyle = (id?: any, name?: any, sizePt?: any, bold?: any) => `<w:style w:type="paragraph" w:styleId="Heading${id}">
  <w:name w:val="heading ${id}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>
  <w:pPr><w:keepNext/><w:outlineLvl w:val="${id - 1}"/></w:pPr>
  <w:rPr><w:b w:val="${bold ? 1 : 0}"/><w:sz w:val="${sizePt * 2}"/><w:szCs w:val="${sizePt * 2}"/></w:rPr>
</w:style>`;
  const stylesXml = XML_HEAD +
`<w:styles xmlns:w="${WNS}">
<w:docDefaults><w:rPrDefault><w:rPr>
<w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/>
<w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="en-US" w:eastAsia="zh-CN"/>
</w:rPr></w:rPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
${headingStyle(1, 16, 1)}${headingStyle(2, 14, 1)}${headingStyle(3, 13, 1)}
</w:styles>`;
  zip.file('word/styles.xml', stylesXml);
  // 项目符号编号定义（1..9）+ 预设编号定义（10..，与 BULLET_NUMS / NUMBER_NUMS 对应）
  const bulletAbstract = BULLET_GLYPHS.map((g, i) =>
    `<w:abstractNum w:abstractNumId="${i}"><w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0">` +
    `<w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${esc(g)}"/>` +
    `<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${(i + 1) * 420}" w:hanging="360"/></w:pPr>` +
    `<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="宋体"/></w:rPr></w:lvl></w:abstractNum>`).join('');
  const numberAbstract = NUMBERING_STYLES.map((s, si) => {
    const levels = s.word.map((w, i) =>
      `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="${w.fmt}"/>` +
      `<w:lvlText w:val="${esc(w.text)}"/><w:suff w:val="${(w as any).suff || 'tab'}"/>` +
      `<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${(i + 1) * 420}" w:hanging="360"/></w:pPr>` +
      `<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:eastAsia="宋体"/></w:rPr></w:lvl>`).join('');
    return `<w:abstractNum w:abstractNumId="${BULLET_GLYPHS.length + si}">` +
      `<w:multiLevelType w:val="multilevel"/>${levels}</w:abstractNum>`;
  }).join('');
  const abstractXml = bulletAbstract + numberAbstract;
  const fixedNumsXml = Object.entries({ ...BULLET_NUMS, ...NUMBER_NUMS }).map(([, id], i) =>
    `<w:num w:numId="${id}"><w:abstractNumId w:val="${i}"/></w:num>`).join('');
  // 每个列表段一个独立 numId 实例，指向同一 abstractNum；各级 startOverride 强制从 1 起
  const listNumsXml = listGroups.map(g => {
    const ai = BULLET_GLYPHS.length + NUMBERING_STYLES.findIndex(s => s.id === g.style);
    const overrides = NUMBERING_BY_ID[g.style].word.map((_, lv) =>
      `<w:lvlOverride w:ilvl="${lv}"><w:startOverride w:val="1"/></w:lvlOverride>`).join('');
    return `<w:num w:numId="${g.numId}"><w:abstractNumId w:val="${ai}"/>${overrides}</w:num>`;
  }).join('');
  const numsXml = fixedNumsXml + listNumsXml;
  zip.file('word/numbering.xml', XML_HEAD +
    `<w:numbering xmlns:w="${WNS}">${abstractXml}${numsXml}</w:numbering>`);

  // 图片文件
  if (images.length) {
    for (const img of images) {
      const b64 = img.src.split(',')[1];
      zip.file(`word/media/image_${img.rid}.${img.ext}`, b64, { base64: true });
    }
  }

  // 内联图片的 w:drawing 生成（替换 document.xml 中的占位——上面 runToXml 对 img 返回空，这里重新处理）
  // 做法：重新遍历生成 document.xml 中的 drawing
  const drawingOf = (r) => {
    if (!r._rid) return '';
    const cx = Math.round(r.width * PX_EMU), cy = Math.round(r.height * PX_EMU);
    return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="1" name="Picture"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name="image"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${r._rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
  };
  if (images.length) {
    const bodyXml2 = doc.body.map(b => blockXml(b, (p) => paraWithImages(p, doc, drawingOf, listNumIds), (t) => tableWithImages(t, drawingOf, listNumIds))).join('');
    zip.file('word/document.xml', XML_HEAD +
      `<w:document xmlns:w="${WNS}" xmlns:r="${RNS}" xmlns:a="${ANSI}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><w:body>${bodyXml2}${sectPr}</w:body></w:document>`);
  }

  // 页眉页脚 part 文件（按节去重生成；含 part 级图片关系）
  for (const p of hfPartsOut) {
    zip.file('word/' + p.file, p.xml);
    if (p.imgRids.size) {
      const rels = [...p.imgRids].map(rid2 => {
        const img = images.find(i => i.rid === rid2);
        return `<Relationship Id="${rid2}" Type="${RNS}/image" Target="media/image_${rid2}.${img ? img.ext : 'png'}"/>`;
      }).join('');
      zip.file(`word/_rels/${p.file}.rels`, XML_HEAD + `<Relationships xmlns="${RPR_NS}">${rels}</Relationships>`);
    }
  }
  // settings.xml：奇偶页不同
  const oddEven = hfResolved.some(h => (h.header && h.header.differentOddEven) || (h.footer && h.footer.differentOddEven));
  zip.file('word/settings.xml', XML_HEAD +
    `<w:settings xmlns:w="${WNS}">${oddEven ? '<w:evenAndOddHeaders/>' : ''}</w:settings>`);

  // 脚注
  if (fnXmlList.length) {
    const fnBody = `<w:footnote w:type="separator"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>
<w:footnote w:type="continuationSeparator"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>` +
      fnXmlList.map(fn => `<w:footnote w:id="${fn.id}"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>${fn.runs.map(r => runToXml(Object.assign({}, r, { text: ' ' + (r.text || '') }))).join('')}</w:p></w:footnote>`).join('');
    zip.file('word/footnotes.xml', XML_HEAD + `<w:footnotes xmlns:w="${WNS}">${fnBody}</w:footnotes>`);
  }
  // 尾注：w:endnoteReference 必须关联 endnotes.xml，否则 Word 打开会报关系缺失
  if (enXmlList.length) {
    const enBody = `<w:endnote w:type="separator"><w:p><w:r><w:separator/></w:r></w:p></w:endnote>
 <w:endnote w:type="continuationSeparator"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>` +
      enXmlList.map(en => `<w:endnote w:id="${en.id}"><w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteRef/></w:r>${en.runs.map(r => runToXml(Object.assign({}, r, { text: ' ' + (r.text || '') }))).join('')}</w:p></w:endnote>`).join('');
    zip.file('word/endnotes.xml', XML_HEAD + `<w:endnotes xmlns:w="${WNS}">${enBody}</w:endnotes>`);
  }

  // 关系
  const imgRels = images.map(img => `<Relationship Id="${img.rid}" Type="${RNS}/image" Target="media/image_${img.rid}.${img.ext}"/>`).join('');
  const hfRels = hfPartsOut.map(p => `<Relationship Id="${p.rid}" Type="${RNS}/${p.kind}" Target="${p.file}"/>`).join('');
  const docRels = XML_HEAD +
`<Relationships xmlns="${RPR_NS}">
<Relationship Id="rId1" Type="${RNS}/styles" Target="styles.xml"/>
<Relationship Id="rIdS1" Type="${RNS}/settings" Target="settings.xml"/>
<Relationship Id="rIdNum" Type="${RNS}/numbering" Target="numbering.xml"/>
${hfRels}
${fnXmlList.length ? `<Relationship Id="rIdFN" Type="${RNS}/footnotes" Target="footnotes.xml"/>` : ''}
${enXmlList.length ? `<Relationship Id="rIdEN" Type="${RNS}/endnotes" Target="endnotes.xml"/>` : ''}
${imgRels}
</Relationships>`;
  zip.file('word/_rels/document.xml.rels', docRels);
  zip.file('_rels/.rels', XML_HEAD +
`<Relationships xmlns="${RPR_NS}">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`);

// sectPr 中 header/footer 引用始终写出（Word 容忍未使用的关系）
  const hfOverrides = hfPartsOut.map(p => `<Override PartName="/word/${p.file}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${p.kind}+xml"/>`).join('');
  zip.file('[Content_Types].xml', XML_HEAD +
`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
${images.length ? `<Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="gif" ContentType="image/gif"/>` : ''}
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
${hfOverrides}
${fnXmlList.length ? `<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>` : ''}
${enXmlList.length ? `<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>` : ''}
</Types>`);

  return await zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
}

// 兼容原有 API：默认仍触发浏览器下载，并返回同一个 Blob（此前不返回，导致
// createKwebDoc.exportDocx() 拿不到附件内容）。opts.download === false 时仅生成 Blob。
export async function exportDocx(doc, opts: any = {}) {
  const blob = await buildDocxBlob(doc)
  if (opts.download !== false && typeof document !== 'undefined') {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = (doc.title || '未命名文档') + '.docx';
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 3000);
  }
  return blob
}

function paraWithImages(para, doc, drawingOf, listNumIds) {
  let xml = paraToXml(para, doc, listNumIds);
  // 把 img run 的 drawing 插进去：重新生成
  const pPrMatch = xml.match(/^<w:p>(<w:pPr>.*?<\/w:pPr>)?/);
  let pPr = pPrMatch && pPrMatch[1] ? pPrMatch[1] : '';
  const runs = [];
  for (const r of para.runs) {
    if (r.t === 'img') runs.push(drawingOf(r));
    else if (r.t === 'text') {
      const r2 = Object.assign({}, r);
      if (para.type && para.type.startsWith('heading')) r2.bold = true;
      runs.push(runToXml(r2));
    } else runs.push(runToXml(r));
  }
  const bm = bookmarkXmlOf(para);
  return `<w:p>${pPr}${bm.start}${tocRunsXmlOf(para, runs.join(''))}${bm.end}</w:p>`;
}

function tableWithImages(tb, drawingOf, listNumIds) {
  const grid = tb.colWidths.map(w => `<w:gridCol w:w="${Math.round(w * PX_DXA)}"/>`).join('');
  const borders = '<w:tblBorders>' +
    ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(s => `<w:${s} w:val="single" w:sz="4" w:color="000000"/>`).join('') +
    '</w:tblBorders>';
  let rowsXml = '';
  for (let ri = 0; ri < tb.rows.length; ri++) {
    const cellsXml = rowCellsXml(tb, ri, (cell) =>
      cell.paras.map(p => paraWithImages(p, null, drawingOf, listNumIds)).join('')
    );
    rowsXml += `<w:tr>${cellsXml}</w:tr>`;
  }
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>${tblAlignXmlOf(tb)}${borders}</w:tblPr><w:tblGrid>${grid}</w:tblGrid>${rowsXml}</w:tbl>`;
}
