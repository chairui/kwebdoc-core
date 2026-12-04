// ============================================================
// kwebdoc 排版引擎
// 度量缓存 + 原子化断行（中英混排/避头尾）+ 分页 + 表格 + 脚注
// 与 kdocs 同路线：隐藏 canvas 只做文本度量
// ============================================================
import { paraText, isParaBlock, splitSections, sectionGeom, sectionHF, newRun, pageNumDigits } from './model.ts';
import { computeNumbering, NUMBERING_BY_ID } from './numbering.ts';

// 度量 canvas 惰性创建：保证 core 在 SSR / Node 环境下可直接 import
let _measureCtx = null;
function measureCtx() {
  if (_measureCtx) return _measureCtx;
  if (typeof document === 'undefined') return null;
  const canvas = document.createElement('canvas');
  canvas.className = 'measure-canvas';
  _measureCtx = canvas.getContext('2d');
  return _measureCtx;
}

const DEFAULT_FONT = '宋体, SimSun, serif';
// kdocs/WPS 空白文档 Normal 样式缺省字号 = 五号 10.5pt：
//   工具栏字号框 input.value="五号"；doc.defFontSize()=210（twips/15=14px=10.5pt）；
//   Normal.chpx.def.font_size_normal=200（西文 10pt）。
// 旧值 12pt（小四）会让空白文档正文比 kdocs 大一号。此值只作 run.size=null 的
// 排版兜底（导入 DOCX 显式 w:sz 不受影响），并与 editor.ts DEF_PT 保持一致。
const BASE_SIZE = 10.5;        // pt（正文五号 10.5pt）
export const HF_BASE_PT = 9;   // pt（页眉/页脚默认字号：小五 9pt）
export const PT2PX = 96 / 72;         // 1pt = 1.333px
// kdocs/WPS 空白文档缺省页眉/页脚距边界（见 model.ts defaultMargins 取证）：
//   页眉 851tw≈56.73px、页脚 992tw≈66.13px。旧值 720tw=48px 是 Word 美式缺省，
//   会让「未显式写 pgMar/@w:header|footer」的文档编辑区虚框高 48px 而非 ≈39/30px。
export const HF_DEFAULT_HEADER_MARGIN = 851 / 15;
export const HF_DEFAULT_FOOTER_MARGIN = 992 / 15;
export const HF_DEFAULT_MARGIN = HF_DEFAULT_HEADER_MARGIN; // 兼容旧引用
// 页眉文字顶格起点（页内 px，SVG 基线锚点用）：Word/kdocs 语义 = 页眉距顶边距
// （header margin，如 1.5cm≈57px）。编辑域虚框仍从页面最上沿开始，但文字落在
// 页眉边距处——与退出后渲染同一函数，保证进出编辑态零偏差
export const HF_TEXT_TOP = 6;   // 仅作下限兜底（无页眉边距配置时）
export function hfHeaderTop(m) {
  return Math.max(HF_TEXT_TOP, (m && m.header) || HF_DEFAULT_HEADER_MARGIN);
}
export function hfFooterMargin(m) {
  return Math.max(24, (m && m.footer) || HF_DEFAULT_FOOTER_MARGIN);
}
// 分割线与文字的间隙（px）：期望分割线紧贴文字内容（kdocs 红线效果），只留细缝
export const HF_DIVIDER_GAP = 4;
// 页眉页码行高（px）：页码按「浮层」绘制在分割线上方（不占排版行），仅作定位口径参考
export const HF_PN_LINE_H = HF_BASE_PT * PT2PX + 4;

// 分割线 y：紧贴末行文字的墨迹底。墨迹底 ≈ 基线(_asc) + 0.12*行盒高（CJK 字面下沿），
// 再加 HF_DIVIDER_GAP 细缝——不能用「行盒底 + 间隔」（行距里的 leading 会被算进去，空隙过大）
export function hfDividerYAt(lastLineTop, lastLine) {
  const h = lastLine.height || 20;
  // fallback 与 render.js 的基线回退（h*0.82）保持同一口径，保证编辑态/非编辑态一致
  const asc = lastLine._asc != null ? lastLine._asc : h * 0.82;
  return lastLineTop + asc + h * 0.12 + HF_DIVIDER_GAP;
}

// 注意：四个「页边距角标」是固定的纸张几何标记，只由纸张宽高 + 四边页边距
// （m.left/right/top/bottom）决定，与页眉/页脚内容、分割线、headLines/footLines、
// 编辑增删行完全无关。实现见 render.ts 的 renderHFRangeGuides()，
// 排版层不提供任何「跟随页眉内容」的辅助函数。
// hfHeaderTop()/hfFooterMargin() 仅用于页眉/页脚文字自身的定位，勿与角标混用。

// ---------- 字体解析 ----------
export function runFont(r) { return r.font || DEFAULT_FONT; }
// 上标/下标：字形缩小到 65%，行高由段落中的正文字号决定（这里缩小后
// maxSz 自然取正文 run，不会被上下标撑高）。
export const SUPER_SUB_SCALE = 0.65;
export function runSizePx(r, defaultPt) {
  const base = (r.size || defaultPt) * PT2PX;
  return r.vertAlign === 'super' || r.vertAlign === 'sub' ? base * SUPER_SUB_SCALE : base;
}

// ---------- 度量缓存 ----------
const widthCache = new Map();
// 常见中文字体 → 跨平台回退链（canvas 与 SVG 共用，保证度量与渲染一致）
const FONT_STACKS = {
  '宋体': 'SimSun,"Songti SC",STSong,serif',
  '新宋体': 'NSimSun,"Songti SC",serif',
  '黑体': 'SimHei,"Heiti SC","PingFang SC",sans-serif',
  '楷体': 'KaiTi,"Kaiti SC",STKaiti,serif',
  '楷体_GB2312': 'KaiTi,"Kaiti SC",STKaiti,serif',
  '仿宋': 'FangSong,"STFangsong",serif',
  '仿宋_GB2312': 'FangSong,"STFangsong",serif',
  '方正小标宋简体': '"Songti SC","STZhongsong",SimSun,serif',
  '方正小标宋_GBK': '"Songti SC","STZhongsong",SimSun,serif',
  '华文中宋': '"STZhongsong","Songti SC",SimSun,serif',
  '华文仿宋': '"STFangsong",FangSong,serif',
  '华文楷体': '"STKaiti","Kaiti SC",serif',
  '华文宋体': '"STSong","Songti SC",serif',
  '微软雅黑': '"Microsoft YaHei","PingFang SC",sans-serif',
  '等线': 'DengXian,"PingFang SC",sans-serif',
  '幼圆': 'YouYuan,"Yuanti SC",sans-serif'
};
// 解析为完整回退链：canvas 度量与 SVG 渲染必须用同一串
export function resolveFontFamily(fam) {
  const f = (fam || '').split(',')[0].trim().replace(/^["']|["']$/g, '');
  if (!f) return 'SimSun,"Songti SC",serif';
  if (FONT_STACKS[f]) return FONT_STACKS[f];
  if (/[\u4e00-\u9fff]/.test(f)) return `"${f}",SimSun,"Songti SC",serif`;
  return `${f},serif`;
}
export function measureText(text?: any, fontPx?: any, bold?: any, italic?: any, fontFamily?: any, charPx?: any) {
  const fam = resolveFontFamily(fontFamily);
  const cs = charPx ? Math.round(charPx * 100) / 100 : 0;
  const key = fontPx + '|' + (bold ? 1 : 0) + (italic ? 1 : 0) + '|' + fam + '|' + cs + '|' + text;
  let w = widthCache.get(key);
  if (w !== undefined) return w;
  const mctx = measureCtx();
  if (!mctx) {
    w = [...text].reduce((n, ch) => n + (/[\u4e00-\u9fff]/.test(ch) ? fontPx : fontPx * 0.55), 0) + cs * [...text].length;
  } else {
    mctx.font = (italic ? 'italic ' : '') + (bold ? 'bold ' : '') + fontPx + 'px ' + fam;
    w = mctx.measureText(text).width + cs * [...text].length;
  }
  if (widthCache.size > 200000) widthCache.clear();
  widthCache.set(key, w);
  return w;
}
export function clearMeasureCache() { widthCache.clear(); }

// 编号标记占宽：按实际文本测量，多级编号按层级再留出缩进
function numberMarkerGap(para, fontPx) {
  const text = para.numPr && para._numText;
  if (!text) return 0;
  const style = NUMBERING_BY_ID[para.numPr.style];
  const level = para._numLevel || 0;
  return Math.max(22, measureText(text + ' ', fontPx || 16, false, false, null) + 6)
    + level * ((style && style.indent) || 8);
}
function markerGapOf(para, fontPx, first) {
  if (!first) return 0;
  if (para.bullet) return 14;
  return numberMarkerGap(para, fontPx);
}

// 字形墨迹范围（相对绘制锚点的 [左, 右] 偏移），标点挤压原子的定位用。
// 《》类标点在 CJK 字体里墨迹偏在 em 盒一侧，半宽槽位内直接按槽位起点绘制
// 会与相邻字相碰，需要按墨迹居中校正。
const inkCache = new Map();
export function textInk(ch, fontPx, bold, italic, fontFamily) {
  const fam = resolveFontFamily(fontFamily);
  const key = fontPx + '|' + (bold ? 1 : 0) + (italic ? 1 : 0) + '|' + fam + '|' + ch;
  let v = inkCache.get(key);
  if (v !== undefined) return v;
  const mctx = measureCtx();
  if (!mctx) {
    v = { inkL: -fontPx * 0.5, inkR: fontPx * 0.5 };
  } else {
    mctx.font = (italic ? 'italic ' : '') + (bold ? 'bold ' : '') + fontPx + 'px ' + fam;
    const m = mctx.measureText(ch);
    v = { inkL: -m.actualBoundingBoxLeft, inkR: m.actualBoundingBoxRight };
  }
  if (inkCache.size > 50000) inkCache.clear();
  inkCache.set(key, v);
  return v;
}

// 字体自然 ascent（基线到字体顶部的距离），墨迹锚定用。
// kdocs/腾讯文档的行盒模型：baseline = 行盒顶 + 自然 ascent，多出来的行距
// 空间全部落在文字下方（墨迹贴行盒顶）；我们此前 baseline = 0.82×行盒高，
// 行盒越高墨迹越下沉，导致不同行高的段落边界处墨迹间距与 kdocs 不一致。
const ascCache = new Map();
export function fontAscent(fontPx, bold, italic, fontFamily) {
  const fam = resolveFontFamily(fontFamily);
  const key = fontPx + '|' + (bold ? 1 : 0) + (italic ? 1 : 0) + '|' + fam;
  let v = ascCache.get(key);
  if (v !== undefined) return v;
  const mctx = measureCtx();
  if (!mctx) {
    v = fontPx * 0.88;
  } else {
    mctx.font = (italic ? 'italic ' : '') + (bold ? 'bold ' : '') + fontPx + 'px ' + fam;
    const m = mctx.measureText('永Mx');
    v = (m.fontBoundingBoxAscent && m.fontBoundingBoxAscent > 0) ? m.fontBoundingBoxAscent : fontPx * 0.88;
  }
  if (ascCache.size > 20000) ascCache.clear();
  ascCache.set(key, v);
  return v;
}
const descCache = new Map();
export function fontDescent(fontPx, bold, italic, fontFamily) {
  const fam = resolveFontFamily(fontFamily);
  const key = fontPx + '|' + (bold ? 1 : 0) + (italic ? 1 : 0) + '|' + fam;
  let v = descCache.get(key);
  if (v !== undefined) return v;
  const mctx = measureCtx();
  if (!mctx) {
    v = fontPx * 0.12;
  } else {
    mctx.font = (italic ? 'italic ' : '') + (bold ? 'bold ' : '') + fontPx + 'px ' + fam;
    const m = mctx.measureText('永Mx');
    v = (m.fontBoundingBoxDescent && m.fontBoundingBoxDescent > 0) ? m.fontBoundingBoxDescent : fontPx * 0.12;
  }
  if (descCache.size > 20000) descCache.clear();
  descCache.set(key, v);
  return v;
}
// 字形墨迹中心到基线的距离（项目符号垂直居中用）。
// 字体盒 ascent（fontBoundingBoxAscent）包含拉丁重音/升部留白，直接取 asc/2 会让
// 中文/大字号行里的符号偏上；这里用当前 run 的实际文字测 actualBoundingBox，
// 不同字体、字号、粗斜体都能贴住可见文字的墨迹中心。
const inkMidCache = new Map();
export function textInkMid(fontPx, bold, italic, fontFamily, sample) {
  const fam = resolveFontFamily(fontFamily);
  const txt = (sample && sample.trim()) ? sample.slice(0, 64) : '永Mx';
  const key = fontPx + '|' + (bold ? 1 : 0) + (italic ? 1 : 0) + '|' + fam + '|' + txt;
  let v = inkMidCache.get(key);
  if (v !== undefined) return v;
  const mctx = measureCtx();
  if (!mctx) {
    const asc = fontAscent(fontPx, bold, italic, fontFamily) * 0.9;
    const desc = fontDescent(fontPx, bold, italic, fontFamily);
    v = (asc - desc) / 2;
  } else {
    mctx.font = (italic ? 'italic ' : '') + (bold ? 'bold ' : '') + fontPx + 'px ' + fam;
    const m = mctx.measureText(txt);
    const asc = m.actualBoundingBoxAscent > 0 ? m.actualBoundingBoxAscent : fontAscent(fontPx, bold, italic, fontFamily) * 0.9;
    const desc = m.actualBoundingBoxDescent > 0 ? m.actualBoundingBoxDescent : fontDescent(fontPx, bold, italic, fontFamily);
    v = (asc - desc) / 2;
  }
  if (inkMidCache.size > 20000) inkMidCache.clear();
  inkMidCache.set(key, v);
  return v;
}
// 空段行高：kdocs/腾讯文档对无内容的段落用字体自然 asc+desc（无 1.3 leading 系数），
// 实测：sz21/line=259 空段 tx ≈16.5px = 14.58×1.0625(Arial asc+desc)×1.0833；
// 文本行仍按 1.3em（正文 45.2px 逐页吻合）
export function emptyLineHeight(fontPx, bold, italic, fontFamily, lineSpacing) {
  const ls = (lineSpacing && lineSpacing > 0) ? lineSpacing : 1.0;
  return (fontAscent(fontPx, bold, italic, fontFamily) + fontDescent(fontPx, bold, italic, fontFamily)) * ls;
}

// ---------- 断行 ----------
// 避头字符（不能出现在行首）
const NO_HEAD = new Set('，。、；：？！）】》〉”’\'"%!?,.;:)]}>…—～·'.split(''));
// 空格类原子（行尾悬挂用）：半角空格 / 全角空格 / 制表符 / 不换行空格
const isSpaceAtom = (a) => a && a.run && a.run.t !== 'img' && /^[ \u3000\t\u00A0]+$/.test(String(a.text));
// 可作为断行点的空格：不含 NBSP。NBSP 的语义就是「不在此换行」，
// kdocs/Word 不会在 `政务外网业务地址 1 个` 的 NBSP 后把「个」挤到下一行。
const isBreakSpaceAtom = (a) => a && a.run && a.run.t !== 'img' && /^[ \u3000\t]+$/.test(String(a.text));
// 避尾字符（不能出现在行尾）
const NO_TAIL = new Set('（【《〈“‘\'"([{<'.split(''));

// ---- 标点挤压（WPS/Word characterSpacingControl=compressPunctuation 等效）----
// 实测 kdocs/WPS：紧邻汉字的半角标点按半宽排版（"(" 10px→5px）；全角闭合标点
// （，。、）后紧跟全角开启标点（《"）时，开启标点按半宽排版。
// 没有这两条规则，WPS 转换的公文每行会少排 1 字（用户可见差异）。
const HALF_PUNCT = new Set('()[]{}<>"\'!?.,;:'.split(''));
const FW_OPEN = new Set('（【《〈「『“‘〔'.split(''));
const FW_CLOSE = new Set('，。、；：？！）》〉」』”’】〕'.split(''));
function atomCh(a, at) { // 取原子首/尾字符（仅文本原子；at<0 取尾字符，否则取首字符）
  if (!a || a.run.t !== 'text' || !a.text) return null;
  return at < 0 ? a.text[a.text.length - 1] : a.text[0];
}
// 段落级预处理：给可挤压的原子打 _half 标记（上下文与断行无关，仅看段内邻居）
function applyPunctSqueeze(atoms) {
  for (let idx = 0; idx < atoms.length; idx++) {
    const a = atoms[idx];
    if (!a || a.run.t !== 'text' || !a.text || a.text.length !== 1) continue;
    const ch = a.text;
    const prevCh = atomCh(atoms[idx - 1], -1), nextCh = atomCh(atoms[idx + 1], 0);
    const prevCjk = prevCh && isCJK(prevCh), nextCjk = nextCh && isCJK(nextCh);
    if (HALF_PUNCT.has(ch) && (prevCjk || nextCjk)) { a._half = true; continue; }
    if (FW_OPEN.has(ch) && prevCh && FW_CLOSE.has(prevCh)) a._half = true;
  }
}





function isCJK(ch) {
  const c = ch.codePointAt(0);
  return (c >= 0x4E00 && c <= 0x9FFF) || (c >= 0x3400 && c <= 0x4DBF) ||
         (c >= 0x3000 && c <= 0x303F) || (c >= 0xFF00 && c <= 0xFFEF) ||
         (c >= 0x2018 && c <= 0x201D);
}

// 把段落拆成原子：CJK 单字、拉丁词、空格、对象符
function atomize(para, defaultPt) {
  const atoms = [];
  let ri = 0, ci = 0, charOff = 0; // charOff = 段内字符偏移（含对象符）
  const push = (text, run, off) => {
    atoms.push({ text, run, runIdx: ri, off });
  };
  for (ri = 0; ri < para.runs.length; ri++) {
    const r = para.runs[ri];
    if (r.t === 'img') {
      // 浮动图片（wrap≠inline）不占内联流，锚定到所在段落由 paginate 落位
      if (r.wrap && r.wrap !== 'inline') { ci = 0; continue; }
      push('\uFFFC', r, charOff); charOff += 1; ci = 0; continue;
    }
    if (r.t === 'fnref') { push('\u200B', r, charOff); charOff += 1; ci = 0; continue; }
    // 定位制表符（目录条目右对齐页码）：零宽原子，行内右对齐时定位
    if (r.t === 'ptab') { atoms.push({ text: '', run: r, runIdx: ri, off: charOff, ptab: r.align, leader: r.leader }); ci = 0; continue; }
    if (r.text == null) { ci = 0; continue; } // 其他无文本 run（防御）
    ci = 0;
    while (ci < r.text.length) {
      const ch = r.text[ci];
      if (isCJK(ch)) { push(ch, r, charOff + ci); ci++; }
      else if (/\s/.test(ch)) {
        let j = ci; while (j < r.text.length && /\s/.test(r.text[j]) && !/\n/.test(r.text[j])) j++;
        push(r.text.slice(ci, j), r, charOff + ci); ci = j;
      } else {
        let j = ci;
        while (j < r.text.length && !isCJK(r.text[j]) && !/\s/.test(r.text[j])) j++;
        push(r.text.slice(ci, j), r, charOff + ci); ci = j;
      }
    }
    charOff += r.text.length;
  }
  return atoms;
}

// 段落 → 行列表。contentWidth 为可用宽度(px)，返回:
// lines: [{atoms:[{text,run,w,x,runIdx,off}], width, height, first}]
export function layoutParagraph(para?: any, contentWidth?: any, defaultPt?: any, opts?: any) {
  opts = opts || {};
  const lines = [];
  const atoms = atomize(para, defaultPt);
  applyPunctSqueeze(atoms);
  // kdocs/WPS 在表格窄列里对超长英文词逐字符折行（word-break: break-all 等效）。
  // 正文默认关闭：Word 的正文行差词超宽时允许溢出/悬挂，不能一刀切。
  const breakLongWord = !!opts.breakLongWord;
  const maxW = contentWidth;
  const charW = para.runs[0] ? runSizePx(para.runs[0], defaultPt) : BASE_SIZE * PT2PX;
  const indLeftPx = para.indLeftPx || 0, indRightPx = para.indRightPx || 0, indHangPx = para.indHangPx || 0;
  // 行内左缩进：首行 = 段左缩进 + 首行缩进（字符数或 px）− 悬挂突出；其余行 = 段左缩进
  const firstInd = para.indFirstPx != null ? para.indFirstPx : (para.indent || 0) * charW;
  // 编号：Word 的 numbering w:ind left=1152 hanging=360 中，left 是「正文」起点，
  // hanging 只让标记向左突出（标记右缘 = left−hanging）。此前把 hanging 扣在正文上
  // 再加 markerGap 补回，导致编号正文右移、标记整体右偏（Continued Lists 的
  // i./ii./iii./iv. 与中断段落左边缘错位）。编号正文各首行都从 left 起。
  // 项目符号仍沿用旧的「首行预留标记位」口径，避免影响已有符号对齐。
  const isNumbered = !!(para.numPr && para._numText);
  // 项目符号/编号：首行预留标记位，不进入 runs/原子（不污染光标与选区偏移）
  const lineIndPx = (isFirst) => isNumbered
    ? indLeftPx
    : indLeftPx + (isFirst ? firstInd - indHangPx + markerGapOf(para, charW, true) : 0);

  let i = 0;
  let first = true;
  while (i < atoms.length || (lines.length === 0 && atoms.length === 0)) {
    // 空段落 → 一个空行
    if (atoms.length === 0 && lines.length === 0) {
      const sz = para.runs[0] ? runSizePx(para.runs[0], defaultPt) : BASE_SIZE * PT2PX;
      lines.push({ atoms: [], width: 0, height: lineHeight(sz, para), first: true,
        bullet: para.bullet || null, markerGap: markerGapOf(para, sz, true) });
      break;
    }
    if (i >= atoms.length) break;

    // 40px 下限是正文口径；窄表格单元格（备注列内宽仅 12px）需要放开，
    // 否则文字按 40px 排版后越过单元格右边框。通过选项只对这类单元格关闭下限。
    const minAvail = opts.minAvail != null ? opts.minAvail : 40;
    // 浮动图绕排时每行可用宽度不同（图片高度内窄、图片下方恢复版心宽）。
    // lineMaxW 由调用方按行号给出；未给出时维持整段统一宽度。
    const lineMaxW = opts.lineMaxW ? opts.lineMaxW(lines.length, first) : maxW;
    const avail = Math.max(minAvail, lineMaxW - lineIndPx(first) - indRightPx);
    // 垂直合并单元格的字体度量取整容差（仅调用方显式开启），普通单元格为 0，
    // 避免改变 sample.docx 等既有表格的断行与行高。
    const fitW = avail + (opts.slackPx || 0);
    let w = 0, j = i, lastOk = i;
    let lineAtoms = [];

    while (j < atoms.length) {
      let a = atoms[j];
      let aw = atomWidth(a, defaultPt);
      // 单原子宽于整行且开启 breakLongWord：拆成单字符原子，让后续按字符折行。
      // off 保持段内字符偏移，光标/选区映射不受影响（渲染按 atoms 逐字绘制）。
      if (breakLongWord && a.run.t === 'text' && a.text.length > 1 && aw > avail) {
        const chars = Array.from(a.text);
        const parts = chars.map((ch, k) => ({ ...a, text: ch, off: a.off + k, _half: k === 0 ? a._half : false }));
        atoms.splice(j, 1, ...parts);
        a = atoms[j];
        aw = atomWidth(a, defaultPt);
      }
      if (w + aw > fitW && j > i) {
        // 行尾空格悬挂（Word/kdocs 行为）：溢出的空格吸附到本行行尾，
        // 不计入行宽（不影响居中/右对齐/两端对齐），下一行从非空格字符开始
        if (isSpaceAtom(a)) {
          let k = j;
          while (k < atoms.length && isSpaceAtom(atoms[k])) k++;
          lineAtoms = atoms.slice(i, k);
          w = sumWidth(atoms.slice(i, j), defaultPt); // 宽度不含悬挂空格
          j = k;
          break;
        }
        // CJK 混排：行内已有空格而溢出的是普通字符 → 优先在最后空格处断行
        // （Word/kdocs 行为：科目表一段多科目时断点落在科目间空格，而不是把科目字折开）
        let spIdx = -1;
        for (let q = lineAtoms.length - 1; q >= 0; q--) {
          if (isBreakSpaceAtom(lineAtoms[q])) { spIdx = q; break; }
        }
        if (spIdx >= 0) {
          lineAtoms = atoms.slice(i, i + spIdx + 1);  // 含行尾空格
          w = sumWidth(atoms.slice(i, i + spIdx), defaultPt); // 宽不含尾空格
          j = i + spIdx + 1;
          break;
        }
        // 超宽：考虑避头尾
        if (j > i && NO_HEAD.has(a.text[0])) {
          // 该原子不能做行首 → 回退到让它跟随前字（把行尾收缩）
          let k = j - 1;
          while (k > i && NO_HEAD.has(atoms[k].text[0])) k--;
          lineAtoms = atoms.slice(i, k === i ? j : k);
          w = sumWidth(lineAtoms, defaultPt);
          j = (k === i ? j : k);
        } else if (j > i && NO_TAIL.has(lastAtomChar(atoms[j - 1]))) {
          // 前一原子不能做行尾 → 把它带到下一行
          let k = j - 1;
          while (k > i && NO_TAIL.has(lastAtomChar(atoms[k - 1]))) k--;
          lineAtoms = atoms.slice(i, k);
          w = sumWidth(lineAtoms, defaultPt);
          j = k;
        } else {
          lineAtoms = atoms.slice(i, j);
          w = sumWidth(lineAtoms, defaultPt);
        }
        break;
      }
      w += aw;
      lineAtoms.push(a);
      j++;
      if (w > avail) { /* 单原子超行宽（长词/大图）：强行截断放入本行 */ break; }
    }
    if (lineAtoms.length === 0) { lineAtoms = [atoms[i]]; w = atomWidth(atoms[i], defaultPt); j = i + 1; }
    lines.push({ atoms: lineAtoms, width: w, height: 0, first,
      bullet: first ? (para.bullet || null) : null, markerGap: markerGapOf(para, charW, first) });
    first = false;
    i = Math.max(j, i + 1);
  }
  // 计算行高
  lines.forEach((ln, idx) => {
    const textAtoms = ln.atoms.filter(a => a.run.t === 'text' || a.run.t === 'fnref');
    const maxSz = textAtoms.length ? Math.max(...textAtoms.map(a => a.run.t === 'text' || a.run.t === 'fnref'
      ? runSizePx(a.run, defaultPt) : (a.run.height || BASE_SIZE * PT2PX))) : (para.runs[0] ? runSizePx(para.runs[0], defaultPt) : BASE_SIZE * PT2PX);
    // 图片行：行高 = 图片实际高度（不乘行距系数），与 kdocs/Word 一致；
    // 但 lineRule=exact（固定行距）时行高由段落决定（如图片横线：line=70exact、图高 4.7px），
    // 不能再按 imgH+4 抬升，否则每张横线图会多占 ~4px 并推动后续分页
    const imgH = Math.max(0, ...ln.atoms.filter(a => a.run.t === 'img').map(a => a.run.height || 0));
    const exactH = para.lineRule === 'exact' && para.linePitchPt ? para.linePitchPt * PT2PX : 0;
    ln.maxSz = maxSz;
    ln.height = imgH ? (exactH || Math.max(imgH + 4, textAtoms.length ? lineHeight(maxSz, para) : 0))
                      : lineHeight(maxSz, para);
    // 空段（无文字无图）行高：kdocs/腾讯用字体自然 asc+desc×行距，无 1.3 leading 系数
    // （精确行距 exactH 优先；lineRule=auto 才走本规则）
    if (!imgH && !textAtoms.length && (!para.lineRule || para.lineRule === 'auto')) {
      const r0 = (para.runs && para.runs[0]) || {};
      ln.height = emptyLineHeight(runSizePx(r0, defaultPt), r0.bold, r0.italic, r0.font || null, para.lineSpacing);
    }
    ln.imgLine = imgH > 0;
    ln.first = idx === 0;
    // 墨迹锚定 ascent：取行内最大字号文本 run 的字体自然 ascent（kdocs/腾讯一致：
    // baseline = 行盒顶 + 自然 ascent，行距的额外空间全部落在文字下方）
    let ascRun = null, ascSz = -1;
    for (const a of textAtoms) {
      const s = runSizePx(a.run, defaultPt);
      if (s > ascSz) { ascSz = s; ascRun = a.run; }
    }
    ln._asc = ascRun ? fontAscent(ascSz, ascRun.bold, ascRun.italic, ascRun.font || null)
                     : fontAscent(maxSz, false, false, null);
    // 项目符号对齐基准：取本行第一个可见文本 run（紧贴符号的文字），按它的实际
    // 字形墨迹计算中心；字体/字号不同也能居中，而不是用字体盒的 asc/2。
    let inkRun = null;
    for (const a of textAtoms) {
      if (a.run.t === 'text' && (a.text || '').trim()) { inkRun = a.run; break; }
    }
    if (!inkRun) inkRun = ascRun;
    ln.bulletFontPx = inkRun ? runSizePx(inkRun, defaultPt) : maxSz;
    ln.bulletFontFamily = inkRun ? runFont(inkRun) : null;
    ln._inkMid = inkRun
      ? textInkMid(ln.bulletFontPx, inkRun.bold, inkRun.italic, inkRun.font || null, inkRun.text || '')
      : ln._asc / 2;
  });
  // 两端对齐：非末行、align=justify → 拉伸；行尾悬挂空格不计入可见宽度
  // 另：align=left 的「近满行」同样拉齐（WPS/kdocs 对烘焙 cs 文档的视觉行为，
  //     实测 kdocs 该类文档行尾统一收在 版心右缘-行尾空格宽 处）
  const lastLine = lines[lines.length - 1];
  lines.forEach((ln, idx) => {
    // 行尾空格（悬挂或挤入两种情况都要从可见宽度中扣除）与可见宽度单独求和
    let k = ln.atoms.length, spW = 0;
    while (k > 1 && isSpaceAtom(ln.atoms[k - 1])) { spW += atomWidth(ln.atoms[k - 1], defaultPt); k--; }
    let visW = 0;
    for (let i = 0; i < k; i++) visW += atomWidth(ln.atoms[i], defaultPt);
    const target = (opts.lineMaxW ? opts.lineMaxW(idx, ln.first) : maxW) - lineIndPx(ln.first) - indRightPx;
    // align=justify 一律拉齐；align=left 的近满行同样拉齐（WPS/kdocs 对烘焙 cs 文档的视觉行为）
    const wantFlush = (para.align === 'justify' || para.align === 'left') && visW >= target - 41 && visW <= target + 8;
    ln.justify = ln !== lastLine && wantFlush;
    ln._visW = visW; ln._spW = spW; ln._vn = k;
  });
  return lines;
}

function lastAtomChar(a) { return a.text[a.text.length - 1]; }
function atomWidth(a, defaultPt) {
  if (a.run.t === 'img') return a.run.width || 100;
  // 脚注/尾注标记：按实际显示字符（1 / i）与缩小后的字号测量，
  // 旧实现按 0.7×字号估算且渲染的是 ①，宽度与字形对不上，导致前后文字挤位。
  if (a.run.t === 'fnref') {
    const base = runSizePx(a.run, defaultPt);
    const sz = base * SUPER_SUB_SCALE;
    return measureText(a.run.mark || '1', sz, a.run.bold, a.run.italic, runFont(a.run),
      (a.run.charSpacePt || 0) * PT2PX) + 2;
  }
  const sz = runSizePx(a.run, defaultPt);
  const cs = (a.run.charSpacePt || 0) * PT2PX;
  let w = 0;
  for (const ch of a.text) w += measureText(ch, sz, a.run.bold, a.run.italic, runFont(a.run), cs);
  if (a._half) {
    // 标点挤压：字形部分减半，字符间距（w:spacing）不折半
    const csTotal = cs * [...a.text].length;
    w = (w - csTotal) * 0.5 + csTotal;
  }
  return w;
}
function sumWidth(atoms, defaultPt) {
  let w = 0; for (const a of atoms) w += atomWidth(a, defaultPt); return w;
}
export function lineHeight(fontPx, para) {
  // 固定值行距（docx lineRule=exact/atLeast 或缺省时 WPS 惯例）：linePitchPt 磅 → px
  if (para && para.lineRule === 'exact' && para.linePitchPt) return para.linePitchPt * PT2PX;
  // docx 导入的倍数行距（lineRule=auto，line/240 倍）：Word/kdocs 公式为
  // 字号 × 倍数 × 字体自然行高（CJK 字体 ≈1.3em，SimSun 15.5pt×1.4333 实测 kdocs 行距 38.3px）
  if (para && para.lineRule === 'auto' && para.lineSpacing) return fontPx * 1.3 * para.lineSpacing;
  // 用户在工具栏设置的倍数行距：单倍基准 ≈ 字号 × 1.45
  return fontPx * 1.45 * (para.lineSpacing || 1.0);
}

// ============================================================
// 分页
// ============================================================
// page: {lines: 每行 {atoms(带x), y, height, para, width, justify, first, indentPx},
//        tables, footnotes, headerH, footerH}
// 返回 Layout: {pages:[PageView], total}
// PageView: {body:[{kind:'line'|'table', ...}], footnotes:[...], footH, headerLines, footerLines}

export function layoutDocument(doc?: any, pageSize?: any) {
  computeNumbering(doc.body);   // 连续同段落编号计数 → para._numText（不进入 runs）
  const secs = splitSections(doc);
  const pages = [];
  let pageNo = 0;          // 全篇连续页码
  secs.forEach((sec, si) => {
    const { page, margins } = sectionGeom(doc, sec);
    const hf = sectionHF(doc, sec);   // 该节生效的页眉/页脚配置
    const W = page.w, H = page.h;
    const m = margins;
    // —— 页眉/页脚：三种变体的行内容，取最大高度作为正文上边距 ——
    const headW = W - m.left - m.right;
    const hv = {
      def: hfLines(hf.header, 'default', headW, m),
      first: hfLines(hf.header, 'first', headW, m),
      even: hfLines(hf.header, 'even', headW, m),
    };
    // 正文上沿 = 分割线（紧贴末行文字）+ 下方间距；无页眉内容时保持旧的页眉边距语义
    const divYs = [hv.def, hv.first, hv.even].filter(l => l.length).map(l => {
      let top = hfHeaderTop(m);
      for (let i = 0; i < l.length - 1; i++) top += l[i].height + 4;
      return hfDividerYAt(top, l[l.length - 1]);
    });
    // 页眉页码是浮层：不占排版行，分割线仍紧贴末行文字，正文上沿不变（不再为页码让位）
    const hfBodyTop = divYs.length ? Math.max(...divYs) + 14 : hfHeaderTop(m) + 14;
    const bodyTop = Math.max(m.top, hfBodyTop);

    // —— 页脚占高：页脚是底部锚定、自下而上堆叠的。常规页脚落在下边距内，
    //    不压缩正文；一旦内容增高跨过下边距上沿，超出部分必须从正文区扣掉，
    //    否则正文末行会与页脚重叠（kdocs/Word：正文自动续到下一页）。
    //    按 first/even/default 三种变体预计算（hfRuns 内部已处理「首页不同/奇偶不同」回落），
    //    传入 paginate 的 contentH，按页索引取变体——新增页也能拿到正确占高。
    const fv = {
      first: hfLines(hf.footer, 'first', headW, m, 1, 1),
      def: hfLines(hf.footer, 'default', headW, m, 1, 1),
      even: hfLines(hf.footer, 'even', headW, m, 1, 1),
    };
    const footOver = {};
    for (const k of ['first', 'def', 'even']) {
      const lns = fv[k];
      if (!lns.length) { footOver[k] = 0; continue; }
      // 与 render.js 页脚渲染、editor.js _hfRepaintDivider 同一公式（含分割线 5px 留白）
      const fbase = H - hfFooterMargin(m) + 10;
      const n = lns.length, h0 = lns[0].height;
      const asc = lns[0]._asc != null ? lns[0]._asc : h0 * 0.82;
      const footTop = fbase - (n - 1) * (h0 + 4) - asc - 5;
      footOver[k] = Math.max(0, (H - m.bottom) - footTop);
    }
    const footOverflowAt = (idx) => {
      const no = (sec.startPage || pageNo + 1) + idx;
      return footOver[idx === 0 ? 'first' : (no % 2 === 0 ? 'even' : 'def')] || 0;
    };
    const pgeom = { W, H, m, bodyTop, headLines: hv.def, footOverflowAt };

    let secPages = paginate(doc, sec.blocks, pgeom, null);

    // 脚注两轮
    const buildFootnotes = (pgs) => {
      for (const pg of pgs) {
        const fids = collectFootnotes(pg);
        if (!fids.length) { pg.footnotes = []; pg.footH = 0; continue; }
        const fnDefaultPt = 10;
        const fnParas = fids.map((fid) => {
          const fn = doc.footnotes[fid] || { runs: [{ t: 'text', text: ' ' }] };
          const para = { uid: -1, type: 'p', align: 'left', runs: fn.runs, indent: 0, lineSpacing: 1.0, spaceBefore: 0, spaceAfter: 0 };
          // kdocs 页脚脚注正文占满版心宽（截图 x240–1420 = 版心宽），旧实现只给 92%，
          // 断行比 kdocs 早一个词。这里改为整行宽。
          const lines = layoutParagraph(para, W - m.left - m.right, fnDefaultPt);
          // layoutParagraph 只断行、不写 atom 的 x/w（正文由 addLine 补）。脚注走的是
          // 另一条渲染路径，旧实现把所有 atom 的 x 都写成 m.left+18，整段文字叠成一团。
          // 这里按与正文相同的 atomWidth 逐字累加，渲染层直接取用真实 x。
          for (const ln of lines) {
            let ax = m.left;
            for (const a of ln.atoms) {
              a.x = ax;
              a.w = atomWidth(a, fnDefaultPt);
              ax += a.w;
            }
          }
          return { fid, lines };
        });
        pg.footnotes = fnParas;
        pg.footH = fnParas.reduce((s, p) => s + p.lines.reduce((a, l) => a + l.height, 0), 0) + 14;
        // 脚注分隔线宽度：kdocs 约版心的 1/3（截图 x238–621 ≈ 383px / 1180px）。
        pg.footSepW = Math.round((W - m.left - m.right) / 3);
      }
    };
    buildFootnotes(secPages);
    const footHs = secPages.map(pg => pg.footH || 0);
    if (footHs.some(h => h > 0)) {
      secPages = paginate(doc, sec.blocks, pgeom, footHs);
      buildFootnotes(secPages);
    }

    const total = secPages.length;
    secPages.forEach((pg, i) => {
      const no = (sec.startPage || pageNo + 1) + i;
      pg.w = W; pg.h = H; pg.margins = m; pg.sectIdx = si;
      pg.isFirst = i === 0;
      pg.even = no % 2 === 0;
      pg.pageNo = no;
      pg.pageTotal = total;
      const hVariant = pg.isFirst ? 'first' : (pg.even ? 'even' : 'def');
      pg.headCfg = hf.header;
      pg.footCfg = hf.footer;
      pg.headLines = hfLines(hf.header, hVariant, headW, m, no, total);
      pg.footLines = hfLines(hf.footer, hVariant, headW, m, no, total);
      pg.headerCfg = hfCfgFor(hf.header, pg, 'header');
      pg.footerCfg = hfCfgFor(hf.footer, pg, 'footer');
      pages.push(pg);
    });
    pageNo += total;
  });

  // ---- 尾注：文末单独一页 ----
  // kdocs 把 endnoteReference 对应的尾注留在文末（不在页脚脚注区），截图里
  // 是「短分隔线 + 上标 i + 三行正文」。导入器已把尾注内容存进 doc.footnotes
  // 的 en* 项，但 collectFootnotes() 明确排除 endnote，旧实现从不渲染它。
  const enIds = Object.keys(doc.footnotes || {}).filter(k => /^en\d+$/.test(k) &&
    (doc.footnotes[k].runs || []).some(r => r.t === 'text' && r.text.trim()));
  if (enIds.length) {
    const last = pages[pages.length - 1];
    const EW = last?.w || 794, EH = last?.h || 1123;
    const em = last?.margins || { left: 96, right: 96, top: 96, bottom: 96 };
    const headW = EW - em.left - em.right;
    const notePt = 10;
    const enParas = enIds.map((fid) => {
      const en = doc.footnotes[fid];
      // EndnoteText 继承 Normal 的 w:firstLine=432tw（28.8px）：kdocs 的尾注首行
      // 确实右移这个量（上标 i 与后续行不对齐），且首行可用宽因此减至 595px，
      // 断行落在 "…into ebook" / "…current position" / "after reading the note."。
      const firstInd = 28.8;
      const para = { uid: -1, type: 'p', align: 'left', runs: en.runs, indent: 0, indFirstPx: firstInd, lineSpacing: 1.0, spaceBefore: 0, spaceAfter: 0 };
      const lines = layoutParagraph(para, headW, notePt);
      lines.forEach((ln, li) => {
        let ax = em.left + (li === 0 ? firstInd : 0);
        for (const a of ln.atoms) {
          a.x = ax;
          a.w = atomWidth(a, notePt);
          ax += a.w;
        }
      });
      return { fid, lines };
    });
    const enPageNo = (last?.pageNo || pages.length) + 1;
    const enPage: any = {
      body: [], endnotes: enParas, footnotes: [], footH: 0, footSepW: 0,
      endnoteSepW: Math.round(headW / 3),
      headLines: [], bodyTop: last?.bodyTop ?? em.top,
      pageIdx: pages.length, w: EW, h: EH, margins: em,
      sectIdx: last?.sectIdx || 0, isFirst: false, even: enPageNo % 2 === 0,
      isEndnotePage: true, pageNo: enPageNo, pageTotal: enPageNo,
      headCfg: last?.headCfg, footCfg: last?.footCfg,
      footerCfg: last?.footerCfg,
      footLines: last?.footLines || [],
    };
    pages.push(enPage);
    // 追加末页后，全篇页码总数同步更新（页眉页脚的 total 由各页 pageTotal 读取）。
    for (const pg of pages) pg.pageTotal = enPageNo;
  }
  return { pages, pageSize: doc.page || { w: 794, h: 1123 } };
}

// 页眉/页脚某变体的 runs（首页不同 / 奇偶页不同；未开启则回落默认）
// hf: 节级或 doc 级 HF 配置对象
function hfRuns(hf, variant) {
  const o = hf;
  if (!o) return null;
  if (variant === 'first') {
    if (!o.differentFirst) return o.runs;
    return o.firstRuns && o.firstRuns.length ? o.firstRuns : o.runs;
  }
  if (variant === 'even') {
    if (!o.differentOddEven) return o.runs;
    return o.evenRuns && o.evenRuns.length ? o.evenRuns : o.runs;
  }
  return o.runs;
}
// 把 runs 按 \n 拆成多段（页眉页脚支持多行，每行一段）
function splitRunParas(runs) {
  const paras = [[]];
  for (const r of runs || []) {
    if (r.t === 'text' && String(r.text).includes('\n')) {
      const parts = String(r.text).split('\n');
      parts.forEach((part, i) => {
        if (i > 0) paras.push([]);
        if (part) paras[paras.length - 1].push({ ...r, text: part });
      });
    } else if (paras[paras.length - 1].length || r.t !== 'text' || r.text) {
      paras[paras.length - 1].push(r);
    }
  }
  return paras;
}

// 页码重编号：与 kdocs「页码设置」的起始编号 / 应用范围一致。
export function hfRenumber(hf, raw) {
  const pnStart = Math.max(1, parseInt((hf && hf.pageNumStart) || 1, 10) || 1);
  const pnScope = (hf && hf.pageNumScope) || 'all';
  const pnStartPage = Math.max(1, parseInt((hf && hf.pageNumStartPage) || 1, 10) || 1);
  const v = raw == null ? 1 : raw;
  return (pnScope !== 'fromHere' || v >= pnStartPage) ? v - 1 + pnStart : v;
}

// 按 runs 顺序给出每个 pagefield/totalfield 在当前页/变体下的显示值（非字段 run 为 null）。
// 就地编辑框用它把页码域渲染成可见只读节点，取值口径与 hfLines 完全一致。
export function hfFieldValues(hf, variant, pageNo, pageTotal) {
  const runs = hfRuns(hf, variant) || [];
  const pnStyle = (hf && hf.pageNumStyle) || 'decimal';
  return runs.map(r => {
    if (r.t === 'pagefield') return pageNumDigits(hfRenumber(hf, pageNo), pnStyle);
    if (r.t === 'totalfield') return pageNumDigits(hfRenumber(hf, pageTotal), pnStyle);
    return null;
  });
}

function hfLines(hf?: any, variant?: any, width?: any, m?: any, pageNo?: any, pageTotal?: any) {
  if (!hf || !hf.show) return [];
  let runs = hfRuns(hf, variant);
  if (!runs) return [];
  // 页码字段内联替换为实际页码（每页不同，因此在 layoutDocument 里逐页调用）。
  // kdocs「页码设置」的样式 / 起始编号 / 应用范围同样作用于 inline 字段：
  // 否则文档自带 PAGE 字段时 footerCfgFor 会因 hasInlinePage 关掉旧式 pageNum，
  // 用户改了「Ⅰ,Ⅱ,Ⅲ…」「起始 5」却在页面上看不到任何变化。
  const pnStyle = hf.pageNumStyle || 'decimal';
  const renum = (raw) => hfRenumber(hf, raw);
  runs = runs.map(r => {
    if (r.t === 'pagefield') return newRun(pageNumDigits(renum(pageNo), pnStyle), r.style || {});
    if (r.t === 'totalfield') return newRun(pageNumDigits(renum(pageTotal), pnStyle), r.style || {});
    return r;
  });
  const out = [];
  splitRunParas(runs).forEach((para, pi) => {
    const ind = (hf.paraInds && hf.paraInds[pi]) || null;
    // 段落级对齐（paraAligns[pi]）：支持多行页眉逐行设置对齐（kdocs 行为），
    // 未单独设置的段落回退到 hf.align
    const al = (hf.paraAligns && hf.paraAligns[pi]) || hf.align || 'center';
    // 把 HF 配置下传：行距（lineSpacing/lineRule/linePitchPt）由「行间距」设置驱动，
    // 之前 layoutHF 内写死 1.0，导致页眉行距无法设置
    if (!para.length) out.push(...layoutHF([], width, m, al, ind, hf));
    else out.push(...layoutHF(para, width, m, al, ind, hf));
  });
  return out;
}

// 按页面属性重排页眉/页脚行（编辑态对齐变化后的局部重绘用，与 layoutDocument 同一套变体逻辑）
export function hfLinesPg(hf, pg, headW) {
  const variant = pg.isFirst ? 'first' : (pg.even ? 'even' : 'def');
  return hfLines(hf, variant, headW, pg.margins, pg.pageNo, pg.pageTotal);
}
// 页眉/页脚渲染配置：内容变体、页码开关（含位置/样式/起始/范围）、框线。
// kdocs 页码设置分「页眉左/中/右」与「页脚左/中/右」两套预设（insertPageNumber 的
// isInHeader 决定插入页眉还是页脚），因此页眉与页脚各自持有一份页码配置。
function hfCfgFor(hf, pg, kind) {
  const f = hf || {};
  const variant = pg.isFirst && f.differentFirst ? 'first' : (f.differentOddEven && pg.even ? 'even' : 'def');
  // 内容为空且不显示页码时视为隐藏
  const runs = hfRuns(f, variant === 'def' ? 'default' : variant);
  const text = runs ? runs.filter(r => r.t === 'text').map(r => r.text).join('') : '';
  const hasInlinePage = !!(runs && runs.some(r => r.t === 'pagefield' || r.t === 'totalfield'));
  // 页码位置：左侧/居中/右侧 直接映射对齐；双面打印 = 奇偶页镜像（外侧/内侧）
  const pos = f.pageNumPos || '';
  let align = f.align || 'center';
  if (pos === 'left' || pos === 'center' || pos === 'right') align = pos;
  else if (pos === 'mirrorOuter') align = pg.even ? 'left' : 'right';
  else if (pos === 'mirrorInner') align = pg.even ? 'right' : 'left';
  return {
    kind,
    // 只设了页码（页眉无文字）时也要能显示页码
    show: !!f.show || !!f.pageNum,
    pageNum: !!f.pageNum && !hasInlinePage,
    // 页码样式即格式（kdocs：「1,2,3...」「第 1 页」「1 / x」…每个样式自带模板），
    // 不再有独立的 pageNumFormat —— 否则选「1,2,3...」仍按旧默认 x/y 渲染成「1 / 2」
    align, border: !!f.border, text,
    pageNumStyle: f.pageNumStyle || 'decimal',
    pageNumStart: f.pageNumStart || 1,
    pageNumScope: f.pageNumScope || 'all',
    pageNumStartPage: f.pageNumStartPage || 1,
  };
}

// 页眉/页脚行排版：
// 1) ptab 定位制表符 → 三段式（左对齐起点 / 居中 / 右对齐）——Word 页眉页脚标准布局
// 2) 锚定浮动图片（hfFloat）不参与文本排版，作为行浮层输出到 ln.floats
function layoutHF(runs, width, m, align, ind, hf) {
  const x0 = (m && m.left) || 0;
  // 默认字号：小五 9pt（页眉/页脚标准默认，kdocs 同款）
  const sizePx = HF_BASE_PT * PT2PX;
  // 行距：取自 HF 配置（顶部大菜单栏「行间距」在页眉编辑态下写回这里）
  const ls = hf || {};
  const lineSpacing = ls.lineSpacing || 1.0;
  const lineRule = ls.lineRule || null;
  const linePitchPt = ls.linePitchPt || null;
  // 段落缩进（页脚页码常用 ind left 推到右侧）
  const indL = ind && ind.left ? ind.left : 0;
  const indR = ind && ind.right ? ind.right : 0;
  const indF = ind && ind.first ? ind.first : 0;
  const indH = ind && ind.hang ? ind.hang : 0;
  // 提取浮动图片
  const floats = [];
  const textRuns = [];
  for (const orig of runs || []) {
    if (orig.t === 'img' && orig.hfFloat) { floats.push(orig); continue; }
    // 无显式字号的 text run 落上小五 9pt（浅拷贝，不动原模型）：
    // 渲染层 renderLine 对 run.size 为空的 run 回落正文 12pt，会造成「排版按 9pt / 显示按 12pt」错位
    textRuns.push(orig.t === 'text' && !orig.size ? { ...orig, size: HF_BASE_PT } : orig);
  }
  const mkPara = (rs) => ({ uid: 0, type: 'p', align: 'left', runs: rs, indent: 0, lineSpacing, lineRule, linePitchPt, spaceBefore: 0, spaceAfter: 0, indLeftPx: indL, indRightPx: indR, indFirstPx: indF, indHangPx: indH });
  // ptab 分段：seg0=左起，后续段按 tabAligns[i-1] 定位
  const hasPtab = textRuns.some(r => r.t === 'ptab');
  if (hasPtab) {
    const segs = [[]];
    const tabAligns = [];
    for (const r of textRuns) {
      if (r.t === 'ptab') {
        if (segs.length <= 2) { segs.push([]); tabAligns.push(r.align); }
      } else segs[segs.length - 1].push(r);
    }
    // 每段独立排版
    const segLines = segs.map(s => layoutParagraph(mkPara(s), width, sizePx));
    const placed = [];
    if (segLines.every(l => l.length === 1)) {
      // 三段式：左 / 中 / 右 定位（防重叠）
      let prevEnd = 0;
      const xs = [];
      for (let i = 0; i < segs.length; i++) {
        const w = segLines[i][0].width;
        const al = i === 0 ? 'left' : (tabAligns[i - 1] || 'left');
        let x;
        if (al === 'center') x = x0 + (width - w) / 2;
        else if (al === 'right') x = x0 + width - w;
        else x = x0 + (prevEnd - x0) + (i === 0 ? 0 : 2); // 'left' 紧接前段
        if (i === 0) x = x0 + indL;
        x = Math.max(x, prevEnd + (i === 0 ? 0 : 2));
        xs.push(x);
        prevEnd = Math.max(prevEnd, x + w);
      }
      const height = Math.max(...segLines.map(s => s[0].height));
      const atoms = [];
      for (let i = 0; i < segs.length; i++) {
        let ax = xs[i];
        for (const a of segLines[i][0].atoms) {
          atoms.push({ text: a.text, run: a.run, off: a.off, x: ax, w: atomWidth(a, sizePx) });
          ax += atomWidth(a, sizePx);
        }
      }
      const line: any = { atoms, height, width: prevEnd - x0, x0 };
      if (floats.length) line.floats = floats;
      placed.push(line);
      return placed;
    }
    // 段内换行退化：顺序铺排（去掉 ptab）
    const flat = [];
    for (let i = 0; i < segs.length; i++) flat.push(...segs[i]);
    return layoutHF(flat, width, m, align, null, hf);
  }
  const para = { uid: 0, type: 'p', align: align || 'center', runs: textRuns, indent: 0, lineSpacing, lineRule, linePitchPt, spaceBefore: 0, spaceAfter: 0, indLeftPx: indL, indRightPx: indR, indFirstPx: indF, indHangPx: indH };
  const lines = layoutParagraph(para, width, sizePx);
  for (const ln of lines) {
    // 缩进定位：left=缩进起排；center/right 在缩进后的有效区内对齐
    const firstExtra = ln.first ? indF - indH : 0;
    const li = indL + firstExtra;
    const effW = Math.max(20, width - indL - indR);
    let sx = li;
    if ((align || 'center') === 'center') sx = li + (effW - ln.width) / 2;
    else if ((align || 'center') === 'right') sx = li + effW - ln.width;
    let x = x0 + sx;
    ln.atoms = ln.atoms.map(a => {
      const item = { text: a.text, run: a.run, off: a.off, x, w: atomWidth(a, sizePx) };
      x += item.w;
      return item;
    });
    ln.x0 = x0 + sx;
    if (floats.length) ln.floats = floats;
  }
  return lines;
}

function collectFootnotes(pg) {
  const fids = [];
  for (const it of pg.body) {
    if (it.kind !== 'line') continue;
    // 尾注（endnoteReference）不是页脚脚注：kdocs 把尾注留在文末，不能混进页脚。
    for (const a of it.atoms) {
      if (a.run.t === 'fnref' && a.run.kind !== 'endnote') fids.push(a.run.fid);
    }
  }
  return [...new Set(fids)];
}

function paginate(doc, blocks, geom, footnoteHeights) {
  const W = geom.W, H = geom.H, m = geom.m, bodyTop = geom.bodyTop, headLines = geom.headLines || [];
  const contentW = W - m.left - m.right;
  const contentH = (pgIdx) => {
    const fnH = footnoteHeights ? (footnoteHeights[pgIdx] || 0) : 0;
    // 正文区 = 页高 − 上边距 − 下边距 − 脚注占高 − 页脚越界占高。
    // 页脚落在下边距内时 footOver=0，保持原有分页结果不变；内容增高跨过下边距
    // 上沿后，超出量从正文扣除，末行自然续到下一页，不再与页脚重叠。
    // 保留 96px 底线（约 4 行正文）：页脚极端到近满页时物理上无法再让位，
    // 此时宁可保留正文可读高度，也不让分页病态膨胀到上百页。
    const fh = geom.footOverflowAt ? geom.footOverflowAt(pgIdx) : 0;
    return Math.max(96, H - bodyTop - m.bottom - fnH - fh);
  };

  const pages = [];
  let cur = null, y = 0, pageIdx = -1;

  const newPage = () => {
    pageIdx++;
    cur = { body: [], footH: 0, footnotes: [], headLines, bodyTop, pageIdx, w: W, h: H, margins: m };
    y = 0;
    pages.push(cur);
    return cur;
  };
  newPage();
  const availH = () => contentH(pageIdx);
  // 本轮排版已落位的浮动表格（避免重复排版时状态残留）
  const floatPlaced = new Set();
  // 每页参与绕排的浮动图（square / topBottom）
  const pgFloats = (pg) => pg._floats || (pg._floats = []);
  // 浮动图几何（相对页面绝对 x、相对 bodyTop 的 y）。anchorY 仅对 V=paragraph 有意义。
  const floatGeom = (r, anchorY) => {
    const w = Math.min(r.width || 100, contentW);
    const h = r.height || 60;
    const f = r.float || {};
    const relH = f.relH || 'column', relV = f.relV || 'paragraph';
    const baseX = (relH === 'page') ? 0 : m.left;
    const baseY = (relV === 'paragraph') ? anchorY : (relV === 'margin') ? 0 : -m.top;
    let fx = baseX + (f.dx || 0);
    let fy = baseY + (f.dy || 0);
    if (f.hAlign === 'left') fx = baseX;
    else if (f.hAlign === 'right') fx = (relH === 'page' ? W - m.right : m.left + contentW) - w;
    else if (f.hAlign === 'center') fx = (relH === 'page' ? W / 2 : m.left + contentW / 2) - w / 2;
    if (f.vAlign === 'top') fy = baseY;
    else if (f.vAlign === 'bottom') fy = (relV === 'page' ? H : bodyTop + availH()) - h;
    else if (f.vAlign === 'center') fy = (relV === 'page' ? H : bodyTop + availH() / 2) - h / 2;
    fx = Math.max(0, Math.min(fx, W - w));
    fy = Math.max(0, Math.min(fy, availH() - h));
    return { x: fx, y: bodyTop + fy, w, h, relV, relH };
  };
  // 把一个 run 的浮动图落位并注册到指定页。anchorY 仅对 V=paragraph 有意义。
  const placeFloatRun = (r, para, targetPg, anchorY) => {
    if (r.t !== 'img' || !r.wrap || r.wrap === 'inline') return;
    const g = floatGeom(r, anchorY);
    const item = { kind: 'floatimg', run: r, para, x: g.x, y: g.y, w: g.w, h: g.h, wrap: r.wrap,
      gap: (r.float && r.float.gap) || 8 };
    targetPg.body.push(item);
    if (r.wrap === 'square' || r.wrap === 'topBottom') pgFloats(targetPg).push(item);
    return item;
  };
  // 当前段排版窗口内「前瞻」的页面绝对定位 square 图（只参与绕排判断，不绘制）。
  // 解决右箭头等锚定在后续段落、却要参与本段文字绕排的场景。
  let lookAheadAbsFloats = [];
  const setLookAhead = (paras) => {
    lookAheadAbsFloats = [];
    for (const p of paras) {
      if (!isParaBlock(p)) continue;
      for (const r of (p.runs || [])) {
        if (r.t !== 'img' || r.wrap !== 'square') continue;
        const relV = (r.float || {}).relV || 'paragraph';
        if (relV !== 'margin' && relV !== 'page') continue;
        const g = floatGeom(r, 0);
        lookAheadAbsFloats.push({ kind: 'floatimg', x: g.x, y: g.y, w: g.w, h: g.h, wrap: 'square',
          gap: ((r.float && r.float.gap) || 8), _lookahead: true });
      }
    }
  };

  const addLine = (para?: any, ln?: any, ctx?: any) => {
    const lineH = ln.height;
    // —— 上下型浮动图：整行落到图片下方 ——
    for (const fl of pgFloats(cur)) {
      if (fl.wrap !== 'topBottom') continue;
      const fTop = fl.y - bodyTop, fBot = fTop + fl.h;
      if (y + lineH > fTop + 2 && y < fBot - 2) {
        const ny = fBot + 4;
        if (ny > y) {
          if (ny + lineH > availH() && (y > 0 || cur.body.length > 0)) { newPage(); return addLine(para, ln, ctx); }
          y = ny;
        }
      }
    }
    // atom x 坐标（含对齐/缩进/justify）
    const charW0 = para.runs[0] ? runSizePx(para.runs[0], BASE_SIZE) : BASE_SIZE * PT2PX;
    // 与 layoutParagraph 的 lineIndPx 保持一致：indFirstPx（精确 px）优先于字符缩进。
    // 编号正文起点 = numbering left（hanging 只让标记向左突出），与上面的 lineIndPx 同口径。
    const lineIndent = (para.numPr && para._numText)
      ? (para.indLeftPx || 0)
      : ln.first
        ? (para.indFirstPx != null ? para.indFirstPx : (para.indent || 0) * charW0) + (para.indLeftPx || 0) - (para.indHangPx || 0) + (ln.markerGap || 0)
        : (para.indLeftPx || 0);
    const rightPx = para.indRightPx || 0;
    const effW = Math.max(40, contentW - lineIndent - rightPx);
    let startX = lineIndent;
    let extraGap = 0;
    if (para.align === 'center') startX = lineIndent + (effW - ln.width) / 2;
    else if (para.align === 'right') startX = lineIndent + effW - ln.width;
    else if (ln.justify) {
      // 可见文字拉到 版心右缘-行尾空格宽（kdocs 实测行为）；无行尾空格则拉满到右缘
      if (ln._vn > 1) extraGap = (effW - ln._spW - ln._visW) / (ln._vn - 1);
    }
    let x = m.left + startX;
    // 项目符号/编号：携带行内字号与字形墨迹中心，作为行附着标记绘制（不进入 atoms）
    const hasNumber = !!(para.numPr && para._numText);
    let bulletInfo = null;
    if (ln.first && (para.bullet || hasNumber)) {
      const gap = ln.markerGap || 0;
      // 编号标记右缘对齐到 numbering 的 left−hanging，而不是左缘对齐：
      // i./ii./iii./iv. 长度不同，右端齐平、正文起点统一才是 Word/kdocs 的行为。
      const numFontPx = ln.bulletFontPx || ln.maxSz || 16;
      const numRight = m.left + startX - (para.indHangPx || 0);
      const numW = hasNumber ? measureText(para._numText, numFontPx, false, false, ln.bulletFontFamily || null) : 0;
      bulletInfo = {
        style: para.bullet || null,
        number: hasNumber ? para._numText : null,
        level: hasNumber ? (para._numLevel || 0) : 0,
        x: hasNumber ? numRight - numW : m.left + startX - 14,
        fontPx: ln.bulletFontPx || ln.maxSz || 16,
        fontFamily: ln.bulletFontFamily || null,
        inkMid: ln._inkMid, asc: ln._asc,
      };
    }
    const atomsOut = [];
    // —— 四周型浮动体：行与浮动体纵向重叠时，文字在左右两侧浮动体之间绕开 ——
    // 左右箭头图（Word 2008 示例）分处版心两侧，文字须同时避开两者：
    // 左边界 = 左侧浮动体右缘 + gap，右边界 = 右侧浮动体左缘 - gap。
    const sqs = pgFloats(cur).concat(lookAheadAbsFloats).filter(fl => {
      if (fl.wrap !== 'square') return false;
      const fTop = fl.y - bodyTop, fBot = fTop + fl.h;
      return y + lineH > fTop + 2 && y < fBot - 2;
    });
    if (sqs.length || (ctx && ctx.narrow)) {
      if (y + lineH > availH() && (y > 0 || cur.body.length > 0)) { newPage(); return addLine(para, ln, ctx); }
      // ctx.narrow：调用方已按「图片高度内窄、图片下方恢复版心宽」重排过行，
      // 即使本行 y 已越过图片底缘，也要沿用该行的窄窗口，否则断行结果与 kdocs 不一致。
      const forced = (ctx && ctx.narrow && y < ctx.narrow.bottom) ? ctx.narrow : null;
      let leftBound = lineIndent;
      let rightBound = contentW - rightPx;
      if (forced) {
        leftBound = Math.max(leftBound, forced.left + lineIndent);
        rightBound = Math.min(rightBound, forced.right);
      }
      // 左侧浮动体（含首字下沉、浮动表格）：把文字起点推到其右缘
      for (const fl of sqs) {
        const fx = fl.x - m.left;
        if (fx >= contentW / 2) continue;
        const gap = fl.gap != null ? fl.gap : 8;
        leftBound = Math.max(leftBound, fx + fl.w + gap);
      }
      // 右侧浮动体：把可用右缘收回到其左缘
      for (const fl of sqs) {
        const fx = fl.x - m.left;
        if (fx < contentW / 2) continue;
        const gap = fl.gap != null ? fl.gap : 8;
        rightBound = Math.min(rightBound, fx - gap);
      }
      // 左侧体右侧仍有空间才落字；若被左右夹死则整行推到浮动体下方
      if (rightBound - leftBound < 12) {
        const bot = sqs.length ? Math.max(...sqs.map(fl => (fl.y - bodyTop) + fl.h + 4)) : 0;
        if (bot > y) { y = bot; return addLine(para, ln, ctx); }
      }
      // 居中/右对齐段落须在浮动体之间的可用窗口内对齐；旧实现一律贴左，
      // 导致 sample.docx 的「Images」标题跑到左箭头旁，而不是两箭头正中。
      let cx = leftBound;
      if (para.align === 'center') cx = leftBound + Math.max(0, (rightBound - leftBound - ln.width) / 2);
      else if (para.align === 'right') cx = leftBound + Math.max(0, rightBound - leftBound - ln.width);
      const startCx = cx;
      let jumped = cx >= leftBound, cut = ln.atoms.length;
      // 首字下沉段已由 layoutParagraph 按 D 的窄窗口重新断行；这里若再按浮动体
      // 二次裁切，会把「drop-cap 」后的空格单独截成一行（kdocs 没有这个空行），
      // 剩余文字整体下移一行，后续每行都错位。已预排好的行只需平移 x，不再裁切。
      const prelayout = !!(ctx && ctx.narrow && (para as any)._dropCapLines);
      for (let k = 0; k < ln.atoms.length; k++) {
        const a = ln.atoms[k];
        const aw = atomWidth(a, BASE_SIZE);
        // 左侧浮动体：跳过与它重叠的原子
        if (!jumped && cx + aw > leftBound && cx < leftBound) { cx = leftBound; jumped = true; }
        // 右侧浮动体或版心右缘：余下原子换到下一行
        if (!prelayout && cx + aw > rightBound && atomsOut.length > 0) { cut = k; break; }
        atomsOut.push({ text: a.text, run: a.run, runIdx: a.runIdx, off: a.off, x: m.left + cx, w: aw, half: a._half });
        cx += aw;
      }
      const baseYw = bodyTop + y + (ln._asc != null ? ln._asc : lineH * 0.82);
      let textDy = 0;
      if (ln.atoms.length) {
        if ((para as any).dropCap) {
          const dc = (para as any).dropCap;
          const fontPx = ln.maxSz || BASE_SIZE * PT2PX;
          textDy = dc.positionPt != null ? dc.positionPt * PT2PX : -fontPx * 0.15;
        } else {
          const fontPx = ln.maxSz || BASE_SIZE * PT2PX;
          const inkMid = ln._inkMid != null ? ln._inkMid : (ln._asc != null ? ln._asc : fontPx * 0.857) * 0.5;
          const asc = ln._asc != null ? ln._asc : fontPx * 0.857;
          textDy = fontPx * 1.03 + inkMid - asc;
        }
      }
      cur.body.push({ kind: 'line', atoms: atomsOut, y: baseYw, height: lineH, asc: ln._asc, textDy, para, width: ln.width, x0: m.left + startCx, bullet: bulletInfo });
      y += lineH;
      if (cut < ln.atoms.length) {
        addLine(para, { atoms: ln.atoms.slice(cut), width: ln.width, height: lineH, first: false, justify: false }, ctx);
      }
      return;
    }
    // ptab 定位制表符行（目录条目"标题…页码"）：tab 后段右对齐到版心右缘；leader 记录点线区间
    const ptabAtom = ln.atoms.find(a => a.ptab);
    let leaderInfo = null;
    if (ptabAtom) {
      const pi = ln.atoms.indexOf(ptabAtom);
      const leftAtoms = ln.atoms.slice(0, pi);
      const rightAtoms = ln.atoms.slice(pi + 1);
      const rightW = rightAtoms.reduce((s, a) => s + atomWidth(a, BASE_SIZE), 0);
      const rightStartAbs = m.left + contentW - rightW;
      let lx = m.left + startX;
      let lw = 0;
      for (const a of leftAtoms) { lw += atomWidth(a, BASE_SIZE); }
      if (para.align === 'center') lx = m.left + startX;
      if (rightStartAbs >= lx + lw + 4) {
        for (const a of leftAtoms) {
          atomsOut.push({ text: a.text, run: a.run, runIdx: a.runIdx, off: a.off, x: lx, w: atomWidth(a, BASE_SIZE), half: a._half });
          lx += atomWidth(a, BASE_SIZE);
        }
        let rx = rightStartAbs;
        for (const a of rightAtoms) {
          atomsOut.push({ text: a.text, run: a.run, runIdx: a.runIdx, off: a.off, x: rx, w: atomWidth(a, BASE_SIZE), half: a._half });
          rx += atomWidth(a, BASE_SIZE);
        }
        if (ptabAtom.leader && ptabAtom.leader !== 'none') leaderInfo = { from: lx, to: rightStartAbs, leader: ptabAtom.leader };
      } else {
        // 重叠（前段过长）：退化为顺序紧排
        for (const a of ln.atoms) {
          if (a.ptab) continue;
          atomsOut.push({ text: a.text, run: a.run, runIdx: a.runIdx, off: a.off, x, w: atomWidth(a, BASE_SIZE), half: a._half });
          x += atomWidth(a, BASE_SIZE);
        }
      }
    } else {
      for (const a of ln.atoms) {
        atomsOut.push({ text: a.text, run: a.run, runIdx: a.runIdx, off: a.off, x, w: atomWidth(a, BASE_SIZE), half: a._half });
        x += atomWidth(a, BASE_SIZE) + extraGap;
      }
    }
    // 图片行基线贴行底，文本行基线 = 行盒顶 + 字体自然 ascent（墨迹贴行盒顶，与 kdocs/腾讯一致）
    const baseY = ln.imgLine ? bodyTop + y + ln.height - 2 : bodyTop + y + (ln._asc != null ? ln._asc : ln.height * 0.82);
    // 正文行文字墨迹中心与光标中心对齐，二者都落在行盒顶 + 1.03em。
    // 空白文档与导入文档使用同一口径，避免打开文档后垂直位置发生变化。
    // textDy 只作用于文字绘制与选区高亮，不改 item.y / asc，光标位置保持原样。
    let textDy = 0;
    if (!ln.imgLine && ln.atoms.length) {
      // 首字下沉不参与普通正文的垂直居中：它的基线由 w:framePr/@w:position
      // 相对段落顶边定位。sample.docx 的 D 为 -10pt，若仍套 1.03em 居中偏移，
      // 基线会比 kdocs 低约 46px，视觉上整个字母被压到正文第 2~4 行。
      if ((para as any).dropCap) {
        const dc = (para as any).dropCap;
        const fontPx = ln.maxSz || BASE_SIZE * PT2PX;
        // 显式 w:position 优先；未写时按 kdocs 的默认下沉口径再上提 0.15em。
        // 仅去掉正文居中偏移仍会比 kdocs 低约 11px（D 顶贴正文首行而非高出首行）。
        textDy = dc.positionPt != null ? dc.positionPt * PT2PX : -fontPx * 0.15;
      } else {
        const fontPx = ln.maxSz || BASE_SIZE * PT2PX;
        const inkMid = ln._inkMid != null ? ln._inkMid : (ln._asc != null ? ln._asc : fontPx * 0.857) * 0.5;
        const asc = ln._asc != null ? ln._asc : fontPx * 0.857;
        textDy = fontPx * 1.03 + inkMid - asc;
      }
    }
    cur.body.push({ kind: 'line', atoms: atomsOut, y: baseY, height: ln.height, asc: ln._asc, textDy, para, width: ln.width, x0: m.left + startX, tabLeader: leaderInfo, bullet: bulletInfo });
    y += ln.height;
  };

  const addPara = (para, nextBlock?: any, nextNextBlock?: any, nextNextNextBlock?: any) => {
    // docx 段落/样式级 pageBreakBefore：kdocs/腾讯在段落前另起一页。
    // 当前页已有内容时才分页，避免文档开头或页首产生空白页。
    if (para.breakBefore && (y > 0 || cur.body.length > 0)) newPage();
    // 前瞻页面绝对定位的 square 图（本段+后两段），让锚定在后续段落的图
    // 也参与本段文字左右绕排（kdocs 左右箭头场景）。
    // sample.docx 的右箭头锚定在标题后第 3 段，需前瞻 3 段才能参与标题居中窗口。
    setLookAhead([para, nextBlock, nextNextBlock, nextNextNextBlock].filter(Boolean));
    let ls = para.spaceBefore ? para.spaceBefore * PT2PX : 0;
    const fullLines = layoutParagraph(para, contentW, BASE_SIZE);
    // kdocs/Word 在表格后紧跟的段落前留一个空行（cloud-form 的「备注：」）；
    // docx 里该段没有 w:spacing/@before，旧实现让文字顶到表格底边。
    // 只对导入时标记 _afterTable 且未显式设 before 的普通段生效，避免影响
    // 表格内段落与其他显式间距场景。
    if ((para as any)._afterTable && !para.spaceBefore && fullLines.length) {
      ls += fullLines[0].height;
    }
    // sample.docx 左右箭头场景：Word/kdocs 是「按浮动体之间可用宽度重新断行」，
    // 而旧实现先用整行宽断行、再在 addLine 里裁切，导致本应合并到同一行的词被切断。
    // 这里先算出浮动体之间的横向窗口，把图片高度内的行用窄宽度重排，
    // 图片下方再恢复版心宽；对齐与首行缩进在 addLine 中按该窗口落位。
    let lines = fullLines;
    let narrowCtx = null;
    {
      const totalH = fullLines.reduce((s, l) => s + l.height, 0);
      const sqs = pgFloats(cur).concat(lookAheadAbsFloats).filter(fl => {
        if (fl.wrap !== 'square') return false;
        const top = fl.y - bodyTop, bot = top + fl.h;
        return top < y + totalH + 2 && bot > y - 2;
      });
      if (sqs.length) {
        const indL = para.indLeftPx || 0, indR = para.indRightPx || 0;
        let leftRel = 0, rightRel = contentW;
        for (const fl of sqs) {
          const fx = fl.x - m.left, gap = fl.gap != null ? fl.gap : 8;
          if (fx + fl.w / 2 < contentW / 2) leftRel = Math.max(leftRel, fx + fl.w + gap);
          else rightRel = Math.min(rightRel, fx - gap);
        }
        const corridorW = rightRel - leftRel;
        if (corridorW >= 40) {
          // lineMaxW 传「窗口宽 + 段缩进」：layoutParagraph 内部会再减去首行缩进，
          // 因此第一行自动比后续行窄 28.8px（Normal 样式 firstLine=432tw），与 kdocs 一致。
          const narrowW = corridorW + indL + indR;
          const probe = layoutParagraph(para, contentW, BASE_SIZE, { lineMaxW: () => narrowW });
          const maxBot = Math.max(...sqs.map(fl => (fl.y - bodyTop) + fl.h));
          const normalLineH = probe.length ? probe[0].height : 24;
          let acc = 0, narrowCount = 0;
          // ls（段前距）在下方才加到 y 上，判断行盒顶时必须先补上。
          const firstLineY = y + (ls && y > 0 ? ls : 0);
          if ((para as any)._dropCapLines) {
            // 首字下沉：环绕行数由 DOCX w:framePr/@w:lines 明确给出（kdocs 同样按它排），
            // 不用探测行高反推。反推会把 72px 的 D 算成 4 行（探测行高 ~18px），
            // 使第 4 行「when converting…」仍留在窄栏，文字整体比 kdocs 多一行错位。
            narrowCount = Math.min(probe.length, (para as any)._dropCapLines);
          } else {
            for (let i = 0; i < probe.length; i++) {
              // 行盒顶仍在图片底缘内时继续窄排；再加一行高会把图片下方首行
              // （sample.docx 的「The next category」）误留在窄栏。
              if (firstLineY + acc >= maxBot) break;
              narrowCount = i + 1;
              acc += probe[i].height;
            }
          }
          if (narrowCount > 0) {
            lines = layoutParagraph(para, contentW, BASE_SIZE, {
              lineMaxW: (idx) => idx < narrowCount ? narrowW : contentW,
            });
            // 图片含透明/阴影边缘，最后一行可落在图片盒底缘后一行内；
            // 浮动表格无此视觉外扩，越过底缘即恢复整行。
            const imageWrap = sqs.some(fl => fl.kind === 'floatimg' || fl.run || fl._lookahead);
            narrowCtx = { left: leftRel, right: rightRel, count: narrowCount,
              // 图片带透明/阴影边缘，可多保留一行；表格按盒底缘判，允许 2px 误差。
              bottom: maxBot + (imageWrap ? normalLineH : -2) };
          }
        }
      }
    }
    // 精确行距的纯图片段（公文横线）：kdocs/腾讯把段前距落在图片下方而非上方
    // （实测：文号→横线间距不含 before，横线→下段间距多出 before 一段）
    const imgExact = lines.length === 1 && lines[0].imgLine && para.lineRule === 'exact';
    if (ls && y > 0 && !imgExact) {
      if (y + ls > availH()) { newPage(); y = 0; } else y += ls;
    }
    // 段落底纹/边框（w:shd / w:pBdr）：kdocs 按满版心宽画在整段文字背后。
    // 先占位后补高度，保证 body 顺序里它在文字行之前（先画底、后画字）。
    const hasDecor = !!(para.shade || (para.borders && Object.keys(para.borders).length));
    let decorItem = null, decorStart = y;
    const startDecor = () => {
      decorItem = null;
      if (!hasDecor) return;
      decorStart = y;
      decorItem = { kind: 'parabg', para, x: m.left, y: bodyTop + y, w: contentW, h: 0, shade: para.shade, borders: para.borders };
      cur.body.push(decorItem);
    };
    const closeDecor = () => {
      if (!decorItem) return;
      // 文字绘制使用 textDy 做垂直居中，边框必须跟随文字墨迹下移，
      // 否则仍按旧行盒底边绘制会穿过标题最后一行。
      const top = bodyTop + decorStart - 0.01;
      const bottom = bodyTop + y + 0.01;
      let inkDy = 0;
      for (const it of cur.body) {
        if (it.kind !== 'line' || it.para !== para || it.y < top || it.y > bottom) continue;
        inkDy = Math.max(inkDy, it.textDy || 0);
      }
      decorItem.h = Math.max(0, y - decorStart + inkDy);
    };
    startDecor();
    // —— 浮动图片：锚定本段（段顶），位置 = 锚点 + float.dx/dy ——
    // square/topBottom 注册到本页参与后续绕排；behind/none 不参与绕排（印章盖文字上/下）
    // relativeFrom：H=column|character→版心左缘、margin→页边距、page→页面左缘；
    //               V=paragraph→段顶、margin→正文区顶、page→页面顶
    // 页面绝对定位的 square 图可能已由 preRegisterPageFloats 提前注册（placeFloatRun 会去重）。
    const anchorY = y;
    for (const r of (para.runs || [])) placeFloatRun(r, para, cur, anchorY);
    // 首字下沉段（w:framePr dropCap）：D 独占一段，下一段文字环绕它。
    // 做法是照常落 D 行，但回退 y 让下一段与 D 重叠起排，同时把 D 注册为
    // square 绕排体（高度 = lines × 正文行高），复用现有浮动图绕排逻辑。
    const dc = (para as any).dropCap;
    const dcTop = y;
    for (let li = 0; li < lines.length; li++) {
      const ln = lines[li];
      if (y + ln.height > availH() && (y > 0 || cur.body.length > 0)) {
        closeDecor();
        newPage();
        startDecor();
      }
      addLine(para, ln, narrowCtx && li < narrowCtx.count ? { narrow: narrowCtx } : null);
    }
    closeDecor();
    if (dc) {
      const dcLines = (cur.body || []).filter(x => x.kind === 'line' && x.para === para);
      const dw = Math.max(24, ...dcLines.map(x => Math.max(0, ...(x.atoms || []).map(a => (a.x - m.left) + (a.w || 0)))));
      // 首字下沉高度：w:lines=3 是 Word 语义行数，但 kdocs 按 D 的真实字形高度
      // 环绕——58.5pt（78px）的字体盒约 87px，向上取整到正文行后为 96px，
      // 折合 4 个正文行。旧实现固定 3×24=72px，第 4 行「when converting…」
      // 被提前放回版心左缘，与 kdocs 截图不一致。
      const capSz = (dc.sz || 58.5) * PT2PX;
      const capH = Math.max(dc.lines * 24, Math.ceil(capSz * 1.2 / 24) * 24);
      // 把 D 实际占高折合的环绕行数传给下一段（kdocs 实测 4 行）。
      // 不能只用 w:lines=3：58.5pt 的 D 加下沉后占近 4 行，kdocs 让第 4 行仍环绕。
      if (nextBlock && isParaBlock(nextBlock)) (nextBlock as any)._dropCapLines = Math.ceil(capH / 24);
      // kdocs 的 D 与右侧文字几乎贴紧（截图实测间隙 <2px），旧实现固定留 6px，
      // 窄栏少 6px 后「…this is not possible」的 possible 被挤到下一行，
      // 后续每行整体错位。按 kdocs 口径不留额外间隙。
      const capItem = { kind: 'dropcap', para, x: m.left + (para.indLeftPx || 0), y: bodyTop + dcTop, w: dw, h: capH, wrap: 'square', gap: 0 };
      cur.body.push(capItem);
      pgFloats(cur).push(capItem);
      y = dcTop;  // 回退：下一段从同一起点排，绕开 D
    }
    const sa = para.spaceAfter ? para.spaceAfter * PT2PX : 0;
    if (sa) { if (y + sa > availH()) { newPage(); } else y += sa; }
    if (imgExact && ls) { if (y + ls > availH()) { newPage(); } else y += ls; }
    // 浮动表格（w:tblpPr, vertAnchor="text"）锚定到「文档流中的插入点」——
    // 即紧随本段之后的段落起点，而不是本段段顶。旧实现在排本段文字之前按段顶
    // 落表，导致 Tables 标题与绿色浮动表顶部齐平；kdocs 截图里标题独占上方，
    // 从下一段正文才开始绕排。这里等本段排完再落表，位置 = 段末 y。
    if (nextBlock && nextBlock.type === 'table' && (nextBlock as any).float && !floatPlaced.has(nextBlock)) {
      addTable(nextBlock, y);
      floatPlaced.add(nextBlock);
    }
  };

  // 表格：网格占位布局（支持 colSpan/rowSpan），整行不跨页（超页高且无 rowSpan 时逐 cell 行拆）
  // floatAnchorY != null 时为浮动表格（w:tblpPr）：整表落在锚点段旁、不占正文流高度，
  // 行/文字项带绝对坐标直接复用现有 tablerow/tableline 渲染，并注册为绕排体。
  const addTable = (tb, floatAnchorY?: any) => {
    const colWs = expandCols(tb);
    const nCols = colWs.length;
    const tableW = colWs.reduce((s, w) => s + (w || 0), 0);
    // w:tblPr/w:jc=center|right 时整表在版心内居中/右对齐（kdocs 口径），
    // 不能沿用左缩进起点；左对齐/未设置时保持原来的 tblInd 行为。
    let baseX = m.left + (tb.indLeftPx || 0);
    if ((tb as any).align === 'center') baseX = m.left + Math.max(0, (contentW - tableW) / 2);
    else if ((tb as any).align === 'right') baseX = m.left + Math.max(0, contentW - tableW);
    const pending = Array(nCols).fill(0);   // 各列剩余的被上方 rowSpan 覆盖的行数
    const rowInfos = [];
    for (const row of tb.rows) {
      const cells = row.cells;
      const cellLayouts = [];
      const drawRects = [];
      let ci = 0, cx = baseX;
      for (let c = 0; c < nCols; ) {
        // 列宽 0 是合法值（docx 细碎 gridCol 换算后可为 0）：只有列不存在才兜底 80，
        // 否则每行会因一个 0 宽列平白多出 80px，导致表格右侧超出版心被裁切。
        const cwAt = (k) => (colWs[k] === undefined ? 80 : colWs[k]);
        if (pending[c] > 0) { pending[c]--; cx += cwAt(c); c++; continue; }  // 上方合并延续，本行不布局
        if (ci >= cells.length) { cx += cwAt(c); c++; continue; }
        const cell = cells[ci];
        const cs = cell.colSpan || 1, rs = cell.rowSpan || 1;
        let cw = 0;
        for (let k = 0; k < cs; k++) cw += cwAt(c + k);
        const lines = [];
        // WPS 导出的 HOT/AT 表显式声明 tblCellMar left/right=0：页眉式表头格里的
        // 上标（2,3,4）本来紧跟正文，旧实现仍按 4px/边扣内宽，上标被挤到下一行，
        // 每个表头行多出一行、整表由 1 页撑成 2 页。仅在显式零边距时全列生效，
        // 有真实边距（如 108tw≈7.2px）的表仍沿用旧口径，避免连锁折行回归。
        const zeroCellMar = !!tb.cellMar && tb.cellMar.left === 0 && tb.cellMar.right === 0;
        // 单元格内容高（Word：cell margin 上下默认 0，首段 spaceBefore / 末段 spaceAfter 计入）
        // WPS 的零边距表常在单元格末尾留空段落（OAT 温度格 3 段中第 3 段为空）。
        // kdocs 不把它排成一行；旧实现照排使数据行 24px→46px、整表多占一页。
        let cellParas = cell.paras || [];
        if (zeroCellMar) {
          while (cellParas.length > 1) {
            const last = cellParas[cellParas.length - 1];
            if ((last.runs || []).some(r => String(r.text || '').trim())) break;
            cellParas = cellParas.slice(0, -1);
          }
        }
        const p0 = cellParas[0], pL = cellParas[cellParas.length - 1];
        const firstBefore = p0 && p0.spaceBefore ? p0.spaceBefore * PT2PX : 0;
        const lastAfter = pL && pL.spaceAfter ? pL.spaceAfter * PT2PX : 0;
        for (let pi = 0; pi < cellParas.length; pi++) {
          const p = cellParas[pi];
          // 段前距：docx 单元格内每段都可能有 w:spacing/@before。
          // 注意 kdocs/Word 对「设置了 trHeight 的多段单元格」按行高均分（见下方
          // uniform 分支），此处的 before 只在非均分的普通多段单元格里才逐段累加；
          // 均分模式下这些 before/line 是 WPS 导出残留的冗余微调值，不参与布局。
          // 口径：表格内 dxa 段前距按 /20 当 px（与表格内 indRight 的 /20 口径一致）。
          const paraBefore = pi === 0 ? 0 : (p.spaceBefore ? p.spaceBefore : 0);
          // 单元格内宽 = 列宽 − 左右 cell margin。docx 的 tblCellMar 左右各 108tw≈7.2px；
          // 旧实现固定按 4px/边，窄列（备注 26px/数量 22px）会多算 6.4px，长英文越过右边框。
          // 只对窄列启用真实 tblCellMar 并放开 40px 行宽下限，其他列沿用旧口径，
          // 避免整表连锁折行（11 页变 14 页）等回归。
          const narrow = tb.cellMar && cw <= 30;
          const marL = zeroCellMar ? 0 : (narrow ? tb.cellMar.left : 4);
          const marR = zeroCellMar ? 0 : (narrow ? tb.cellMar.right : 4);
          const innerW = Math.max(cw - marL - marR, 12);
          // kdocs 在表格单元格里尊重 w:ind/@w:firstLine（Calendar3 继承 Normal 的
          // 432tw≈28.8px）：40px 下限会把这段缩进整体吃掉，Sun/Mon/Tue 不再折行。
          // 仅在段落显式带缩进时放开下限，普通单元格仍沿用 40px 防连锁折行。
          const hasCellIndent = p.indFirstPx != null || !!p.indLeftPx || !!p.indRightPx || !!p.indHangPx;
          const minAvail = (narrow || hasCellIndent) ? 1 : 40;
          const pls = layoutParagraph(p, innerW, BASE_SIZE,
            { breakLongWord: true, minAvail, slackPx: rs > 1 ? 1 : 0 });
          // 表格单元格末尾的半角空格可能度量成一个「纯空格行」，把后续段落整体下移一行。
          // kdocs 将其作为行尾悬挂空格处理，这里并回上一行，保持视觉行数一致。
          if (rs > 1) for (let li = pls.length - 1; li > 0; li--) {
            const as = pls[li].atoms || [];
            if (as.length && as.every(a => /^[ \u3000\t]+$/.test(String(a.text)))) {
              pls[li - 1].atoms.push(...as);
              pls.splice(li, 1);
            }
          }
          // 行首缩进：与正文 addLine 同规则（layoutParagraph 只用缩进决定换行宽，
          // atoms x 在此重建 —— 必须把 indLeftPx/indFirstPx 加回来，否则单元格内
          // 「伪居中」（docx 用大左缩进模拟）会全部顶格）
          const chW0 = p.runs[0] ? runSizePx(p.runs[0], BASE_SIZE) : BASE_SIZE * PT2PX;
          const lineInd = ln => ln.first
            ? (p.indFirstPx != null ? p.indFirstPx : (p.indent || 0) * chW0) + (p.indLeftPx || 0) - (p.indHangPx || 0)
            : (p.indLeftPx || 0);
          for (const ln of pls) {
            const li = lineInd(ln);
            // 单元格内水平对齐（center/right，与正文 addLine 同规则）。
            // 注意：单元格内不启用正文的「left 近满行拉齐」（ln.justify）——
            // Word/kdocs 表格内 left 段不拉伸，否则多科目段会拉出大空隙
            let sx = 0, extraGap = 0;
            // 正文口径：center/right 单独定位，其余（left / justify(both) / 默认）
            // 都从 lineIndent 起排。旧代码只在 align==='left' 时加 li，导致单元格内
            // w:jc="both" 段（如科目表 3082 组「应付短期政府债券…」）的
            // w:ind left=385 被丢掉，反而比顶格行更靠左（kdocs/腾讯保留缩进）。
            if (p.align === 'center') sx = Math.max(0, li + ((innerW - li) - ln.width) / 2);
            else if (p.align === 'right') sx = Math.max(0, innerW - ln.width);
            let x = sx + ((p.align === 'center' || p.align === 'right') ? 0 : li);
            const atoms = ln.atoms.map(a => { const it = { text: a.text, run: a.run, runIdx: a.runIdx, off: a.off, x, w: atomWidth(a, BASE_SIZE), half: a._half }; x += it.w + extraGap; return it; });
            // 必须携带 _asc：否则渲染回退到 height*0.82，多科目段（height 33px）
            // 的 baseline 会比普通行低 14px，造成同格内文字高低不齐。
            lines.push({ para: p, ln: { atoms, width: ln.width, height: ln.height, first: ln.first, justify: ln.justify, _asc: ln._asc }, before: ln.first ? paraBefore : 0 });
          }
        }
        const linesH = lines.reduce((s, l) => s + l.ln.height + (l.before || 0), 0);
        // rowSpan>1 的 vMerge 起始格：内容分布在它跨越的多行里（起始行 + 下方 rs-1 行），
        // 不应把全部内容高度算在起始行上撑高本行。典型：9.3-5 表「告诫 CAUTION」格 5 段
        // 跨 8 行、温度格 2 段跨 3 行——kdocs/Word 严格按 trHeight 走，起始行不被撑大。
        // 按 rs 折算内容高度贡献（内容仍从起始行顶自然排列，跨越总高足够容纳）。
        const effLinesH = rs > 1 ? linesH / rs : linesH;
        let h;
        if (row.minHPx != null) {
          // trHeight：exact 固定行高；atLeast 最小行高（内容可撑开）
          h = row.hRule === 'exact' ? row.minHPx : Math.max(firstBefore + effLinesH + lastAfter, row.minHPx);
        } else {
          // kdocs/Word 表格行高 = 字号 × 1.3 × 行数（lineHeight 已含 CJK 自然行高），
          // 不额外加垂直 padding。旧实现 +8 使 sample.docx 的 College 表
          // 表头 57.6px→实测 kdocs 41.6px、数据行 28.8px→20.8px，整表偏高。
          h = effLinesH;
        }
        const padTop = row.minHPx != null ? firstBefore : 0;
        // 垂直对齐用真实内容高：h 可能被 trHeight/minHPx 撑大，若拿 h 计算 bottom，
        // 单行格（Calendar3 表头 Fri）只会下移几像素而不是贴到下边框。
        cellLayouts.push({ cell, lines, h, contentH: firstBefore + linesH + lastAfter, padTop, x: cx, w: cw, colIdx: c, rowSpan: rs, colSpan: cs });
        // cell 引用：命中测试要靠它把点击映射回具体单元格（空单元格 / vMerge 延续区域也要能定位）
        drawRects.push({ x: cx, w: cw, rowSpan: rs, colSpan: cs, colIdx: c, shade: cell.shade || null, cell });
        if (rs > 1) for (let k = 0; k < cs && c + k < nCols; k++) pending[c + k] = rs - 1;
        cx += cw; c += cs; ci++;
      }
      // 最小行高取 20px（kdocs 12pt 单倍行距 16×1.3=20.8px）；旧下限 24 会
      // 把空白段组行（Undergraduate/Graduate）撑高 3px 以上。
      const rowH = Math.max(...cellLayouts.map(cl => cl.h), 20);
      // kdocs/Word 对「设了 trHeight、且各格渲染行数相同的多行单元格」按行高均分：
      // 典型是科目表一格内多个科目（34 行 5 科目 / 35 行 7 科目），trHeight
      // 162.87px÷5=32.57px、227.8px÷7=32.54px，两列各行严格水平对齐。
      // docx 里这些段落的 w:spacing/@line=446/457、@before 是 WPS 导出残留的
      // 冗余微调值，kdocs 渲染时忽略、实际按均分行高走（实测两列间距恒定 32.5px）。
      // 判定从紧：行数≥3、各格行数相等、atLeast 行高、至少一格是多段——避免误伤
      // 普通单行/两行表格。仅改变行内 y，不改变 rowH，故分页不受影响。
      const lineCounts = cellLayouts.map(cl => cl.lines.length);
      const uniN = lineCounts[0];
      const uniformRow = row.minHPx != null && row.hRule !== 'exact' && uniN >= 3 &&
        lineCounts.every(n => n === uniN) && cellLayouts.some(cl => (cl.cell.paras || []).length >= 2);
      if (uniformRow) {
        const step = rowH / uniN;
        const pad = Math.max(...cellLayouts.map(cl => cl.padTop != null ? cl.padTop : 4));
        // 统一 baseline：同一「科目行」的各列文字必须落在同一水平线。
        // 不能用各行自身的 ln._asc（多科目段的 asc 会被残留 line 影响而漂移），
        // 取本行首个有文字的行 asc 作为全行列参考。
        let refAsc = null;
        for (const cl of cellLayouts) {
          for (const it of cl.lines) {
            if (!it.ln.atoms || !it.ln.atoms.length || it.ln._asc == null) continue;
            // 取最小值：首段 before 为 0 的短行 asc 最稳定；
            // 多科目段的 asc 受残留 line 影响会虚高，不能作为参考。
            if (refAsc == null || it.ln._asc < refAsc) refAsc = it.ln._asc;
          }
        }
        for (const cl of cellLayouts) { cl.uniformStep = step; cl.uniformPad = pad; cl.uniformAsc = refAsc; }
      }
      rowInfos.push({ row, cellLayouts, drawRects, rowH });
    }
    // rowSpan 单元格绘制高度 = 起始行到结束行的行高之和
    rowInfos.forEach((ri, idx) => {
      for (const dr of ri.drawRects) {
        const end = Math.min(idx + dr.rowSpan, rowInfos.length);
        dr.h = 0;
        for (let k = idx; k < end; k++) dr.h += rowInfos[k].rowH;
      }
      ri.hasRowSpan = ri.drawRects.some(d => d.rowSpan > 1);
    });
    // —— 浮动表格：整表落在锚点段旁，不占正文流高度，文字从右侧绕排 ——
    if (floatAnchorY != null) {
      const tw0 = tableW;
      const th = rowInfos.reduce((s, ri) => s + ri.rowH, 0);
      const f = (tb as any).float || {};
      // kdocs 实测：浮动表左缘落在版心左缘；tblpX（相对 column，twips）为水平偏移，
      // tblpY 相对锚点段顶（twips）。rightFromText 是文字与表格右缘的间距（twips→px）。
      const fx = baseX + (f.tblpX || 0) / 15;
      const fy = bodyTop + floatAnchorY + (f.tblpY || 0) / 15;
      const dx = fx - baseX;
      const gap = Math.max(8, f.rightFromText || 0);
      const anchorPage = cur;
      let ry = fy;
      for (let ii = 0; ii < rowInfos.length; ii++) {
        const ri = rowInfos[ii];
        anchorPage.body.push({
          kind: 'tablerow', table: tb, row: ri.row, rowIdx: ii, y: ry, height: ri.rowH,
          drawRects: ri.drawRects.map(dr => ({ ...dr, x: dr.x + dx })),
        });
        for (const cl of ri.cellLayouts) {
          const dr = ri.drawRects.find(d => d.colIdx === cl.colIdx && (d.colSpan || 1) === (cl.colSpan || 1));
          const cellH = dr && dr.h ? dr.h : ri.rowH;
          const va = cl.cell && cl.cell.valign;
          const contentH = cl.contentH != null ? cl.contentH : cl.h;
          // 均分行已用 uniformStep 把各行铺满整格；再按 contentH 做 middle/bottom
          // 偏移会二次下移，末行越过行底边框（cloud-form 盖章行的「年 月 日」）。
          const offY = cl.uniformStep != null ? 0 : va === 'middle' ? Math.max(0, (cellH - contentH) / 2) : va === 'bottom' ? Math.max(0, cellH - contentH) : 0;
          let ly = ry + offY + (cl.padTop != null ? cl.padTop : 4);
          let li = 0;
          for (const item of cl.lines) {
            if (cl.uniformStep != null) ly = ry + offY + cl.uniformPad + li * cl.uniformStep;
            else ly += item.before || 0;
            const atomsOut = item.ln.atoms.map(a => ({ text: a.text, run: a.run, runIdx: a.runIdx, off: a.off, x: cl.x + 4 + (a.x || 0) + dx, w: a.w || 0 }));
            const baseAsc = cl.uniformAsc != null ? cl.uniformAsc : (item.ln._asc != null ? item.ln._asc : item.ln.height * 0.82);
            anchorPage.body.push({ kind: 'tableline', atoms: atomsOut, y: ly + baseAsc, height: item.ln.height, asc: baseAsc, para: item.para, table: tb, row: ri.row, cell: cl.cell, x0: cl.x + 4 + dx + (item.ln.atoms.length ? (item.ln.atoms[0].x || 0) : 0) });
            if (cl.uniformStep == null) ly += item.ln.height;
            li++;
          }
        }
        ry += ri.rowH;
      }
      pgFloats(anchorPage).push({ kind: 'floattable', x: fx, y: fy, w: tw0, h: th, wrap: 'square', gap, table: tb });
      return;
    }
    // 分页与落项（rowSpan 跨页：起始格按本页高度收口，下一页生成延续矩形，Word/kdocs 行为）
    const spanCov = new Map();  // colIdx -> {x,w,colIdx,colSpan,cell,shade,remaining,mode,dr,hAcc,startItem}
    const finalizePageSpans = () => {
      // 换页时收口：本页起始的 rowSpan 格按「起始行高+本页已覆盖高度」截断（hAcc=0 即只画起始行）；
      // 已在延续中的格落延续矩形
      const done = new Set();
      for (const sp of spanCov.values()) {
        if (done.has(sp)) continue;
        done.add(sp);
        if (sp.remaining > 0) {
          if (sp.mode === 'start') sp.dr.h = sp.startRowH + sp.hAcc;
          else if (sp.hAcc > 0 && sp.startItem) sp.startItem.drawRects.push({ x: sp.x, w: sp.w, colIdx: sp.colIdx, colSpan: sp.colSpan, rowSpan: 1, shade: sp.shade, cell: sp.cell, cont: true, h: sp.hAcc });
        }
        sp.mode = 'cont';
        sp.hAcc = 0;
        sp.startItem = null;
      }
    };
    for (let ii = 0; ii < rowInfos.length; ii++) {
      const ri = rowInfos[ii];
      // 垂直合并单元格必须作为整体分页：若本行开启的 rowSpan（或上方延续中的
      // rowSpan）跨到后续行，先检查整个合并区域能否放下。旧实现只看本行高度，
      // 会把 cloud-form「IP 地址 / 勾选项 / 带宽」这类跨 4 行的合并格拆开，
      // 文字停留在首页合并格之外，续页只剩空边框。
      let groupEnd = ii;
      for (const sp of spanCov.values()) if (sp.remaining > 0) groupEnd = Math.max(groupEnd, ii + sp.remaining);
      for (const dr of ri.drawRects) if ((dr.rowSpan || 1) > 1) groupEnd = Math.max(groupEnd, ii + (dr.rowSpan || 1) - 1);
      let groupH = 0;
      for (let k = ii; k <= groupEnd && k < rowInfos.length; k++) groupH += rowInfos[k].rowH;
      // 小节标题行（独占整行、形如「5、网络资源需求」）要与下一行开启的合并块
      // 同页；kdocs 不会把标题留在上页末尾、正文另起一页。
      const titleRow = ri.row.cells.length === 1 &&
        /^\s*\d+、/.test((ri.row.cells[0].paras || []).map(paraText).join(''));
      if (titleRow && ii + 1 < rowInfos.length) {
        const nx = rowInfos[ii + 1];
        let nxEnd = ii + 1;
        for (const dr of nx.drawRects) if ((dr.rowSpan || 1) > 1) nxEnd = Math.max(nxEnd, ii + 1 + (dr.rowSpan || 1) - 1);
        for (let k = ii + 1; k <= nxEnd && k < rowInfos.length; k++) groupH += rowInfos[k].rowH;
      }
      if (y + groupH > availH() && (y > 0 || cur.body.length > 0)) {
        finalizePageSpans();
        newPage();
      }
      const spanActive = [...spanCov.values()].some(s => s.remaining > 0);
      if (ri.rowH > availH() && !ri.hasRowSpan && !spanActive) {
        const maxLines = Math.max(...ri.cellLayouts.map(c2 => c2.lines.length), 1);
        for (let li = 0; li < maxLines; li++) {
          if (y + 20 > availH()) newPage();
          let lineH = 8;
          for (const cl of ri.cellLayouts) {
            if (li >= cl.lines.length) continue;
            const item = cl.lines[li];
            const atomsOut = item.ln.atoms.map(a => ({ text: a.text, run: a.run, runIdx: a.runIdx, off: a.off, x: cl.x + 4 + (a.x || 0), w: a.w || 0 }));
            const padT = li === 0 && cl.padTop != null ? cl.padTop : 0;
            cur.body.push({ kind: 'tableline', atoms: atomsOut, y: bodyTop + y + padT + (item.ln._asc != null ? item.ln._asc : item.ln.height * 0.82), height: item.ln.height, asc: item.ln._asc, para: item.para, table: tb, row: ri.row, cell: cl.cell, x0: cl.x + 4 + (item.ln.atoms.length ? (item.ln.atoms[0].x || 0) : 0) });
            lineH = Math.max(lineH, item.ln.height);
          }
          y += lineH;
        }
        continue;
      }
      // tablerow 只画边框（含跨行高度），文字由 tableline 项渲染
      const trItem = { kind: 'tablerow', table: tb, row: ri.row, rowIdx: ii, y: bodyTop + y, height: ri.rowH, drawRects: ri.drawRects };
      cur.body.push(trItem);
      // 被上方 rowSpan 覆盖的列：累计本页高度（延续格落到本行首个覆盖行上）
      for (const [c, sp] of [...spanCov]) {
        if (sp.remaining > 0) {
          if (!sp.startItem) sp.startItem = trItem;
          sp.hAcc += ri.rowH;
          sp.remaining--;
          if (sp.remaining <= 0) {
            // 跨页延续的格在本页内结束 → 立即落延续矩形（不等下一次换页）
            if (sp.mode === 'cont' && sp.hAcc > 0 && sp.startItem) {
              sp.startItem.drawRects.push({ x: sp.x, w: sp.w, colIdx: sp.colIdx, colSpan: sp.colSpan, rowSpan: 1, shade: sp.shade, cell: sp.cell, cont: true, h: sp.hAcc });
            }
            for (let k = 0; k < sp.colSpan; k++) if (spanCov.get(sp.colIdx + k) === sp) spanCov.delete(sp.colIdx + k);
          }
        }
      }
      // 注册本行新开的 rowSpan（在覆盖累计之后，避免起始行被误计入延续）
      for (const dr of ri.drawRects) {
        if ((dr.rowSpan || 1) > 1 && !dr.cont) {
          const sp = { x: dr.x, w: dr.w, colIdx: dr.colIdx, colSpan: dr.colSpan || 1, cell: dr.cell, shade: dr.shade, remaining: dr.rowSpan - 1, mode: 'start', dr, startRowH: ri.rowH, hAcc: 0, startItem: null };
          for (let k = 0; k < sp.colSpan; k++) spanCov.set(sp.colIdx + k, sp);
        }
      }
      for (const cl of ri.cellLayouts) {
        // 垂直对齐：单元格内容在行内偏移（top / middle / bottom）
        const dr = ri.drawRects.find(d => d.colIdx === cl.colIdx && (d.colSpan || 1) === (cl.colSpan || 1));
        const cellH = dr && dr.h ? dr.h : ri.rowH;
        const va = cl.cell && cl.cell.valign;
        const contentH = cl.contentH != null ? cl.contentH : cl.h;
        // 同上：uniformRow 分支的 uniformStep 已覆盖整行高度，不再叠加垂直对齐偏移。
        const offY = cl.uniformStep != null ? 0 : va === 'middle' ? Math.max(0, (cellH - contentH) / 2) : va === 'bottom' ? Math.max(0, cellH - contentH) : 0;
        let ly = bodyTop + y + offY + (cl.padTop != null ? cl.padTop : 4);
        let li = 0;
        for (const item of cl.lines) {
          // 均分行：忽略 docx 残留的 before/line，按 trHeight 均分的行距等距落位，
          // 使数字列与文字列同一科目严格水平对齐；墨迹仍用各行自身 asc 锚定。
          if (cl.uniformStep != null) {
            ly = bodyTop + y + offY + cl.uniformPad + li * cl.uniformStep;
          } else {
            ly += item.before || 0;   // 段前距（首段为 0，已计入 cl.padTop）
          }
          const atomsOut = item.ln.atoms.map(a => ({ text: a.text, run: a.run, runIdx: a.runIdx, off: a.off, x: cl.x + 4 + (a.x || 0), w: a.w || 0 }));
          const baseAsc = cl.uniformAsc != null ? cl.uniformAsc : (item.ln._asc != null ? item.ln._asc : item.ln.height * 0.82);
          cur.body.push({ kind: 'tableline', atoms: atomsOut, y: ly + baseAsc, height: item.ln.height, asc: baseAsc, para: item.para, table: tb, row: ri.row, cell: cl.cell, x0: cl.x + 4 + (item.ln.atoms.length ? (item.ln.atoms[0].x || 0) : 0) });
          if (cl.uniformStep == null) ly += item.ln.height;
          li++;
        }
      }
      y += ri.rowH;
    }
  };

  for (let bi = 0; bi < blocks.length; bi++) {
    const b = blocks[bi];
    if (b.type === 'pagebreak') { newPage(); continue; }
    if (b.type === 'sectbreak') continue;
    if (isParaBlock(b)) {
      // 携带 sectPr 的空段（导入时标记 _sectCarrier）：WPS/kdocs 折叠为零高不占行，
      // 否则会漂到下一页顶部成为空行（「零」后分节符案例）。
      if (b._sectCarrier && (b.runs || []).every(r => r.t === 'text' && !(r.text || '').trim())) continue;
      addPara(b, blocks[bi + 1], blocks[bi + 2], blocks[bi + 3]);
    }
    else if (b.type === 'table' && !floatPlaced.has(b)) {
      // 无前置段落可锚定时（表格位于块流开头），以当前 y 落浮动表格
      addTable(b, (b as any).float ? y : undefined);
    }
  }
  return pages;
}

function expandCols(tb) {
  // 简化：列宽 = colWidths；gridSpan 场景按比例
  return tb.colWidths;
}
function cellWidth(colWs, cells, ci) {
  let start = 0;
  for (let k = 0; k < ci; k++) start += cells[k].colSpan || 1;
  let w = 0;
  for (let k = start; k < start + (cells[ci].colSpan || 1); k++) w += (colWs[k] === undefined ? 80 : colWs[k]);
  return w;
}
export { cellWidth, expandCols };
