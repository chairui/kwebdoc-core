// ============================================================
// kwebdoc SVG 渲染器
// 逐页 SVG（A4 794×1123 @96dpi），真实 <text> 逐字符 x 定位
// 光标/选区/IME 组合文本均画进 SVG
// ============================================================
import { paraText, findPara, pageNumDigits } from './model.ts';
import { runFont, runSizePx, measureText, textInk, resolveFontFamily, fontDescent, PT2PX, HF_BASE_PT, hfHeaderTop, hfDividerYAt, hfFooterMargin, SUPER_SUB_SCALE } from './layout.ts';
import { KD_BULLETS } from '../data/kdocsIcons.ts';

export const PAGE_W = 794, PAGE_H = 1123;
const DEF_PT = 10.5; // 正文五号 10.5pt：与 layout.ts BASE_SIZE / editor.ts DEF_PT 保持一致。
// 旧值 12pt(16px) 会让默认光标按 16px 绘制，而正文按 14px 排版，
// 导致光标顶端高于上边距线（kdocs 实测光标基于 14px，顶端在上边距线下方）。
const SVGNS = 'http://www.w3.org/2000/svg';

function el(tag, attrs) {
  const e = document.createElementNS(SVGNS, tag);
  for (const k in attrs || {}) {
    // xml:* 属性必须用 XML 命名空间设置，否则 Chrome 会忽略（空格被折叠 → 字形错位重叠）
    if (k.startsWith('xml:')) e.setAttributeNS('http://www.w3.org/XML/1998/namespace', k, attrs[k]);
    else e.setAttribute(k, attrs[k]);
  }
  return e;
}
function esc(s) { return s; } // textContent 赋值无需转义

// ---- 页眉分割线（renderPage 与就地编辑态即时重绘共用）----
// data-hf-divider 让编辑态可以精确定位并替换分割线，而不重绘整页（避免销毁编辑框）
export function drawHFDivider(g, hcfg, m, pw, hy) {
  if (!hcfg || hcfg.border === false) return;
  const style = hcfg.borderStyle || 'single';
  if (style === 'none') return;                       // 「无线条」
  const color = hcfg.borderColor || '#999999';
  const w = hcfg.borderWidth || 0.7;
  const dash = { dashed: `${w * 6} ${w * 4}`, dotted: `${w} ${w * 3}`,
                 dashDot: `${w * 6} ${w * 3} ${w} ${w * 3}`,
                 dashDotDot: `${w * 6} ${w * 3} ${w} ${w * 3} ${w} ${w * 3}`,
                 wavy: null }[style];
  const attrs = { x1: m.left, x2: pw - m.right, stroke: color, 'stroke-width': w };
  if (dash) attrs['stroke-dasharray'] = dash;
  const add = (n) => { n.setAttribute('data-hf-divider', ''); g.appendChild(n); };
  // y 即分割线位置（调用方用 hfDividerYAt 紧贴文字墨迹底计算，不再内置偏移）
  const y = hy;
  if (style === 'wavy') {
    // 波浪线：用正弦折线近似（半个周期 4px）
    const pts = [];
    for (let x = m.left; x <= pw - m.right; x += 2) {
      pts.push(`${x},${(y + Math.sin((x - m.left) / 2) * w).toFixed(2)}`);
    }
    add(el('polyline', { points: pts.join(' '), fill: 'none', stroke: color, 'stroke-width': w }));
  } else if (style === 'double') {
    for (const dy of [-1.5, 1.5]) add(el('line', { ...attrs, y1: y + dy, y2: y + dy }));
  } else if (style === 'thick') {
    add(el('line', { ...attrs, y1: y, y2: y, 'stroke-width': w * 3 }));
  } else {
    add(el('line', { ...attrs, y1: y, y2: y }));
  }
}

function runColor(r) { return r.color || '#000000'; }

// 单条文本段（同一样式的连续原子）→ 一个 <text>
// SVG x 列表按"字符"消耗，因此多字符原子必须展开为逐字符 x（与 kdocs 同做法）
 function textEl(atoms, run, y, fontPx) {
  const cs = (run.charSpacePt || 0) * PT2PX;
  const glyphs = [];
  for (const a of atoms) {
    // 标点挤压原子（half）：kdocs/Word 模型是只压缩步进宽度、字形不缩放。
    // 但 CJK 字体里《（等开启标点的墨迹偏在 em 盒右侧，按槽位起点绘制会与
    // 后字相碰（kdocs 里《与后字有空隙）——按「墨迹中心对齐槽位中心」校正锚点。
    if (a.run.t === 'text' && a.half && a.text && a.text.length === 1 && a.w) {
      const ink = textInk(a.text, fontPx, run.bold, run.italic, runFont(run));
      const anchor = a.x + a.w / 2 - (ink.inkL + ink.inkR) / 2;
      glyphs.push({ ch: a.text, x: anchor });
      continue;
    }
    if (a.run.t === 'text' && a.text.length > 1) {
      let cx = a.x;
      for (const ch of a.text) {
        glyphs.push({ ch, x: cx });
        cx += measureText(ch, fontPx, run.bold, run.italic, runFont(run), cs);
      }
    } else {
      glyphs.push({ ch: a.text, x: a.x });
    }
  }
  const mkText = () => {
    const t = el('text', {
      'font-family': resolveFontFamily(runFont(run)),
      'font-size': fontPx + 'px',
      fill: runColor(run),
      'xml:space': 'preserve'
    });
    if (run.bold) t.setAttribute('font-weight', 'bold');
    if (run.italic) t.setAttribute('font-style', 'italic');
    const deco = [];
    if (run.underline) deco.push('underline');
    // 删除线只由 renderLine 里的 SVG <line> 绘制（stroke-width=1 细线）。
    // 不再叠加 CSS text-decoration:line-through——两者叠加会让横线明显偏粗。
    if (deco.length) t.setAttribute('text-decoration', deco.join(' '));
    return t;
  };
  const parts = [];
  if (glyphs.length) {
    const t = mkText();
    t.setAttribute('x', glyphs.map(g => round2(g.x)).join(' '));
    t.setAttribute('y', glyphs.map(() => round2(y)).join(' '));
    t.textContent = glyphs.map(g => g.ch).join('');
    // 突出显示（文字底色）
    if (run.hl) {
      const hg = el('g', {});
      const x0 = round2(glyphs[0].x);
      const last = glyphs[glyphs.length - 1];
      const x1 = round2(last.x + measureText(last.ch, fontPx, run.bold, run.italic, runFont(run), cs));
      hg.appendChild(el('rect', { x: x0, y: round2(y - fontPx * 0.88), width: Math.max(2, round2(x1 - x0)), height: round2(fontPx * 1.18), fill: run.hl }));
      hg.appendChild(t);
      parts.push(hg);
    } else {
      parts.push(t);
    }
  }
  if (parts.length === 1) return parts[0];
  const g = el('g', {});
  parts.forEach(pt => g.appendChild(pt));
  return g;
}
function round2(n) { return Math.round(n * 100) / 100; }

// ============================================================
// 渲染整篇文档到容器
// ============================================================
export class Renderer {
  [key: string]: any
  constructor(container: any) {
    this.container = container;
    this.pageEls = [];      // 每个 page 的外层 div
  }

  render(doc, layout, sel, caret, imeText, zoom, extra) {
    this.container.innerHTML = '';
    this.pageEls = [];
    const cellSel = extra && extra.cellSel;
    const imgSel = extra && extra.imgSel;
    // 查找结果淡黄高亮（与当前选中项的蓝色选区叠加，不修改文档 run 样式）
    this._finds = (extra && extra.finds) || null;
    // 缓存 overlay 所需状态，供 updateOverlay 局部重绘（拖选时不重建整篇 DOM）
    this._ov = { doc, layout, sel, caret, imeText, cellSel, finds: this._finds };
    // 段落文档顺序表：跨段选区高亮中间段落（renderSelection → selectionOnLine 用）
    this._paraOrder = buildParaOrder(doc);
    const total = layout.pages.length;
    for (let i = 0; i < total; i++) {
      const pg = layout.pages[i];
      const pw = pg.w || PAGE_W, ph = pg.h || PAGE_H;
      const wrap = document.createElement('div');
      wrap.className = 'canvas-unit';
      wrap.style.width = pw + 'px';
      wrap.style.height = ph + 'px';
      const svg = this.renderPage(doc, pg, i, total, sel, caret, imeText, cellSel, imgSel, this._finds);
      wrap.appendChild(svg);
      this.container.appendChild(wrap);
      this.pageEls.push(wrap);
    }
  }

  // 只更新选区 / 高亮 / 光标 overlay，不重建页面正文 DOM。
  // 拖选鼠标每帧只调这个：159 页文档从 ~460ms 降到数毫秒。
  updateOverlay(sel, caret, cellSel) {
    const ov = this._ov;
    if (!ov || !this.pageEls || !this.pageEls.length) return false;
    if (sel !== undefined) ov.sel = sel;
    if (caret !== undefined) ov.caret = caret;
    if (cellSel !== undefined) ov.cellSel = cellSel;
    const { doc, layout, sel: s, caret: c, imeText, finds, cellSel: cs } = ov;
    for (let i = 0; i < this.pageEls.length; i++) {
      const svg = this.pageEls[i] && this.pageEls[i].querySelector('svg');
      if (!svg) continue;
      // 清掉旧 overlay 节点（含上一次的单元格高亮）
      for (const n of [...svg.querySelectorAll('[data-ov]')]) n.remove();
      const pg = layout.pages[i];
      if (!pg) continue;
      if (finds && finds.length) this.renderFindHighlights(svg, pg, finds);
      if (cs && cs.table) this.renderCellSelection(svg, pg, cs);
      if (s && !s.collapsed) this.renderSelection(svg, pg, s);
      if (c) this.renderCaret(svg, pg, c, imeText);
    }
    return true;
  }

  // 单元格区域高亮：全量渲染与局部 overlay 共用同一实现，
  // 节点带 data-ov 标记，拖动过程中可逐帧增量刷新（无需全量重排/重绘）。
  renderCellSelection(svg, pg, cellSel) {
    if (!cellSel || !cellSel.table) return;
    const r0 = Math.min(cellSel.r0, cellSel.r1), r1 = Math.max(cellSel.r0, cellSel.r1);
    const c0 = Math.min(cellSel.c0, cellSel.c1), c1 = Math.max(cellSel.c0, cellSel.c1);
    const hg = el('g', { 'data-ov': 'cellsel', fill: '#9dc4f5', opacity: 0.4 });
    for (const item of pg.body) {
      if (item.kind !== 'tablerow' || item.table !== cellSel.table) continue;
      if (item.rowIdx === undefined || item.rowIdx < r0 || item.rowIdx > r1) continue;
      for (const dr of item.drawRects) {
        if (dr.colIdx === undefined) continue;
        const dc1 = dr.colIdx + (dr.colSpan || 1) - 1;
        if (dc1 < c0 || dr.colIdx > c1) continue;
        hg.appendChild(el('rect', { x: round2(dr.x), y: round2(item.y), width: round2(dr.w), height: round2(dr.h || item.height) }));
      }
    }
    if (hg.childNodes.length) svg.appendChild(hg);
  }

  renderPage(doc, pg, idx, total, sel, caret, imeText, cellSel, imgSel, finds) {
    const pw = pg.w || PAGE_W, ph = pg.h || PAGE_H;
    this._selCtx = { bodyRight: pw - ((pg.margins || doc.margins).right) };
    const svg = el('svg', { version: '1.1', width: pw, height: ph, viewBox: `0 0 ${pw} ${ph}` });
    const m = pg.margins || doc.margins;
    const bodyTop = pg.bodyTop;

    // ---- 页眉 ----
    const hcfg = pg.headCfg || doc.header;
    const hc = pg.headerCfg;
    // 页码文案：样式即格式（kdocs 页码样式每个自带模板），样式/起始编号/应用范围同一套语义。
    // 页眉与页脚共用：rawNo 为该页在文档中的物理页号
    const pageNumLabel = (fc) => {
      const rawNo = pg.pageNo || (idx + 1), rawTot = pg.pageTotal || total;
      const start = Math.max(1, parseInt(fc.pageNumStart || 1, 10) || 1);
      const scope = fc.pageNumScope || 'all';
      const startPage = Math.max(1, parseInt(fc.pageNumStartPage || 1, 10) || 1);
      if (scope === 'fromHere' && rawNo < startPage) return null;
      const no = rawNo - 1 + start, tot = rawTot - 1 + start;
      const style = fc.pageNumStyle || 'decimal';
      const nd = (v) => pageNumDigits(v, style);
      const cnv = (v) => pageNumDigits(v, 'cn');
      switch (style) {
        case 'pageNum': return `第 ${nd(no)} 页`;
        case 'pageNumTotal': return `第 ${nd(no)} 页 共 ${nd(tot)} 页`;
        case 'slash': return `${nd(no)} / ${nd(tot)}`;
        case 'pageCn': return `第${cnv(no)}页`;
        case 'cnPageTotal': return `第${cnv(no)}页共${cnv(tot)}页`;
        default: return nd(no);   // 1,2,3... / - 1 - / (1) / 罗马 / 字母 / 中文数字…
      }
    };
    const hasHeadLines = !!(pg.headLines && pg.headLines.length);
    // 页眉可见条件：有文字行，或只设了页码（kdocs：页码可单独插在页眉区域）
    if (hc ? hc.show : (hcfg && hcfg.show && hasHeadLines)) {
      const g = el('g', { class: 'hf-layer' });
      // 页眉文字顶格（kdocs）：与编辑域内文字同一位置，退出编辑域后内容仍在行首显示。
      // 文字放在 .hf-texts 子组：退出编辑域后整体淡化（kdocs 的页眉灰显），分割线不受影响
      const tg = el('g', { class: 'hf-texts' });
      let hy = hfHeaderTop(m);
      let lastTop = hy, lastLn = null;
      for (const ln of pg.headLines || []) {
        this.renderLine(tg, ln, hy + (ln._asc != null ? ln._asc : ln.height * 0.82), doc, null);
        if (ln.floats) this.renderHFFloats(tg, ln, hy);
        lastTop = hy; lastLn = ln;
        hy += ln.height + 4;
      }
      g.appendChild(tg);
      // 页眉页码（kdocs「页眉左侧/中间/右侧」预设）：浮层——直接浮在分割线上方，
      // 不占排版行（分割线仍紧贴末行文字、正文上沿不变）；位置按 pageNumPos 对齐
      // （双面打印 = 奇偶镜像）
      const divY0 = hasHeadLines ? hfDividerYAt(lastTop, lastLn || { height: 20 }) : null;
      if (hc && hc.pageNum) {
        const label = pageNumLabel(hc);
        if (label) {
          const al = hc.align || 'center';
          const anchor = al === 'center' ? 'middle' : (al === 'right' ? 'end' : 'start');
          const ax = al === 'center' ? pw / 2 : (al === 'right' ? pw - m.right : m.left);
          // 有文字行：基线与末行文字对齐（底边对齐，kdocs 同款）；纯页码页眉：区域顶部
          const baseY = lastLn
            ? lastTop + (lastLn._asc != null ? lastLn._asc : lastLn.height * 0.82)
            : hfHeaderTop(m) + HF_BASE_PT * PT2PX * 0.82;
          // data-hf-pn 标记：页眉编辑态不隐藏此节点（kdocs：页码域在编辑层始终可见），
          // 且 _hfRepaintDivider 在编辑中实时重定位它
          const pn = el('text', { x: round2(ax), y: round2(baseY), 'text-anchor': anchor, 'font-size': 9, fill: '#555', 'font-family': '宋体, serif', 'data-hf-pn': '1' });
          pn.textContent = label;
          tg.appendChild(pn);
        }
      }
      // 分割线紧贴末行文字墨迹底（kdocs 红线效果，只留细缝）；页码是浮层，不影响分割线位置
      if (hasHeadLines && hcfg) drawHFDivider(g, hcfg, m, pw, divY0);
      svg.appendChild(g);
    }

    // ---- 正文 ----
    const g = el('g', {});
    for (const item of pg.body) {
      if (item.kind === 'parabg') this.renderParaBg(g, item);
      else if (item.kind === 'line') this.renderLine(g, item, item.y + (item.textDy || 0), doc, sel);
      else if (item.kind === 'tablerow') this.renderTableRow(g, item, sel, doc);
      else if (item.kind === 'tableline') this.renderLine(g, item, item.y + (item.textDy || 0), doc, sel);
      else if (item.kind === 'tablerowline') { /* 边框由 tablerow 处理 */ }
    }
    // 衬于文字下方的浮动图片（画在正文下层，文字覆盖其上）
    for (const item of pg.body) {
      if (item.kind === 'floatimg' && item.wrap === 'behind') this.renderFloatImg(svg, item);
    }
    svg.appendChild(g);
    // 其余浮动图片（square/topBottom/front）画在文字上层
    for (const item of pg.body) {
      if (item.kind === 'floatimg' && item.wrap !== 'behind') this.renderFloatImg(svg, item);
    }

    // ---- 表格单元格区域选区（画在底纹之上：否则被表头灰底完全盖住不可见）----
    this.renderCellSelection(svg, pg, cellSel);

    // ---- 图片编辑态：选中框 + 手柄 / 裁剪覆盖 ----
    if (imgSel && imgSel.rect && imgSel.rect.pageIdx === idx) {
      const { x, y, w, h } = imgSel.rect;
      const imgG = el('g', {});
      if (imgSel.crop) {
        // 裁剪模式：裁剪区外压暗 + 裁剪框白虚线 + 角手柄
        const c = imgSel.crop;
        const cx0 = x + Math.min(c.x0, c.x1) * w, cx1 = x + Math.max(c.x0, c.x1) * w;
        const cy0 = y + Math.min(c.y0, c.y1) * h, cy1 = y + Math.max(c.y0, c.y1) * h;
        const dim = el('g', { fill: '#000', opacity: 0.45 });
        dim.appendChild(el('rect', { x: round2(x), y: round2(y), width: round2(w), height: round2(cy0 - y) }));
        dim.appendChild(el('rect', { x: round2(x), y: round2(cy1), width: round2(w), height: round2(y + h - cy1) }));
        dim.appendChild(el('rect', { x: round2(x), y: round2(cy0), width: round2(cx0 - x), height: round2(cy1 - cy0) }));
        dim.appendChild(el('rect', { x: round2(cx1), y: round2(cy0), width: round2(x + w - cx1), height: round2(cy1 - cy0) }));
        imgG.appendChild(dim);
        imgG.appendChild(el('rect', { x: round2(cx0), y: round2(cy0), width: round2(cx1 - cx0), height: round2(cy1 - cy0), fill: 'none', stroke: '#fff', 'stroke-width': 1.2, 'stroke-dasharray': '4,3' }));
        for (const [hx, hy] of [[cx0, cy0], [cx1, cy0], [cx0, cy1], [cx1, cy1]]) {
          imgG.appendChild(el('rect', { x: round2(hx - 4), y: round2(hy - 4), width: 8, height: 8, fill: '#fff', stroke: '#4285f4', 'stroke-width': 1.2 }));
        }
      } else {
        imgG.appendChild(el('rect', { x: round2(x), y: round2(y), width: round2(w), height: round2(h), fill: 'none', stroke: '#4285f4', 'stroke-width': 1.4 }));
        const mx = x + w / 2, my = y + h / 2;
        for (const [hx, hy] of [[x, y], [mx, y], [x + w, y], [x + w, my], [x + w, y + h], [mx, y + h], [x, y + h], [x, my]]) {
          imgG.appendChild(el('rect', { x: round2(hx - 3.5), y: round2(hy - 3.5), width: 7, height: 7, fill: '#fff', stroke: '#4285f4', 'stroke-width': 1.2 }));
        }
      }
      svg.appendChild(imgG);
    }

    // ---- 脚注 ----
    if (pg.footnotes && pg.footnotes.length) {
      let fy = ph - m.bottom - pg.footH + 6;
      const sepY = fy - 4;
      const sepW = pg.footSepW || Math.round((pw - m.left - m.right) / 3);
      svg.appendChild(el('line', { x1: m.left, y1: sepY, x2: m.left + sepW, y2: sepY, stroke: '#444', 'stroke-width': 0.8 }));
      for (const fn of pg.footnotes) {
        const para = { uid: -1, type: 'p', align: 'left', runs: fn.runs, indent: 0, lineSpacing: 1.0 };
        for (const ln of fn.lines) {
          // layout 的 buildFootnotes 已按 atomWidth 逐字累加生成 x/w；旧实现把所有
          // atom 的 x 都写成 m.left+18，整段文字叠成一团。这里直接取真实 x。
          const atoms = ln.atoms.map(a => ({ text: a.text, run: a.run, x: a.x != null ? a.x : m.left, w: a.w || 0 }));
          this.renderLine(g, { atoms, width: ln.width || 0 }, fy + (ln._asc != null ? ln._asc : ln.height * 0.82), doc, null, fn.fid);
          fy += ln.height;
        }
      }
    }

    // ---- 尾注（文末独立页）：短分隔线 + 上标 i + 正文，排在版心顶部 ----
    if (pg.endnotes && pg.endnotes.length) {
      let ey = pg.bodyTop != null ? pg.bodyTop : m.top;
      const sepW = pg.endnoteSepW || Math.round((pw - m.left - m.right) / 3);
      svg.appendChild(el('line', { x1: m.left, y1: ey, x2: m.left + sepW, y2: ey, stroke: '#444', 'stroke-width': 0.8 }));
      ey += 8;
      for (const en of pg.endnotes) {
        for (const ln of en.lines) {
          const atoms = ln.atoms.map(a => ({ text: a.text, run: a.run, x: a.x != null ? a.x : m.left, w: a.w || 0 }));
          this.renderLine(g, { atoms, width: ln.width || 0 }, ey + (ln._asc != null ? ln._asc : ln.height * 0.82), doc, null, en.fid);
          ey += ln.height;
        }
      }
    }

    // ---- 页脚 / 页码 ----
    // footerCfg 由排版层逐页生成；此兜底仅用于旧序列化文档
    const fcfg0 = pg.footCfg || doc.footer;
    const fc = pg.footerCfg || (fcfg0 && fcfg0.show ? {
      show: true, pageNum: !!fcfg0.pageNum, pageNumStyle: fcfg0.pageNumStyle || 'decimal',
      align: fcfg0.align || 'center', text: paraText({ runs: fcfg0.runs || [] }),
    } : null);
    if (fc && fc.show) {
      const fbase = ph - hfFooterMargin(m) + 10;
      const align = fc.align || 'center';
      const anchor = align === 'center' ? 'middle' : (align === 'right' ? 'end' : 'start');
      const ax = align === 'center' ? pw / 2 : (align === 'right' ? pw - m.right : m.left);
      if (pg.footLines && pg.footLines.length) {
        // 多行页脚从下往上堆叠（末行贴 fbase）；文字放 .hf-texts 子组（退出编辑域后灰显）
        const tg = el('g', { class: 'hf-texts' });
        const n = pg.footLines.length;
        pg.footLines.forEach((ln, i) => {
          const base = fbase - (n - 1 - i) * (ln.height + 4);
          this.renderLine(tg, ln, base, doc, null);
          if (ln.floats) this.renderHFFloats(tg, ln, base - (ln._asc != null ? ln._asc : ln.height * 0.82));
        });
        svg.appendChild(tg);
        // 页脚上框线（pBdr top）：与页眉分割线同款样式/颜色，用 drawHFDivider 统一渲染，
        // 并挂到独立的 .hf-foot-layer 便于编辑态精确定位替换（不再写死 #999/0.7px）。
        // 空层始终创建：编辑态从「无线条」选样式时有容器可画。
        const fl = el('g', { class: 'hf-foot-layer' });
        if (fc.border) {
          const h0 = pg.footLines[0].height;
          const topY = fbase - (n - 1) * (h0 + 4) - (pg.footLines[0]._asc != null ? pg.footLines[0]._asc : h0 * 0.82) - 5;
          // fcfg0 = 该节的完整 HF 配置（含 borderStyle/borderColor/borderWidth）；
          // fc 是渲染摘要，只有 border 布尔值，不足以还原样式
          drawHFDivider(fl, fcfg0, m, pw, topY);
        }
        svg.appendChild(fl);
      } else if (fc.text && fc.text.trim()) {
        const t = el('text', { x: ax, y: fbase, 'text-anchor': anchor, 'font-size': 9, fill: '#666', 'font-family': '宋体, serif' });
        t.textContent = fc.text;
        svg.appendChild(t);
      }
      // 页码（kdocs「页码设置」：样式 / 起始编号 / 应用范围 / 位置）
      if (fc.pageNum) {
        const label = pageNumLabel(fc);
        if (label) {
          const pnY = (pg.footLines && pg.footLines.length) ? fbase + 14 : fbase + 16;
          const pn = el('text', { x: ax, y: pnY, 'text-anchor': anchor, 'font-size': 10, fill: '#555', 'font-family': '宋体, serif', 'data-hf-pn': '1' });
          pn.textContent = label;
          svg.appendChild(pn);
        }
      }
    }

    // ---- 查找结果高亮（先画淡黄，再画当前选区的蓝色，避免盖住当前项）----
    if (finds && finds.length) this.renderFindHighlights(svg, pg, finds);

    // ---- 选区 ----
    if (sel && !sel.collapsed) this.renderSelection(svg, pg, sel);

    // ---- 每页固定纸张边距角标（kdocs renderLayoutCorner：四个 L 形直角）----
    this.renderHFRangeGuides(svg, m, pw, ph);

    // ---- 光标 + IME ----
    if (caret) this.renderCaret(svg, pg, caret, imeText);

    return svg;
  }

  // 页边距角标由分节页边距与页面尺寸计算：
  // 缺省 1440/1440/1800/1800 twips 对应 96/96/120/120 px；
  // 四边坐标分别为 left、width-right、top、height-bottom。
  // 角标默认臂长 24px、颜色 #0D0D0D1F、线宽 1。
  //
  // 因此四个角标是固定的纸张几何：只由纸张宽高 + 四边页边距决定，与页眉/页脚
  // 内容、分割线、headLines/footLines、编辑中增删行完全无关。纸张预设或横竖版
  // 改变时 page.w/page.h 随之交换，pw/ph 自动带入；页边距改变由 m 自动带入。
  // 类名/键名沿用历史 hf-range-guide、header-*/footer-* 仅为兼容既有测试。
  renderHFRangeGuides(svg, m, pw, ph) {
    const g = el('g', { class: 'hf-range-guide', 'pointer-events': 'none', 'shape-rendering': 'crispEdges' });
    const arm = 24;                          // kdocs renderRightAngle 默认臂长
    const left = (m && m.left) || 120;       // 1800 twips / 15（kdocs 缺省）
    const right = (m && m.right) || 120;
    const top = (m && m.top) || 96;          // 1440 twips / 15
    const bottom = (m && m.bottom) || 96;
    const xL = Math.round(left) + 0.5;       // +0.5 配合 crispEdges 对齐 1px 线
    const xR = Math.round(pw - right) + 0.5;
    const yT = Math.round(top) + 0.5;
    const yB = Math.round(ph - bottom) + 0.5;
    const stroke = '#e2e2e2';                // ≈ kdocs #0D0D0D1F 叠加在白纸上
    const line = (x1, y1, x2, y2, key) => g.appendChild(el('line', {
      x1: round2(x1), y1: round2(y1), x2: round2(x2), y2: round2(y2),
      stroke, 'stroke-width': 1, 'data-hf-guide': key,
    }));
    // 顶部：左 ┐ / 右 ┌（横臂向纸外、竖臂向页内，横竖两臂均固定 24px）
    line(xL - arm, yT, xL, yT, 'header-left');
    line(xL, yT, xL, yT + arm, 'header-left');
    line(xR, yT, xR + arm, yT, 'header-right');
    line(xR, yT, xR, yT + arm, 'header-right');
    // 底部：左 ┘ / 右 └
    line(xL - arm, yB, xL, yB, 'footer-left');
    line(xL, yB - arm, xL, yB, 'footer-left');
    line(xR, yB, xR + arm, yB, 'footer-right');
    line(xR, yB - arm, xR, yB, 'footer-right');
    svg.appendChild(g);
  }

  renderFloatImg(svg, item) {
    const img = el('image', { x: round2(item.x), y: round2(item.y), width: round2(item.w), height: round2(item.h), href: item.run.src, preserveAspectRatio: 'none' });
    svg.appendChild(img);
  }

  // 页眉/页脚里的锚定浮动图片（logo 等）：floats 存于 HF 行对象，y 相对行顶
  renderHFFloats(g, ln, lineTop) {
    for (const f of ln.floats || []) {
      g.appendChild(el('image', {
        x: round2(f.hfFloat.pageAbs ? f.hfFloat.x : (ln.x0 || 0) + f.hfFloat.x),
        y: round2(lineTop + f.hfFloat.y),
        width: round2(f.width), height: round2(f.height),
        href: f.src, preserveAspectRatio: 'none',
        // data-hf-img：页眉图片命中 / 编辑态保留显示 / 点击不退出编辑域的标记
        'data-hf-img': '1',
      }));
    }
  }

  renderHFText(svg, runs, y, align) {
    const t = el('text', { 'font-size': 9, fill: '#666', 'font-family': '宋体, serif', x: align === 'center' ? PAGE_W / 2 : 120, y, 'text-anchor': align === 'center' ? 'middle' : 'start' });
    t.textContent = paraText({ runs });
    svg.appendChild(t);
  }

  // 项目符号：作为行附着图形绘制，不进入 atoms（光标/选区偏移保持纯文本口径）
  // 垂直位置按当前 run 的实际字形墨迹中心（基线 - inkMid），不同字体/字号都能
  // 贴住可见文字；尺寸随字号等比缩放（默认 16px 行对应 r=2.2）。
  bulletEl(b, y) {
    const fp = b.fontPx || 16;
    const s = Math.max(0.75, Math.min(fp / 16, 2.6));
    const mid = b.inkMid != null ? b.inkMid : (b.asc || fp * 0.88) / 2;
    const x = round2(b.x), cy = round2(y - mid);
    const common = { 'data-bullet': b.style };
    if (b.style === 'arrow') return el('path', { ...common, d: `M${x} ${round2(cy - 2.6 * s)}L${round2(x + 4.6 * s)} ${cy}L${x} ${round2(cy + 2.6 * s)}Z`, fill: '#333' });
    if (b.style === 'check') return el('path', { ...common, d: `M${x} ${cy}l${round2(1.7 * s)} ${round2(1.7 * s)} ${round2(3.1 * s)} ${round2(-3.7 * s)}`, fill: 'none', stroke: '#333', 'stroke-width': round2(1.5 * s), 'stroke-linecap': 'round', 'stroke-linejoin': 'round' });
    if (b.style === 'diamond') return el('path', { ...common, d: `M${round2(x + 2.3 * s)} ${round2(cy - 3 * s)}L${round2(x + 4.6 * s)} ${cy}L${round2(x + 2.3 * s)} ${round2(cy + 3 * s)}L${x} ${cy}Z`, fill: '#333' });
    if (b.style === 'square') return el('rect', { ...common, x, y: round2(cy - 2.3 * s), width: round2(4.6 * s), height: round2(4.6 * s), fill: '#333' });
    if (b.style === 'circle') return el('circle', { ...common, cx: round2(x + 2.3 * s), cy, r: round2(2.2 * s), fill: 'none', stroke: '#333', 'stroke-width': round2(1.1 * s) });
    if (b.style === 'squareBold') return el('rect', { ...common, x, y: round2(cy - 2.5 * s), width: round2(4.6 * s), height: round2(4.6 * s), fill: 'none', stroke: '#333', 'stroke-width': round2(1.6 * s) });
    // 空心菱形（kdocs 预览第 7 项）
    if (b.style === 'diamondOutline') return el('path', { ...common,
      d: `M${round2(x + 2.3 * s)} ${round2(cy - 3 * s)}L${round2(x + 4.6 * s)} ${cy}L${round2(x + 2.3 * s)} ${round2(cy + 3 * s)}L${x} ${cy}Z`,
      fill: 'none', stroke: '#333', 'stroke-width': round2(1.1 * s) });
    // 带点菱形（kdocs 预览第 8 项）：原版是四个小菱形组成的花形，直接复用 kdocs path
    // （52 格内中心约 14.1,14.1）。花形由四个小菱形组成，留白多；按 1.0*s 放大，
    // 整体视觉尺寸才与实心圆/方块/菱形等其他符号相当（0.78*s 明显偏小）。
    if (b.style === 'diamondDot') {
      const g = el('g', common);
      const inner = el('g', { transform: `translate(${round2(x + 2.3 * s)} ${cy}) scale(${round2(1.0 * s)}) translate(-14.1 -14.1)` });
      for (const p of KD_BULLETS[6].paths.slice(3, 7)) inner.appendChild(el('path', { d: p.d, fill: '#333', 'fill-rule': p.fillRule || undefined }));
      g.appendChild(inner);
      return g;
    }
    return el('circle', { ...common, cx: round2(x + 2.3 * s), cy, r: round2(2.2 * s), fill: '#333' }); // disc 默认
  }

  // 编号：作为行附着 <text> 绘制，与项目符号共用首行标记位，不进入 atoms
  numberEl(b, y) {
    const t = el('text', {
      'data-number': b.number,
      x: round2(b.x), y: round2(y),
      'font-size': round2(b.fontPx || 16),
      'font-family': resolveFontFamily(b.fontFamily || null),
      fill: '#333',
    });
    t.textContent = b.number;
    return t;
  }

  renderLine(g?: any, item?: any, y?: any, doc?: any, sel?: any, footnoteId?: any) {
    // 目录项（带文档内链接锚点）：文字给手型光标，与 kdocs 的可点击目录一致
    const isToc = !!(item.para && item.para.tocAnchor);
    if (item.bullet) {
      g.appendChild(item.bullet.number ? this.numberEl(item.bullet, y) : this.bulletEl(item.bullet, y));
    }
    // 制表符点线（目录条目 leader：dot/hyphen/underscore）
    if (item.tabLeader) {
      const tl = item.tabLeader;
      const dash = tl.leader === 'hyphen' ? '3 2.5' : tl.leader === 'underscore' || tl.leader === 'heavy' ? null : '1 3';
      const ly = y - 2;
      if (dash) {
        g.appendChild(el('line', { x1: round2(tl.from), y1: round2(ly), x2: round2(tl.to), y2: round2(ly), stroke: '#555', 'stroke-width': 0.8, 'stroke-dasharray': dash }));
      } else {
        g.appendChild(el('line', { x1: round2(tl.from), y1: round2(ly), x2: round2(tl.to), y2: round2(ly), stroke: '#555', 'stroke-width': 0.9 }));
      }
    }
    // 相同样式连续字符分组
    const groups = [];
    for (const a of item.atoms) {
      if (a.run.t === 'ptab') continue;
      const last = groups[groups.length - 1];
      if (last && sameStyle(last.run, a.run)) last.chars.push(a);
      else groups.push({ run: a.run, chars: [a] });
    }
    for (const grp of groups) {
      const fontPx = grp.run.t === 'text' ? runSizePx(grp.run, DEF_PT) : (grp.run.height || DEF_PT * 4 / 3);
      if (grp.run.t === 'img') {
        for (const c of grp.chars) {
          const img = el('image', { x: round2(c.x), y: round2(y - (grp.run.height || 60)) + 4, width: grp.run.width, height: grp.run.height, href: grp.run.src, preserveAspectRatio: 'none' });
          g.appendChild(img);
        }
        continue;
      }
      if (grp.run.t === 'fnref') {
        // kdocs 的引用标记是「黑色小号上标数字/罗马数字」，用正文同款字体，
        // 而不是蓝色 serif 的 ①。basePx 取正文字号（导入时已清掉 run 的 vertAlign，
        // 避免 runSizePx 再缩一次），字形缩到 65%，基线抬 0.45em。
        const basePx = runSizePx(grp.run, DEF_PT);
        const markPx = basePx * SUPER_SUB_SCALE;
        const supY = y - basePx * 0.45;
        for (const c of grp.chars) {
          const t = el('text', {
            x: round2(c.x), y: round2(supY), 'font-size': round2(markPx),
            fill: runColor(grp.run), 'font-family': resolveFontFamily(runFont(grp.run)),
            'data-fnref': grp.run.mark || '1',
          });
          t.textContent = grp.run.mark || '1';
          g.appendChild(t);
        }
        continue;
      }
      // 上标/下标：字形已由 runSizePx 缩小，这里按基线抬升/下沉。
      // 偏移相对缩小后的字号：上标抬 ~0.45em，下标沉 ~0.18em。
      const va = grp.run.vertAlign;
      const yBase = va === 'super' ? y - fontPx * 0.45 : va === 'sub' ? y + fontPx * 0.18 : y;
      const t = textEl(grp.chars, grp.run, yBase, fontPx);
      if (isToc) t.setAttribute('data-toc', '1');
      g.appendChild(t);
      if (grp.run.underline) {
        const w = grp.chars.reduce((s, c) => s + c.w, 0);
        g.appendChild(el('line', { x1: round2(grp.chars[0].x), y1: round2(yBase + 2), x2: round2(grp.chars[0].x + w), y2: round2(yBase + 2), stroke: runColor(grp.run), 'stroke-width': 1 }));
      }
      if (grp.run.strike) {
        const w = grp.chars.reduce((s, c) => s + c.w, 0);
        g.appendChild(el('line', { x1: round2(grp.chars[0].x), y1: round2(yBase - fontPx * 0.3), x2: round2(grp.chars[0].x + w), y2: round2(yBase - fontPx * 0.3), stroke: runColor(grp.run), 'stroke-width': 1 }));
      }
    }
  }

  // 段落底纹 w:shd + 段落边框 w:pBdr：满版心宽，画在文字行之前。
  renderParaBg(g, item) {
    const { x, y, w, h, shade, borders } = item;
    if (shade) g.appendChild(el('rect', { x: round2(x), y: round2(y), width: round2(w), height: round2(h), fill: shade, stroke: 'none' }));
    if (!borders) return;
    for (const [side, spec] of [['top', borders.top], ['bottom', borders.bottom], ['left', borders.left], ['right', borders.right]]) {
      if (!spec) continue;
      const lw = spec.w || 0.75;
      const stroke = spec.color || '#000';
      const gap = Math.max(0, spec.space || 0);
      if (side === 'top') g.appendChild(el('line', { x1: round2(x), y1: round2(y - gap + lw / 2), x2: round2(x + w), y2: round2(y - gap + lw / 2), stroke, 'stroke-width': lw }));
      else if (side === 'bottom') g.appendChild(el('line', { x1: round2(x), y1: round2(y + h + gap - lw / 2), x2: round2(x + w), y2: round2(y + h + gap - lw / 2), stroke, 'stroke-width': lw }));
      else if (side === 'left') g.appendChild(el('line', { x1: round2(x + lw / 2), y1: round2(y), x2: round2(x + lw / 2), y2: round2(y + h), stroke, 'stroke-width': lw }));
      else g.appendChild(el('line', { x1: round2(x + w - lw / 2), y1: round2(y), x2: round2(x + w - lw / 2), y2: round2(y + h), stroke, 'stroke-width': lw }));
    }
  }

  // 嵌套表格（单元格内 tbl）：渲染层按本格区域绘制，复用逐边边框模型。
  // 编辑态不作为独立表格参与选区（命中仍落在外层单元格），与 kdocs 的只读展示一致。
  // kdocs 对照（sample.docx 的 One/Two/Three/Four 嵌套表）：
  // - 内表宽取 tblGrid 的绝对列宽（1343+1267tw ≈ 174px），不是 tblW 的 4000pct
  //   再按外层格宽折算；旧代码又把 pct 钳到 50%，内表只有外层格宽的一半。
  // - vMerge 起始格必须按跨行总高绘制，不能只画起始行（否则 Three 掉到边框外、
  //   左列多出一条本不存在的横线）。
  renderNestedTables(g, dr, rowY) {
    const list = dr.cell && dr.cell.nestedTables;
    if (!list || !list.length) return;
    const avail = Math.max(40, dr.w - 8);
    for (const tb of list) {
      const cols = tb.colWidths || [];
      const gridSum = cols.reduce((a, b) => a + b, 0);
      // 有 tblGrid 时优先用绝对列宽（Word/kdocs 口径）；仅无网格时回落到 tblW pct。
      const w = gridSum > 0
        ? Math.min(avail, gridSum)
        : Math.max(60, Math.min(avail, avail * Math.min((tb as any).widthPct || 50, 100) / 100));
      const x0 = dr.x + (dr.w - w) / 2;
      const widths = cols.map(c => w * c / (gridSum || 1));
      if (!widths.length) continue;
      const rows = tb.rows || [];
      const contentH = (c: any) => {
        let ch = 0;
        for (const p of c.paras || []) {
          const first = (p.runs || []).find((r: any) => r.t === 'text');
          const fs = first ? runSizePx(first, 12) : 15;
          ch += (p.spaceBefore ? p.spaceBefore * PT2PX : 0) + fs * 1.45;
        }
        return Math.max(ch, 20);
      };
      // 先算所有行高（跨行起始格的高度不重复计入单行），再让跨行格的段落总高
      // 能容纳在它跨越的行高中；不够时把差额加到起始行。
      const rowHs = rows.map((row: any) => {
        let rh = row.minHPx || 0;
        for (const c of row.cells || []) if ((c.rowSpan || 1) <= 1) rh = Math.max(rh, contentH(c));
        return Math.max(rh, 24);
      });
      rows.forEach((row: any, ri: number) => {
        for (const c of row.cells || []) {
          const rs = c.rowSpan || 1;
          if (rs <= 1) continue;
          const need = contentH(c);
          const have = rowHs.slice(ri, ri + rs).reduce((a: number, b: number) => a + b, 0);
          if (need > have) rowHs[ri] += need - have;
        }
      });
      const totalH = rowHs.reduce((a: number, b: number) => a + b, 0);
      // 行高合计通常等于外层格高；居中放置可兼容 trHeight 偏大的单元格。
      let yy = rowY + (dr.h ? Math.max(0, (dr.h - totalH) / 2) : 4);
      const pending = Array(widths.length).fill(0);
      for (let ri = 0; ri < rows.length; ri++) {
        const row = rows[ri];
        const rh = rowHs[ri];
        let k = 0, ci = 0;
        while (k < widths.length) {
          if (pending[k] > 0) { pending[k]--; k++; continue; }
          if (ci >= (row.cells || []).length) { k++; continue; }
          const c = row.cells[ci++];
          const cs = c.colSpan || 1, rs = c.rowSpan || 1;
          const ch = rowHs.slice(ri, ri + rs).reduce((a: number, b: number) => a + b, 0);
          let cw = 0;
          for (let q = 0; q < cs && k + q < widths.length; q++) cw += widths[k + q];
          const cx = x0 + widths.slice(0, k).reduce((a: number, b: number) => a + b, 0);
          if (c.shade) g.appendChild(el('rect', { x: round2(cx), y: round2(yy), width: round2(cw), height: round2(ch), fill: c.shade, stroke: 'none' }));
          const b = c.borders || null;
          if (b) {
            for (const [side, spec] of [['top', b.top], ['bottom', b.bottom], ['left', b.left], ['right', b.right]]) {
              if (!spec) continue;
              const lw = spec.w || 0.75, stroke = spec.color || '#000';
              if (side === 'top') g.appendChild(el('line', { x1: round2(cx), y1: round2(yy + lw / 2), x2: round2(cx + cw), y2: round2(yy + lw / 2), stroke, 'stroke-width': lw }));
              else if (side === 'bottom') g.appendChild(el('line', { x1: round2(cx), y1: round2(yy + ch - lw / 2), x2: round2(cx + cw), y2: round2(yy + ch - lw / 2), stroke, 'stroke-width': lw }));
              else if (side === 'left') g.appendChild(el('line', { x1: round2(cx + lw / 2), y1: round2(yy), x2: round2(cx + lw / 2), y2: round2(yy + ch), stroke, 'stroke-width': lw }));
              else g.appendChild(el('line', { x1: round2(cx + cw - lw / 2), y1: round2(yy), x2: round2(cx + cw - lw / 2), y2: round2(yy + ch), stroke, 'stroke-width': lw }));
            }
          } else {
            g.appendChild(el('rect', { x: round2(cx), y: round2(yy), width: round2(cw), height: round2(ch), fill: 'none', stroke: '#000', 'stroke-width': 0.8 }));
          }
          let ty = yy + 4;
          for (const p of c.paras || []) {
            const r = (p.runs || []).find((x: any) => x.t === 'text');
            const fs = r ? runSizePx(r, 12) : 15;
            if (r && r.text) {
              ty += (p.spaceBefore ? p.spaceBefore * PT2PX : 0);
              const t = el('text', { x: round2(cx + 4), y: round2(ty + fs * 0.82), 'font-size': fs, 'font-family': resolveFontFamily(runFont(r)), fill: runColor(r) });
              t.textContent = r.text;
              g.appendChild(t);
            }
            ty += fs * 1.45;
          }
          if (rs > 1) for (let q = 0; q < cs && k + q < widths.length; q++) pending[k + q] = rs - 1;
          k += cs;
        }
        yy += rh;
      }
    }
  }

  renderTableRow(g, item, sel, doc) {
    const { y, drawRects, height } = item;
    // 只画单元格边框/底色；rowSpan 单元格高度为跨行行高之和（跨页时被页边裁剪）
    // 边框模型：cell.borders 存在（docx 带tblBorders/tcBorders）→ 逐边画线（无边的边不画，
    // 公文版记表格只有上下横线、无竖线）；无模型（旧文档/无 tblBorders）→ 回落全网格 rect
    // 相邻格会在同一条共享线上各写一次 left/right（Calendar3 的 sz=24 两侧各 4px），
    // 逐格直画会叠成 8px 粗线；kdocs 按 OOXML 的共享边框只画一条，这里按位置去重。
    const drawnV = new Set();
    for (const dr of drawRects) {
      g.appendChild(el('rect', { x: round2(dr.x), y: round2(y), width: round2(dr.w), height: round2(dr.h || height), fill: dr.shade || 'none', stroke: 'none' }));
      const b = dr.cell && dr.cell.borders;
      if (!b) {
        // 有边框模型的表（含只给部分单元格写 tcBorders 的 Calendar3）：未声明的边不画。
        // 只有完全无边框信息的旧表才回落全网格。
        if (item.table && (item.table as any).hasBorderModel) continue;
        g.appendChild(el('rect', { x: round2(dr.x), y: round2(y), width: round2(dr.w), height: round2(dr.h || height), fill: 'none', stroke: '#000', 'stroke-width': 0.8 }));
        continue;
      }
      const h = dr.h || height;
      for (const [side, spec] of [['top', b.top], ['bottom', b.bottom], ['left', b.left], ['right', b.right]]) {
        if (!spec) continue;
        const lw = spec.w || 0.75;
        const stroke = spec.color || '#000';
        if (side === 'top') g.appendChild(el('line', { x1: round2(dr.x), y1: round2(y + lw / 2), x2: round2(dr.x + dr.w), y2: round2(y + lw / 2), stroke, 'stroke-width': lw }));
        else if (side === 'bottom') g.appendChild(el('line', { x1: round2(dr.x), y1: round2(y + h - lw / 2), x2: round2(dr.x + dr.w), y2: round2(y + h - lw / 2), stroke, 'stroke-width': lw }));
        else {
          // 共享竖边只画一次：以格边界（而非描边内侧）为键，两侧 left/right 落在同一位置。
          const bx = side === 'left' ? dr.x : dr.x + dr.w;
          const key = `${round2(bx)}|${round2(y)}|${round2(y + h)}`;
          if (drawnV.has(key)) continue;
          drawnV.add(key);
          g.appendChild(el('line', { x1: round2(bx), y1: round2(y), x2: round2(bx), y2: round2(y + h), stroke, 'stroke-width': lw }));
        }
      }
      this.renderNestedTables(g, dr, y);
    }
  }

  renderCellLine(g, item, y) {
    const groups = [];
    for (const a of item.atoms) {
      const last = groups[groups.length - 1];
      if (last && sameStyle(last.run, a.run)) last.chars.push(a);
      else groups.push({ run: a.run, chars: [a] });
    }
    for (const grp of groups) {
      if (grp.run.t !== 'text') continue;
      const fontPx = runSizePx(grp.run, DEF_PT);
      g.appendChild(textEl(grp.chars, grp.run, y, fontPx));
    }
  }

  // 高亮框高度只覆盖文字墨迹（asc + descent），不把行距 leading 算进去。
  // item.height 是整行行高（约 1.45×字号，行距空间落在文字下方），直接拿来画高亮
  // 会在文字下方多出一截空白色块；kdocs 只高亮文字本身。
  _hlInkRect(item) {
    // 默认文档文字有 textDy 垂直居中偏移，选区/查找高亮需同步下移才能贴合墨迹。
    const top = item.y - (item.asc != null ? item.asc : item.height * 0.82) + (item.textDy || 0);
    let fontPx = 0, bold = false, italic = false, font = null;
    const atoms = item.atoms || [];
    for (const a of atoms) {
      if (a && a.run && a.text) { fontPx = runSizePx(a.run, DEF_PT); bold = !!a.run.bold; italic = !!a.run.italic; font = runFont(a.run); break; }
    }
    if (!fontPx) fontPx = 16;
    // 用字体自然 descent 收底：墨迹顶(from asc)到基线的距离已由 asc 给出，
    // 再补一段 descent 即覆盖文字下沿，不触及行距空白。
    const height = (item.asc != null ? item.asc : fontPx * 0.88) + fontDescent(fontPx, bold, italic, font);
    return { top, height };
  }

  renderSelection(svg, pg, sel) {
    // 收集本页所有行做逐行高亮
    const g = el('g', { fill: '#378ADD', opacity: 0.35, 'data-ov': 'sel' });
    for (const item of pg.body) {
      if (item.kind !== 'line' && item.kind !== 'tableline') continue;
      const { lineRects } = selectionOnLine(item, sel, this._paraOrder, this._selCtx);
      if (!lineRects.length) continue;
      const ink = this._hlInkRect(item);
      for (const r of lineRects) {
        g.appendChild(el('rect', { x: round2(r.x), y: round2(ink.top), width: round2(r.w), height: round2(ink.height) }));
      }
    }
    svg.appendChild(g);
  }

  // 查找结果的淡黄高亮：复用 selectionOnLine 逐行算矩形，不改动文档 run 样式
  renderFindHighlights(svg, pg, finds) {
    const g = el('g', { fill: '#FFD54A', opacity: 0.55, 'data-find-highlight': '1', 'data-ov': 'find' });
    for (const m of finds) {
      if (!m || m.start === m.end) continue;
      const sel = { anchorPid: m.pid, anchorOff: m.start, focusPid: m.pid, focusOff: m.end, collapsed: false };
      for (const item of pg.body) {
        if (item.kind !== 'line' && item.kind !== 'tableline') continue;
        if (!item.para || item.para.uid !== m.pid) continue;
        const { lineRects } = selectionOnLine(item, sel, this._paraOrder, this._selCtx);
        if (!lineRects.length) continue;
        const ink = this._hlInkRect(item);
        for (const r of lineRects) {
          g.appendChild(el('rect', {
            x: round2(r.x), y: round2(ink.top),
            width: round2(r.w), height: round2(ink.height),
          }));
        }
      }
    }
    if (g.childNodes.length) svg.appendChild(g);
  }

  renderCaret(svg, pg, caret, imeText) {
    // 找到光标所在行（行首 off <= caret.off <= 行末 off）
    for (const item of pg.body) {
      if (item.kind !== 'line' && item.kind !== 'tableline') continue;
      if (!item.para || item.para.uid !== caret.pid) continue;
      const atoms = item.atoms;
      const st = atoms.length ? atoms[0].off : 0;
      const en = atoms.length ? atoms[atoms.length - 1].off + (atoms[atoms.length - 1].text.length || 1) : 0;
      if (caret.off < st || caret.off > en) continue;
      const { x: cx, fontPx } = caretMetrics(item, caret.off);
      // 光标垂直位置按 kdocs 实测锚定到「行盒顶」而非文字基线：
      //   kdocs（14px 五号、A4 上边距 96px）截图实测：上边距线 y=96，
      //   光标顶 y≈98.5（+2.5px）、光标底 y≈122（+26px），总高约 1.7em。
      // 旧实现锚到 item.y（文字基线 = 行盒顶 + fontAscent≈12px），
      //   光标顶 = 基线 − 1.05em，落在行盒顶上方约 4.8px —— 比 kdocs 高约 7px。
      // 行盒顶可由 item.y − item.asc 反推（layout.addLine 写入 asc）。
      const asc = (item.asc != null ? item.asc : fontPx * 0.857);
      const boxTop = item.y - asc;
      // 首字下沉：光标不按通用 1.7em 随字号放大。kdocs 实测（sample.docx 的
      // 58.5pt D）光标只有 62.5px≈0.8em、约 2.45 个正文行，顶部与 D 可见字形
      // 顶齐平；通用规则会画出 1.7×78=132.6px、跨越 5.6 行的长竖线，与 kdocs
      // 相差一倍多。这里按 kdocs 口径单独收窄，普通正文行仍保持 1.7em。
      const isDropCap = !!(item.para && (item.para as any).dropCap);
      const y1 = boxTop + fontPx * (isDropCap ? 0.06 : 0.18);
      const y2 = y1 + fontPx * (isDropCap ? 0.8 : 1.7);
      svg.appendChild(el('line', {
        x1: round2(cx), y1: round2(y1),
        x2: round2(cx), y2: round2(y2),
        stroke: '#111', 'stroke-width': 1.4, class: 'kcaret', 'data-ov': 'caret'
      }));
      // IME 组合文本已通过预览文档注入排版（editor.buildImePreview），此处只画光标
      return;
    }
  }
}

function spanWidth(colWs, cells, k) {
  let start = 0;
  for (let i = 0; i < k; i++) start += cells[i].colSpan || 1;
  let w = 0;
  for (let i = start; i < start + (cells[k].colSpan || 1); i++) w += colWs[i] || 80;
  return w;
}

function sameStyle(a, b) {
  if (a.t !== b.t) return false;
  if (a.t !== 'text') return (a.src === b.src && a.fid === b.fid);
  return a.bold === b.bold && a.italic === b.italic && a.underline === b.underline &&
         a.strike === b.strike && a.color === b.color && a.size === b.size && a.font === b.font &&
         (a.vertAlign || null) === (b.vertAlign || null) &&
         (a.hl || null) === (b.hl || null) && (a.charSpacePt || 0) === (b.charSpacePt || 0);
}

// ============================================================
// 命中测试工具（供 editor.js 使用）
// ============================================================
// ---- 字符级度量：光标 x / 点击→偏移 ----
// 行内原子里，拉丁词是"整词一个原子"，必须按字符边界细分，否则点词中间会吸到词边缘、
// 光标画在词边界（kdocs/Word 都是字符级）。
function charW(a, ch) {
  const sz = runSizePx(a.run, DEF_PT);
  return measureText(ch, sz, a.run.bold, a.run.italic, a.run.font || null);
}

// 偏移 → 行内 x（字符级）
export function xForOffset(atoms, off, item) {
  if (!atoms.length) return item && item.x0 !== undefined ? item.x0 : 0;
  let x = atoms[0].x;
  for (let i = 0; i < atoms.length; i++) {
    const a = atoms[i];
    if (a.off >= off) break;
    if (a.run.t === 'text' && a.text.length > 1) {
      const len = a.text.length;
      // 该原子覆盖 [a.off, a.off+len]
      if (off <= a.off + len) {
        let px = a.x;
        for (let k = 0; k < len && a.off + k < off; k++) px += charW(a, a.text[k]);
        return px;
      }
      x = a.x + (a.w || 0);
    } else {
      x = a.x + (a.w || 10);
    }
  }
  return x;
}

// 行内 x → 最近的字符边界（字符级命中，点击左半落前、右半落后）
export function caretFromPoint(item, x) {
  const atoms = item ? item.atoms : null;
  if (!atoms || !atoms.length) return 0;
  let bestOff = atoms[0].off, bestDx = Infinity;
  const consider = (off, px) => {
    const d = Math.abs(x - px);
    if (d < bestDx) { bestDx = d; bestOff = off; }
  };
  for (let i = 0; i < atoms.length; i++) {
    const a = atoms[i];
    if (a.run.t === 'text' && a.text.length > 1) {
      let px = a.x;
      consider(a.off, px);
      for (let k = 0; k < a.text.length; k++) {
        px += charW(a, a.text[k]);
        consider(a.off + k + 1, px);
      }
    } else {
      consider(a.off, a.x);
      consider(a.off + (a.text.length || 1), a.x + (a.w || 10));
    }
  }
  return bestOff;
}

// 光标/插入点度量：x + 该处字符字号（光标高度随字号，混排时不再一刀切行高）
export function caretMetrics(item, off) {
  const atoms = item ? item.atoms : null;
  const x = xForOffset(atoms || [], off, item);
  let fontPx = 0;
  if (atoms && atoms.length) {
    for (const a of atoms) {
      if (a.run.t !== 'text') continue;
      const len = a.text.length || 1;
      if (off >= a.off && off <= a.off + len) { fontPx = runSizePx(a.run, DEF_PT); break; }
    }
    if (!fontPx) {
      const last = atoms[atoms.length - 1];
      fontPx = last.run.t === 'text' ? runSizePx(last.run, DEF_PT) : DEF_PT * 4 / 3;
    }
  }
  if (!fontPx && item && item.para && item.para.runs && item.para.runs[0]) fontPx = runSizePx(item.para.runs[0], DEF_PT);
  if (!fontPx) fontPx = DEF_PT * 4 / 3;
  return { x, fontPx };
}

// 在行内定位字符偏移 → 返回 {x, index}
export function locateOffsetInLine(item, pid, off) {
  const atoms = item.atoms;
  for (let i = 0; i < atoms.length; i++) {
    if (atoms[i].off === off) return { x: xForOffset(atoms, off, item), index: i, atom: atoms[i] };
    if (atoms[i].off > off) return { x: xForOffset(atoms, off, item), index: i, atom: atoms[i], inside: true };
  }
  if (!atoms.length) return { x: item.x0 !== undefined ? item.x0 : 0, index: 0, eol: true, empty: true };
  return { x: xForOffset(atoms, off, item), index: atoms.length, atom: atoms[atoms.length - 1], eol: true };
}

// 段落 → 文档顺序表（uid → 序号；表格单元格内段落也计入）
function buildParaOrder(doc) {
  const order = new Map();
  let i = 0;
  const add = (p) => { if (p && p.uid !== undefined && !order.has(p.uid)) order.set(p.uid, i++); };
  for (const b of doc.body || []) {
    if (b.type === 'table') {
      for (const row of b.rows || []) for (const c of row.cells || []) for (const p of c.paras || []) add(p);
    } else if (b.runs) add(b);
  }
  return order;
}

// 选区与行的交集 → 高亮矩形数组
export function selectionOnLine(item, sel, order, ctx) {
  // sel: {anchorPid, anchorOff, focusPid, focusOff, collapsed}
  // order: uid→文档序号（跨段选区：两端之间的段落整段选中）
  const rects = [];
  if (!item.para) return { lineRects: rects };
  const pid = item.para.uid;
  const atoms = item.atoms;
  const lineStart = atoms.length ? atoms[0].off : 0;
  const lineEnd = atoms.length ? atoms[atoms.length - 1].off + (atoms[atoms.length - 1].text.length || 1) : 0;
  const myIdx = order ? order.get(pid) : undefined;
  const aIdx = order ? order.get(sel.anchorPid) : undefined;
  const fIdx = order ? order.get(sel.focusPid) : undefined;
  let lo, hi;
  if (sel.anchorPid === pid && sel.focusPid === pid) {
    lo = Math.min(sel.anchorOff, sel.focusOff);
    hi = Math.max(sel.anchorOff, sel.focusOff);
  } else if (myIdx !== undefined && aIdx !== undefined && fIdx !== undefined) {
    // 本段在两端段落之外 → 不选中
    if (myIdx < Math.min(aIdx, fIdx) || myIdx > Math.max(aIdx, fIdx)) return { lineRects: rects };
    // 起点：本段是锚点段取 anchorOff，在锚点段之后取行首、之前取行尾；终点同理
    const s = sel.anchorPid === pid ? sel.anchorOff : (myIdx > aIdx ? lineStart : lineEnd);
    const e = sel.focusPid === pid ? sel.focusOff : (myIdx > fIdx ? lineStart : lineEnd);
    lo = Math.min(s, e); hi = Math.max(s, e);
  } else {
    // 无序表兜底（旧行为）：仅 anchor/focus 所在段高亮
    const a = sel.anchorPid === pid ? sel.anchorOff : null;
    const f = sel.focusPid === pid ? sel.focusOff : null;
    if (a === null && f === null) return { lineRects: rects };
    const s = a !== null ? a : (sel.anchorPid < pid ? lineStart : lineEnd);
    const e = f !== null ? f : (sel.focusPid < pid ? lineStart : lineEnd);
    lo = Math.min(s, e); hi = Math.max(s, e);
  }
  // 空行（被选中的空段落）：整行一条高亮（Word/kdocs 行为）
  if (!atoms.length) {
    const x0 = item.x0 !== undefined ? item.x0 : 0;
    const w = (ctx && ctx.bodyRight) ? Math.max(18, ctx.bodyRight - x0) : 18;
    rects.push({ x: x0, w });
    return { lineRects: rects };
  }
  // 转为行内字符区间
  for (let i = 0; i < atoms.length; i++) {
    const a2 = atoms[i];
    const st = a2.off, en = a2.off + (a2.text.length || 1);
    if (en <= lo || st >= hi) continue;
    const cs = Math.max(st, lo), ce = Math.min(en, hi);
    const x0 = charX(atoms, i, cs - st);
    const w = charSpanW(atoms, i, cs - st, ce - st);
    rects.push({ x: x0, w });
  }
  return { lineRects: rects };
}

// 行内第 i 个原子内部第 k 个字符的 x
function charX(atoms, i, k) {
  const a = atoms[i];
  if (k === 0) return a.x;
  if (a.run.t === 'text' && a.text.length > 1) {
    const sz = runSizePx(a.run, DEF_PT);
    return a.x + measureText(a.text.slice(0, k), sz, a.run.bold, a.run.italic, a.run.font || null);
  }
  return a.x;
}
function charSpanW(atoms, i, k0, k1) {
  const a = atoms[i];
  if (a.text.length === 1 || a.run.t !== 'text') {
    let w = 0;
    for (let j = i; j < atoms.length; j++) {
      const b = atoms[j];
      const b0 = j === i ? k0 : 0, b1 = j === i ? Math.min(k1, b.text.length || 1) : (j < atoms.length && containsRange(atoms, i, j, k1) ? k1 : (b.text.length || 1));
      if (j === i && k1 <= (b.text.length || 1)) { return spanOne(a, k0, k1); }
      if (j === i) w += spanOne(a, k0, b.text.length || 1);
      else if (containsRange(atoms, i, j, k1)) { w += spanOne(b, 0, k1); break; }
      else w += b.w || 0;
    }
    return w;
  }
  return spanOne(a, k0, k1);
}
function spanOne(a, k0, k1) {
  if (a.run.t === 'text' && a.text.length > 1) {
    return measureText(a.text.slice(k0, k1), runSizePx(a.run, DEF_PT), a.run.bold, a.run.italic, a.run.font || null);
  }
  return a.w || 0;
}
function containsRange(atoms, i, j, k1) {
  const b = atoms[j];
  return k1 <= (b.off - atoms[i].off) + (b.text.length || 1) && k1 > (b.off - atoms[i].off);
}

// 命中测试：x,y → {pid, off}
// 关键：表格同一行内多个单元格的文本行 y 完全相同，若只比垂直距离，
// 并列时永远命中第一个单元格（第 3/4 列点不进去）。所以先按"单元格矩形"定位格子，
// 再在格子内部选最近的行；空格子（无文本行）直接落到该格首段 off 0。
export function hitTest(layout, x, y, pageIdx) {
  // x,y 是页面内坐标（不含 zoom）；pageIdx 明确给出时 y 即页内 y，
  // 否则按各页累计高度把全局 y 换算成「页序号 + 页内 y」（兼容旧调用）
  let pIdx;
  let ly;
  if (typeof pageIdx === 'number' && pageIdx >= 0 && pageIdx < layout.pages.length) {
    pIdx = pageIdx;
    ly = y;
  } else {
    let acc = 0;
    pIdx = 0;
    ly = y;
    for (let i = 0; i < layout.pages.length; i++) {
      const hh = layout.pages[i].h || PAGE_H;
      if (y < acc + hh) { pIdx = i; ly = y - acc; break; }
      acc += hh;
      pIdx = i;
      ly = y - acc;
    }
    pIdx = Math.max(0, Math.min(layout.pages.length - 1, pIdx));
  }
  const pg = layout.pages[pIdx];
  if (!pg) return null;
  const lx = x;

  // ① 单元格矩形命中（含 rowSpan 跨行高度）
  for (const item of pg.body) {
    if (item.kind !== 'tablerow' || !item.drawRects) continue;
    for (const dr of item.drawRects) {
      const h = dr.h || item.height || 0;
      if (lx < dr.x - 1 || lx > dr.x + dr.w + 1) continue;
      if (ly < item.y - 1 || ly > item.y + h) continue;
      const cell = dr.cell || item.row?.cells?.[dr.colIdx];
      if (!cell) continue;
      const ins = cell.paras && cell.paras[0];
      if (!ins) continue;
      // 该单元格内的文本行（含被上方 rowSpan 挤到起始行的情形）
      let best = null, bestDy = 1e9;
      for (const it of pg.body) {
        if (it.kind !== 'tableline' || it.cell !== cell || !it.para) continue;
        const top = it.imgLine ? it.y - it.height + 2 : it.y - (it.asc != null ? it.asc : it.height * 0.82);
        const dy = Math.abs(ly - (top + it.height / 2));
        if (dy < bestDy) { bestDy = dy; best = it; }
      }
      if (!best) return { pid: ins.uid, off: 0, pageIdx: pIdx };   // 空单元格 / 合并延续
      return pickInLine(best, lx, pIdx);
    }
  }

  // ② 普通段落行
  let bestLine = null, bestDy = 1e9;
  for (const item of pg.body) {
    if (item.kind !== 'line') continue;
    if (!item.para) continue;
    const lineTop = item.imgLine ? item.y - item.height + 2 : item.y - (item.asc != null ? item.asc : item.height * 0.82);
    const dy = Math.abs(ly - (lineTop + item.height / 2));
    if (dy < bestDy) { bestDy = dy; bestLine = item; }
  }
  if (bestLine) return pickInLine(bestLine, lx, pIdx);

  // ③ 兜底：点在表格左右外侧时，落到最近的表格文本行
  for (const item of pg.body) {
    if (item.kind !== 'tableline' || !item.para) continue;
    const lineTop = item.imgLine ? item.y - item.height + 2 : item.y - (item.asc != null ? item.asc : item.height * 0.82);
    const dy = Math.abs(ly - (lineTop + item.height / 2));
    if (dy < bestDy) { bestDy = dy; bestLine = item; }
  }
  if (!bestLine) return null;
  return pickInLine(bestLine, lx, pIdx);
}

// 行内按 x 找最近的插入点（字符级：点击字符左半 → 插到前，右半 → 插到后）
function pickInLine(item, lx, pIdx) {
  return { pid: item.para.uid, off: caretFromPoint(item, lx), pageIdx: pIdx };
}
