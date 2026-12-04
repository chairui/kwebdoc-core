// ============================================================
// kwebdoc 编辑器核心
// 隐藏 textarea 捕获键盘与中文 IME，光标/选区/撤销重做/样式命令
// ============================================================
import * as M from './model.ts';
import * as TO from './table-ops.ts';
import { NUMBERING_BY_ID, DEFAULT_NUMBERING } from './numbering.ts';
import { layoutDocument, measureText, lineHeight, runSizePx, runFont, resolveFontFamily, clearMeasureCache, PT2PX, HF_BASE_PT, hfHeaderTop, hfFooterMargin, hfDividerYAt, hfLinesPg, hfFieldValues } from './layout.ts';
import { Renderer, PAGE_W, PAGE_H, hitTest, selectionOnLine, locateOffsetInLine, xForOffset, caretFromPoint, caretMetrics, drawHFDivider } from './render.ts';
import { themeRows, STD_COLORS, DEFAULT_LINE_COLOR } from '../colorPalette.ts';

// 与 layout.ts BASE_SIZE 一致：kdocs/WPS 空白文档默认五号 10.5pt（旧值 12pt 小四）。
// 光标处 run.size=null（未显式设字号）时，字号阶梯按钮以此为基准跳转。
const DEF_PT = 10.5;

// kdocs 增大/减小字号：按标准中文字号阶梯跳转（与字号下拉一致）
export const FONT_SIZE_STEPS = [6.5, 7.5, 9, 10.5, 12, 14, 15, 16, 18, 22, 24, 26, 36, 42];
export function stepFontSizeValue(current, dir) {
  const v = Number(current) || DEF_PT;
  if (dir > 0) {
    const next = FONT_SIZE_STEPS.find(s => s > v + 0.01);
    return next != null ? next : Math.min(72, v + 1);
  }
  const next = [...FONT_SIZE_STEPS].reverse().find(s => s < v - 0.01);
  return next != null ? next : Math.max(5, v - 1);
}
// 页眉/页脚默认字号：小五 9pt，与 layout.js 的 layoutHF（HF_BASE_PT）保持一致
const HF_FONT_PX = HF_BASE_PT * PT2PX;

// 回车时新段落要继承的段落属性（uid/runs 除外）
function paraPropsOf(para) {
  const out = {};
  for (const k of ['align', 'bullet', 'indent', 'lineSpacing', 'spaceBefore', 'spaceAfter', 'headingLevel', 'numPr', 'styleId']) {
    if (para[k] !== undefined && para[k] !== null) out[k] = k === 'numPr' ? { ...para[k] } : para[k];
  }
  return out;
}

// 回车产生新段时，尾段空 run 的字符样式继承原段落最后一个字符（Word 行为，否则回落 10.5pt 默认）
function tailRunStyle(para) {
  const runs = para.runs || [];
  let cand = null;
  for (let i = runs.length - 1; i >= 0; i--) {
    const r = runs[i];
    if (r.t !== 'text') continue;
    if ((r.text || '').length) { cand = r; break; }
    if (!cand) cand = r;
  }
  if (!cand) return null;
  const style = Object.assign({}, cand);
  delete style.t; delete style.text;
  return Object.keys(style).length ? style : null;
}

// 字符类别（按词移动的边界判定）：1=英数标识符 2=汉字 3=其它标点
function charClass(ch) {
  if (!ch) return 0;
  if (/[A-Za-z0-9_$]/.test(ch)) return 1;
  if (/[\u3400-\u4dbf\u4e00-\u9fff]/.test(ch)) return 2;
  return 3;
}

// 在段落 runs 的 off 处插入 IME 组合文本 run（浅克隆，不修改原段落）
// insStyle：插入点继承的字符样式（run 边界处新 run 需要显式样式，避免回落全局默认）
function splitInsertIme(para, off, imeText, insStyle) {
  const runs = [];
  let pos = 0, done = false;
  for (const r0 of para.runs) {
    if (done) { runs.push(r0); continue; }
    if (r0.t !== 'text') {
      if (off === pos) { runs.push(Object.assign({ t: 'text', text: imeText, ime: true }, M.defStyle(), insStyle || {}, { underline: true }), r0); done = true; }
      else runs.push(r0);
      pos += 1;
      continue;
    }
    const len = r0.text.length;
    if (off <= pos + len) {
      const k = off - pos;
      const before = Object.assign({}, r0, { text: r0.text.slice(0, k) });
      const ime = Object.assign({}, r0, { text: imeText, ime: true, underline: true });
      const after = Object.assign({}, r0, { text: r0.text.slice(k) });
      if (before.text) runs.push(before);
      runs.push(ime);
      if (after.text) runs.push(after);
      done = true;
    } else { runs.push(r0); pos += len; }
  }
  if (!done) runs.push(Object.assign({ t: 'text', text: imeText, ime: true }, M.defStyle(), insStyle || {}, { underline: true }));
  return Object.assign({}, para, { runs });
}

export class Editor {
  [key: string]: any
  constructor(container: any, imeInput: any, onStateChange?: any) {
    this.doc = null;
    this.layout = null;
    this.renderer = new Renderer(container);
    this.container = container;      // 页面容器（滚动区内）
    this.ime = imeInput;             // 隐藏 textarea
    this.caret = { pid: null, off: 0 };
    this.sel = { anchorPid: null, anchorOff: 0, focusPid: null, focusOff: 0, collapsed: true };
    this.imeText = '';               // 正在组合的拼音/候选文本
    this._imeCommitting = false;     // compositionend 刚提交，忽略随后的 input 兜底
    this.cellSel = null;             // 表格单元格区域选择 {table, r0, c0, r1, c1}
    this._cellDrag = null;           // 单元格框选拖拽中 {table, r, c, moved, x, y}
    this._colResize = null;          // 列宽拖拽中 {table, col, startX, w0, w1, snapshot}
    this.imgSel = null;              // 图片编辑态 {pid, off, run}
    this.imgCrop = null;             // 裁剪中 {x0,y0,x1,y1} 图片比例
    this._imgDrag = null;            // 手柄缩放中
    this._imgMove = null;            // 浮动图拖拽移动中
    this._cropDrag = null;           // 裁剪框拖拽中
    this.undoStack = []; this.redoStack = [];
    this.zoom = 1;
    this.readOnly = false;           // 只读模式：仅允许查看/选择，禁止一切修改
    this.onStateChange = onStateChange || (() => {});
    this.flatCache = null;
    this.bindIME();
    this.bindMouse();
    this.bindContextMenu();
    this.bindKeys();
  }

  // ---------- 初始化 ----------
  loadDoc(doc) {
    M.syncUidCounter(doc);
    this.doc = doc;
    this.autoNumbering = doc.autoNumbering !== false;  // kdocs 默认勾选「输入时应用自动编号」
    this.caret = { pid: doc.body[0] && doc.body[0].uid, off: 0 };
    this.sel = this.collapsedSel();
    this.cellSel = null;
    this.imgSel = null; this.imgCrop = null;
    this.undoStack = []; this.redoStack = [];
    this.relayout();
  }

  relayout(fast?: any) {
    if (!fast) clearMeasureCache();
    // 光标被"非上下键"改变时重置目标列（Word 的 goalX 只在连续上下移动中保持）
    const sig = (this.caret && this.caret.pid) + ':' + (this.caret && this.caret.off);
    if (this._caretSig !== sig) {
      if (!this._keepGoalX) this._goalX = null;
      this._caretSig = sig;
    }
    this._keepGoalX = false;
    // IME 组合中：把拼音文本注入预览文档参与真实排版（后续内容跟随推移/换行）
    let layoutDoc = this.doc;
    let caret = this.caret;
    if (this.imeText && this.caret && this.caret.pid) {
      this._imeStyle = Object.assign({}, this.deriveInsertStyle(this.caret), this.typingStyle || {});
      layoutDoc = this.buildImePreview();
      if (layoutDoc !== this.doc) caret = { pid: this.caret.pid, off: this.caret.off + this.imeText.length };
    }
    this.layout = layoutDocument(layoutDoc);
    this._lastLayoutDoc = layoutDoc;
    this._repaintFromLayout(layoutDoc, caret);
  }

  // 只更新选区 / 光标 overlay，不重排也不重建页面正文 DOM。
  // 拖动选区 / 单元格框选时文档内容未变，全量重排在 159 页文档上要 ~800ms、
  // 全量重绘 ~460ms，都是拖选卡顿的主因；这里走 overlay 局部更新降到数毫秒。
  refreshSel() {
    // 单元格框选也走同一条 overlay 通道：第三参传入当前 cellSel，拖动时逐帧刷新高亮
    if (!this.layout || !this.renderer.updateOverlay(this.sel, this.cellSel ? null : this.caret, this.cellSel)) {
      this.relayout();
      return;
    }
    this.applyZoom();
    // 选区/光标变化不改文档内容：通知 UI 只同步与光标相关的状态，
    // 跳过 docStats / 大纲全量遍历（大文档上这两项 ~20ms，快速点击会累积卡顿）
    this.onStateChange({ selectionOnly: true });
    this.flatCache = null;
  }

  // 点击目录项跳转：docx 的 w:hyperlink w:anchor 指向目标标题段的 w:bookmarkStart。
  // kdocs 行为：单击目录项滚到对应标题；Ctrl/⌘ 单击保留纯光标定位（便于编辑目录文字）。
  jumpToTocEntry(para) {
    if (!para || !para.tocAnchor || !this.layout) return false;
    const key = String(para.tocAnchor);
    let target = null;
    const paras = M.flatParas(this.doc);
    for (const { para: p } of paras) {
      if ((p.bookmarks || []).includes(key)) { target = p; break; }
    }
    if (!target) {
      // 书签被删掉时按目录文字兜底匹配标题（去掉末尾页码与所有空白）
      const want = M.paraText(para).replace(/\d+\s*$/, '').replace(/\s+/g, '');
      if (want) {
        for (const { para: p } of paras) {
          const text = p.type && p.type.startsWith('heading') ? M.paraText(p).replace(/\s+/g, '') : '';
          if (text && text.startsWith(want)) { target = p; break; }
        }
      }
    }
    if (!target) return false;
    // 按各页真实高度累加定位（与大纲/查找跳转同口径），不用物理页号估算
    const vp = this.container.parentElement;
    let top = 24, found = false;
    for (let i = 0; i < this.layout.pages.length; i++) {
      const pg = this.layout.pages[i];
      for (const it of pg.body) {
        if (it.para && it.para.uid === target.uid && (it.kind === 'line' || it.kind === 'tableline')) {
          top += (it.y || 0);
          found = true;
          break;
        }
      }
      if (found) break;
      top += (pg.h || 1123) + 16;
    }
    if (vp && found) vp.scrollTop = Math.max(0, top - vp.clientHeight * 0.25);
    this.setSel({ pid: target.uid, off: 0 }, { pid: target.uid, off: 0 });
    this.refreshSel();
    return true;
  }

  _repaintFromLayout(layoutDoc, caret) {
    // 单元格框选中不显示文本光标（与 Word/kdocs 一致）
    const showCaret = this.cellSel ? null : caret;
    const imgExtra = this.imgSel ? (() => { const r = this.imgRectOf(this.imgSel.run); return r ? { rect: r, crop: this.imgCrop } : null; })() : null;
    this.renderer.render(layoutDoc, this.layout, this.sel, showCaret, '', this.zoom, {
      cellSel: this.cellSel, imgSel: imgExtra, finds: this.findHighlights || null,
    });
    // 页眉就地编辑：render 会重建 DOM，把编辑框重新挂回并重设光标位置，
    // 保证逐字输入（实时回填 + 重绘）不会打断编辑焦点
    if (this._hfEdit && this._hfEdit.box) {
      const st = this._hfEdit;
      const pageEl = this.renderer.pageEls && this.renderer.pageEls[st.pageIdx];
      if (pageEl) {
        const caretOff = Math.min(st.box.innerText.length, st.caretOff != null ? st.caretOff : st.box.innerText.length);
        pageEl.appendChild(st.box);
        if (st.bar) pageEl.appendChild(st.bar);
        pageEl.classList.add('hf-editing');   // render 重建页面 DOM，编辑态标记需随挂回恢复
        this._setEditableCaret(st.box, caretOff);
        // 编辑页眉时隐藏原 SVG 页眉文字（ptab 三段定位的文字会露出编辑框外），保留分割线。
        // 图片例外（kdocs：编辑态下页眉 logo 仍可见、可选中拖动）：只隐藏 text，
        // 带 data-hf-img 的浮动图片继续显示；页码 text 有 data-hf-pn 但也要隐藏（编辑框内已有）
        if (st.kind === 'header') {
          const hfLayer = pageEl.querySelector('.hf-layer');
          if (hfLayer) for (const n of hfLayer.querySelectorAll('text')) n.style.display = 'none';
        } else {
          // 只隐藏页脚文字，保留图片（编辑态图片可见、可选中拖动）
          for (const g of pageEl.querySelectorAll('svg > .hf-texts')) {
            for (const n of g.querySelectorAll('text')) n.style.display = 'none';
          }
        }
      }
    }
    this.applyZoom();
    this.resetCaretBlink();
    this.syncImePosition();
    this.onStateChange();
    this.flatCache = null;
  }

  // 输入/移动后让光标"常亮"一会儿：重启闪烁动画，避免刚打完字光标恰好处于隐身相
  resetCaretBlink() {
    if (this._blinkRAF) cancelAnimationFrame(this._blinkRAF);
    this._blinkRAF = requestAnimationFrame(() => {
      this._blinkRAF = 0;
      const el = this.container.querySelector('.kcaret');
      if (!el) return;
      el.style.animation = 'none';
      void el.getBoundingClientRect();
      el.style.animation = '';
    });
  }

  // 推导插入点应继承的字符样式：光标前一字符所属 run（段首取后一 run），与 Word 行为一致
  deriveInsertStyle(caret) {
    const found = caret && caret.pid && M.findPara(this.doc, caret.pid);
    if (!found) return {};
    const para = found.para;
    let off = 0, prev = null, next = null;
    for (const r of para.runs) {
      const rl = r.t === 'text' ? r.text.length : 1;
      if (r.t === 'text' && rl > 0) {
        if (caret.off > off && caret.off <= off + rl && !prev) prev = r;
        if (caret.off >= off && caret.off < off + rl && !next) next = r;
      }
      off += rl;
    }
    const src = prev || next
      // 空段/段首无相邻文本 run：回落到段落自身的 run（回车新段的空 run 已继承末字符样式）
      || para.runs.find(r => r.t === 'text');
    if (!src) return {};
    const { bold, italic, underline, strike, color, size, font, hl } = src;
    return { bold, italic, underline, strike, color, size, font, hl };
  }

  // 把隐藏 textarea 移动到光标屏幕位置（浏览器按 textarea 位置锚定 IME 候选窗）
  syncImePosition() {
    const c = this.container.querySelector('.kcaret');
    if (!c) return;
    const r = c.getBoundingClientRect();
    if (!r.width && !r.height) return;
    this.ime.style.left = Math.round(r.left) + 'px';
    this.ime.style.top = Math.round(r.bottom) + 'px';
  }

  // 构造含 IME 组合文本的预览文档（浅克隆链：doc → body → table → row → cell → para）
  buildImePreview() {
    const { pid, off } = this.caret;
    const found = M.findPara(this.doc, pid);
    if (!found) return this.doc;
    const { para, container } = found;
    const imePara = splitInsertIme(para, off, this.imeText, this._imeStyle);
    const body = this.doc.body.map(b => {
      if (container.kind === 'body') return b === container.block ? imePara : b;
      if (container.kind === 'cell' && b === container.block) {
        return Object.assign({}, b, {
          rows: b.rows.map(row => row === container.row ? Object.assign({}, row, {
            cells: row.cells.map(c => c === container.cell ? Object.assign({}, c, {
              paras: c.paras.map(p => p === para ? imePara : p)
            }) : c)
          }) : row)
        });
      }
      return b;
    });
    return Object.assign({}, this.doc, { body });
  }

  applyZoom() {
    this.container.style.transform = `scale(${this.zoom})`;
    this.container.style.transformOrigin = 'top center';
  }
  setZoom(z) { this.zoom = Math.min(3, Math.max(0.4, z)); this.applyZoom(); this.onStateChange(); }

  // ---------- 平坦段落序 ----------
  flat() {
    if (!this.flatCache) this.flatCache = M.flatParas(this.doc, false);
    return this.flatCache;
  }
  flatIndex(pid) {
    const f = this.flat();
    return f.findIndex(x => x.para.uid === pid);
  }
  paraByIndex(i) {
    const f = this.flat();
    if (i < 0 || i >= f.length) return null;
    return f[i];
  }

  collapsedSel() {
    return { anchorPid: this.caret.pid, anchorOff: this.caret.off, focusPid: this.caret.pid, focusOff: this.caret.off, collapsed: true };
  }

  // ---------- 选区 ----------
  // 光标/选区位置改变后「待输入样式」立即失效：kdocs/Word 语义下 typingStyle 只
  // 作用于当前插入点的下一次输入；点击、方向键、拖选、跳转一旦把光标放到别处，
  // 工具栏字号/字体/加粗等必须还原为该处字符样式（否则字号下拉一直停留在上次
  // 设置的值，无法还原光标处的字体大小）。输入提交是直接写 this.caret，不走这里，
  // 因此连续输入仍会继承刚设置的打字样式。
  dropTypingStyle() {
    if (this.typingStyle && Object.keys(this.typingStyle).length) this.typingStyle = {};
  }
  setSel(anchor, focus) {
    const c = this.caret;
    if (c && (c.pid !== focus.pid || c.off !== focus.off)) this.dropTypingStyle();
    this.sel = { anchorPid: anchor.pid, anchorOff: anchor.off, focusPid: focus.pid, focusOff: focus.off,
                 collapsed: anchor.pid === focus.pid && anchor.off === focus.off };
    this.caret = { pid: focus.pid, off: focus.off };
  }
  hasSelection() { return !this.sel.collapsed; }

  // 位置比较（平坦序）
  cmpPos(p1, p2) {
    const i1 = this.flatIndex(p1.pid), i2 = this.flatIndex(p2.pid);
    if (i1 !== i2) return i1 < i2 ? -1 : 1;
    return p1.off < p2.off ? -1 : (p1.off > p2.off ? 1 : 0);
  }

  // 获取选区覆盖的所有 (paraRef, startOff, endOff)
  selectionPieces() {
    if (this.sel.collapsed) return [];
    const cmp = this.cmpPos({ pid: this.sel.anchorPid, off: this.sel.anchorOff }, { pid: this.sel.focusPid, off: this.sel.focusOff });
    const start = cmp <= 0 ? { pid: this.sel.anchorPid, off: this.sel.anchorOff } : { pid: this.sel.focusPid, off: this.sel.focusOff };
    const end = cmp <= 0 ? { pid: this.sel.focusPid, off: this.sel.focusOff } : { pid: this.sel.anchorPid, off: this.sel.anchorOff };
    const f = this.flat();
    const i0 = f.findIndex(x => x.para.uid === start.pid);
    const i1 = f.findIndex(x => x.para.uid === end.pid);
    if (i0 < 0 || i1 < 0) return [];
    const pieces = [];
    for (let i = i0; i <= i1; i++) {
      const { para } = f[i];
      const s = i === i0 ? start.off : 0;
      const e = i === i1 ? end.off : M.paraText(para).length;
      pieces.push({ para: f[i].para, container: f[i].container, start: s, end: e });
    }
    return pieces;
  }

  // 选区字符数（与 docStats 同口径：排除图片/零宽占位），供状态栏展示
  selectionCharCount() {
    let n = 0;
    for (const p of this.selectionPieces()) {
      n += M.paraText(p.para).slice(p.start, p.end).replace(/[\uFFFC\u200B]/g, '').length;
    }
    return n;
  }

  // ---------- 模型操作 ----------
  paraLen(para) { return M.paraText(para).length; }

  insertTextAt(caret, text, style) {
    const found = M.findPara(this.doc, caret.pid);
    if (!found) return;
    const para = found.para;
    this.splitRunsAt(para, caret.off);
    // 找到插入点 run
    let off = 0, target = null;
    for (const r of para.runs) {
      const rl = r.t === 'text' ? r.text.length : 1;
      if (off + rl >= caret.off) { target = r; break; }
      off += rl;
    }
    if (!target) target = para.runs[para.runs.length - 1];
    if (target.t !== 'text') {
      // 插到对象前/后：新 run
      const idx = para.runs.indexOf(target);
      para.runs.splice(idx + (caret.off === off ? 0 : 1), 0, M.newRun(text, style));
    } else {
      const local = caret.off - off;
      // 样式合并：若新样式与 run 相同直接插入，否则拆 run
      if (sameRunStyle(target, style)) {
        target.text = target.text.slice(0, local) + text + target.text.slice(local);
      } else {
        const before = target.text.slice(0, local), after = target.text.slice(local);
        const idx = para.runs.indexOf(target);
        const runs = [];
        if (before) runs.push(Object.assign({}, target, { text: before }));
        runs.push(M.newRun(text, style));
        if (after) runs.push(Object.assign({}, target, { text: after }));
        para.runs.splice(idx, 1, ...runs);
      }
    }
  }

  splitRunsAt(para, pos) {
    let off = 0;
    for (let i = 0; i < para.runs.length; i++) {
      const r = para.runs[i];
      const rl = r.t === 'text' ? r.text.length : 1;
      if (off < pos && pos < off + rl && r.t === 'text') {
        const a = Object.assign({}, r, { text: r.text.slice(0, pos - off) });
        const b = Object.assign({}, r, { text: r.text.slice(pos - off) });
        para.runs.splice(i, 1, a, b);
        return;
      }
      if (off >= pos) return;
      off += rl;
    }
  }

  deleteRange(start, end) {
    // 跨段落删除：start <= end（平坦序）
    const cmp = this.cmpPos(start, end);
    if (cmp >= 0) return { start, end };
    const f = this.flat();
    const i0 = f.findIndex(x => x.para.uid === start.pid);
    const i1 = f.findIndex(x => x.para.uid === end.pid);
    if (i0 < 0 || i1 < 0) return null;
    // 同段
    if (i0 === i1) {
      const para = f[i0].para;
      this.deleteInPara(para, start.off, end.off);
      return null;
    }
    // 跨段：首段截尾，末段截头，中间整段删除；段落实体合并到首段
    const first = f[i0], last = f[i1];
    this.deleteInPara(first.para, start.off, this.paraLen(first.para));
    this.deleteInPara(last.para, 0, end.off);
    const tailRuns = last.para.runs.slice();
    // 跨段删除：清除两端段落之间的分页符/分节符（Word 行为）
    if (first.container && first.container.kind === 'body' && last.container && last.container.kind === 'body') {
      const b0 = this.doc.body.findIndex(b => b.uid === first.para.uid);
      const b1 = this.doc.body.findIndex(b => b.uid === last.para.uid);
      if (b0 >= 0 && b1 > b0) {
        for (let bi = b1 - 1; bi > b0; bi--) {
          const t = this.doc.body[bi].type;
          if (t === 'pagebreak' || t === 'sectbreak') this.doc.body.splice(bi, 1);
        }
      }
    }
    const midUids = [];
    for (let i = i0 + 1; i <= i1; i++) midUids.push(f[i].para.uid);
    this.removeParasAndBlocks(midUids, first.para.uid, tailRuns);
  }

  deleteInPara(para, s, e) {
    if (s >= e) return;
    // 逐 run 删
    let off = 0;
    const newRuns = [];
    for (const r of para.runs) {
      const rl = r.t === 'text' ? r.text.length : 1;
      const rs = off, re = off + rl;
      if (re <= s || rs >= e) { newRuns.push(r); }
      else if (r.t === 'text') {
        const keepA = r.text.slice(0, Math.max(0, s - rs));
        const keepB = r.text.slice(Math.max(0, e - rs));
        const kept = keepA + keepB;
        if (kept) newRuns.push(Object.assign({}, r, { text: kept }));
      }
      // 对象符整删
      off += rl;
    }
    para.runs = newRuns.length ? newRuns : [M.newRun('')];
  }

  removeParasAndBlocks(uids, mergeIntoUid, tailRuns) {
    // 删除中段；首段与末段剩余内容合并
    const doc = this.doc;
    const delSet = new Set(uids);
    // 收集首段和末段所在的块
    const blocks = doc.body;
    let firstBlockIdx = -1, lastBlockIdx = -1, lastCell = null, lastPara = null;
    let firstPara = M.findPara(doc, mergeIntoUid)?.para || null;

    // 移除 body 中的空段落块/空表格
    for (let bi = blocks.length - 1; bi >= 0; bi--) {
      const b = blocks[bi];
      if (M.isParaBlock(b) && delSet.has(b.uid)) blocks.splice(bi, 1);
      else if (b.type === 'table') {
        let empty = true;
        for (const row of b.rows) for (const cell of row.cells) {
          cell.paras = cell.paras.filter(p => {
            if (delSet.has(p.uid)) return false;
            empty = false; return true;
          });
          if (!cell.paras.length) cell.paras.push(M.newPara());
          else empty = false;
        }
        if (empty) blocks.splice(bi, 1);
      }
    }
    // 合并末段剩余 runs 到首段
    if (firstPara && tailRuns && tailRuns.some(r => (r.t === 'text' && r.text) || r.t !== 'text')) {
      firstPara.runs = firstPara.runs.concat(tailRuns.map(r => Object.assign({}, r)));
    }
    this.flatCache = null;
  }

  deleteBlock(blockIdx) {
    this.doc.body.splice(blockIdx, 1);
    this.flatCache = null;
  }

  insertBlockAfter(pid, block) {
    const idx = this.doc.body.findIndex(b => b.uid === pid);
    if (idx < 0) this.doc.body.push(block);
    else this.doc.body.splice(idx + 1, 0, block);
    this.flatCache = null;
  }

  // ---------- 撤销 ----------
  pushUndo(op) {
    this.undoStack.push(op);
    if (this.undoStack.length > 200) this.undoStack.shift();
    this.redoStack = [];
  }
  snapshotOp(label) { return { kind: 'snapshot', label, doc: M.serialize(this.doc) }; }
  pushSnapshot(label) { this.pushUndo(this.snapshotOp(label)); }
  // 撤销/重做可用性：供工具栏按钮禁用态使用。栈空时命令虽安全 no-op，但按钮应置灰。
  canUndo() { return this.undoStack.length > 0; }
  canRedo() { return this.redoStack.length > 0; }
  undo() {
    const op = this.undoStack.pop();
    if (!op) return;
    if (op.kind === 'snapshot') {
      this.redoStack.push(this.snapshotOp(op.label));
      this.doc = M.deserialize(op.doc);
    } else if (op.kind === 'insertText') {
      this.redoStack.push(op);
      const para = M.findPara(this.doc, op.pid)?.para;
      if (para) {
        this.deleteInPara(para, op.off, op.off + op.text.length);
        this.caret = { pid: op.pid, off: op.off };
      }
    }
    this.flatCache = null;
    this.normalizeCaret();
    this.relayout();
  }
  redo() {
    const op = this.redoStack.pop();
    if (!op) return;
    if (op.kind === 'snapshot') {
      this.undoStack.push(this.snapshotOp(op.label));
      this.doc = M.deserialize(op.doc);
    } else if (op.kind === 'insertText') {
      this.undoStack.push(op);
      const para = M.findPara(this.doc, op.pid)?.para;
      if (para) {
        this.insertTextAt({ pid: op.pid, off: op.off }, op.text, op.style);
        this.caret = { pid: op.pid, off: op.off + op.text.length };
      }
    }
    this.flatCache = null;
    this.normalizeCaret();
    this.relayout();
  }

  normalizeCaret() {
    const f = this.flat();
    if (!f.length) return;
    if (!f.some(x => x.para.uid === this.caret.pid)) {
      this.caret = { pid: f[0].para.uid, off: 0 };
    }
    this.sel = this.collapsedSel();
  }

  // ---------- 高层编辑命令 ----------
  typeText(text) {
    if (this.cellSel) { this.cellSel = null; }   // 输入即取消单元格选区
    if (this.imgSel) { this.imgSel = null; this.imgCrop = null; } // 输入即退出图片编辑态
    // kdocs「输入时应用自动编号」：在空段键入 1. / 1) 后按空格 → 转为编号列表
    if (!this._hfEdit && this.autoNumbering !== false && !this.hasSelection()
      && (text === ' ' || text === '\u3000')) {
      const autoPara = M.findPara(this.doc, this.caret.pid)?.para;
      if (autoPara && !autoPara.bullet && !autoPara.numPr
        && /^\d+[.)]$/.test((autoPara.runs || []).map(r => r.t === 'text' ? r.text : '').join('').trim())) {
        if (this.applyAutoNumbering(autoPara)) return;
      }
    }
    if (this.hasSelection()) this.deleteSelection(false);
    const before = { pid: this.caret.pid, off: this.caret.off };
    // 继承插入点字符样式，再叠加用户手动设置的 typingStyle
    const style = Object.assign({}, this.deriveInsertStyle(this.caret), this.typingStyle || {});
    this.insertTextAt(this.caret, text, Object.keys(style).length ? style : null);
    this.pushUndo({ kind: 'insertText', pid: before.pid, off: before.off, text, style: Object.keys(style).length ? style : null });
    this.caret = { pid: before.pid, off: before.off + text.length };
    this.sel = this.collapsedSel();
    this.relayout();
    this.autoSave();
  }

  // 把段首已键入的「1. 」「1) 」转成编号标记（kdocs 自动编号）
  applyAutoNumbering(para) {
    if (!para) return false;
    const text = M.paraText(para);
    const m = text.match(/^(\d+)([.)])\s*$/);
    if (!m) return false;
    this.pushUndo(this.snapshotOp('自动编号'));
    const rest = this.extractRuns(para, m[0].length, text.length);
    para.runs = rest.length ? rest : [M.newRun('')];
    para.numPr = { style: m[2] === '.' ? DEFAULT_NUMBERING : 'rightParenAlpha', level: 0 };
    delete para.bullet;
    this.caret = { pid: para.uid, off: 0 };
    this.sel = this.collapsedSel();
    this.flatCache = null;
    this.relayout();
    this.autoSave();
    return true;
  }

  deleteSelection(recordUndo = true) {
    const pieces = this.selectionPieces();
    if (!pieces.length) return;
    if (recordUndo) this.pushUndo(this.snapshotOp('删除'));
    const first = pieces[0], last = pieces[pieces.length - 1];
    this.deleteRange({ pid: first.para.uid, off: first.start }, { pid: last.para.uid, off: last.end });
    this.caret = { pid: first.para.uid, off: first.start };
    this.sel = this.collapsedSel();
    if (recordUndo) this.relayout();
  }

  backspace() {
    if (this.hasSelection()) { this.deleteSelection(); this.autoSave(); return; }
    if (this.caret.off > 0) {
      this.pushUndo(this.snapshotOp('退格'));
      const para = M.findPara(this.doc, this.caret.pid).para;
      this.deleteInPara(para, this.caret.off - 1, this.caret.off);
      this.caret.off--;
    } else {
      // 段首退格：有首行缩进 → 先删缩进（kdocs/Word 行为），再次退格才与前一段合并
      const curInfo = M.findPara(this.doc, this.caret.pid);
      if (curInfo && (curInfo.para.indent || 0) > 0) {
        this.pushUndo(this.snapshotOp('删除缩进'));
        curInfo.para.indent = 0;
        this.sel = this.collapsedSel();
        this.flatCache = null;
        this.relayout();
        this.autoSave();
        return;
      }
      // 段首退格：上一 body 块是分页符/分节符 → 先删除该符号（Word 行为），再次退格才合并段落
      if (curInfo && curInfo.container.kind !== 'cell') {
        const bi = this.doc.body.findIndex(b => b.uid === this.caret.pid);
        const pb = bi > 0 ? this.doc.body[bi - 1] : null;
        if (pb && (pb.type === 'pagebreak' || pb.type === 'sectbreak')) {
          this.pushUndo(this.snapshotOp(pb.type === 'pagebreak' ? '删除分页符' : '删除分节符'));
          this.doc.body.splice(bi - 1, 1);
          this.sel = this.collapsedSel();
          this.flatCache = null;
          this.relayout();
          this.autoSave();
          return;
        }
      }
      // 与前一段合并
      const idx = this.flatIndex(this.caret.pid);
      if (idx <= 0) return;
      const prev = this.paraByIndex(idx - 1);
      const cur = M.findPara(this.doc, this.caret.pid);
      this.pushUndo(this.snapshotOp('合并段落'));
      if (cur.container.kind === 'cell') {
        // 单元格内：仅当上一段也属于同一单元格时合并（单元格首段不合并到表格外）
        if (prev.container.kind !== 'cell' || prev.container.cell !== cur.container.cell) return;
        const prevLen = this.paraLen(prev.para);
        prev.para.runs = prev.para.runs.concat(cur.para.runs.map(r => Object.assign({}, r)));
        const ps = cur.container.cell.paras;
        ps.splice(ps.indexOf(cur.para), 1);
        this.caret = { pid: prev.para.uid, off: prevLen };
      } else {
        const prevLen = this.paraLen(prev.para);
        prev.para.runs = prev.para.runs.concat(cur.para.runs.map(r => Object.assign({}, r)));
        // 删除当前段落块
        const bi = this.doc.body.findIndex(b => b.uid === this.caret.pid);
        if (bi >= 0) this.doc.body.splice(bi, 1);
        this.caret = { pid: prev.para.uid, off: prevLen };
      }
    }
    this.sel = this.collapsedSel();
    this.flatCache = null;
    this.relayout();
    this.autoSave();
  }

  deleteKey() {
    if (this.hasSelection()) { this.deleteSelection(); this.autoSave(); return; }
    const para = M.findPara(this.doc, this.caret.pid)?.para;
    if (!para) return;
    const len = this.paraLen(para);
    if (this.caret.off < len) {
      this.pushUndo(this.snapshotOp('删除'));
      this.deleteInPara(para, this.caret.off, this.caret.off + 1);
    } else {
      // 段尾 Delete：下一 body 块是分页符/分节符 → 删除该符号（Word 行为）
      const bi = this.doc.body.findIndex(b => b.uid === this.caret.pid);
      if (bi >= 0) {
        const nb = this.doc.body[bi + 1];
        if (nb && (nb.type === 'pagebreak' || nb.type === 'sectbreak')) {
          this.pushUndo(this.snapshotOp(nb.type === 'pagebreak' ? '删除分页符' : '删除分节符'));
          this.doc.body.splice(bi + 1, 1);
          this.flatCache = null;
          this.relayout();
          this.autoSave();
          return;
        }
      }
      // 与下一段合并
      const idx = this.flatIndex(this.caret.pid);
      const next = this.paraByIndex(idx + 1);
      const found = M.findPara(this.doc, this.caret.pid);
      if (!next || !found) return;
      if (found.container.kind === 'cell') {
        // 单元格内：仅当下一段也属于同一单元格时合并
        if (next.container.kind !== 'cell' || next.container.cell !== found.container.cell) return;
        this.pushUndo(this.snapshotOp('合并段落'));
        para.runs = para.runs.concat(next.para.runs.map(r => Object.assign({}, r)));
        const ps = next.container.cell.paras;
        ps.splice(ps.indexOf(next.para), 1);
      } else {
        this.pushUndo(this.snapshotOp('合并段落'));
        para.runs = para.runs.concat(next.para.runs.map(r => Object.assign({}, r)));
        const bi = this.doc.body.findIndex(b => b.uid === next.para.uid);
        if (bi >= 0) this.doc.body.splice(bi, 1);
      }
    }
    this.flatCache = null;
    this.relayout();
    this.autoSave();
  }

  // ---------- 剪贴板（Ctrl+C/X/V：接管 copy/cut/paste 事件，支持跨段富文本） ----------
  // 选区 → 段落数组（首段并入粘贴点不带原缩进；其余段保留段落属性）
  clipboardParas() {
    const pieces = this.selectionPieces();
    if (!pieces.length) return null;
    return pieces.map(({ para, start, end }, i) => ({
      type: para.type || 'p',
      indent: i === 0 ? 0 : (para.indent || 0),
      align: para.align,
      lineSpacing: para.lineSpacing,
      lineRule: para.lineRule,
      runs: this.extractRuns(para, start, end)
    }));
  }

  // 摘取段内 [start, end) 的 runs（保留样式；对象符整取）
  extractRuns(para, start, end) {
    const out = [];
    let off = 0;
    for (const r of para.runs) {
      const rl = r.t === 'text' ? r.text.length : 1;
      if (off + rl > start && off < end) {
        if (r.t === 'text') {
          const s = Math.max(0, start - off), e = Math.min(r.text.length, end - off);
          if (e > s) out.push(Object.assign({}, r, { text: r.text.slice(s, e) }));
        } else {
          out.push(Object.assign({}, r));
        }
      }
      off += rl;
    }
    return out;
  }

  // ---------- 选区 → 有序块快照（para / table）：表格选区整表克隆，保结构 ----------
  clipboardBlocks() {
    const pieces = this.selectionPieces();
    if (!pieces.length) return null;
    const f = this.flat();
    const pieceByPid = new Map(pieces.map(p => [p.para.uid, p]));
    const i0 = f.findIndex(x => x.para.uid === pieces[0].para.uid);
    const i1 = f.findIndex(x => x.para.uid === pieces[pieces.length - 1].para.uid);
    if (i0 < 0 || i1 < 0) return null;
    const c0 = f[i0].container, c1 = f[i1].container;
    // 两端在同一单元格且未整表选中 → 按普通段落复制（格内局部复制不整表）
    const sameCell = c0.kind === 'cell' && c1.kind === 'cell' && c0.block === c1.block;
    const blocks = [];
    const seenTables = new Set();
    for (let i = i0; i <= i1; i++) {
      const { para, container } = f[i];
      const pc = pieceByPid.get(para.uid);
      const s = pc ? pc.start : 0, e = pc ? pc.end : M.paraText(para).length;
      if (container.kind === 'cell') {
        const tb = container.block;
        const whole = this.tableFullyCovered(tb, pieceByPid);
        if (sameCell && !whole) {
          blocks.push({ kind: 'para', para: this.paraSnap(para, s, e, blocks.length === 0) });
          continue;
        }
        if (!seenTables.has(tb.uid)) {
          seenTables.add(tb.uid);
          blocks.push({ kind: 'table', table: this.cloneTableBlock(tb) });
        }
      } else {
        blocks.push({ kind: 'para', para: this.paraSnap(para, s, e, blocks.length === 0) });
      }
    }
    return blocks.length ? blocks : null;
  }

  // 表格的所有段落是否都被选区整段覆盖
  tableFullyCovered(tb, pieceByPid) {
    for (const row of tb.rows) for (const cell of row.cells) for (const p of cell.paras) {
      const pc = pieceByPid.get(p.uid);
      if (!pc) return false;
      if (pc.start !== 0 || pc.end < M.paraText(p).length) return false;
    }
    return true;
  }

  // 段落快照（isFirst 首段不带原缩进，粘贴时并入插入点）
  paraSnap(para, s, e, isFirst) {
    return {
      type: para.type || 'p',
      indent: isFirst ? 0 : (para.indent || 0),
      align: para.align,
      lineSpacing: para.lineSpacing,
      lineRule: para.lineRule,
      spaceBefore: para.spaceBefore,
      spaceAfter: para.spaceAfter,
      runs: this.extractRuns(para, s, e)
    };
  }

  // 深拷贝表格块（新 uid，保留列宽/跨行跨列/底纹等全部字段）
  cloneTableBlock(tb) {
    const nt = M.newTable(tb.colWidths);
    for (const row of tb.rows) {
      const nrow = Object.assign({}, row, { cells: [] });
      for (const cell of row.cells) {
        const nc = Object.assign({}, cell, { paras: [] });
        for (const p of cell.paras) {
          nc.paras.push(M.newPara({
            type: p.type || 'p',
            align: p.align,
            indent: p.indent || 0,
            lineSpacing: p.lineSpacing,
            lineRule: p.lineRule,
            spaceBefore: p.spaceBefore,
            spaceAfter: p.spaceAfter,
            runs: p.runs.map(r => Object.assign({}, r))
          }));
        }
        if (!nc.paras.length) nc.paras.push(M.newPara());
        nrow.cells.push(nc);
      }
      nt.rows.push(nrow);
    }
    return nt;
  }

  // 选区完全覆盖的表格块列表（用于剪切后移除整表）
  fullySelectedTables() {
    const pieces = this.selectionPieces();
    const byBlock = new Map();
    for (const pc of pieces) {
      if (pc.container.kind !== 'cell') continue;
      // 边界段必须整段选中才算覆盖
      if (pc.start !== 0 || pc.end < M.paraText(pc.para).length) continue;
      const tb = pc.container.block;
      if (!byBlock.has(tb)) byBlock.set(tb, new Set());
      byBlock.get(tb).add(pc.para.uid);
    }
    const out = [];
    for (const [tb, uids] of byBlock) {
      let all = true;
      for (const row of tb.rows) for (const cell of row.cells) for (const p of cell.paras)
        if (!uids.has(p.uid)) { all = false; break; }
      if (all) out.push(tb);
    }
    return out;
  }

  copySelection(e) {
    const cellR = this.cellRange();
    if (!this.hasSelection() && cellR) return this.copyCellTable(e, cellR); // 框选单元格（无文字选区）
    if (!this.hasSelection()) return false;
    const blocks = this.clipboardBlocks();
    const paras = this.clipboardParas();
    const text = paras ? paras.map(p => p.runs.map(r => (r.t === 'text' ? r.text : '\uFFFC')).join('')).join('\n') : '';
    this._clip = { blocks, paras, text };
    if (e && e.clipboardData) {
      e.clipboardData.setData('text/plain', text);
      e.preventDefault();
    }
    return true;
  }

  // 框选单元格复制：整表克隆快照
  copyCellTable(e, cellR) {
    const tb = cellR.table;
    const blocks = [{ kind: 'table', table: this.cloneTableBlock(tb) }];
    const text = tb.rows.map(row => row.cells.map(c => c.paras.map(p => M.paraText(p)).join('')).join('\t')).join('\n');
    this._clip = { blocks, paras: null, text };
    if (e && e.clipboardData) {
      e.clipboardData.setData('text/plain', text);
      e.preventDefault();
    }
    return true;
  }

  cutSelection(e) {
    if (!this.copySelection(e)) return false;
    this.pushUndo(this.snapshotOp('剪切'));
    const cellR = this.cellRange();
    let removedTables = [];
    if (!this.hasSelection() && cellR) {
      // 框选单元格剪切：整表 → 移除表格；局部 → 清空所选格内容
      const tb = cellR.table;
      const inRange = new Set(this.cellsInRange(cellR));
      const allCells = [];
      for (const row of tb.rows) for (const c of row.cells) allCells.push(c);
      if (allCells.every(c => inRange.has(c))) {
        removedTables = [tb];
      } else {
        for (const c of inRange) c.paras = [M.newPara({ runs: [M.newRun('')] })];
      }
      this.cellSel = null;
      this.sel = this.collapsedSel();
    } else {
      removedTables = this.fullySelectedTables();
      this.deleteSelection(false);
    }
    let removedAt = -1;
    for (const tb of removedTables) {
      const bi = this.doc.body.indexOf(tb);
      if (bi >= 0) { if (removedAt < 0) removedAt = bi; this.doc.body.splice(bi, 1); }
    }
    // 光标悬挂修复（剪切起点在被删表格内）
    if (!M.findPara(this.doc, this.caret.pid)) {
      let idx = removedAt >= 0 ? removedAt : 0;
      while (idx < this.doc.body.length && !M.isParaBlock(this.doc.body[idx])) idx++;
      if (idx >= this.doc.body.length) {
        idx = removedAt - 1;
        while (idx >= 0 && !M.isParaBlock(this.doc.body[idx])) idx--;
      }
      const nb = idx >= 0 ? this.doc.body[idx] : null;
      if (nb) this.caret = { pid: nb.uid, off: this.paraLen(nb) };
    }
    this.flatCache = null;
    this.relayout();
    this.autoSave();
    return true;
  }

  pasteFromClipboard(e) {
    const cd = e.clipboardData;
    if (!cd) return false;
    const text = cd.getData('text/plain') || '';
    e.preventDefault();
    if (!text) return true;
    // 内部复制（富文本块快照，含表格）优先；其次段落快照；否则纯文本粘贴
    if (this._clip && this._clip.blocks && text === this._clip.text) this.pasteBlocks(this._clip.blocks);
    else if (this._clip && this._clip.paras && text === this._clip.text) this.pasteParas(this._clip.paras);
    else this.pastePlainText(text);
    return true;
  }

  // 粘贴块序列（para/table 交错）：表格整块插入正文；光标在单元格内时降级为段落粘贴
  pasteBlocks(blocks) {
    if (!blocks || !blocks.length) return;
    const found = M.findPara(this.doc, this.caret.pid);
    if (!found) return;
    const hasTable = blocks.some(b => b.kind === 'table');
    if (hasTable && found.container.kind !== 'body') {
      // 单元格内不支持嵌套表格 → 拍平为段落
      const flatParas = [];
      for (const b of blocks) {
        if (b.kind === 'para') flatParas.push(b.para);
        else for (const row of b.table.rows) for (const c of row.cells) for (const p of c.paras)
          flatParas.push(this.paraSnap(p, 0, M.paraText(p).length, flatParas.length === 0));
      }
      this.pasteParas(flatParas);
      return;
    }
    if (!blocks.some(b => b.kind === 'table')) { this.pasteParas(blocks.map(b => b.para)); return; }
    this.pushUndo(this.snapshotOp('粘贴'));
    if (this.hasSelection()) this.deleteSelection(false);
    const para = found.para;
    const off = this.caret.off;
    // 插入点拆头尾
    let cur = 0;
    const headRuns = [], tailRuns = [];
    for (const r of para.runs) {
      const rl = r.t === 'text' ? r.text.length : 1;
      if (cur + rl <= off) headRuns.push(r);
      else if (cur >= off) tailRuns.push(r);
      else {
        headRuns.push(Object.assign({}, r, { text: r.text.slice(0, off - cur) }));
        tailRuns.push(Object.assign({}, r, { text: r.text.slice(off - cur) }));
      }
      cur += rl;
    }
    const tail = tailRuns.filter(r => (r.t === 'text' && r.text) || r.t !== 'text');
    const makePara = (snap) => M.newPara({
      type: snap.type || 'p',
      indent: snap.indent || 0,
      align: snap.align,
      lineSpacing: snap.lineSpacing,
      lineRule: snap.lineRule,
      spaceBefore: snap.spaceBefore,
      spaceAfter: snap.spaceAfter,
      runs: (snap.runs || []).map(r => Object.assign({}, r))
    });
    const bi = this.doc.body.indexOf(para);
    const insertions = [];
    let endPid = para.uid, endOff = off;
    const [first, ...rest] = blocks;
    if (first.kind === 'para') {
      para.runs = headRuns.concat(first.para.runs.map(r => Object.assign({}, r)));
      if (!para.runs.length) para.runs = [M.newRun('')];
      endPid = para.uid;
      endOff = off + first.para.runs.reduce((s, r) => s + (r.t === 'text' ? r.text.length : 1), 0);
      let lastPara = para;
      for (const b of rest) {
        if (b.kind === 'para') {
          const np = makePara(b.para);
          insertions.push(np);
          lastPara = np;
          endPid = np.uid;
          endOff = this.paraLen(np);
        } else {
          insertions.push(b.table);
          lastPara = null;
        }
      }
      if (tail.length) {
        if (lastPara) {
          lastPara.runs = lastPara.runs.concat(tail.map(r => Object.assign({}, r)));
          endPid = lastPara.uid;
          endOff = this.paraLen(lastPara);
        } else {
          const np = M.newPara({ runs: tail.map(r => Object.assign({}, r)) });
          this.copyParaProps(para, np);
          insertions.push(np);
          endPid = np.uid;
          endOff = this.paraLen(np);
        }
      }
    } else {
      // 首块是表格：当前段只留头部，尾部移到插入序列末尾的新段
      para.runs = headRuns;
      if (!para.runs.length) para.runs = [M.newRun('')];
      let tailDone = false;
      for (const b of blocks) {
        if (b.kind === 'para') {
          const np = makePara(b.para);
          insertions.push(np);
          endPid = np.uid;
          endOff = this.paraLen(np);
        } else {
          insertions.push(b.table);
        }
      }
      if (tail.length || blocks[blocks.length - 1].kind === 'table') {
        const np = M.newPara({ runs: tail.map(r => Object.assign({}, r)) });
        this.copyParaProps(para, np);
        insertions.push(np);
        endPid = np.uid;
        endOff = this.paraLen(np);
        tailDone = true;
      }
      if (!tailDone && !tail.length) { endPid = para.uid; endOff = off; }
    }
    this.doc.body.splice(bi + 1, 0, ...insertions);
    this.caret = { pid: endPid, off: endOff };
    this.sel = this.collapsedSel();
    this.flatCache = null;
    this.relayout();
    this.autoSave();
  }

  copyParaProps(src, dst) {
    dst.type = src.type || 'p';
    dst.align = src.align;
    dst.indent = src.indent || 0;
    dst.lineSpacing = src.lineSpacing;
    dst.lineRule = src.lineRule;
  }

  pastePlainText(text) {
    const found = M.findPara(this.doc, this.caret.pid);
    const para = found ? found.para : null;
    const style = para ? (this.deriveInsertStyle(this.caret) || {}) : {};
    const lines = String(text).replace(/\r\n?/g, '\n').split('\n');
    const paras = lines.map((ln, i) => ({
      type: 'p',
      indent: i === 0 ? 0 : (para ? (para.indent || 0) : 0),
      align: para ? para.align : undefined,
      lineSpacing: para ? para.lineSpacing : undefined,
      lineRule: para ? para.lineRule : undefined,
      runs: [M.newRun(ln, style)]
    }));
    this.pasteParas(paras);
  }

  // 粘贴段落数组：第一段并入当前段插入点，其余段依次新建（尾部内容移到最后一段）
  pasteParas(paras) {
    if (!paras || !paras.length) return;
    this.pushUndo(this.snapshotOp('粘贴'));
    if (this.hasSelection()) this.deleteSelection(false);
    const found = M.findPara(this.doc, this.caret.pid);
    if (!found) return;
    const para = found.para;
    const off = this.caret.off;
    // 插入点拆头尾
    let cur = 0;
    const headRuns = [], tailRuns = [];
    for (const r of para.runs) {
      const rl = r.t === 'text' ? r.text.length : 1;
      if (cur + rl <= off) headRuns.push(r);
      else if (cur >= off) tailRuns.push(r);
      else {
        headRuns.push(Object.assign({}, r, { text: r.text.slice(0, off - cur) }));
        tailRuns.push(Object.assign({}, r, { text: r.text.slice(off - cur) }));
      }
      cur += rl;
    }
    const tail = tailRuns.filter(r => (r.t === 'text' && r.text) || r.t !== 'text');
    const [c1, ...rest] = paras;
    para.runs = headRuns.concat(c1.runs.map(r => Object.assign({}, r)));
    if (!para.runs.length) para.runs = [M.newRun('')];
    let endPid = para.uid, endOff = off + c1.runs.reduce((s, r) => s + (r.t === 'text' ? r.text.length : 1), 0);
    if (rest.length) {
      const newParas = rest.map(c => M.newPara({
        type: c.type || 'p',
        indent: c.indent || 0,
        align: c.align,
        lineSpacing: c.lineSpacing,
        lineRule: c.lineRule,
        runs: c.runs.map(r => Object.assign({}, r))
      }));
      const lastNew = newParas[newParas.length - 1];
      endPid = lastNew.uid;
      endOff = this.paraLen(lastNew);
      if (tail.length) lastNew.runs = lastNew.runs.concat(tail.map(r => Object.assign({}, r)));
      if (!lastNew.runs.length) lastNew.runs = [M.newRun('')];
      if (found.container.kind === 'cell') {
        const cell = found.container.cell;
        cell.paras.splice(cell.paras.indexOf(para) + 1, 0, ...newParas);
      } else {
        const bi = this.doc.body.findIndex(b => b.uid === para.uid);
        this.doc.body.splice(bi + 1, 0, ...newParas);
      }
    } else if (tail.length) {
      para.runs = para.runs.concat(tail.map(r => Object.assign({}, r)));
    }
    this.caret = { pid: endPid, off: endOff };
    this.sel = this.collapsedSel();
    this.flatCache = null;
    this.relayout();
    this.autoSave();
  }

  enter() {
    this.pushUndo(this.snapshotOp('换行'));
    if (this.hasSelection()) this.deleteSelection(false);
    const found = M.findPara(this.doc, this.caret.pid);
    if (!found) return;
    const para = found.para;
    // 空编号段回车 = 结束列表（Word/kdocs 行为），不再插入空段
    if (para.numPr && !M.paraText(para).trim()) {
      delete para.numPr;
      this.caret = { pid: para.uid, off: 0 };
      this.sel = this.collapsedSel();
      this.flatCache = null;
      this.relayout(); this.autoSave();
      return;
    }
    // 若在表格单元格内：单元格内换段
    if (found.container.kind === 'cell') {
      this.splitRunsAt(para, this.caret.off);
      const tail = para.runs.slice();
      // 截取后半
      let off = 0;
      const headRuns = [];
      const tailRuns = [];
      for (const r of para.runs) {
        const rl = r.t === 'text' ? r.text.length : 1;
        if (off + rl <= this.caret.off) headRuns.push(r);
        else if (off >= this.caret.off) tailRuns.push(r);
        else {
          headRuns.push(Object.assign({}, r, { text: r.text.slice(0, this.caret.off - off) }));
          tailRuns.push(Object.assign({}, r, { text: r.text.slice(this.caret.off - off) }));
        }
        off += rl;
      }
      para.runs = headRuns.length ? headRuns : [M.newRun('')];
      // 新段继承原段落的段落属性（对齐/缩进/行距/段距）与末字符样式（否则打字回落默认字号）
      const np = M.newPara({ ...paraPropsOf(para), runs: tailRuns.length ? tailRuns : [M.newRun('', tailRunStyle(para))] });
      const cell = found.container.cell;
      cell.paras.splice(cell.paras.indexOf(para) + 1, 0, np);
      this.caret = { pid: np.uid, off: 0 };
      this.flatCache = null;
      this.relayout(); this.autoSave();
      return;
    }
    // 标题回车 → 下一段恢复正文
    const nextType = para.type && para.type.startsWith('heading') ? 'p' : para.type;
    this.splitRunsAt(para, this.caret.off);
    let off = 0;
    const headRuns = [], tailRuns = [];
    for (const r of para.runs) {
      const rl = r.t === 'text' ? r.text.length : 1;
      if (off + rl <= this.caret.off) headRuns.push(r);
      else if (off >= this.caret.off) tailRuns.push(r);
      else {
        headRuns.push(Object.assign({}, r, { text: r.text.slice(0, this.caret.off - off) }));
        tailRuns.push(Object.assign({}, r, { text: r.text.slice(this.caret.off - off) }));
      }
      off += rl;
    }
    para.runs = headRuns.length ? headRuns : [M.newRun('')];
    const np = M.newPara({ type: nextType, ...paraPropsOf(para), runs: tailRuns.length ? tailRuns : [M.newRun('', tailRunStyle(para))] });
    const bi = this.doc.body.findIndex(b => b.uid === para.uid);
    this.doc.body.splice(bi + 1, 0, np);
    this.caret = { pid: np.uid, off: 0 };
    this.sel = this.collapsedSel();
    this.flatCache = null;
    this.relayout();
    this.autoSave();
  }

  // ---------- 导航 ----------
  // 统一的落点应用：extend=true 时以原锚点扩展选区（Shift+方向键，Word/kdocs 行为）
  applyCaret(pos, extend) {
    if (!pos) return false;
    if (extend) {
      const anchor = this.hasSelection()
        ? { pid: this.sel.anchorPid, off: this.sel.anchorOff }
        : { pid: this.caret.pid, off: this.caret.off };
      this.setSel(anchor, pos);
    } else {
      const c = this.caret;
      if (c && (c.pid !== pos.pid || c.off !== pos.off)) this.dropTypingStyle();
      this.caret = { pid: pos.pid, off: pos.off };
      this.sel = this.collapsedSel();
    }
    this.relayout();
    return true;
  }

  moveCaret(dx, extend, byWord) { // dx: -1 left, 1 right（含跨行/跨段）
    if (this.hasSelection() && !extend) {
      // 折叠选区到端点
      const cmp = this.cmpPos({ pid: this.sel.anchorPid, off: this.sel.anchorOff }, { pid: this.sel.focusPid, off: this.sel.focusOff });
      const edge = (dx < 0 ? (cmp <= 0 ? 'anchor' : 'focus') : (cmp <= 0 ? 'focus' : 'anchor'));
      const pos = edge === 'anchor' ? { pid: this.sel.anchorPid, off: this.sel.anchorOff } : { pid: this.sel.focusPid, off: this.sel.focusOff };
      this._selAnchor = null;
      this.caret = pos; this.sel = this.collapsedSel();
      this.relayout();
      return;
    }
    const para = M.findPara(this.doc, this.caret.pid)?.para;
    if (!para) return;
    const len = this.paraLen(para);
    const text = M.paraText(para);
    let pos = { pid: this.caret.pid, off: this.caret.off };
    if (byWord) {
      const off = this.wordBoundary(text, this.caret.off, dx);
      // 段内没有下一个词边界 → 跨段
      if (off !== null) pos = { pid: this.caret.pid, off };
      else pos = this.crossPara(this.caret.pid, dx);
    } else if (dx < 0 && this.caret.off > 0) pos.off--;
    else if (dx > 0 && this.caret.off < len) pos.off++;
    else pos = this.crossPara(this.caret.pid, dx);
    this._goalX = null;
    this.applyCaret(pos, extend);
  }

  // 跨段落移动（表格单元格内不跨格，Word 里光标在单元格末尾按 → 才进下一格）
  crossPara(pid, dx) {
    const idx = this.flatIndex(pid);
    const nb = this.paraByIndex(idx + dx);
    if (!nb) return null;
    return dx < 0 ? { pid: nb.para.uid, off: this.paraLen(nb.para) } : { pid: nb.para.uid, off: 0 };
  }

  // 词边界：中文按字、英文数字按词、标点单独一步（kdocs/Word 的 Ctrl+←/→）
  wordBoundary(text, off, dx) {
    if (dx < 0) {
      let i = off;
      while (i > 0 && /\s/.test(text[i - 1])) i--;
      if (i === 0) return null;
      const cls = charClass(text[i - 1]);
      if (cls === 2) return i - 1;
      while (i > 0 && charClass(text[i - 1]) === cls) i--;
      return i;
    }
    let i = off;
    while (i < text.length && /\s/.test(text[i])) i++;
    if (i >= text.length) return null;
    const cls = charClass(text[i]);
    if (cls === 2) { i++; }
    else while (i < text.length && charClass(text[i]) === cls) i++;
    while (i < text.length && /\s/.test(text[i])) i++;
    return i;
  }

  // 视觉行序列：普通段落行各占一行；同一表格行的各单元格文本行归为一个"视觉行"
  visualRows() {
    const rows = [];
    this.layout.pages.forEach((pg, pageIdx) => {
      let cur = null;
      for (const item of pg.body) {
        if (item.kind === 'line') {
          if (!item.para) continue;
          rows.push({ kind: 'line', pageIdx, item });
          cur = null;
        } else if (item.kind === 'tableline') {
          if (!item.para) continue;
          if (!cur || cur.table !== item.table || cur.row !== item.row) {
            cur = { kind: 'trow', pageIdx, table: item.table, row: item.row, cells: [], map: new Map() };
            rows.push(cur);
          }
          let e = cur.map.get(item.cell);
          if (!e) { e = { cell: item.cell, lines: [], colIdx: cur.cells.length }; cur.map.set(item.cell, e); cur.cells.push(e); }
          e.lines.push(item);
        }
      }
    });
    return rows;
  }

  // 当前光标在视觉行序列中的位置
  locateCaretRow(rows) {
    for (let ri = 0; ri < rows.length; ri++) {
      const r = rows[ri];
      if (r.kind === 'line') {
        if (r.item.para.uid === this.caret.pid && this.offInItem(r.item)) return { ri, li: 0, cell: null };
      } else {
        for (let ci = 0; ci < r.cells.length; ci++) {
          const e = r.cells[ci];
          for (let li = 0; li < e.lines.length; li++) {
            if (e.lines[li].para.uid === this.caret.pid && this.offInItem(e.lines[li])) return { ri, li, cell: e };
          }
        }
      }
    }
    return null;
  }

  offInItem(item) {
    const atoms = item.atoms;
    if (!atoms.length) return this.caret.off === 0;
    const st = atoms[0].off;
    const last = atoms[atoms.length - 1];
    const en = last.off + (last.text.length || 1);
    return this.caret.off >= st && this.caret.off <= en;
  }

  // 上下移动：保持目标列 x（goalX），表格内先走本格多行，再跳到相邻视觉行的同列单元格
  moveCaretVertical(dir, extend) {
    const rows = this.visualRows();
    const cur = this.locateCaretRow(rows);
    if (!cur) return;
    const curRow = rows[cur.ri];
    // 目标列位置：首次按方向键时记录，连续移动不改（避免逐行漂移）
    if (this._goalX === null || this._goalX === undefined) {
      this._goalX = this.caretScreenX(curRow, cur) ?? 0;
    }
    const goalX = this._goalX;

    // ① 单元格内多行
    if (curRow.kind === 'trow' && cur.cell) {
      const li = cur.li + dir;
      if (li >= 0 && li < cur.cell.lines.length) {
        const item = cur.cell.lines[li];
        this._keepGoalX = true;
        return this.applyCaret({ pid: item.para.uid, off: caretFromPoint(item, goalX) }, extend);
      }
    }
    // ② 相邻视觉行
    let ri = cur.ri + dir;
    while (ri >= 0 && ri < rows.length) {
      const r = rows[ri];
      if (r.kind === 'line') {
        this._keepGoalX = true;
        return this.applyCaret({ pid: r.item.para.uid, off: caretFromPoint(r.item, goalX) }, extend);
      }
      // 表格行：优先同列单元格，否则选横向最接近的单元格
      const target = this.pickCellByX(r, goalX);
      if (target) {
        const item = dir > 0 ? target.lines[0] : target.lines[target.lines.length - 1];
        this._keepGoalX = true;
        return this.applyCaret({ pid: item.para.uid, off: caretFromPoint(item, goalX) }, extend);
      }
      ri += dir;
    }
  }

  // 视觉行里挑选与 goalX 最接近的单元格（按绘制列宽，而非文本宽度）
  pickCellByX(row, goalX) {
    let best = null, bestD = Infinity;
    for (const e of row.cells) {
      const it = e.lines[0];
      const x0 = it.x0 !== undefined ? it.x0 - 4 : 0;
      const w = this.cellWidthOf(e.cell);
      if (!isFinite(w)) continue;
      const x1 = x0 + w;
      const d = goalX < x0 ? x0 - goalX : (goalX > x1 ? goalX - x1 : 0);
      if (d < bestD) { bestD = d; best = e; }
    }
    return best;
  }

  // 单元格宽度 = 起始列起 colSpan 个列宽之和
  cellWidthOf(cell) {
    const tb = this.doc.body.find(b => b.type === 'table' && b.rows.some(rw => rw.cells.includes(cell)));
    if (!tb) return NaN;
    const rect = TO.cellRect(tb, cell);
    if (!rect) return NaN;
    let w = 0;
    for (let k = 0; k < (rect.colSpan || 1); k++) w += tb.colWidths[rect.colIdx + k] || 80;
    return w;
  }

  // 光标当前的页面 x（用于 goalX）
  caretScreenX(row, loc) {
    if (row.kind === 'line') return (caretMetrics(row.item, this.caret.off) || {}).x || 0;
    const e = loc.cell;
    if (!e) return 0;
    const item = e.lines[Math.min(loc.li, e.lines.length - 1)];
    return item ? (caretMetrics(item, this.caret.off) || {}).x || 0 : 0;
  }

  allLines() {
    const out = [];
    this.layout.pages.forEach((pg, pageIdx) => {
      for (const item of pg.body) if (item.kind === 'line' || item.kind === 'tableline') out.push({ pageIdx, item });
    });
    return out;
  }
  findCaretLine() {
    for (const item of this.layout.pages.flatMap((pg, pi) => pg.body.map(it => ({ it, pi })))) {
      if ((item.it.kind === 'line' || item.it.kind === 'tableline') && item.it.para && item.it.para.uid === this.caret.pid) {
        const atoms = item.it.atoms;
        if (!atoms.length || (atoms[atoms.length-1].off >= this.caret.off || atoms[0].off <= this.caret.off)) {
          // 确认光标在此行（行首 off <= caret.off <= 行末）
          const st = atoms.length ? atoms[0].off : 0;
          const en = atoms.length ? atoms[atoms.length - 1].off + (atoms[atoms.length - 1].text.length || 1) : 0;
          if (this.caret.off >= st && this.caret.off <= en) {
            const x = this.caretXOnLine(item.it);
            return { pageIdx: item.pi, item: item.it, x };
          }
        }
      }
    }
    // 兜底：段落最后一行
    return null;
  }
  caretXOnLine(item) {
    return xForOffset(item.atoms || [], this.caret.off, item);
  }
  closestOffsetOnLine(lineRef, x) {
    const item = lineRef.item;
    return { pid: item.para.uid, off: caretFromPoint(item, x) };
  }

  // 行首 / 行尾（Home / End）：单元格内为所在行，Ctrl 时到单元格首尾
  moveToLineStart(extend?: any, toCell?: any) {
    if (toCell && this.cellCoordOf(this.caret.pid)) return this.moveToCellEdge(extend, -1);
    const loc = this.findCaretLine();
    if (loc && loc.item.atoms.length) this.applyCaret({ pid: loc.item.para.uid, off: loc.item.atoms[0].off }, extend);
    else this.applyCaret({ pid: this.caret.pid, off: 0 }, extend);
  }
  moveToLineEnd(extend?: any, toCell?: any) {
    if (toCell && this.cellCoordOf(this.caret.pid)) return this.moveToCellEdge(extend, 1);
    const loc = this.findCaretLine();
    if (loc && loc.item.atoms.length) {
      const last = loc.item.atoms[loc.item.atoms.length - 1];
      this.applyCaret({ pid: loc.item.para.uid, off: last.off + (last.text.length || 1) }, extend);
    } else {
      const para = M.findPara(this.doc, this.caret.pid)?.para || { runs: [] };
      this.applyCaret({ pid: this.caret.pid, off: this.paraLen(para) }, extend);
    }
  }

  // 单元格首/尾（Ctrl+Home / Ctrl+End 在表格内）
  moveToCellEdge(extend, dir) {
    const cc = this.cellCoordOf(this.caret.pid);
    if (!cc) return;
    const paras = cc.cell.paras || [];
    if (!paras.length) return;
    const p = dir < 0 ? paras[0] : paras[paras.length - 1];
    this.applyCaret({ pid: p.uid, off: dir < 0 ? 0 : this.paraLen(p) }, extend);
  }

  // 文档首尾（Ctrl+Home / Ctrl+End）
  moveToDocEdge(extend, dir) {
    const f = this.flat();
    if (!f.length) return;
    const p = dir < 0 ? f[0].para : f[f.length - 1].para;
    this.applyCaret({ pid: p.uid, off: dir < 0 ? 0 : this.paraLen(p) }, extend);
  }

  selectAll() {
    const f = this.flat();
    if (!f.length) return;
    const first = f[0].para, last = f[f.length - 1].para;
    this.setSel({ pid: first.uid, off: 0 }, { pid: last.uid, off: this.paraLen(last) });
    this.relayout();
  }

  // 判断一次指针事件是否真的落在编辑区页面上。
  // ① 事件目标必须在编辑区（viewport）内——工具栏 / 标题栏 / 状态栏 / 下拉面板 /
  //    浮动菜单等 UI 的 mouseup 会冒泡到 window，不能被当成正文点击；
  // ② 指针坐标若被可见浮层（下拉面板、表格/图片浮动菜单、右键菜单、查找面板、
  //    对话框遮罩等）遮挡，也不算编辑区点击——页面滚动后这些 fixed 浮层会盖在
  //    页面内容上方，此时只按坐标命中会把「点菜单按钮」误判成「点下方页面」。
  // 缺了这层判据时：快速连点菜单按钮 → window mouseup 连击计数到 3 →
  // handleMultiClick 用坐标命中被遮挡的页面 → 三击选段覆盖用户原有选区。
  _pointerOnEditor(e: any) {
    const vp = this.container && this.container.parentElement;
    const t = e && e.target;
    if (!t || !vp) return false;
    // e.target 可能是 window（回归测试里用 window.dispatchEvent 派发合成 mouseup）
    // 或其它非 Node 对象；Node.contains 收到非 Node 会抛 TypeError，先兜住。
    let inVp = false;
    try { inVp = (t === vp) || (typeof vp.contains === 'function' && vp.contains(t)); }
    catch { inVp = false; }
    if (!inVp) return false;
    const overlays = document.querySelectorAll(
      '.dd-panel, .compact-pop, .table-menu, .img-menu, .ctx-menu, .find-panel, .dialog-mask, .import-overlay');
    for (const el of overlays) {
      const r = el.getBoundingClientRect();
      if (r.width > 0 && r.height > 0 &&
          e.clientX >= r.left && e.clientX <= r.right &&
          e.clientY >= r.top && e.clientY <= r.bottom) return false;
    }
    return true;
  }

  // ---------- 鼠标 ----------
  bindMouse() {
    const c = this.container.parentElement; // viewport
    let dragging = false;
    c.addEventListener('mousedown', (e) => {
      if (e.button === 2) return; // 右键交给 contextmenu
      this._tocClick = null;
      this._clickMoved = false;
      this._dragStartX = e.clientX; this._dragStartY = e.clientY;
      // 页眉/页脚就地编辑：编辑框内的按下交给浏览器原生处理选区，
      // 不能 ime.focus() 抢焦点、也不能走正文 setSel/relayout（否则 blur 立即提交退出）
      if (this._hfEdit) {
        const box = this._hfEdit.box, bar = this._hfEdit.bar;
        const inBox = box && (box === e.target || box.contains(e.target));
        const inBar = bar && (bar === e.target || bar.contains(e.target));
        // 编辑框覆盖整条页眉（含图片位置）；点在页眉浮动图片上时让图片选中/拖动接管，
        // 否则图片永远选不中（kdocs：编辑态下图片仍可点选拖动）
        const frHit = this.pageFrame(e);
        const hfImg = frHit ? this.imgHitTest(frHit) : null;
        if (inBox || inBar || this._hfEdit._selDrag) {
          if (!(hfImg && hfImg.hf)) {
            if (inBox) this._hfEdit._selDrag = true;
            return;
          }
        }
      }
      const fr = this.pageFrame(e);
      if (!fr) return;
      this.ime.focus({ preventScroll: true });

      // 1) 列宽调整：命中列的竖直边框
      const border = this.colBorderAt(fr);
      if (border && !this.readOnly) {
        this._colResize = {
          table: border.table, k: border.k,
          startX: fr.x, wL: border.table.colWidths[border.k - 1], wR: border.table.colWidths[border.k],
          moved: false
        };
        e.preventDefault();
        return;
      }

      // 图片命中必须在 pageHit 之前：页眉/页脚区域没有正文文本命中（pageHit=null），
      // 但仍要能选中/拖动页眉浮动图片（kdocs 行为）
      // 1.6) 图片编辑态：手柄缩放 / 裁剪调整 / 点选图片（仅限指针所在页）
      if (this.imgSel) {
        const rect = this.imgRectOf(this.imgSel.run);
        if (rect && rect.pageIdx === fr.idx) {
          if (this.imgCrop) {
            const cr = this.cropRect(rect);
            const hd = this.imgHandleAt(fr, cr, 6);
            if (hd && !this.readOnly) { this._cropDrag = { hd, f: { ...this.imgCrop }, fx: fr.x, fy: fr.y }; e.preventDefault(); return; }
            if (fr.x > cr.x && fr.x < cr.x + cr.w && fr.y > cr.y && fr.y < cr.y + cr.h && !this.readOnly) {
              this._cropDrag = { hd: { id: 'move' }, f: { ...this.imgCrop }, fx: fr.x, fy: fr.y };
              e.preventDefault(); return;
            }
            // 点裁剪区外 → 取消裁剪，继续正常选择流程
            this.imgCrop = null;
            this.relayout();
          } else {
            const hd = this.imgHandleAt(fr, rect, 6);
            if (hd && !this.readOnly) { this.startImgResize(hd, fr); e.preventDefault(); return; }
            if (!(fr.x >= rect.x && fr.x <= rect.x + rect.w && fr.y >= rect.y && fr.y <= rect.y + rect.h)) {
              this.clearImgSel(); // 点击图片外 → 取消选中，继续正常流程
            } else {
              // 浮动图片（wrap≠inline / 页眉 hfFloat）：按住图片本体拖拽移动
              if (this.imgSel.hf && !this.readOnly) {
                const ff = this.imgSel.run.hfFloat || {};
                this._imgMove = { x0: fr.x, y0: fr.y, moved: false,
                  hf: true, fx0: ff.x || 0, fy0: ff.y || 0, pageAbs: !!ff.pageAbs };
              } else {
                const wr = this.imgSel.run.wrap;
                if (wr && wr !== 'inline' && !this.readOnly) {
                  const f = this.imgSel.run.float || {};
                  this._imgMove = { x0: fr.x, y0: fr.y, dx0: f.dx || 0, dy0: f.dy || 0, moved: false };
                }
              }
              e.preventDefault(); return; // 点击已选中的图片本体，保持选中
            }
          }
        } else {
          this.clearImgSel();
        }
      }
      // 图片本体命中 → 进入图片编辑态
      const imgHit = this.imgHitTest(fr);
      if (imgHit) {
        this.cellSel = null;
        this._cellDrag = null;
        this._selAnchor = null;
        this.imgSel = imgHit;
        // 浮动图片（含页眉 hfFloat）：按住图片本体拖拽移动
        const wr = imgHit.run.wrap;
        if (!this.readOnly && (imgHit.hf || (wr && wr !== 'inline'))) {
          if (imgHit.hf) {
            const ff = imgHit.run.hfFloat || {};
            this._imgMove = { x0: fr.x, y0: fr.y, moved: false,
              hf: true, fx0: ff.x || 0, fy0: ff.y || 0, pageAbs: !!ff.pageAbs };
          } else {
            const f = imgHit.run.float || {};
            this._imgMove = { x0: fr.x, y0: fr.y, dx0: f.dx || 0, dy0: f.dy || 0, moved: false };
          }
        }
        this.relayout();
        e.preventDefault();
        return;
      }

      const hit = this.pageHit(e);
      if (!hit) return;
      // 目录项：记录待跳转锚点；Ctrl/⌘/Alt + 单击不跳，留给编辑目录文字
      const hitPara = M.findPara(this.doc, hit.pid)?.para;
      if (hitPara && hitPara.tocAnchor && !e.shiftKey) {
        this._tocClick = { para: hitPara, edit: e.ctrlKey || e.metaKey || e.altKey };
      }

      // 2) 表格单元格：按下先定位光标，拖动则转为框选单元格区域
      const cc = this.cellCoordOf(hit.pid);
      this.cellSel = null;
      this._cellDrag = cc ? { table: cc.table, r: cc.r, c: cc.c, r1: cc.r, c1: cc.c, moved: false } : null;
      this._goalX = null;         // 鼠标落点重置"目标列"，上下键从新位置重新计
      this._selAnchor = null;

      dragging = true;
      this._dragActive = true;
      this._dragPoint = { x: e.clientX, y: e.clientY };
      // 鼠标点击是一次明确的「重新落位」：即使点回同一 off，也要丢弃待输入样式，
      // 让工具栏重新读取该处字符样式（kdocs/Word：设了字号未输入，点一下即还原）。
      // 键盘导航 / 程序化 setSel 仍由 setSel/applyCaret 的「位置变化才清」判据保护。
      this.dropTypingStyle();
      const anchor = { pid: hit.pid, off: hit.off };
      if (e.shiftKey && !this.sel.collapsed) {
        this.setSel(this.sel.anchorPid ? { pid: this.sel.anchorPid, off: this.sel.anchorOff } : anchor, anchor);
      } else if (e.shiftKey) {
        // Shift+点击：从当前光标处扩展选区
        this.setSel({ pid: this.caret.pid, off: this.caret.off }, anchor);
      } else {
        this.setSel(anchor, anchor);
      }
      // 点击只改选区/光标，不改文档内容：走 overlay 局部更新。
      // 原来这里调 relayout() 会全量重排（159 页文档 ~878ms），快速连续点击时
      // 每次点击都被上一次的重排阻塞，光标跟随滞后、中间点击丢失。
      this.refreshSel();
      e.preventDefault();
    });

    window.addEventListener('mousemove', (e) => {
      // 页眉编辑态的选区拖动：不触发正文拖选 / 图片手柄 hover
      if (this._hfEdit && this._hfEdit._selDrag) return;
      // 浮动图片拖拽移动
      if (this._imgMove) {
        const fr = this.pageFrame(e);
        if (fr) this.imgFloatMove(fr);
        return;
      }
      // 图片手柄缩放
      if (this._imgDrag) {
        const fr = this.pageFrame(e);
        if (fr) this.imgResizeMove(fr);
        return;
      }
      // 图片裁剪框拖拽
      if (this._cropDrag) {
        const fr = this.pageFrame(e);
        if (fr) this.cropDragMove(fr);
        return;
      }
      // 列宽拖拽
      if (this._colResize) {
        const fr = this.pageFrame(e);
        if (!fr) return;
        const rs = this._colResize;
        let dx = fr.x - rs.startX;
        const total = rs.wL + rs.wR;
        dx = Math.max(24 - rs.wL, Math.min(rs.wR - 24, dx));
        if (!rs.moved && Math.abs(dx) < 1) return;
        if (!rs.moved) { this.pushUndo(this.snapshotOp('调整列宽')); rs.moved = true; }
        rs.table.colWidths[rs.k - 1] = Math.round(rs.wL + dx);
        rs.table.colWidths[rs.k] = Math.round(total - (rs.wL + dx));
        this.relayout(true);
        return;
      }
      // 单元格框选
      if (this._cellDrag && dragging) {
        const fr = this.pageFrame(e);
        if (!fr) return;
        const cc = this.cellCoordAtFrame(fr);
        if (cc && cc.table === this._cellDrag.table) {
          if (cc.r !== this._cellDrag.r || cc.c !== this._cellDrag.c) this._cellDrag.moved = true;
          if (this._cellDrag.moved) {
            this.cellSel = { table: cc.table, r0: this._cellDrag.r, c0: this._cellDrag.c, r1: cc.r, c1: cc.c };
            this.sel = this.collapsedSel();
            this.refreshSel();
            return;
          }
        }
      }
      if (!dragging) {
        // 悬停列边框时给出 col-resize 光标（含 kdocs 式拉伸提示）
        const fr = this.pageFrame(e);
        c.style.cursor = fr && this.colBorderAt(fr) ? 'col-resize' : '';
        return;
      }
      // 文本拖选：记录指针位置，rAF 节流后统一落点（拖动中重排全文档很贵）
      if (Math.abs(e.clientX - (this._dragStartX || 0)) + Math.abs(e.clientY - (this._dragStartY || 0)) > 3) {
        this._clickMoved = true;
      }
      this._dragPoint = { x: e.clientX, y: e.clientY };
      if (!this._dragPending) {
        this._dragPending = true;
        requestAnimationFrame(() => {
          this._dragPending = false;
          if (!this._dragActive || !this._dragPoint) return;
          this.dragSelectAt(this._dragPoint.x, this._dragPoint.y);
        });
      }
      this.startDragAutoScroll();
    });

    window.addEventListener('mouseup', (e) => {
      // 页眉编辑态：清掉选区拖动标记，但绝不走连击自检测（会把双击当页眉重入）
      if (this._hfEdit && this._hfEdit._selDrag) {
        this._hfEdit._selDrag = false;
        this._syncHFCaret(this._hfEdit.box);
        this._syncHFMiniBar();
        return;
      }
      if (this._imgMove) {
        if (this._imgMove.moved) { this.autoSave(); this.onStateChange(); }
        this._imgMove = null;
      }
      if (this._imgDrag) {
        if (this._imgDrag.moved) { this.autoSave(); this.onStateChange(); }
        this._imgDrag = null;
      }
      if (this._cropDrag) {
        this._cropDrag = null;
        this.onStateChange();
      }
      if (this._colResize) {
        if (this._colResize.moved) { this.autoSave(); this.onStateChange(); }
        this._colResize = null;
      }
      if (this._cellDrag && !this._cellDrag.moved) this.cellSel = null;
      this._cellDrag = null;
      // 格式刷：仅在正文按下（dragging=true）且非图片/页眉编辑态时，释放后把格式刷到选区
      const fpApply = dragging && this._formatPainter && e.button === 0 && !this._hfEdit;
      dragging = false;
      this._dragActive = false;
      this._dragPoint = null;
      // 连击自检测（双击选词 / 三击选段 / 双击列边框自适应）：
      // 正文 mousedown 现在只走 refreshSel（overlay 局部更新，不重建 SVG 节点），
      // 浏览器可能合成 dblclick——但 dblclick 监听器只处理列边框与页眉/页脚，
      // 正文选词/选段仍靠这里按"时间 + 距离"自己计数，两条路径互不冲突。
      // 窗口放宽到 600ms（浏览器原生双击判定为 500ms，450ms 会漏掉偏慢的双击）
      let tocJump = null;
      if (e.button === 0) {
        // 只有指针真正落在编辑区页面上的 mouseup 才参与连击自检测。
        // 工具栏 / 下拉面板 / 浮动菜单等 UI 的 mouseup 也会冒泡到 window；
        // 页面滚动后这些浮层盖在页面上方，按钮坐标恰好落进页面矩形时，
        // 若仍按坐标计数，快速连点菜单按钮会被误判成三击选段并覆盖选区。
        if (!this._pointerOnEditor(e)) {
          this._clickSeq = 0;
          this._lastUpT = 0;
          this._lastUpX = -9999; this._lastUpY = -9999;
          this._dblDone = false;
          this._tocClick = null;
        } else {
          const now = Date.now();
          const dx = e.clientX - (this._lastUpX || -9999), dy = e.clientY - (this._lastUpY || -9999);
          const seq = (now - (this._lastUpT || 0) < 600 && dx * dx + dy * dy < 100) ? (this._clickSeq || 0) + 1 : 1;
          this._clickSeq = seq;
          this._lastUpT = now; this._lastUpX = e.clientX; this._lastUpY = e.clientY;
          // 目录项单击（非拖动、非修饰键）→ 跳到书签目标；双击/三击留给选词编辑
          if (seq === 1 && this._tocClick && !this._tocClick.edit && !this._clickMoved) tocJump = this._tocClick;
          if (seq >= 2 && !this.imgSel) this.handleMultiClick(e, seq);
          else this._dblDone = false;
        }
      }
      // 格式刷：双击选词/三击选段已更新选区，这里统一应用格式
      if (fpApply) { this._tocClick = null; this.applyFormatPainter(); return; }
      if (tocJump) { this._tocClick = null; this.jumpToTocEntry(tocJump.para); return; }
      this._tocClick = null;
      // 点击结束同样只同步轻量状态（正文点击不修改文档）
      this.onStateChange({ selectionOnly: true });
  });

    c.addEventListener('dblclick', (e) => {
      // 与连击自检测一致：被浮层遮挡 / 非编辑区指针不按坐标命中页面
      if (!this._pointerOnEditor(e)) return;
      // 双击列边框 → 该列按内容自适应宽度（兜底：浏览器能合成 dblclick 时优先）
      const fr = this.pageFrame(e);
      const border = fr && this.colBorderAt(fr);
      if (border) { this.autoFitColumn(border.table, border.k - 1); e.preventDefault(); return; }
      // 双击页眉/页脚兜底：mousedown 未命中正文时不 relayout、不重建节点，
      // 浏览器会正常合成 dblclick——连击计数窗口（600ms）之外的双击也能进入编辑态
      if (this._dblDone || this._hfEdit || this.imgSel || !fr) return;
      const pg = this.layout && this.layout.pages[fr.idx];
      if (!pg) return;
      const m = pg.margins || {};
      if (fr.y < (pg.bodyTop || 0) - 4) { e.preventDefault(); this.beginHFInline('header', fr.idx); this._dblDone = true; return; }
      if (fr.y > (pg.h || PAGE_H) - (m.bottom || 0) + 4) { e.preventDefault(); this.beginHFInline('footer', fr.idx); this._dblDone = true; }
    });
  }

  // 连击处理：2 击=选词（列边框上=列宽自适应），3 击=选段
  handleMultiClick(e, seq) {
    // 防御：只按坐标命中会误伤被浮层遮挡的页面，先确认指针确实落在编辑区
    if (!this._pointerOnEditor(e)) return;
    const fr = this.pageFrame(e);
    if (!fr) return;
    // 双击页眉/页脚区域 → 就地进入编辑态（kdocs/腾讯式，原地打字）。
    // 已处于编辑域时跳过：双击交给浏览器原生选词，不能重进（否则销毁编辑框丢选区）
    if (seq === 2 && !this._hfEdit) {
      const pg = this.layout && this.layout.pages[fr.idx];
      if (pg) {
        const m = pg.margins || {};
        if (fr.y < (pg.bodyTop || 0) - 4) { this.beginHFInline('header', fr.idx); this._dblDone = true; return; }
        if (fr.y > (pg.h || PAGE_H) - (m.bottom || 0) + 4) { this.beginHFInline('footer', fr.idx); this._dblDone = true; return; }
      }
    }
    // 双击列边框 → 该列按内容自适应宽度
    if (seq === 2) {
      const border = this.colBorderAt(fr);
      if (border && !this.readOnly) { this.autoFitColumn(border.table, border.k - 1); this._dblDone = true; return; }
    }
    if (this._dblDone) return;
    const hit = this.pageHit(e);
    if (!hit) return;
    const para = M.findPara(this.doc, hit.pid)?.para;
    if (!para) return;
    if (seq >= 3) {
      // 三击选段
      this.setSel({ pid: hit.pid, off: 0 }, { pid: hit.pid, off: this.paraLen(para) });
    } else {
      // 双击选词：英文/数字整词；中文取词（最多 4 字），标点选中该字符
      const text = M.paraText(para);
      const s = this.wordRangeAt(text, hit.off);
      if (s && s[1] > s[0]) this.setSel({ pid: hit.pid, off: s[0] }, { pid: hit.pid, off: s[1] });
    }
    // 双击选词 / 三击选段只改选区，走 overlay 局部更新
    this.refreshSel();
  }
  // 双击词范围：中文按"最多 4 字"取词，英文数字按 \w 整词，标点/空白单独成段不选
  wordRangeAt(text, off) {
    const isWord = (ch) => /[A-Za-z0-9_\u3400-\u4dbf\u4e00-\u9fff]/.test(ch);
    const isCJK = (ch) => /[\u3400-\u4dbf\u4e00-\u9fff]/.test(ch);
    if (off >= text.length && off > 0) off = off - 1;
    if (!text.length || !isWord(text[off] || '')) {
      // 点在标点/空白：至少选中该字符
      if (off < text.length) return [off, off + 1];
      return null;
    }
    let s = off, e = off + 1;
    if (isCJK(text[off])) {
      // 中文：向左/右各扩到词感边界，总长不超过 4 字
      while (s > 0 && isCJK(text[s - 1]) && (e - s) < 4) s--;
      while (e < text.length && isCJK(text[e]) && (e - s) < 4) e++;
      return [s, e];
    }
    while (s > 0 && isWord(text[s - 1])) s--;
    while (e < text.length && isWord(text[e])) e++;
    return [s, e];
  }

  // 拖选落点：允许拖出页面（纵向吸附到最近页），超出视口时由自动滚动推进
  dragSelectAt(clientX, clientY) {
    const fr = this.pageFrameClamped({ clientX, clientY });
    if (!fr) return;
    const hit = hitTest(this.layout, fr.x, fr.y, fr.idx);
    if (!hit) return;
    this.setSel({ pid: this.sel.anchorPid, off: this.sel.anchorOff }, hit);
    this.refreshSel();
  }

  // 拖到视口上下边缘时持续滚动（Word/kdocs 的拖选行为）
  startDragAutoScroll() {
    if (this._dragRAF) return;
    const tick = () => {
      if (!this._dragActive || !this._dragPoint) { this._dragRAF = 0; return; }
      const vp = this.container.closest('.viewport') || this.container.parentElement;
      const r = vp.getBoundingClientRect();
      const p = this._dragPoint;
      let dy = 0;
      const M0 = 44;
      if (p.y < r.top + M0) dy = -Math.min(28, (r.top + M0 - p.y) / 2);
      else if (p.y > r.bottom - M0) dy = Math.min(28, (p.y - (r.bottom - M0)) / 2);
      if (dy) {
        vp.scrollTop += dy;
        this.dragSelectAt(p.x, Math.max(r.top + 2, Math.min(r.bottom - 2, p.y)));
      }
      this._dragRAF = requestAnimationFrame(tick);
    };
    this._dragRAF = requestAnimationFrame(tick);
  }

  // 事件 → 页面坐标（允许越界：纵向钳到页面范围，供拖选/自动滚动用）
  pageFrameClamped(e) {
    const els = this.renderer.pageEls || [];
    if (!els.length) return null;
    let idx = -1;
    for (let i = 0; i < els.length; i++) {
      const r = els[i].getBoundingClientRect();
      if (e.clientY >= r.top && e.clientY <= r.bottom + 6) { idx = i; break; }
    }
    if (idx < 0) {
      let bestD = 1e9;
      els.forEach((el, i) => {
        const r = el.getBoundingClientRect();
        const d = e.clientY < r.top ? r.top - e.clientY : e.clientY - r.bottom;
        if (d < bestD) { bestD = d; idx = i; }
      });
    }
    const r = els[idx].getBoundingClientRect();
    const z = this.zoom || 1;
    const pg = this.layout && this.layout.pages[idx];
    const pw = (pg && pg.w) || PAGE_W, ph = (pg && pg.h) || PAGE_H;
    return {
      idx,
      x: Math.max(0, Math.min(pw, (e.clientX - r.left) / z)),
      y: Math.max(0, Math.min(ph - 1, (e.clientY - r.top) / z))
    };
  }

  // 右键菜单（表格内）：交给 Vue 层渲染，位置为视口坐标
  bindContextMenu() {
    const c = this.container.parentElement;
    c.addEventListener('contextmenu', (e) => {
      const fr = this.pageFrame(e);
      if (!fr) return;
      const hit = this.pageHit(e);
      if (!hit) return;
      const cc = this.cellCoordOf(hit.pid);
      if (!cc) return;                     // 仅表格内提供菜单
      e.preventDefault();
      const r = this.cellRange();
      const inside = r && cc.table === r.table && cc.r >= r.r0 && cc.r <= r.r1 && cc.c >= r.c0 && cc.c <= r.c1;
      if (!inside) this.cellSel = null;    // 右键点在选区外 → 取消选区
      this.caret = { pid: hit.pid, off: hit.off };
      this.sel = this.collapsedSel();
      this.relayout();
      this.onStateChange({ action: 'contextmenu', x: e.clientX, y: e.clientY, items: this.tableMenuItems() });
    });
    // 点击其它位置 / Esc 关闭（由 Vue 层处理关闭，这里兜底清状态）
    c.addEventListener('mousedown', () => {
      if (this._ctxOpen) { this._ctxOpen = false; this.onStateChange({ action: 'contextmenu-close' }); }
    });
  }

  // 表格右键菜单项（参考 kdocs 的表格上下文菜单）
  tableMenuItems() {
    const range = this.activeCellRange();
    const sel = this.cellRange();
    const spanTxt = !range ? '' : (() => {
      const rs = range.r1 - range.r0 + 1, cs = range.c1 - range.c0 + 1;
      return rs * cs > 1 ? ` (${rs}×${cs})` : '';
    })();
    this._ctxOpen = true;
    return [
      { label: '上方插入行', icon: 'ri-insert-row-top', cmd: 'table-row-above' },
      { label: '下方插入行', icon: 'ri-insert-row-bottom', cmd: 'table-row-below' },
      { label: '左侧插入列', icon: 'ri-insert-column-left', cmd: 'table-col-left' },
      { label: '右侧插入列', icon: 'ri-insert-column-right', cmd: 'table-col-right' },
      { sep: true },
      { label: `合并单元格${spanTxt}`, icon: 'ri-merge-cells-horizontal', cmd: 'table-merge', disabled: !spanTxt },
      { label: '拆分单元格', icon: 'ri-split-cells-horizontal', cmd: 'table-split' },
      { sep: true },
      { label: '单元格左对齐', icon: 'ri-align-left', cmd: 'table-align', arg: 'left' },
      { label: '单元格居中', icon: 'ri-align-center', cmd: 'table-align', arg: 'center' },
      { label: '单元格右对齐', icon: 'ri-align-right', cmd: 'table-align', arg: 'right' },
      { sep: true },
      { label: '平均分布列宽', icon: 'ri-layout-column-line', cmd: 'table-distribute' },
      { label: '表格宽度适应版心', icon: 'ri-expand-width-line', cmd: 'table-fit' },
      { sep: true },
      { label: '选择整行', icon: 'ri-layout-row-line', cmd: 'table-select-row' },
      { label: '选择整列', icon: 'ri-layout-column-line', cmd: 'table-select-col' },
      { label: '选择整个表格', icon: 'ri-layout-grid-line', cmd: 'table-select-all' },
      { sep: true },
      { label: '删除行', icon: 'ri-delete-row', cmd: 'table-del-row', danger: true },
      { label: '删除列', icon: 'ri-delete-column', cmd: 'table-del-col', danger: true },
      { label: '删除表格', icon: 'ri-delete-bin-line', cmd: 'table-del', danger: true }
    ];
  }

  // 事件 → 页面内坐标 {idx, x, y}（x/y 为未缩放的页面坐标）
  pageFrame(e) {
    const els = this.renderer.pageEls || [];
    if (!els.length) return null;
    let idx = -1;
    for (let i = 0; i < els.length; i++) {
      const r = els[i].getBoundingClientRect();
      if (e.clientY >= r.top && e.clientY <= r.bottom + 6) { idx = i; break; }
    }
    if (idx < 0) {
      let bestD = 1e9;
      els.forEach((el, i) => {
        const r = el.getBoundingClientRect();
        const d = e.clientY < r.top ? r.top - e.clientY : e.clientY - r.bottom;
        if (d < bestD) { bestD = d; idx = i; }
      });
    }
    const r = els[idx].getBoundingClientRect();
    const z = this.zoom || 1;
    const x = (e.clientX - r.left) / z;
    const y = (e.clientY - r.top) / z;
    const pg = this.layout && this.layout.pages[idx];
    const pw = (pg && pg.w) || PAGE_W, ph = (pg && pg.h) || PAGE_H;
    if (y < -8 || y > ph + 8) return null;
    if (x < -20 || x > pw + 20) return null;
    return { idx, x, y };
  }

  // 命中表格的列边框（用于拖拽列宽）：返回 {table, k} —— k 为边框右侧列序号
  colBorderAt(fr) {
    if (!this.layout) return null;
    const pg = this.layout.pages[fr.idx];
    if (!pg) return null;
    const m = this.doc.margins;
    const seen = new Set();
    for (const it of pg.body) {
      if (it.kind !== 'tablerow' || !it.table || seen.has(it.table)) continue;
      // 该表格在本页的竖直范围
      let top = 1e9, bot = -1e9;
      for (const it2 of pg.body) {
        if (it2.kind === 'tablerow' && it2.table === it.table) { top = Math.min(top, it2.y); bot = Math.max(bot, it2.y + (it2.height || 0)); }
      }
      seen.add(it.table);
      if (fr.y < top - 3 || fr.y > bot + 3) continue;
      const ws = it.table.colWidths;
      let bx = m.left;
      for (let k = 1; k < ws.length; k++) {
        bx += ws[k - 1] || 0;
        if (Math.abs(fr.x - bx) <= 4) return { table: it.table, k };
      }
    }
    return null;
  }

  // 页面坐标 → 表格单元格网格坐标
  cellCoordAtFrame(fr) {
    const hit = hitTest(this.layout, Math.max(0, fr.x), fr.y, fr.idx);
    if (!hit) return null;
    return this.cellCoordOf(hit.pid);
  }

  // 段落 uid → {table, r, c}
  cellCoordOf(pid) {
    if (!pid) return null;
    const found = M.findPara(this.doc, pid);
    if (!found || found.container.kind !== 'cell') return null;
    const { block, row, cell } = found.container;
    const rect = TO.cellRect(block, cell);
    if (!rect) return null;
    return { table: block, row, cell, r: rect.rowIdx, c: rect.colIdx, rowSpan: rect.rowSpan, colSpan: rect.colSpan, rowIdx: block.rows.indexOf(row) };
  }

  pageHit(e) {
    const fr = this.pageFrame(e);
    if (!fr) return null;
    const hit = hitTest(this.layout, Math.max(0, fr.x), fr.y, fr.idx);
    // IME 组合中 layout 是预览文档：把偏移映射回真实文档坐标
    if (hit && this.imeText && this.caret && hit.pid === this.caret.pid) {
      const L = this.imeText.length, ins = this.caret.off;
      if (hit.off >= ins + L) hit.off -= L;
      else if (hit.off > ins) hit.off = ins;
    }
    return hit;
  }

  // ---------- 键盘 / IME ----------
  bindIME() {
    const ime = this.ime;
    // 滚动时同步 textarea 位置，保证候选窗跟随光标
    const scroller = this.container.closest('.viewport') || this.container.parentElement;
    if (scroller) scroller.addEventListener('scroll', () => this.syncImePosition(), { passive: true });
    // 让 textarea 始终可聚焦但不可见
    ime.addEventListener('compositionstart', () => { if (this.readOnly) { ime.value = ''; return; } this._composing = true; });
    ime.addEventListener('compositionupdate', (e) => { if (this.readOnly) return; this.imeText = e.data; this.relayout(); });
    ime.addEventListener('compositionend', (e) => {
      if (this.readOnly) { ime.value = ''; return; }
      this._composing = false;
      this._imeCommitting = true;
      const data = e.data;
      this.imeText = '';
      if (data) {
        // 提交文本：继承插入点字符样式（当前段落字体/字号），叠加 typingStyle
        if (this.hasSelection()) this.deleteSelection(false);
        const style = Object.assign({}, this.deriveInsertStyle(this.caret), this.typingStyle || {});
        this.insertTextAt(this.caret, data, Object.keys(style).length ? style : null);
        this.caret = { pid: this.caret.pid, off: this.caret.off + data.length };
        this.pushUndo(this.snapshotOp('输入'));
        this.sel = this.collapsedSel();
        if (this.autoNumbering !== false && !this._hfEdit) {
          this.applyAutoNumbering(M.findPara(this.doc, this.caret.pid)?.para);
        }
      }
      ime.value = '';
      this.relayout();
      this.autoSave();
      // compositionend 后浏览器还会补一次 input(insertFromComposition)，
      // 已在上面提交过，这里只放行普通输入，避免重复插入。
      queueMicrotask(() => { this._imeCommitting = false; });
    });
    // 兜底：非组合路径直接落入 textarea 的文本（英文/数字/程序化 insertText）
    ime.addEventListener('input', (e) => {
      if (this.readOnly) { ime.value = ''; return; }
      // 组合期间保留 textarea 里的拼音，候选窗依赖它；提交后的 input 也跳过。
      if (this._composing || e.isComposing || this._imeCommitting) return;
      if (/Composition/i.test(e.inputType || '')) return;
      if (ime.value) {
        const v = ime.value;
        ime.value = '';
        this.typeText(v);
      }
    });
  }

  bindKeys() {
    const ime = this.ime;
    ime.addEventListener('keydown', (e) => {
      if (this._composing) return;
      const ctrl = e.ctrlKey || e.metaKey;
      if (this.readOnly) {
        const nav = ['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End', 'PageUp', 'PageDown', 'Escape', 'Tab'];
        const k = (e.key || '').toLowerCase();
        if (!nav.includes(e.key) && !(ctrl && ['c', 'a', 'f', 'h'].includes(k))) { e.preventDefault(); return; }
      }
      // 图片编辑态：Esc 退出裁剪/取消选中；Delete/Backspace 删除图片
      if (this.imgSel) {
        if (e.key === 'Escape') {
          e.preventDefault();
          if (this.imgCrop) this.imgCropCancel(); else this.clearImgSel();
          return;
        }
        if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); this.imgDelete(); return; }
        if (e.key === 'ArrowLeft' || e.key === 'ArrowRight' || e.key === 'ArrowUp' || e.key === 'ArrowDown' || e.key === 'Enter') {
          e.preventDefault(); this.clearImgSel(); return;
        }
      }
      if (ctrl && e.key.toLowerCase() === 'z') { e.preventDefault(); this.undo(); return; }
      if (ctrl && e.key.toLowerCase() === 'y') { e.preventDefault(); this.redo(); return; }
      if (ctrl && e.key.toLowerCase() === 'a') {
        e.preventDefault();
        // 表格内：第一次全选整个表格（Word/kdocs 行为）
        if (!this.cellSel && this.cellCoordOf(this.caret && this.caret.pid)) this.selectTable();
        else this.selectAll();
        return;
      }
      if (ctrl && e.key.toLowerCase() === 'b') { e.preventDefault(); this.toggleStyle('bold'); return; }
      if (ctrl && e.key.toLowerCase() === 'i') { e.preventDefault(); this.toggleStyle('italic'); return; }
      if (ctrl && e.key.toLowerCase() === 'u') { e.preventDefault(); this.toggleStyle('underline'); return; }
      if (ctrl && (e.key === ']' || e.code === 'BracketRight')) { e.preventDefault(); this.applyFontSizeStep(1); return; }
      if (ctrl && (e.key === '[' || e.code === 'BracketLeft')) { e.preventDefault(); this.applyFontSizeStep(-1); return; }
      if (ctrl && e.key.toLowerCase() === 's') { e.preventDefault(); this.onStateChange({ action: 'save' }); return; }

      if (e.key === 'ArrowLeft') { e.preventDefault(); this.moveCaret(-1, e.shiftKey, ctrl || e.altKey); return; }
      if (e.key === 'ArrowRight') { e.preventDefault(); this.moveCaret(1, e.shiftKey, ctrl || e.altKey); return; }
      if (e.key === 'ArrowUp') { e.preventDefault(); this.moveCaretVertical(-1, e.shiftKey); return; }
      if (e.key === 'ArrowDown') { e.preventDefault(); this.moveCaretVertical(1, e.shiftKey); return; }
      if (e.key === 'Home') {
        e.preventDefault();
        if (ctrl) {
          if (this.cellCoordOf(this.caret.pid)) this.moveToCellEdge(e.shiftKey, -1);
          else this.moveToDocEdge(e.shiftKey, -1);
        } else this.moveToLineStart(e.shiftKey);
        return;
      }
      if (e.key === 'End') {
        e.preventDefault();
        if (ctrl) {
          if (this.cellCoordOf(this.caret.pid)) this.moveToCellEdge(e.shiftKey, 1);
          else this.moveToDocEdge(e.shiftKey, 1);
        } else this.moveToLineEnd(e.shiftKey);
        return;
      }
      if (e.key === 'Enter') { e.preventDefault(); if (this.cellSel) this.cellSel = null; this.enter(); return; }
      if (e.key === 'Backspace') { e.preventDefault(); if (this.cellSel && this.deleteCellSelection()) return; this.backspace(); return; }
      if (e.key === 'Delete') { e.preventDefault(); if (this.cellSel && this.deleteCellSelection()) return; this.deleteKey(); return; }
      if (e.key === 'Escape') {
        if (this._formatPainter) { e.preventDefault(); this.exitFormatPainter(); return; }
        if (this.cellSel) { e.preventDefault(); this.clearCellSel(); return; }
      }
      if (e.key === 'Tab') {
        e.preventDefault();
        this.cellSel = null;
        if (!this.tableNav(e.shiftKey ? -1 : 1) && !this.adjustNumberingLevel(e.shiftKey ? -1 : 1)) this.typeText('    ');
        return;
      }
      // 可打印字符不在 keydown 直接插入：中文输入法首个按键的 keydown 会在
      // compositionstart 之前触发，直接 typeText(e.key) 会把拼音首字母泄漏进正文
      // （输入“中文输入法”变成“z中文输入法”）。统一交给 textarea 的 input 事件，
      // 组合文本仍由 compositionend 提交。
    });
    // 剪贴板：Ctrl+C/X/V 走浏览器原生 copy/cut/paste 事件（选区在引擎侧，接管默认行为）。
    // 只处理本编辑器（隐藏 IME textarea / 页面）；弹窗等输入框的粘贴不拦截
    const isEditorTarget = (t) => t === this.ime || !(t && (t.tagName === 'INPUT' || t.tagName === 'TEXTAREA'));
    document.addEventListener('copy', (e) => { if (isEditorTarget(e.target) && (this.hasSelection() || this.cellRange())) this.copySelection(e); });
    document.addEventListener('cut', (e) => { if (isEditorTarget(e.target) && (this.hasSelection() || this.cellRange())) this.cutSelection(e); });
    document.addEventListener('paste', (e) => { if (isEditorTarget(e.target)) this.pasteFromClipboard(e); });
  }

  // ---------- 样式命令 ----------
  currentStyle() {
    // 取光标处或选区首字符样式
    const pid = this.hasSelection() ? this.sel.anchorPid : this.caret.pid;
    const off = this.hasSelection() ? this.sel.anchorOff : this.caret.off;
    const para = M.findPara(this.doc, pid)?.para;
    if (!para) return {};
    let offAcc = 0;
    for (const r of para.runs) {
      const rl = r.t === 'text' ? r.text.length : 1;
      if (off >= offAcc && off < offAcc + rl) return r;
      offAcc += rl;
    }
    return para.runs[para.runs.length - 1] || {};
  }

  toggleStyle(key) {
    if (this.hasSelection()) {
      this.pushUndo(this.snapshotOp('样式'));
      const pieces = this.selectionPieces();
      // 判断选区内是否全部已有该样式
      let all = true;
      for (const p of pieces) {
        this.eachStyledChar(p.para, p.start, p.end, (r) => { if (!r[key]) all = false; });
      }
      const val = !all;
      for (const p of pieces) {
        this.splitRunsAt(p.para, p.start); this.splitRunsAt(p.para, p.end);
        this.eachStyledChar(p.para, p.start, p.end, (r) => { r[key] = val; });
      }
      this.flatCache = null;
      this.relayout();
    } else {
      // 无选区：设置"打字样式"（应用到后续输入）
      this.typingStyle = this.typingStyle || {};
      this.typingStyle[key] = !this.currentStyle()[key];
      this.onStateChange();
    }
    this.autoSave();
  }

  // 按标准字号阶梯增大/减小字号；页眉页脚编辑态走同一套字号命令
  applyFontSizeStep(dir) {
    const base = this._hfEdit ? (this.hfCurrentStyle() || {}) : (this.currentStyle() || {});
    const st = this._hfEdit || this.hasSelection() ? base : { ...base, ...(this.typingStyle || {}) };
    const next = stepFontSizeValue(st.size, dir);
    if (this._hfEdit) this.hfApplyStyle('size', next);
    else this.setStyleProp('size', next);
    return next;
  }

  setStyleProp(key, value) {
    if (this.hasSelection()) {
      this.pushUndo(this.snapshotOp('样式'));
      const pieces = this.selectionPieces();
      for (const p of pieces) {
        this.splitRunsAt(p.para, p.start); this.splitRunsAt(p.para, p.end);
        this.eachStyledChar(p.para, p.start, p.end, (r) => { r[key] = value; });
      }
      this.flatCache = null;
      this.relayout();
    } else {
      this.typingStyle = this.typingStyle || {};
      this.typingStyle[key] = value;
    }
    this.autoSave();
  }

  // 清空字符样式（设为正文时恢复默认：字号/字体/颜色/加粗等全部清除）
  clearCharStyles() {
    const KEYS = ['bold', 'italic', 'underline', 'strike', 'vertAlign', 'color', 'size', 'font', 'hl'];
    if (this.hasSelection()) {
      this.pushUndo(this.snapshotOp('清除样式'));
      for (const p of this.selectionPieces()) {
        this.eachStyledChar(p.para, p.start, p.end, (r) => { for (const k of KEYS) delete r[k]; });
      }
      this.flatCache = null;
      this.relayout();
    } else {
      this.typingStyle = {};
    }
    this.autoSave();
  }

  // 清除格式：所选内容（无选区则光标所在段）恢复纯文本——字符样式 + 段落样式全部复位
  clearFormat() {
    const CHAR_KEYS = ['bold', 'italic', 'underline', 'strike', 'color', 'size', 'font', 'hl'];
    const resetPara = (p) => {
      p.type = 'p'; p.align = 'left'; p.indent = 0;
      p.lineSpacing = 1.0; p.spaceBefore = 0; p.spaceAfter = 0;
      delete p.lineRule; delete p.linePitchPt; delete p._lsExplicit; delete p.bullet; delete p.numPr;
    };
    this.pushUndo(this.snapshotOp('清除格式'));
    if (this.hasSelection()) {
      for (const piece of this.selectionPieces()) {
        resetPara(piece.para);
        this.eachStyledChar(piece.para, piece.start, piece.end, (r) => {
          for (const k of CHAR_KEYS) delete r[k];
        });
      }
    } else {
      const para = M.findPara(this.doc, this.caret.pid)?.para;
      if (para) {
        resetPara(para);
        for (const r of para.runs) for (const k of CHAR_KEYS) delete r[k];
      }
      this.typingStyle = {};
    }
    this.flatCache = null;
    this.relayout();
    this.autoSave();
  }

  // 列表类型：项目符号与编号互斥；带参选预设，null 取消
  applyListType(kind, value) {
    const apply = (p) => {
      if (kind === 'bullet') {
        if (value) { p.bullet = value; delete p.numPr; }
        else delete p.bullet;
      } else {
        if (value) { p.numPr = { style: value, level: 0 }; delete p.bullet; }
        else delete p.numPr;
      }
    };
    this.pushUndo(this.snapshotOp(kind === 'bullet' ? '项目符号' : '编号'));
    if (this.hasSelection()) {
      for (const piece of this.selectionPieces()) apply(piece.para);
    } else {
      const para = M.findPara(this.doc, this.caret.pid)?.para;
      if (para) apply(para);
    }
    this.flatCache = null;
    this.relayout();
    this.autoSave();
  }

  setBullet(value) { this.applyListType('bullet', value || null); }

  setNumbering(value) {
    const style = value && NUMBERING_BY_ID[value] ? value : null;
    this.applyListType('numbering', style);
  }

  setAutoNumbering(value) {
    this.autoNumbering = !!value;
    if (this.doc) this.doc.autoNumbering = !!value;
    this.autoSave();
  }

  // Tab / Shift+Tab 调整编号层级（项目符号段落不适用）
  adjustNumberingLevel(delta) {
    const para = M.findPara(this.doc, this.caret.pid)?.para;
    if (!para || !para.numPr) return false;
    const st = NUMBERING_BY_ID[para.numPr.style];
    const max = st ? st.levels.length - 1 : 2;
    const old = para.numPr.level || 0;
    const next = Math.max(0, Math.min(max, old + delta));
    if (next === old) return true;
    this.pushUndo(this.snapshotOp('编号层级'));
    para.numPr.level = next;
    this.flatCache = null;
    this.relayout();
    this.autoSave();
    return true;
  }

  setParaProp(key, value) {
    if (this.hasSelection()) {
      this.pushUndo(this.snapshotOp('段落'));
      for (const p of this.selectionPieces()) p.para[key] = value;
    } else {
      this.pushUndo(this.snapshotOp('段落'));
      const para = M.findPara(this.doc, this.caret.pid)?.para;
      if (para) para[key] = value;
    }
    this.flatCache = null;
    this.relayout();
    this.autoSave();
  }

  // 增加缩进(+1)/减少缩进(-1)：在当前首行缩进字符数上步进，可连点累积；
  // 多选时作用于选区内所有段落；下限 0（无缩进）
  adjustIndent(delta) {
    const apply = (p) => { p.indent = Math.max(0, (p.indent || 0) + delta); };
    this.pushUndo(this.snapshotOp('段落'));
    if (this.hasSelection()) {
      for (const piece of this.selectionPieces()) apply(piece.para);
    } else {
      const para = M.findPara(this.doc, this.caret.pid)?.para;
      if (para) apply(para);
    }
    this.flatCache = null;
    this.relayout();
    this.autoSave();
  }

  eachStyledChar(para, s, e, fn) {
    let off = 0;
    for (const r of para.runs) {
      const rl = r.t === 'text' ? r.text.length : 1;
      if (off + rl > s && off < e) fn(r);
      off += rl;
    }
  }

  // ---------- 格式刷（kdocs 风格） ----------
  // 字符样式字段：与 clearCharStyles 口径一致
  _fpCharKeys() { return ['bold', 'italic', 'underline', 'strike', 'color', 'size', 'font', 'hl']; }
  // 段落样式字段：与 clearFormat.resetPara 口径一致（不含 uid/runs 等结构字段）
  _fpParaKeys() { return ['type', 'align', 'indent', 'lineSpacing', 'spaceBefore', 'spaceAfter', 'lineRule', 'linePitchPt', '_lsExplicit', 'bullet', 'numPr']; }

  // 从当前选区（无选区则光标处）抓取格式：字符取首字符 run，段落取首段
  captureFormat() {
    const src = this.hasSelection() ? this.selectionPieces()[0] : null;
    const para = src ? src.para : (M.findPara(this.doc, this.caret.pid)?.para);
    if (!para) return null;
    const charFrom = src && src.start < src.end
      ? (() => { let acc = 0, r0 = null; for (const r of para.runs) { const rl = r.t === 'text' ? r.text.length : 1; if (acc + rl > src.start) { r0 = r; break; } acc += rl; } return r0; })()
      : this.currentStyle();
    const char = {};
    for (const k of this._fpCharKeys()) if (charFrom && charFrom[k] != null) char[k] = charFrom[k];
    const pfmt = {};
    for (const k of this._fpParaKeys()) if (para[k] != null) pfmt[k] = para[k];
    return { char, para: pfmt };
  }

  // 进入格式刷模式。continuous=true 为双击连续模式（应用后不自动退出）
  startFormatPainter(continuous) {
    const fmt = this.captureFormat();
    if (!fmt) return false;
    this._formatPainter = { fmt, continuous: !!continuous };
    this.onStateChange({ selectionOnly: true });
    return true;
  }

  exitFormatPainter() {
    if (!this._formatPainter) return;
    this._formatPainter = null;
    this.onStateChange({ selectionOnly: true });
  }

  // 把抓取的格式刷到当前选区（无选区则刷光标所在段 + 打字样式）。
  // 返回是否仍处于格式刷模式（连续模式保持，一次性退出）。
  applyFormatPainter() {
    const fp = this._formatPainter;
    if (!fp) return false;
    const { char, para: pfmt } = fp.fmt;
    this.pushUndo(this.snapshotOp('格式刷'));
    const applyPara = (para) => {
      // 先清空源段同类字段，避免残留旧格式（如原来是编号、源是普通段）
      for (const k of this._fpParaKeys()) delete para[k];
      for (const k of Object.keys(pfmt)) para[k] = pfmt[k];
    };
    const applyChar = (para, s, e) => {
      this.splitRunsAt(para, s); this.splitRunsAt(para, e);
      this.eachStyledChar(para, s, e, (r) => {
        for (const k of this._fpCharKeys()) delete r[k];
        for (const k of Object.keys(char)) r[k] = char[k];
      });
    };
    if (this.hasSelection()) {
      for (const piece of this.selectionPieces()) {
        applyPara(piece.para);
        applyChar(piece.para, piece.start, piece.end);
      }
    } else {
      const para = M.findPara(this.doc, this.caret.pid)?.para;
      if (para) applyPara(para);
      // 无选区：字符格式写入打字样式，供后续输入沿用
      this.typingStyle = this.typingStyle || {};
      for (const k of this._fpCharKeys()) delete this.typingStyle[k];
      Object.assign(this.typingStyle, char);
    }
    this.flatCache = null;
    this.relayout();
    this.autoSave();
    if (!fp.continuous) this._formatPainter = null;
    this.onStateChange({ selectionOnly: true });
    return !!this._formatPainter;
  }

  // ---------- 结构插入 ----------
  insertImage(dataURL, w, h) {
    if (this.hasSelection()) this.deleteSelection(false);
    this.pushUndo(this.snapshotOp('插入图片'));
    const found = M.findPara(this.doc, this.caret.pid);
    const para = found?.para || this.doc.body[0];
    this.splitRunsAt(para, this.caret.off);
    // 插入 img run
    let offAcc = 0, idx = para.runs.length;
    for (let i = 0; i < para.runs.length; i++) {
      const r = para.runs[i];
      const rl = r.t === 'text' ? r.text.length : 1;
      if (offAcc + rl >= this.caret.off) { idx = i + 1; break; }
      offAcc += rl; idx = i + 1;
    }
    const maxW = this.contentWidth();
    const scale = Math.min(1, (maxW * 0.8) / w);
    para.runs.splice(idx, 0, { t: 'img', src: dataURL, width: Math.round(w * scale), height: Math.round(h * scale) });
    this.flatCache = null;
    this.relayout();
    this.autoSave();
  }

  insertTable(rows, cols) {
    this.pushUndo(this.snapshotOp('插入表格'));
    const curIdx = this.doc.body.findIndex(b => b.uid === this.caret.pid);
    const W = this.contentWidth();
    const cw = Math.floor(W / cols);
    const tb = M.newTable(Array(cols).fill(cw));
    for (let r = 0; r < rows; r++) {
      const row = { cells: [] };
      for (let c = 0; c < cols; c++) row.cells.push(M.newCell(1));
      tb.rows.push(row);
    }
    this.doc.body.splice(curIdx + 1, 0, tb);
    // 表后补一个段落供光标落位
    const np = M.newPara();
    this.doc.body.splice(curIdx + 2, 0, np);
    this.caret = { pid: tb.rows[0].cells[0].paras[0].uid, off: 0 };
    this.flatCache = null;
    this.relayout();
    this.autoSave();
  }

  // ---------- 表格操作 ----------
  // 单元格网格定位（考虑 colSpan/rowSpan 占位）→ {rowIdx, colIdx, colSpan, rowSpan}
  cellGrid(table, target) {
    const nCols = table.colWidths.length;
    const pending = Array(nCols).fill(0);
    for (let ri = 0; ri < table.rows.length; ri++) {
      const row = table.rows[ri];
      let ci = 0;
      for (let c = 0; c < nCols && ci < row.cells.length; ) {
        if (pending[c] > 0) { pending[c]--; c++; continue; }
        const cell = row.cells[ci];
        const cs = cell.colSpan || 1, rs = cell.rowSpan || 1;
        if (cell === target) return { rowIdx: ri, colIdx: c, colSpan: cs, rowSpan: rs };
        if (rs > 1) for (let k = 0; k < cs && c + k < nCols; k++) pending[c + k] = rs - 1;
        c += cs; ci++;
      }
    }
    return null;
  }

  // 第 rowIdx 行各 cell 的网格起始列号（基于上方 rowSpan 占位）
  _rowCellCols(table, rowIdx) {
    const nCols = table.colWidths.length;
    const pending = Array(nCols).fill(0);
    const out = [];
    for (let ri = 0; ri <= rowIdx && ri < table.rows.length; ri++) {
      const row = table.rows[ri];
      let ci = 0;
      for (let c = 0; c < nCols && ci < row.cells.length; ) {
        if (pending[c] > 0) { pending[c]--; c++; continue; }
        const cell = row.cells[ci];
        const cs = cell.colSpan || 1, rs = cell.rowSpan || 1;
        if (ri === rowIdx) out[ci] = c;
        if (rs > 1) for (let k = 0; k < cs && c + k < nCols; k++) pending[c + k] = rs - 1;
        c += cs; ci++;
      }
    }
    return out;
  }

  // 光标所在的表格上下文
  tableContext() {
    if (!this.caret || !this.caret.pid) return null;
    const found = M.findPara(this.doc, this.caret.pid);
    if (!found || found.container.kind !== 'cell') return null;
    const { block, row, cell } = found.container;
    const grid = this.cellGrid(block, cell);
    return { table: block, row, cell, rowIdx: block.rows.indexOf(row), cellIdx: row.cells.indexOf(cell), grid };
  }

  // ---------- 单元格区域选择（框选 / 整行整列 / 全表）----------
  cellRange() {
    if (!this.cellSel || !this.cellSel.table) return null;
    const { table, r0, c0, r1, c1 } = this.cellSel;
    if (!this.doc.body.includes(table)) return null;
    return { table, r0: Math.min(r0, r1), r1: Math.max(r0, r1), c0: Math.min(c0, c1), c1: Math.max(c0, c1) };
  }

  // 当前操作范围：优先框选区域，否则为光标所在单元格
  activeCellRange() {
    const r = this.cellRange();
    if (r) return r;
    const cc = this.cellCoordOf(this.caret && this.caret.pid);
    if (!cc) return null;
    return { table: cc.table, r0: cc.r, r1: cc.r + (cc.rowSpan || 1) - 1, c0: cc.c, c1: cc.c + (cc.colSpan || 1) - 1 };
  }

  cellsInRange(range) {
    const grid = TO.buildGrid(range.table);
    const out = [], seen = new Set();
    for (let r = range.r0; r <= range.r1; r++) {
      for (let c = range.c0; c <= range.c1; c++) {
        const g = grid[r] && grid[r][c];
        if (g && !seen.has(g.cell)) { seen.add(g.cell); out.push(g.cell); }
      }
    }
    return out;
  }

  selectCellRange(table, r0, c0, r1, c1) {
    this.cellSel = { table, r0, c0, r1, c1 };
    this.sel = this.collapsedSel();
    this.relayout();
  }

  selectTableRow() {
    const cc = this.cellCoordOf(this.caret && this.caret.pid);
    if (!cc) return;
    const n = cc.table.colWidths.length;
    this.selectCellRange(cc.table, cc.rowIdx, 0, cc.rowIdx, n - 1);
  }

  selectTableColumn() {
    const cc = this.cellCoordOf(this.caret && this.caret.pid);
    if (!cc) return;
    const n = cc.table.rows.length;
    this.selectCellRange(cc.table, 0, cc.c, n - 1, cc.c);
  }

  selectTable() {
    const cc = this.cellCoordOf(this.caret && this.caret.pid);
    if (!cc) return;
    this.selectCellRange(cc.table, 0, 0, cc.table.rows.length - 1, cc.table.colWidths.length - 1);
  }

  clearCellSel() {
    if (!this.cellSel) return;
    this.cellSel = null;
    this.relayout();
  }

  // 焦点落到单元格首段
  focusCell(cell) {
    const p = cell && cell.paras && cell.paras[0];
    if (!p) return;
    this.cellSel = null;
    this.caret = { pid: p.uid, off: 0 };
    this.sel = this.collapsedSel();
    this.relayout();
    this.scrollCaretIntoView();
  }

  // 让光标所在行滚入可视区（Tab 跳格 / 加行后）
  scrollCaretIntoView() {
    const c = this.container.querySelector('.kcaret');
    if (!c) return;
    const r = c.getBoundingClientRect();
    const vp = document.getElementById('viewport') || this.container.parentElement;
    if (!vp) return;
    const vr = vp.getBoundingClientRect();
    if (r.top < vr.top + 40) vp.scrollTop += r.top - vr.top - 80;
    else if (r.bottom > vr.bottom - 40) vp.scrollTop += r.bottom - vr.bottom + 80;
  }

  // Tab / Shift+Tab：在单元格间移动；末格 Tab 自动新增一行（Word/kdocs 行为）
  tableNav(dir) {
    const cc = this.cellCoordOf(this.caret && this.caret.pid);
    if (!cc) return false;
    const tb = cc.table;
    const row = tb.rows[cc.rowIdx];
    const idx = row.cells.indexOf(cc.cell);
    if (dir > 0) {
      if (idx + 1 < row.cells.length) { this.focusCell(row.cells[idx + 1]); return true; }
      if (cc.rowIdx + 1 < tb.rows.length) { this.focusCell(tb.rows[cc.rowIdx + 1].cells[0]); return true; }
      this.insertTableRow('below');   // 末行末格 → 新增一行
      this.scrollCaretIntoView();
      return true;
    }
    if (idx > 0) { this.focusCell(row.cells[idx - 1]); return true; }
    if (cc.rowIdx > 0) {
      const pr = tb.rows[cc.rowIdx - 1];
      this.focusCell(pr.cells[pr.cells.length - 1]);
      return true;
    }
    return true;
  }

  // 列宽按内容自适应（双击列边框 / 菜单「按内容自适应」）
  autoFitColumn(table, k) {
    if (!table || k < 0 || k >= table.colWidths.length) return;
    const contentW = this.contentWidth();
    let maxW = 24;
    for (const row of table.rows) {
      for (const cell of row.cells) {
        const rect = TO.cellRect(table, cell);
        if (!rect || rect.colIdx !== k || rect.colSpan !== 1) continue;
        for (const p of cell.paras) {
          let w = 0;
          for (const r of p.runs) {
            if (r.t !== 'text') { w += r.width || 0; continue; }
            const fs = runSizePx(r, DEF_PT);
            for (const ch of r.text) w += measureText(ch, fs, r.bold, r.italic, runFont(r));
          }
          maxW = Math.max(maxW, w);
        }
      }
    }
    this.pushUndo(this.snapshotOp('列宽自适应'));
    table.colWidths[k] = Math.round(Math.min(maxW + 10, Math.max(24, contentW * 0.7)));
    TO.shrinkOthersToFit(table, contentW, k);
    this._afterTableEdit('列宽自适应');
  }

  // 平均分布列宽（作用于选区覆盖的列，默认全表）
  distributeColumns() {
    const range = this.activeCellRange();
    if (!range) return;
    // 光标在单个单元格（无单元格选区）时按 kdocs 语义分布全表；
    // 只有真正框选了多列才只作用于选区列，否则本命令会静默无效。
    const all = range.c0 === range.c1;
    const c0 = all ? 0 : Math.min(range.c0, range.c1);
    const c1 = all ? range.table.colWidths.length - 1 : Math.max(range.c0, range.c1);
    this.pushUndo(this.snapshotOp('平均分布列宽'));
    TO.distributeColumns(range.table, c0, c1);
    this._afterTableEdit('平均分布列宽');
  }

  // 表格整体宽度适配版心：左缘贴版心左缘、右缘贴版心右缘
  fitTableToPage() {
    const range = this.activeCellRange();
    if (!range) return;
    this.pushUndo(this.snapshotOp('调整表格宽度'));
    // docx 的 tblInd 会落为 tb.indLeftPx（如公文科目表 680tw≈45px）：
    // fitTableWidth 会清掉缩进再缩放，避免左缘不动、右侧超出版心。
    TO.fitTableWidth(range.table, this.contentWidth());
    this._afterTableEdit('调整表格宽度');
  }

  // 合并选区（矩形），无选区时合并当前格与其右侧格
  mergeCells() {
    const range = this.activeCellRange();
    if (!range) return;
    this.pushUndo(this.snapshotOp('合并单元格'));
    const res = TO.mergeRange(range.table, range.r0, range.c0, range.r1, range.c1);
    if (!res) { this.undoStack.pop(); return; }
    const anchor = TO.cellAt(range.table, res.r0, res.c0);
    if (anchor && anchor.cell && anchor.cell.paras[0]) this.caret = { pid: anchor.cell.paras[0].uid, off: 0 };
    this.cellSel = { table: range.table, r0: res.r0, c0: res.c0, r1: res.r1, c1: res.c1 };
    this._afterTableEdit('合并单元格');
  }

  // 拆分选区内的合并单元格（横纵都拆）
  splitCells() {
    const range = this.activeCellRange();
    if (!range) return;
    this.pushUndo(this.snapshotOp('拆分单元格'));
    let done = false;
    for (const cell of this.cellsInRange(range)) {
      const rect = TO.cellRect(range.table, cell);
      if (!rect) continue;
      if (TO.splitCellAt(range.table, rect.rowIdx, rect.colIdx)) done = true;
    }
    if (!done) { this.undoStack.pop(); return; }
    this.cellSel = null;
    this._afterTableEdit('拆分单元格');
  }

  // 按 kdocs「拆分单元格」对话框的行列数，把当前单元格拆成 rows × cols
  splitCellInto(rows, cols) {
    const range = this.activeCellRange();
    if (!range) return false;
    this.pushUndo(this.snapshotOp('拆分单元格'));
    const ok = TO.splitCellInto(range.table, range.r0, range.c0, rows, cols);
    if (!ok) { this.undoStack.pop(); return false; }
    this.cellSel = null;
    const anchor = TO.cellAt(range.table, range.r0, range.c0);
    if (anchor && anchor.cell && anchor.cell.paras[0]) this.caret = { pid: anchor.cell.paras[0].uid, off: 0 };
    this._afterTableEdit('拆分单元格');
    return true;
  }

  // 删除选区内的多行 / 多列（整行整列选择时使用）
  deleteTableRows() {
    const range = this.activeCellRange();
    if (!range) return;
    const n = range.r1 - range.r0 + 1;
    if (n >= range.table.rows.length) { this.deleteTable(); return; }
    this.pushUndo(this.snapshotOp('删除行'));
    for (let i = 0; i < n; i++) {
      this.cellSel = { table: range.table, r0: range.r0, c0: 0, r1: range.r0, c1: range.table.colWidths.length - 1 };
      this._deleteOneRow(range.table, range.r0);
    }
    this.cellSel = null;
    const r = range.table.rows[Math.min(range.r0, range.table.rows.length - 1)];
    if (r && r.cells[0]) this.caret = { pid: r.cells[0].paras[0].uid, off: 0 };
    this._afterTableEdit('删除行');
  }

  deleteTableCols() {
    const range = this.activeCellRange();
    if (!range) return;
    const n = range.c1 - range.c0 + 1;
    if (n >= range.table.colWidths.length) { this.deleteTable(); return; }
    this.pushUndo(this.snapshotOp('删除列'));
    for (let i = 0; i < n; i++) this._deleteOneCol(range.table, range.c0);
    this.cellSel = null;
    const r = range.table.rows[0];
    if (r && r.cells[0]) this.caret = { pid: r.cells[0].paras[0].uid, off: 0 };
    this._afterTableEdit('删除列');
  }

  // 清空选区内单元格文字（Delete/Backspace 作用于单元格选区）
  deleteCellSelection() {
    const range = this.cellRange();
    if (!range) return false;
    this.pushUndo(this.snapshotOp('清空单元格'));
    for (const cell of this.cellsInRange(range)) {
      const first = cell.paras[0];
      cell.paras = [first || M.newPara()];
      first.runs = [M.newRun('')];
    }
    this._afterTableEdit('清空单元格');
    return true;
  }

  // 表格在视口中的包围盒（供弹出菜单定位）
  tableAnchor() {
    const ctx = this.tableContext();
    if (!ctx || !this.layout || !this.renderer.pageEls.length) return null;
    const m = this.doc.margins;
    const tw = ctx.table.colWidths.reduce((s, w) => s + w, 0);
    let best = null;
    for (let pi = 0; pi < this.layout.pages.length; pi++) {
      const el = this.renderer.pageEls[pi];
      if (!el) continue;
      const pr = el.getBoundingClientRect();
      for (const it of this.layout.pages[pi].body) {
        if (it.table !== ctx.table || it.kind !== 'tablerow') continue;
        const top = pr.top + it.y * this.zoom;
        const bottom = top + (it.height || 0) * this.zoom;
        if (!best) best = { left: pr.left + m.left * this.zoom, top, bottom, pageIdx: pi };
        else { best.top = Math.min(best.top, top); best.bottom = Math.max(best.bottom, bottom); }
      }
    }
    if (!best) return null;
    best.right = best.left + tw * this.zoom;
    best.width = tw * this.zoom;
    return best;
  }

  // ---------- 图片编辑态（参考 kdocs：点选 → 浮动工具条 / 手柄缩放 / 裁剪）----------
  // 找 run 在版面上的矩形（页内坐标）
  // 页眉/页脚浮动图片（hfFloat）在页面内的矩形：与 render.js renderHFFloats 同一坐标公式。
  // y 需按行累加 hfHeaderTop + Σ(height+4)，与 renderPage 的 hy 步进一致。
  hfFloatRectOf(pi, run) {
    const pg = this.layout && this.layout.pages[pi];
    if (!pg) return null;
    // 同时查页眉/页脚两套行，返回图片所在那一套——之前固定用 headLines，
    // 页脚图片（footLines.floats）永远命中不到，编辑态点选/拖动失效。
    for (const [kind, lines] of [['header', pg.headLines], ['footer', pg.footLines]]) {
      if (!lines || !lines.length) continue;
      const m = pg.margins || {};
      let hy;
      if (kind === 'header') {
        hy = hfHeaderTop(m);   // 页眉行自顶向下累加
      } else {
        // 页脚行从 fbase 自下而上堆叠：第 i 行行顶 = fbase - (n-1-i)*(h+4) - asc
        const ph = pg.h || PAGE_H;
        const fbase = ph - hfFooterMargin(m) + 10;
        const n = lines.length, h0 = lines[0].height;
        const asc0 = lines[0]._asc != null ? lines[0]._asc : h0 * 0.82;
        hy = fbase - (n - 1) * (h0 + 4) - asc0;
      }
      for (const ln of lines) {
        for (const f of (ln.floats || [])) {
          if (f !== run) continue;
          const ff = f.hfFloat || {};
          return {
            pageIdx: pi,
            x: ff.pageAbs ? ff.x : (ln.x0 || 0) + (ff.x || 0),
            y: hy + (ff.y || 0),
            w: f.width || 100, h: f.height || 60,
            hf: true, hfKind: kind,
          };
        }
        hy += (ln.height || 20) + 4;
      }
    }
    return null;
  }

  imgRectOf(run) {
    if (!this.layout) return null;
    // 页眉/页脚图片优先（hfFloat run 不在 body 排版项里）
    for (let pi = 0; pi < this.layout.pages.length; pi++) {
      const hr = this.hfFloatRectOf(pi, run);
      if (hr) return hr;
    }
    for (let pi = 0; pi < this.layout.pages.length; pi++) {
      for (const item of this.layout.pages[pi].body) {
        // 浮动图片项自带矩形
        if (item.kind === 'floatimg' && item.run === run) {
          return { pageIdx: pi, x: item.x, y: item.y, w: item.w, h: item.h };
        }
        if ((item.kind !== 'line' && item.kind !== 'tableline') || !item.atoms) continue;
        for (const a of item.atoms) {
          if (a.run.t === 'img' && a.run === run) {
            const h = a.run.height || 60, w = a.run.width || 100;
            return { pageIdx: pi, x: a.x, y: item.y - h + 4, w, h };
          }
        }
      }
    }
    return null;
  }

  // 点命中图片（页内坐标；只匹配指针所在页 fr.idx，否则跨页同位置图片会误命中）
  imgHitTest(fr) {
    if (!this.layout) return null;
    const pg = this.layout.pages[fr.idx];
    if (!pg) return null;
    // 页眉/页脚浮动图片（logo 等）：hfFloat run 不在 body 里，单独命中
    for (const lines of [pg.headLines, pg.footLines]) {
      for (const ln of (lines || [])) {
        for (const f of (ln.floats || [])) {
          // 与 render.js 同口径：用矩形 API 反查（含行顶累加 / pageAbs）
          const rect = this.hfFloatRectOf(fr.idx, f);
          if (!rect) continue;
          if (fr.x >= rect.x && fr.x <= rect.x + rect.w && fr.y >= rect.y && fr.y <= rect.y + rect.h) {
            return { pid: null, off: 0, run: f, hf: true, hfKind: lines === pg.headLines ? 'header' : 'footer' };
          }
        }
      }
    }
    for (const item of pg.body) {
      // 浮动图片：矩形即命中区
      if (item.kind === 'floatimg') {
        if (fr.x >= item.x && fr.x <= item.x + item.w && fr.y >= item.y && fr.y <= item.y + item.h) {
          return { pid: item.para.uid, off: 0, run: item.run };
        }
        continue;
      }
      if ((item.kind !== 'line' && item.kind !== 'tableline') || !item.atoms || !item.para) continue;
      for (const a of item.atoms) {
        if (a.run.t !== 'img') continue;
        const top = item.y - (a.run.height || 60) + 4;
        if (fr.x >= a.x && fr.x <= a.x + (a.run.width || 100) && fr.y >= top && fr.y <= top + (a.run.height || 60)) {
          return { pid: item.para.uid, off: a.off, run: a.run };
        }
      }
    }
    return null;
  }

  imgHandles(rect) {
    const { x, y, w, h } = rect, mx = x + w / 2, my = y + h / 2;
    return [
      { id: 'nw', x, y }, { id: 'n', x: mx, y }, { id: 'ne', x: x + w, y },
      { id: 'e', x: x + w, y: my }, { id: 'se', x: x + w, y: y + h },
      { id: 's', x: mx, y: y + h }, { id: 'sw', x, y: y + h }, { id: 'w', x, y: my }
    ];
  }

  imgHandleAt(fr, rect, tol = 6) {
    for (const hd of this.imgHandles(rect)) {
      if (Math.abs(fr.x - hd.x) <= tol && Math.abs(fr.y - hd.y) <= tol) return hd;
    }
    return null;
  }

  startImgResize(hd, fr) {
    const rect = this.imgRectOf(this.imgSel.run);
    if (!rect) return;
    this._imgDrag = { hd, w0: this.imgSel.run.width, h0: this.imgSel.run.height, x0: fr.x, y0: fr.y, moved: false };
  }

  imgResizeMove(fr) {
    const d = this._imgDrag, run = this.imgSel.run;
    const dx = fr.x - d.x0, dy = fr.y - d.y0;
    const ratio = Math.max(0.05, d.w0 / d.h0);
    let w, h;
    if (['nw', 'ne', 'se', 'sw'].includes(d.hd.id)) {
      // 角手柄：等比缩放（按位移较大的轴主导）
      const sx = d.hd.id.includes('e') ? 1 : -1;
      const sy = d.hd.id.includes('s') ? 1 : -1;
      w = d.w0 + sx * dx;
      h = w / ratio;
      if (Math.abs(d.h0 + sy * dy) > Math.abs(h) + 4) { h = d.h0 + sy * dy; w = h * ratio; }
    } else if (d.hd.id === 'e' || d.hd.id === 'w') {
      w = d.w0 + (d.hd.id === 'e' ? dx : -dx); h = w / ratio;
    } else {
      h = d.h0 + (d.hd.id === 's' ? dy : -dy); w = h * ratio;
    }
    const maxW = this.contentWidth();
    w = Math.max(24, Math.min(maxW, w));
    h = Math.max(24, w / ratio);
    if (!d.moved) { this.pushUndo(this.snapshotOp('调整图片大小')); d.moved = true; }
    run.width = Math.round(w); run.height = Math.round(h);
    this.relayout(true);
  }

  // 裁剪比例 → 页内裁剪矩形
  cropRect(rect) {
    const c = this.imgCrop || { x0: 0, y0: 0, x1: 1, y1: 1 };
    const x0 = Math.min(c.x0, c.x1), x1 = Math.max(c.x0, c.x1);
    const y0 = Math.min(c.y0, c.y1), y1 = Math.max(c.y0, c.y1);
    return { x: rect.x + x0 * rect.w, y: rect.y + y0 * rect.h, w: (x1 - x0) * rect.w, h: (y1 - y0) * rect.h };
  }

  cropDragMove(fr) {
    const d = this._cropDrag;
    const rect = this.imgRectOf(this.imgSel.run);
    if (!rect) return;
    const fx = Math.max(0, Math.min(1, (fr.x - rect.x) / rect.w));
    const fy = Math.max(0, Math.min(1, (fr.y - rect.y) / rect.h));
    const f = { ...d.f };
    const MIN = 0.05;
    if (d.hd.id === 'move') {
      const w = f.x1 - f.x0, h = f.y1 - f.y0;
      let nx0 = Math.max(0, Math.min(1 - w, f.x0 + (fr.x - d.fx) / rect.w));
      let ny0 = Math.max(0, Math.min(1 - h, f.y0 + (fr.y - d.fy) / rect.h));
      f.x0 = nx0; f.x1 = nx0 + w; f.y0 = ny0; f.y1 = ny0 + h;
    } else {
      if (d.hd.id.includes('w')) f.x0 = Math.min(fx, f.x1 - MIN);
      if (d.hd.id.includes('e')) f.x1 = Math.max(fx, f.x0 + MIN);
      if (d.hd.id.includes('n')) f.y0 = Math.min(fy, f.y1 - MIN);
      if (d.hd.id.includes('s')) f.y1 = Math.max(fy, f.y0 + MIN);
    }
    this.imgCrop = f;
    this.relayout(true);
  }

  imgCropStart() {
    if (!this.imgSel) return;
    this.imgCrop = { x0: 0, y0: 0, x1: 1, y1: 1 };
    this.relayout();
    this.onStateChange();
  }

  imgCropCancel() { this.imgCrop = null; this.relayout(); this.onStateChange(); }

  imgCropApply() {
    if (!this.imgSel || !this.imgCrop) return;
    const run = this.imgSel.run;
    const c = this.imgCrop;
    const x0 = Math.min(c.x0, c.x1), x1 = Math.max(c.x0, c.x1);
    const y0 = Math.min(c.y0, c.y1), y1 = Math.max(c.y0, c.y1);
    if (x1 - x0 < 0.05 || y1 - y0 < 0.05) { this.imgCrop = null; return; }
    this.pushUndo(this.snapshotOp('裁剪图片'));
    this.imgCrop = null;
    const im = new Image();
    im.onload = () => {
      const sw = Math.round(im.naturalWidth * (x1 - x0));
      const sh = Math.round(im.naturalHeight * (y1 - y0));
      const cv = document.createElement('canvas');
      cv.width = sw; cv.height = sh;
      cv.getContext('2d').drawImage(im, Math.round(im.naturalWidth * x0), Math.round(im.naturalHeight * y0), sw, sh, 0, 0, sw, sh);
      try { run.src = cv.toDataURL('image/png'); } catch (e) { /* 跨域等情况忽略 */ }
      this.flatCache = null;
      this.relayout();
      this.autoSave();
    };
    im.src = run.src;
    this.onStateChange();
  }

  imgDelete() {
    if (!this.imgSel) return;
    this.pushUndo(this.snapshotOp('删除图片'));
    if (this.imgSel.hf) {
      // 页眉/页脚图片：从 HF runs 删除（含节级副本），不依赖正文段落 pid
      const kind = this.imgSel.hfKind || 'header';
      const cfgs = [];
      const pushCfg = (cfg) => { if (cfg && cfgs.indexOf(cfg) < 0) cfgs.push(cfg); };
      pushCfg(this.doc[kind]);
      for (const b of this.doc.body || []) if (b.type === 'sectbreak' && b.hf && b.hf[kind]) pushCfg(b.hf[kind]);
      if (this.doc.sectPr && this.doc.sectPr.hf && this.doc.sectPr.hf[kind]) pushCfg(this.doc.sectPr.hf[kind]);
      for (const cfg of cfgs) {
        const runs = (cfg && cfg.runs) || [];
        const i = runs.indexOf(this.imgSel.run);
        if (i >= 0) runs.splice(i, 1);
        else for (let k = 0; k < runs.length; k++) {
          const r = runs[k];
          if (r.t === 'img' && r.src === this.imgSel.run.src && r.width === this.imgSel.run.width) { runs.splice(k, 1); break; }
        }
      }
    } else {
      const found = M.findPara(this.doc, this.imgSel.pid);
      if (found) {
        const i = found.para.runs.indexOf(this.imgSel.run);
        if (i >= 0) found.para.runs.splice(i, 1);
        if (!found.para.runs.length) found.para.runs.push(M.newRun(''));
      }
    }
    this.imgSel = null;
    this.flatCache = null;
    this.relayout();
    this.autoSave();
    this.onStateChange();
  }

  imgRotate() {
    if (!this.imgSel) return;
    this.pushUndo(this.snapshotOp('旋转图片'));
    const run = this.imgSel.run;
    const t = run.width; run.width = Math.round(run.height); run.height = Math.round(t);
    this.flatCache = null;
    this.relayout();
    this.autoSave();
  }

  imgSetSize(w, h) {
    if (!this.imgSel) return;
    const maxW = this.contentWidth();
    w = Math.max(24, Math.min(maxW, Math.round(w)));
    h = Math.max(24, Math.round(h));
    this.pushUndo(this.snapshotOp('图片大小'));
    this.imgSel.run.width = w;
    this.imgSel.run.height = h;
    this.flatCache = null;
    this.relayout();
    this.autoSave();
  }

  imgAlign(align) {
    if (!this.imgSel) return;
    if (this.imgSel.hf) {
      // 页眉图片没有宿主段落：对齐等价于把 hfFloat.x 定位到版心左/中/右
      const run = this.imgSel.run;
      const kind = this.imgSel.hfKind || 'header';
      const contentW = this.contentWidth();
      const w = run.width || 100;
      this.pushUndo(this.snapshotOp('图片对齐'));
      if (!run.hfFloat) run.hfFloat = {};
      run.hfFloat.pageAbs = false;
      run.hfFloat.x = Math.round(align === 'center' ? (contentW - w) / 2 : align === 'right' ? contentW - w : 0);
      for (const b of this.doc.body || []) if (b.type === 'sectbreak' && b.hf && b.hf[kind]) this._syncHFImgRun(b.hf[kind], run);
      if (this.doc.sectPr && this.doc.sectPr.hf && this.doc.sectPr.hf[kind]) this._syncHFImgRun(this.doc.sectPr.hf[kind], run);
      this.relayout();
      this.autoSave();
      return;
    }
    const found = M.findPara(this.doc, this.imgSel.pid);
    if (!found) return;
    this.pushUndo(this.snapshotOp('图片对齐'));
    found.para.align = align;
    this.relayout();
    this.autoSave();
  }

  // 浮动图片拖拽移动（dx/dy 相对锚点段落）
  imgFloatMove(fr) {
    const d = this._imgMove, run = this.imgSel && this.imgSel.run;
    if (!run) { this._imgMove = null; return; }
    if (!d.moved && Math.abs(fr.x - d.x0) < 2 && Math.abs(fr.y - d.y0) < 2) return;
    if (!d.moved) { this.pushUndo(this.snapshotOp('移动图片')); d.moved = true; }
    if (d.hf) {
      // 页眉/页脚浮动图片：hfFloat.x/y 是「相对锚点」坐标（x 在 pageAbs 时为页绝对、
      // 否则相对行 x0；y 恒相对行顶）。按拖动增量写回，保留原 pageAbs 语义——
      // 直接写绝对页 y 会与 render.js 的 lineTop + hfFloat.y 叠加，导致图片跳位。
      if (!run.hfFloat) run.hfFloat = {};
      const pw = (this.layout.pages[fr.idx] || {}).w || PAGE_W;
      run.hfFloat.pageAbs = d.pageAbs;
      run.hfFloat.x = Math.round(Math.max(-200, Math.min(pw, d.fx0 + (fr.x - d.x0))));
      run.hfFloat.y = Math.round(Math.max(-80, Math.min(300, d.fy0 + (fr.y - d.y0))));
      // 同步节级副本，避免 sectbreak.hf 覆盖写回后旧位置
      const kind = this.imgSel.hfKind || 'header';
      for (const b of this.doc.body || []) {
        if (b.type === 'sectbreak' && b.hf && b.hf[kind]) this._syncHFImgRun(b.hf[kind], run);
      }
      if (this.doc.sectPr && this.doc.sectPr.hf && this.doc.sectPr.hf[kind]) this._syncHFImgRun(this.doc.sectPr.hf[kind], run);
    } else {
      if (!run.float) run.float = { dx: 0, dy: 0 };
      const contentW = this.contentWidth();
      run.float.dx = Math.round(Math.max(-this.doc.margins.left, Math.min(contentW - (run.width || 100), d.dx0 + (fr.x - d.x0))));
      run.float.dy = Math.round(Math.max(-40, Math.min(((this.layout.pages[fr.idx] || {}).h || PAGE_H), d.dy0 + (fr.y - d.y0))));
    }
    this.relayout(true);
  }

  // 节级 HF 副本里同步同一 img run 的坐标（副本 run 与 doc[kind] 里不是同一对象，
  // 按 src + 显示尺寸匹配；多张同图时取第一个未同步的）
  _syncHFImgRun(hfCfg, imgRun) {
    for (const r of (hfCfg.runs || [])) {
      if (r === imgRun) { r.hfFloat = { ...(imgRun.hfFloat || {}) }; return; }
      if (r.t === 'img' && r.src === imgRun.src && r.width === imgRun.width && r.height === imgRun.height) {
        r.hfFloat = { ...(imgRun.hfFloat || {}) };
        return;
      }
    }
  }

  // 环绕方式：inline 嵌入型 / square 四周型 / topBottom 上下型 / behind 衬于文字下方 / front 浮于文字上方
  imgSetWrap(wrap) {
    if (!this.imgSel) return;
    const run = this.imgSel.run;
    if (this.imgSel.hf) return;   // 页眉图片是 hfFloat 锚定浮动图，不适用正文环绕方式
    this.pushUndo(this.snapshotOp('环绕方式'));
    if (wrap === 'inline') {
      run.wrap = 'inline';
      delete run.float;
    } else {
      run.wrap = wrap;
      if (!run.float) run.float = { dx: 0, dy: 0 };
    }
    this.flatCache = null;
    this.relayout();
    this.autoSave();
    this.onStateChange();
  }

  // 压缩图片：canvas 重编码（最大边 1600px；非 PNG 转 JPEG q0.72；有收益才覆盖）
  imgCompress() {
    if (!this.imgSel) return;
    const run = this.imgSel.run;
    if (!run.src || !/^data:image/i.test(run.src)) return;
    const bytesOf = (s) => Math.max(0, Math.round((s.length - ((s.indexOf(',') + 1) || 0)) * 3 / 4));
    const before = bytesOf(run.src);
    const img = new Image();
    img.onload = () => {
      const MAX = 1600;
      const scale = Math.min(1, MAX / Math.max(img.naturalWidth, img.naturalHeight));
      const w = Math.max(1, Math.round(img.naturalWidth * scale));
      const h = Math.max(1, Math.round(img.naturalHeight * scale));
      const c = document.createElement('canvas');
      c.width = w; c.height = h;
      const ctx = c.getContext('2d');
      const keepPng = /^data:image\/png/i.test(run.src);
      if (!keepPng) { ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, w, h); }
      ctx.drawImage(img, 0, 0, w, h);
      const out = keepPng ? c.toDataURL('image/png') : c.toDataURL('image/jpeg', 0.72);
      const after = bytesOf(out);
      if (after >= before) return; // 无收益不覆盖
      this.pushUndo(this.snapshotOp('压缩图片'));
      run.src = out;
      this.flatCache = null;
      this.relayout();
      this.autoSave();
      this.onStateChange({ action: 'img-compressed', before, after });
    };
    img.src = run.src;
  }

  imgReplaceSrc(src, natW, natH) {
    if (!this.imgSel) return false;
    this.pushUndo(this.snapshotOp('更换图片'));
    const run = this.imgSel.run;
    run.src = src;
    // 选区/图片框跟随新图比例：保持原显示宽度，高度按新图宽高比重算
    if (natW && natH && run.width) {
      const maxW = this.contentWidth();
      const w = Math.max(24, Math.min(run.width, maxW));
      run.width = Math.round(w);
      run.height = Math.max(24, Math.round(w * natH / natW));
    }
    this.flatCache = null;
    this.relayout();
    this.autoSave();
    return true;
  }

  clearImgSel() {
    if (!this.imgSel && !this.imgCrop) return;
    this.imgSel = null; this.imgCrop = null;
    this.relayout();
    this.onStateChange();
  }

  // 图片屏幕锚点（浮动工具条定位）
  imgAnchor() {
    if (!this.imgSel || !this.layout || !this.renderer.pageEls.length) return null;
    const rect = this.imgRectOf(this.imgSel.run);
    if (!rect) return null;
    const el = this.renderer.pageEls[rect.pageIdx];
    if (!el) return null;
    const pr = el.getBoundingClientRect();
    return {
      left: pr.left + rect.x * this.zoom,
      top: pr.top + rect.y * this.zoom,
      width: rect.w * this.zoom,
      height: rect.h * this.zoom,
      w: this.imgSel.run.width, h: this.imgSel.run.height
    };
  }

  _afterTableEdit(label) {
    this.flatCache = null;
    this.sel = this.collapsedSel();
    this.relayout();
    this.autoSave();  }

  // 在光标所在行上方/下方插入一行（上方 rowSpan 延续覆盖的列不再新建单元格）
  insertTableRow(where) {
    const ctx = this.tableContext();
    if (!ctx) return;
    this.pushUndo(this.snapshotOp('插入行'));
    const { table, rowIdx } = ctx;
    const insertAt = where === 'above' ? rowIdx : rowIdx + 1;
    const nCols = table.colWidths.length;
    // 计算插入行位置上方的 rowSpan 占位
    const pending = Array(nCols).fill(0);
    for (let ri = 0; ri < insertAt && ri < table.rows.length; ri++) {
      const row = table.rows[ri];
      let ci = 0;
      for (let c = 0; c < nCols && ci < row.cells.length; ) {
        if (pending[c] > 0) { pending[c]--; c++; continue; }
        const cell = row.cells[ci];
        const cs = cell.colSpan || 1, rs = cell.rowSpan || 1;
        if (rs > 1) for (let k = 0; k < cs && c + k < nCols; k++) pending[c + k] = rs - 1;
        c += cs; ci++;
      }
    }
    // 每个空闲列各建一个新单元格（被上方 rowSpan 覆盖的列跳过）
    const cells = [];
    for (let c = 0; c < nCols; c++) {
      if (pending[c] > 0) continue;
      cells.push(M.newCell(1));
    }
    if (!cells.length) cells.push(M.newCell(1));
    const newRow = { cells };
    table.rows.splice(insertAt, 0, newRow);
    this.caret = { pid: newRow.cells[0].paras[0].uid, off: 0 };
    this._afterTableEdit('插入行');
  }

  // 在光标所在列左侧/右侧插入一列（网格感知：被跨列单元格覆盖时扩其 colSpan）
  insertTableCol(where) {
    const ctx = this.tableContext();
    if (!ctx || !ctx.grid) return;
    this.pushUndo(this.snapshotOp('插入列'));
    const { table, grid } = ctx;
    const at = where === 'left' ? grid.colIdx : grid.colIdx + grid.colSpan;
    const nCols = table.colWidths.length;
    const pending = Array(nCols).fill(0);
    for (const row of table.rows) {
      const newCells = [];
      let ci = 0, c = 0, placed = false;
      while (ci < row.cells.length || c < nCols) {
        if (c >= nCols) { newCells.push(row.cells[ci++]); continue; }  // 超宽残余原样保留
        if (pending[c] > 0) { pending[c]--; c++; continue; }
        if (ci >= row.cells.length) { c++; continue; }
        const cell = row.cells[ci];
        const cs = cell.colSpan || 1, rs = cell.rowSpan || 1;
        if (rs > 1) for (let k = 0; k < cs && c + k < nCols; k++) pending[c + k] = rs - 1;
        if (!placed && at === c) { newCells.push(M.newCell(1)); placed = true; }
        else if (!placed && at > c && at < c + cs) { cell.colSpan = cs + 1; placed = true; } // 插入点落在跨列单元格内部
        newCells.push(cell);
        c += cs; ci++;
      }
      if (!placed) newCells.push(M.newCell(1));
      row.cells = newCells;
    }
    table.colWidths.splice(Math.min(at, table.colWidths.length), 0, table.colWidths[Math.max(0, at - 1)] || 80);
    const rr = table.rows[Math.min(ctx.rowIdx, table.rows.length - 1)];
    this.caret = { pid: rr.cells[0].paras[0].uid, off: 0 };
    this._afterTableEdit('插入列');
  }

  // 删除行（选区跨多行时整段删除）
  deleteTableRow() {
    const range = this.activeCellRange();
    if (!range) return;
    if (range.r1 > range.r0) { this.deleteTableRows(); return; }
    const table = range.table;
    this.pushUndo(this.snapshotOp('删除行'));
    const nextPid = this._deleteOneRow(table, range.r0);
    if (!table.rows.length) { this._removeTableBlock(table); if (nextPid) this.caret = { pid: nextPid, off: 0 }; }
    else {
      const r = table.rows[Math.min(range.r0, table.rows.length - 1)];
      this.caret = { pid: r.cells[0].paras[0].uid, off: 0 };
    }
    this.cellSel = null;
    this._afterTableEdit('删除行');
  }

  // 内部：删除单行，返回相邻正文段落 uid（供整表删除时落位）
  _deleteOneRow(table, rowIdx) {
    const row = table.rows[rowIdx];
    if (!row) return null;
    const nCols = table.colWidths.length;
    // 该行内未结束的 rowSpan 合并：转为空单元格放到下一行继续
    const cols = this._rowCellCols(table, rowIdx);
    const ghosts = [];
    row.cells.forEach((cell, i) => {
      const rs = cell.rowSpan || 1;
      if (rs > 1) ghosts.push({ colIdx: cols[i] !== undefined ? cols[i] : 0, cell: M.newCell(cell.colSpan || 1, rs - 1) });
    });
    const nextPid = this._adjacentParaPid(table);
    table.rows.splice(rowIdx, 1);
    if (ghosts.length && rowIdx < table.rows.length) {
      const nextRow = table.rows[rowIdx];
      const nextCols = this._rowCellCols(table, rowIdx);
      const merged = [];
      let gi = 0;
      nextRow.cells.forEach((cell, i) => {
        const startCol = nextCols[i] !== undefined ? nextCols[i] : nCols;
        while (gi < ghosts.length && ghosts[gi].colIdx <= startCol) merged.push(ghosts[gi++].cell);
        merged.push(cell);
      });
      while (gi < ghosts.length) merged.push(ghosts[gi++].cell);
      nextRow.cells = merged;
    }
    return nextPid;
  }

  // 删除列（选区跨多列时整段删除）
  deleteTableCol() {
    const range = this.activeCellRange();
    if (!range) return;
    if (range.c1 > range.c0) { this.deleteTableCols(); return; }
    const table = range.table;
    if (table.colWidths.length <= 1) { this.deleteTable(); return; }
    this.pushUndo(this.snapshotOp('删除列'));
    this._deleteOneCol(table, range.c0);
    const r = table.rows[Math.min(range.r0, table.rows.length - 1)];
    if (r && r.cells[0]) this.caret = { pid: r.cells[0].paras[0].uid, off: 0 };
    this.cellSel = null;
    this._afterTableEdit('删除列');
  }

  // 内部：删除单列（跨列单元格仅减 colSpan）
  _deleteOneCol(table, at) {
    const nCols = table.colWidths.length;
    if (nCols <= 1) return;
    const pending = Array(nCols).fill(0);
    for (const row of table.rows) {
      const kept = [];
      let ci = 0, c = 0;
      while (ci < row.cells.length && c < nCols) {
        if (pending[c] > 0) { pending[c]--; c++; continue; }
        const cell = row.cells[ci];
        const cs = cell.colSpan || 1, rs = cell.rowSpan || 1;
        if (rs > 1) for (let k = 0; k < cs && c + k < nCols; k++) pending[c + k] = rs - 1;
        if (at >= c && at < c + cs) {
          if (cs > 1) { cell.colSpan = cs - 1; kept.push(cell); }
          // cs==1 → 该单元格被删除
        } else kept.push(cell);
        c += cs; ci++;
      }
      row.cells = kept.length ? kept : [M.newCell(1)];
    }
    table.colWidths.splice(at, 1);
  }

  // 合并：兼容旧调用（无选区时 → 当前格与右侧格）
  mergeCellRight() {
    if (!this.cellSel) {
      const cc = this.cellCoordOf(this.caret && this.caret.pid);
      if (cc && cc.c + cc.colSpan < cc.table.colWidths.length) {
        this.cellSel = { table: cc.table, r0: cc.r, c0: cc.c, r1: cc.r, c1: cc.c + cc.colSpan };
      }
    }
    this.mergeCells();
  }

  // 拆分：兼容旧调用
  splitCell() { this.splitCells(); }

  // 单元格对齐（作用于选区/当前单元格，含水平 + 垂直）
  setCellAlign(align, vertical) {
    const range = this.activeCellRange();
    if (!range) return;
    this.pushUndo(this.snapshotOp('单元格对齐'));
    for (const cell of this.cellsInRange(range)) {
      for (const p of cell.paras) {
        if (align) p.align = align;
        p.valign = vertical || null;
      }
      cell.valign = vertical || null;
    }
    this._afterTableEdit('单元格对齐');
  }

  // 单元格底纹
  setCellShade(color) {
    const range = this.activeCellRange();
    if (!range) return;
    this.pushUndo(this.snapshotOp('单元格底纹'));
    for (const cell of this.cellsInRange(range)) cell.shade = color || null;
    this._afterTableEdit('单元格底纹');
  }


  deleteTable() {
    const ctx = this.tableContext();
    if (!ctx) return;
    this.pushUndo(this.snapshotOp('删除表格'));
    const nextPid = this._adjacentParaPid(ctx.table);
    this._removeTableBlock(ctx.table);
    if (nextPid) this.caret = { pid: nextPid, off: 0 };
    this._afterTableEdit('删除表格');
  }

  _removeTableBlock(tb) {
    const bi = this.doc.body.indexOf(tb);
    if (bi >= 0) this.doc.body.splice(bi, 1);
    if (!this.doc.body.length) this.doc.body.push(M.newPara());
  }

  // 表格相邻的正文段落（删除表格后光标落位）
  _adjacentParaPid(tb) {
    const bi = this.doc.body.indexOf(tb);
    for (let i = bi + 1; i < this.doc.body.length; i++) {
      const b = this.doc.body[i];
      if (M.isParaBlock(b)) return b.uid;
    }
    for (let i = bi - 1; i >= 0; i--) {
      const b = this.doc.body[i];
      if (M.isParaBlock(b)) return b.uid;
    }
    return null;
  }

  insertPageBreak() {
    this.pushUndo(this.snapshotOp('分页符'));
    // Word 语义：段首插入 → 分页符在当前段之前（当前段移到新页）；否则在当前段之后
    const info = M.findPara(this.doc, this.caret.pid);
    if (!info) return;
    const ownerUid = info.container.kind === 'body' ? info.para.uid : info.container.block.uid;
    const idx = this.doc.body.findIndex(b => b.uid === ownerUid);
    if (idx < 0) return;
    const at = (info.container.kind === 'body' && this.caret.off === 0) ? idx : idx + 1;
    this.doc.body.splice(at, 0, { uid: M.nextUid(), type: 'pagebreak' });
    this.flatCache = null;
    this.relayout();
    this.autoSave();
  }

  // 分节符：在光标处断节（Word 语义：光标之后的内容进入新节，另起一页）
  insertSectionBreak() {
    const info = M.findPara(this.doc, this.caret.pid);
    if (!info || info.container.kind !== 'body') return false;
    const idx = this.doc.body.findIndex(b => b.uid === info.para.uid);
    if (idx < 0) return false;
    this.pushUndo(this.snapshotOp('分节符'));
    const g = this.sectionOfCaret();
    // 段首插入 → 分节符在当前段之前（当前段移入新节）；否则在当前段之后
    const at = this.caret.off === 0 ? idx : idx + 1;
    this.doc.body.splice(at, 0, M.newSectionBreak(g.page, g.margins));
    this.flatCache = null;
    this.relayout();
    this.autoSave();
    return true;
  }

  // ---------- 页面设置 ----------
  // 光标所在节的几何与节序号
  sectionOfCaret() {
    const doc = this.doc || {};
    if (!doc.body) return { page: { ...M.defaultPage() }, margins: { ...M.defaultMargins() }, idx: 0, total: 1 };
    const secs = M.splitSections(doc);
    let idx = secs.length - 1;
    if (this.caret && this.caret.pid != null) {
      const hit = M.sectionIndexPara(doc, this.caret.pid);
      if (hit >= 0) idx = Math.min(hit, secs.length - 1);
    }
    const g = M.sectionGeom(doc, secs[idx]);
    return { page: g.page, margins: g.margins, idx, total: secs.length };
  }

  contentWidth() {
    const g = this.sectionOfCaret();
    const w = (g.page && g.page.w) || PAGE_W;
    const m = g.margins || {};
    return Math.max(120, w - (m.left || 0) - (m.right || 0));
  }

  // 应用页面设置；scope: 'section'（默认，当前节） | 'all'（整篇）
  setPageSetup(patch, scope) {
    const secs = M.splitSections(this.doc);
    const cur = this.sectionOfCaret();
    this.pushUndo(this.snapshotOp('页面设置'));
    const applyHolder = (holder) => {
      if (!holder) return;
      const page = { ...M.defaultPage(), ...(holder.page || {}), ...(patch.page || {}) };
      const margins = { ...M.defaultMargins(), ...(holder.margins || {}), ...(patch.margins || {}) };
      // 方向与宽高保持一致（宽 > 高 = 横向）
      if (page.orient === 'landscape' && page.w < page.h) { const t = page.w; page.w = page.h; page.h = t; }
      if (page.orient === 'portrait' && page.w > page.h) { const t = page.w; page.w = page.h; page.h = t; }
      holder.page = page;
      holder.margins = margins;
    };
    if (scope === 'all') {
      applyHolder(this.doc.sectPr);
      for (const b of this.doc.body) if (b.type === 'sectbreak') applyHolder(b);
      applyHolder(this.doc);   // 兼容：doc 级 page/margins 作为默认
      this.doc.page = { ...this.doc.sectPr.page };
      this.doc.margins = { ...this.doc.sectPr.margins };
    } else {
      const target = cur.idx < secs.length - 1 ? secs[cur.idx].props : this.doc.sectPr;
      applyHolder(target);
    }
    this.flatCache = null;
    this.relayout();
    this.autoSave();
  }

  // ---------- 页眉/页脚配置 ----------
  hfConfig(kind) {
    const d = M.defaultHF(kind);
    const o = this.doc[kind] || {};
    return { ...d, ...o };
  }

  // patch: { show, runs, align, border, differentFirst, differentOddEven, firstRuns, evenRuns, pageNum, pageNumFormat }
  setHFConfig(kind, patch) {
    this.pushUndo(this.snapshotOp(kind === 'header' ? '页眉' : '页脚'));
    const cur = this.hfConfig(kind);
    const next = { ...cur, ...patch };
    if (patch && typeof patch.text === 'string') {
      next.runs = [M.newRun(patch.text)];
      next.paraInds = null;   // 旧缩进随旧段落失效
      next.paraAligns = null; // 旧段落对齐随旧段落失效
      delete next.text;
    }
    if (next.show === undefined) next.show = true;
    this.doc[kind] = next;
    // 清除各节的页眉/页脚覆盖，让编辑结果全篇生效
    for (const b of this.doc.body || []) {
      if (b.type === 'sectbreak' && b.hf) delete b.hf[kind];
    }
    if (this.doc.sectPr && this.doc.sectPr.hf) delete this.doc.sectPr.hf[kind];
    this.relayout();
    this.autoSave();
  }

  hfText(kind) {
    const o = this.doc[kind];
    if (!o) return '';
    return (o.runs || []).map(r => (r.t === 'text' ? r.text : '')).join('');
  }

  // ---------- 页眉/页脚就地编辑（kdocs/腾讯式：双击页眉区域原地打字） ----------
  // 工具栏「编辑页眉 / 编辑页脚」入口：进入就地编辑（原弹窗入口已移除，kdocs 行为）。
  // 优先正文光标所在页，找不到则落在第一页。
  hfBeginFromToolbar(kind) {
    let pageIdx = 0;
    if (this.layout && this.caret && this.caret.pid != null) {
      for (let i = 0; i < this.layout.pages.length; i++) {
        const items = this.layout.pages[i].body || [];
        const hit = items.some(it => {
          const ln = it && (it.kind === 'line' || it.kind === 'tableline') ? it : (it && it.it);
          return ln && (ln.kind === 'line' || ln.kind === 'tableline') && ln.para && ln.para.uid === this.caret.pid;
        });
        if (hit) { pageIdx = i; break; }
      }
    }
    this.beginHFInline(kind, pageIdx);
    this.focusIME && this.focusIME();
  }

  // 与顶部大菜单栏配合：就地编辑支持富文本（粗体/斜体/下划线/删除线/字体/字号/颜色/高亮），
  // 格式写回原有 text runs；ptab / img / pagefield 等非文字 run 原样保留。
  beginHFInline(kind, pageIdx) {
    if (this.readOnly) return;    // 只读模式不进入页眉/页脚编辑
    this.endHFInline(true);   // 先提交上一个（若有）
    const cfg = this.doc[kind] || {};
    // 空白判据：该页眉/页脚的所有变体 run 都是「纯空文字」——没有文字、没有页码域
    // (pagefield)、制表位 (ptab)、图片等非文字 run。页眉默认 show=false（空且未启用），
    // 页脚默认 show=true 且 align=center、pageNum=true（defaultHF 模型缺省，非文档显式设置），
    // 两者都只在「纯空 + 模型默认 center」时覆盖为 kdocs 空白段落缺省的左对齐。
    // 有文字、有页码域（导入文档常见：页脚只有页码）或显式对齐的文档均不受影响。
    const allRuns = [...(cfg.runs || []), ...(cfg.firstRuns || []), ...(cfg.evenRuns || [])];
    const pureEmpty = allRuns.every(r => r.t === 'text' && !(r.text || '').trim());
    if (pureEmpty && cfg.align === 'center') {
      // 空且未启用：给一个空 run，允许直接输入创建页眉/页脚。
      const next = { ...M.defaultHF(kind), ...cfg, show: true, align: 'left' };
      this.doc[kind] = next;
      this.flatCache = null;
      this.relayout();
    }
    // 进入编辑态做一次快照；编辑期间实时回填不再逐字入栈，退出时可整体撤销
    this.pushUndo(this.snapshotOp(kind === 'header' ? '页眉' : '页脚'));
    const pg = this.layout && this.layout.pages[pageIdx];
    if (!pg) return;
    const m = pg.margins || {};
    const pw = pg.w || PAGE_W;
    const pageEl = this.renderer.pageEls && this.renderer.pageEls[pageIdx];
    if (!pageEl) return;
    // 编辑中的页不做灰显（CSS：.canvas-unit.hf-editing .hf-texts 不淡化）
    pageEl.classList.add('hf-editing');
    const cur = this.doc[kind] || {};
    const lines = (kind === 'header' ? pg.headLines : pg.footLines) || [];
    // 与 SVG 渲染一致：行盒步进 = ln.height + 4；字号/字体取自首个 text run，
    // 保证「进入编辑态」与「退出后排版」的字体、行距完全相同。
    const lineStep = lines.length ? lines[0].height + 4 : 20;
    const height = Math.max(26, lines.reduce((s, l) => s + l.height + 4, 0) + 4);
    // 页眉编辑区以页眉距离为上边界并向下展开；页脚编辑区以下页边距线为下边界并向上展开。
    // 编辑区同时受版心上下边界约束，避免与正文区域重叠。
    // 空白文档的初始区域使用当前文档的分节边距，而不是固定的 720tw 缺省值。
    //   header2Top=851tw≈56.73px、footer2Bottom=992tw≈66.13px、m.top/bottom=1440tw=96px
    //   → 页眉虚框 [56.73, 96] 高 ≈39px；页脚虚框 [ph-96, ph-66.13] 高 ≈30px
    //   （用户 kdocs 截图两条虚线间距 61px@2x≈30.5 CSS px）。
    //   这些值由 model.ts defaultMargins() 提供，setPageSetup 改边距后自动重算。
    // 旧实现 top = ph-footer+8-height、minHeight = height（仅 26px）且 align=center，
    // 导致「默认编辑区大小」与「光标定位」都与 kdocs 不一致。
    const headerTop = hfHeaderTop(m);            // = header2Top（空白文档 851/15≈56.73px）
    const footer2Bottom = hfFooterMargin(m);     // = getPageFooter2Bottom()/15（空白文档 992/15≈66.13px）
    const textTop = headerTop - 10;
    const bodyTop = pg.bodyTop || (textTop + height + 8);
    const footerBottomY = (pg.h || PAGE_H) - footer2Bottom;   // 页脚虚框底边（固定）
    const footerLimitTop = (pg.h || PAGE_H) - (m.bottom || 96); // 页脚虚框顶边下限
    const top = kind === 'header'
      ? headerTop
      : Math.min(footerLimitTop, footerBottomY - height);
    const text = this.hfText(kind);
    const hfcfg = kind === 'header' ? (pg.headCfg || this.doc.header) : (pg.footCfg || this.doc.footer);
    const align = (hfcfg && hfcfg.align) || cur.align || 'center';
    // 首个 text run 的字号（pt）/字体，回退到页眉基准（小五 9pt，与 layoutHF 的 HF_BASE_PT 一致）
    const firstTextRun = (cur.runs || []).find(r => r.t === 'text' && r.text) || (cur.runs || []).find(r => r.t === 'text');
    const fontPt = (firstTextRun && firstTextRun.size) || HF_BASE_PT;
    const fontFamily = resolveFontFamily(runFont(firstTextRun || {}));
    // DOM 行盒：用与渲染相同的行距(lineHeight)，字号用 run 实际值，
    // 垂直方向令首行墨迹基线落在 SVG 的 hy+asc 附近（line-height 居中即近似 asc 对齐）
    const fontPx = fontPt * PT2PX;

    const box = document.createElement('div');
    box.className = 'hf-inline-edit' + (kind === 'footer' ? ' is-footer' : '');
    box.setAttribute('contenteditable', 'true');   // 富文本编辑：支持 b/i/u/font/span
    box.setAttribute('spellcheck', 'false');
    box.style.left = (m.left || 0) + 'px';
    box.style.top = top + 'px';
    box.style.width = Math.max(60, pw - (m.left || 0) - (m.right || 0)) + 'px';
    if (kind === 'header') {
      // 初始编辑区 = [header2Top, 上页边距]（kdocs header_footer_limit.top），
      // 内容撑高时由内容自然向下增长；minHeight 只决定初始虚框高度。
      box.style.minHeight = Math.max(height, (m.top || 96) - headerTop) + 'px';
    } else {
      // 初始编辑区 = [ph - m.bottom, ph - footer2Bottom]（kdocs header_footer_limit.bottom
      // 与 calcPackRect 固定的 rect.bottom），高 = m.bottom - footer2Bottom（空白文档 ≈30px）。
      // 内容增多时 top 已按 footerBottomY - height 向上长，底边不动（kdocs 页脚语义）。
      box.style.minHeight = Math.max(height, (m.bottom || 96) - footer2Bottom) + 'px';
    }
    if (kind === 'footer' && !text.trim()) {
      // kdocs 空白页脚 calcPackRect()：rect.bottom 固定在 ph - footer2Bottom，
      // rect.top = bottom - 内容高（与页眉「顶边固定向下长」镜像），文字/光标贴虚框底边。
      // 虚框已有 ≈30px 高，用 paddingTop 把首行推到框底，否则文字落在框顶，
      // 光标垂直位置与 kdocs 不一致。已有内容的页脚不加，交给下方墨迹对齐链路保证零偏差。
      const blankH = Math.max(height, (m.bottom || 96) - footer2Bottom);
      box.style.paddingTop = Math.max(0, blankH - lineStep - 2) + 'px';
    }
    box.style.lineHeight = lineStep + 'px';
    box.style.fontSize = fontPx + 'px';
    box.style.fontFamily = fontFamily;
    box.style.textAlign = align;
    // 页码/总页数域的当前页显示值（与渲染同口径）——作为只读原子节点进编辑框，
    // 编辑态可见、可点开页码设置，但不会被文字编辑拆散。
    const variant = pg.isFirst && cur.differentFirst ? 'first' : ((pg.even && cur.differentOddEven) ? 'even' : 'def');
    const fieldVals = typeof hfFieldValues === 'function'
      ? hfFieldValues(cur, variant, pg.pageNo, pg.pageTotal) : null;
    // 用 run 样式还原富文本；页码域以只读节点进编辑框，ptab/图片仍留在模型里
    box.innerHTML = this._hfRunsToHtml(cur.runs || [], cur.paraAligns, align, fieldVals);
    pageEl.appendChild(box);
    // 页脚是「底部锚定」区域（渲染层 footLines 从 fbase 向上堆叠）：
    // ① 先把编辑框文字与渲染态页脚文字的墨迹底对齐——否则编辑框文字比渲染文字高约 12px，
    //    分割线（仍在渲染位置）就会横穿文字（kdocs 进出编辑态零偏差）。
    // ② 再改为 bottom 锚定：回车/换行时编辑框向上长高、底边不动，不会溢出页面下沿；
    //    分割线与浮动菜单随 box.offsetTop 上移（见 _hfRepaintDivider / _syncHFMiniBar）。
    let footerTop0 = top, footerDivBase = null;
    if (kind === 'footer') {
      // 渲染态页脚文字的墨迹底（屏幕坐标）
      const footTexts = [...pageEl.querySelectorAll('svg > .hf-texts text')];
      let renderedBottom = null;
      if (footTexts.length) {
        const last = footTexts.reduce((a, b) =>
          (parseFloat((b.getAttribute('y') || '').split(' ')[0]) || 0) >=
          (parseFloat((a.getAttribute('y') || '').split(' ')[0]) || 0) ? b : a);
        const lr = last.getBoundingClientRect();
        if (lr.height) renderedBottom = lr.bottom;
      }
      // 编辑框末行文字的「真实墨迹」底（屏幕坐标）：必须 Range 选到 text 节点，
      // 若选 .hf-p 元素会拿到 line-height 的整行盒（比字形高 ~10px），对齐会少移半截仍压线。
      let editBottom = null;
      const walker0 = document.createTreeWalker(box, NodeFilter.SHOW_TEXT);
      let lastText = null, tn;
      while ((tn = walker0.nextNode())) if ((tn.nodeValue || '').length) lastText = tn;
      if (lastText) {
        const rg = document.createRange();
        rg.selectNodeContents(lastText);
        const er = rg.getBoundingClientRect();
        if (er.height) editBottom = er.bottom;
      }
      // 屏幕 px → 页面坐标（canvas 可能被 zoom transform 缩放）
      const scale = box.getBoundingClientRect().height / Math.max(1, box.offsetHeight) || 1;
      let alignedTop = top;
      if (renderedBottom != null && editBottom != null && isFinite(scale) && scale > 0) {
        const delta = (renderedBottom - editBottom) / scale;
        if (isFinite(delta) && Math.abs(delta) < 200) alignedTop = top + delta;
      }
      // 分割线基准（该页排版态位置）：编辑页整体随编辑框位移
      const lns = pg.footLines || [];
      if (lns.length) {
        const ph0 = pg.h || PAGE_H, fbase = ph0 - hfFooterMargin(m) + 10;
        const h0 = lns[0].height, asc = lns[0]._asc != null ? lns[0]._asc : h0 * 0.82;
        footerDivBase = fbase - (lns.length - 1) * (h0 + 4) - asc - 5;
      }
      footerTop0 = alignedTop;
      box.style.top = 'auto';
      box.style.bottom = Math.max(0, (pg.h || PAGE_H) - alignedTop - box.offsetHeight) + 'px';
    }
    const bar = this._makeHFMiniBar(box, top, kind === 'header' ? bodyTop : null);
    pageEl.appendChild(bar);
    // 原始 ptab 分段（文字+对齐）快照：退格跨段时浏览器会重写 span 丢掉 data-hfseg，
    // 解析时靠这份快照按文字匹配恢复段号，保住「除冰防冰大纲」的中段定位
    const baseSegs = [];
    let segNo = 0;
    let segText = '';
    for (const r of cur.runs || []) {
      if (r.t === 'ptab') { baseSegs.push({ no: segNo, text: segText, align: r.align || 'left' }); segNo++; segText = ''; }
      else if (r.t === 'text') segText += r.text || '';
    }
    baseSegs.push({ no: segNo, text: segText, align: align });
    this._hfEdit = { kind, pageIdx, box, bar, baseText: text, caretOff: 0, align, fontPx, lineStep, baseSegs,
      footerTop0, footerDivBase };
    const st = this._hfEdit;
    // 进入编辑域：取消正文（外部）光标，kdocs 行为——编辑页眉时正文不应再有闪烁光标；
    // 退出 endHFInline 时还原。pid 置空后后续 relayout 也不会再画正文光标。
    st.bodyCaret = (this.caret && this.caret.pid) ? { ...this.caret } : null;
    if (st.bodyCaret) {
      this.caret = { pid: null, off: 0 };
      for (const el of this.container.querySelectorAll('.kcaret')) el.remove();
    }
    if (kind === 'header') {
      // 编辑框顶边已落在 header2Top，不再用 paddingTop 顶下文字（否则文字会掉到 96px）。
      // 进出编辑态零偏差：DOM 首行盒顶 = box.top = hfHeaderTop == 渲染层基线锚点。
      box.style.paddingTop = '0px';
      // kdocs 编辑域：只隐藏页眉文字（logo 图片与页码域保持可见——图片没有编辑框替身，
      // 隐藏会造成「编辑时右上角图片消失」），保留分割线供样式/颜色即时预览
      const hfLayer = pageEl.querySelector('.hf-layer');
      if (hfLayer) {
        for (const n of hfLayer.querySelectorAll('text, image')) {
          if (n.localName === 'image') continue;
          if (n.hasAttribute && n.hasAttribute('data-hf-pn')) continue;
          n.style.display = 'none';
        }
      }
    } else {
      // 页脚：只隐藏 .hf-texts 组里的 <text> 文字节点，保留 <image>（页脚浮动图片与页眉同款，
      // 编辑态下仍可见、可选中拖动，复用正文图片浮动工具）。此前整组 display:none 会让
      // 页脚图片编辑态消失、退出才显示。
      for (const g of pageEl.querySelectorAll('svg > .hf-texts')) {
        for (const n of g.querySelectorAll('text')) n.style.display = 'none';
      }
      for (const n of pageEl.querySelectorAll('svg > text')) {
        if (n.hasAttribute && n.hasAttribute('data-hf-pn')) continue;   // 页码域编辑态保持可见
        const y = parseFloat(n.getAttribute('y') || '0');
        if (y >= (pg.h || PAGE_H) - hfFooterMargin(m) - 40) n.style.display = 'none';
      }
    }

    // 光标置于文本末尾（kdocs 进入编辑态即可继续输入）
    // 光标默认在区域最上面（首行行首，kdocs 行为）
    this._setEditableCaret(box, 0);
    box.focus();
    st._savedRange = null;

    // ---- kdocs 式「编辑域」：编辑态是显式模式，与 DOM 焦点解耦 ----
    // 焦点可以临时转移到工具栏 / 字体下拉 / 搜索框 / 取色器 / 弹窗，模式不变；
    // 只有「点击编辑域之外的页面区域」或 Esc/回车 才退出。
    // blur 只负责保存选区，绝不触发退出——这是「选中文字后点字体退出」的根因。
    st._blurHandler = () => this._hfSaveRange();
    box.addEventListener('blur', st._blurHandler);
    // document 捕获阶段：先于 viewport/正文鼠标链路执行，外部点击时先收尾再让正文接管
    st._outsideHandler = (e) => this._hfOutsideDown(e);
    document.addEventListener('mousedown', st._outsideHandler, true);
    // 页面卸载/重建时兜底移除，避免监听泄漏
    st._keydownHandler = (e) => {
      if (e.key === 'Escape') {
        // 有弹窗打开（如点页码域弹出的「页码设置」）时，Esc 交给弹窗自己「取消」，
        // 不退出编辑域——此时焦点仍在编辑框，不能只靠 target 判断
        if (this._hfHasOpenDialog()) return;
        e.preventDefault();
        e.stopPropagation();
        this.endHFInline(true);
        this.focusIME();
      } else if (e.key === 'Enter' && !e.shiftKey) {
        // kdocs 行为：编辑域内回车 = 新段落（段落继承当前段对齐，可逐段设置对齐方式）；
        // 退出走 Esc / 点击编辑域外 / 退出按钮。
        e.preventDefault();
        e.stopPropagation();
        // ptab 三段式页眉：execCommand('insertParagraph') 会拆散 flex 的 hf-ptseg span，
        // 退格跨段时把「除冰防冰大纲」并进第一段、ptab 丢失。改用段内 <br> 换行保住三段结构；
        // walk()/hfText 都已把 <br> 读成 \n，排版与分割线下移不受影响。
        const sel0 = window.getSelection();
        let anchor = sel0 && sel0.anchorNode;
        if (anchor && anchor.nodeType === 3) anchor = anchor.parentElement;
        const inSeg = anchor && (anchor as any).closest && (anchor as any).closest('.hf-ptseg');
        document.execCommand(inSeg ? 'insertLineBreak' : 'insertParagraph');
      }
    };
    box.addEventListener('keydown', st._keydownHandler);
    // 兜底：焦点不在编辑框时（如点过浮动条空白后落在 body），Esc 仍退出编辑域
    st._docKeyHandler = (e) => {
      if (e.key !== 'Escape' || !this._hfEdit) return;
      const t = e.target;
      if (t === box || (t && box.contains(t))) return;            // 编辑框自己的处理函数负责
      if (t && t.closest && t.closest('.dialog, .dialog-mask, .dd-panel, .hf-dd-panel')) return;   // 弹窗/下拉自行处理
      if (this._hfHasOpenDialog()) return;
      e.preventDefault();
      this.endHFInline(true);
      this.focusIME();
    };
    document.addEventListener('keydown', st._docKeyHandler, true);
    // 输入实时回填（保留 run 结构 + 富文本样式），只改内存不重绘：
    // 避免逐字 relayout 打断中文输入法与编辑框焦点
    st._inputHandler = () => {
      this._syncHFCaret(box);
      this._hfSyncFromBox();
      this._syncHFMiniBar();
      this._hfSaveRange();
      this._hfRepaintDivider();   // 换行/删行时分割线实时跟随（下移/上移）
    };
    box.addEventListener('input', st._inputHandler);
    st._caretHandler = () => { this._syncHFCaret(box); this._syncHFMiniBar(); this._hfSaveRange(); };
    box.addEventListener('keyup', st._caretHandler);
    // 页码域可点：点击只读的 hf-field 节点打开「页码设置」（kdocs 行为）。
    st._clickHandler = (e) => {
      const fld = e.target && e.target.closest && e.target.closest('.hf-field');
      if (fld && this.onRequestPageNum) {
        e.preventDefault();
        this.onRequestPageNum(kind, pageIdx);
        return;
      }
      this._syncHFCaret(box); this._syncHFMiniBar(); this._hfSaveRange();
    };
    box.addEventListener('click', st._clickHandler);
    box.addEventListener('mouseup', st._caretHandler);
    this.onStateChange && this.onStateChange({ hfEditing: kind });
  }

  // 是否有可见的模态/面板：Esc 应交给它自己处理「取消」，不退出 HF 编辑域。
  _hfHasOpenDialog() {
    if (typeof document.querySelector !== 'function') return false;
    const dlg = document.querySelector('.dialog-mask, .dialog, .hf-dd-panel, .hf-line-panel, .hf-color-panel');
    return !!(dlg && getComputedStyle(dlg).display !== 'none');
  }

  // 编辑态内 UI 判定：编辑框、浮动条、顶部工具栏及其下拉面板、取色器、对话框。
  // 命中这些区域时焦点怎么转移都不退出编辑域（kdocs 行为）。
  _hfIsEditUI(t) {
    const st = this._hfEdit;
    if (!st) return false;
    if (st.box && (t === st.box || st.box.contains(t))) return true;
    if (st.bar && (t === st.bar || st.bar.contains(t))) return true;
    // 页眉图片与其浮动工具条（ImgMenu）：点选/拖动图片不退出编辑域（kdocs 行为）
    if (t && t.closest && t.closest('.img-menu')) return true;
    if (t && t.getAttribute && t.getAttribute('data-hf-img') === '1') return true;
    if (t && t.closest && (t.closest('#toolbar') || t.closest('.dd-panel') ||
        t.closest('.dialog') || t.closest('.dialog-mask') || t.closest('[data-hf-keep]'))) return true;
    return false;
  }

  // 捕获阶段的全局 mousedown：唯一的「退出」判据是点击落在编辑域之外。
  _hfOutsideDown(e) {
    const st = this._hfEdit;
    if (!st || e.button === 2) return;
    if (this._hfIsEditUI(e.target)) { this._hfSaveRange(); return; }
    // 外部点击：先提交并退出编辑域，随后让正文鼠标链路正常接管这次点击
    this.endHFInline(true);
  }

  // 保存编辑框内的选区 Range（焦点转移到工具栏时浏览器可能清空/灰化选区）
  _hfSaveRange() {
    const st = this._hfEdit;
    if (!st || !st.box || !st.box.isConnected) return;
    const s = window.getSelection();
    if (!s || !s.rangeCount) return;
    const r = s.getRangeAt(0);
    if (!st.box.contains(r.commonAncestorContainer)) return;
    st._savedRange = r.cloneRange();
  }

  // 命令执行前把选区放回去：格式作用于用户「选中的文字」，而非全文或正文
  _hfRestoreRange() {
    const st = this._hfEdit;
    if (!st || !st._savedRange || !st.box || !st.box.isConnected) return false;
    const r = st._savedRange;
    if (!st.box.contains(r.commonAncestorContainer)) { st._savedRange = null; return false; }
    const s = window.getSelection();
    if (!s) return false;
    try { s.removeAllRanges(); s.addRange(r.cloneRange()); return true; }
    catch (_) { st._savedRange = null; return false; }
  }

  // 读取 contenteditable 当前光标字符偏移（按 textContent 计）
  _syncHFCaret(box) {
    if (!this._hfEdit) return;
    const s = window.getSelection();
    if (!s || !s.rangeCount) return;
    const r = s.getRangeAt(0).cloneRange();
    r.selectNodeContents(box);
    r.setEnd(s.anchorNode, s.anchorOffset);
    this._hfEdit.caretOff = r.toString().length;
  }

  // 把光标放到 contenteditable 的第 off 个字符处（富文本多节点）
  _setEditableCaret(box, off) {
    const rng = document.createRange();
    const walker = document.createTreeWalker(box, NodeFilter.SHOW_TEXT);
    let node = walker.nextNode(), left = Math.max(0, off || 0);
    while (node) {
      const len = (node.nodeValue || '').length;
      if (left <= len) { rng.setStart(node, left); rng.collapse(true); break; }
      left -= len;
      node = walker.nextNode();
    }
    if (!node) { rng.selectNodeContents(box); rng.collapse(false); }
    const s = window.getSelection();
    if (s) { s.removeAllRanges(); s.addRange(rng); }
  }

  // ---------- 富文本工具：run 样式 <-> contenteditable DOM ----------
  // runs → 编辑框 HTML：每个段落一个 <div class="hf-p">（段落级对齐可单独设置，kdocs 行为），
  // 段内为富文本 span；空段落放 <br> 占位保证可见可点
  // fieldVals：按顺序给出 pagefield/totalfield 在当前页的显示值（layout 已替换好的数字）。
  // 页码域作为不可编辑原子节点进编辑框：编辑态可见、可点，且不会被文字编辑拆散/吞掉。
  _hfRunsToHtml(runs, aligns, defAlign, fieldVals) {
    const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
    let fieldIdx = 0;
    const runHtml = (r) => {
      // 页码/总页数域：只读原子节点（contenteditable=false），显示当前页已算好的数字。
      // data-hffield 记录域类型，_hfHtmlToRuns 解析时还原为结构 run 原位保留。
      if (r.t === 'pagefield' || r.t === 'totalfield') {
        const val = (fieldVals && fieldVals[fieldIdx] != null) ? fieldVals[fieldIdx] : (r.t === 'pagefield' ? '1' : '1');
        fieldIdx++;
        return `<span class="hf-field" contenteditable="false" data-hffield="${r.t}" data-hfval="${esc(val)}">${esc(val)}</span>`;
      }
      const css = [];
      if (r.bold) css.push('font-weight:bold');
      if (r.italic) css.push('font-style:italic');
      const dec = [];
      if (r.underline) dec.push('underline');
      if (r.strike) dec.push('line-through');
      if (dec.length) css.push('text-decoration:' + dec.join(' '));
      if (r.color) css.push('color:' + r.color);
      if (r.hl) css.push('background-color:' + r.hl);
      if (r.size) css.push('font-size:' + (r.size * PT2PX).toFixed(2) + 'px');
      if (r.font) css.push('font-family:' + String(r.font).replace(/["';]/g, ''));
      return css.length ? `<span style="${css.join(';')}">${esc(r.text)}</span>` : esc(r.text);
    };
    // 按 \n 切段：每段引用 run 的样式，但文本用切出来的 part——
    // 必须浅拷贝（{...r, text: part}），否则整段原文会重复进每个段（退出重进后内容翻倍的根因）
    // ptab 必须随文字一起保留（kdocs 模型：页眉是文档子流，制表位是段落里的真实 run）；
    // 否则「ZZH … [tab居中] 除冰防冰大纲」会在编辑框里连成一行挤到左端，中间标题视觉消失。
    const rawParas = [[]];
    for (const r of runs || []) {
      if (!r) continue;
      if (r.t === 'ptab') { rawParas[rawParas.length - 1].push(r); continue; }
      // 页码域作为只读原子节点进段（runHtml 会渲染成 .hf-field），位置与 runs 顺序一致
      if (r.t === 'pagefield' || r.t === 'totalfield') {
        rawParas[rawParas.length - 1].push(r); continue;
      }
      if (r.t !== 'text' || !r.text) continue;
      String(r.text).split('\n').forEach((part, i) => {
        if (i > 0) rawParas.push([]);
        if (part) rawParas[rawParas.length - 1].push({ ...r, text: part });
      });
    }
    if (!rawParas.length) rawParas.push([]);
    return rawParas.map((pr, i) => {
      const al = (aligns && aligns[i]) || defAlign || 'center';
      // 段内按 ptab 再切：seg[0] 左起，后续段的对齐取前置 ptab 的 align
      const segs = [[]];
      const segAligns = [null];
      for (const r of pr) {
        if (r.t === 'ptab') { segs.push([]); segAligns.push(r.align || 'left'); }
        else segs[segs.length - 1].push(r);
      }
      if (segs.length === 1) {
        let inner = segs[0].map(runHtml).join('');
        if (!inner) inner = '<br>';
        return `<div class="hf-p" style="text-align:${al}">${inner}</div>`;
      }
      // 三段式：用 flex 等宽列复现渲染层 layoutHF 的左/中/右定位
      // （中段 flex 列中心恰在版心中点，右段列右缘贴版心右缘）
      const segHtml = segs.map((rs, si) => {
        const a = si === 0 ? 'left' : (segAligns[si] || 'left');
        // 内层文字 run 也带 data-hfseg：退格跨段时浏览器会把后段 span 搬进前段，
        // 外层 hf-ptseg 标记随之丢失；内层标记让解析仍可还原 ptab 与对齐
        const inner = rs.map(r => {
          const h = runHtml(r);
          return h.startsWith('<span ') ? h.replace(/^<span /, `<span data-hfseg="${si}" data-hfalign="${a}" `)
                                        : `<span data-hfseg="${si}" data-hfalign="${a}">${h}</span>`;
        }).join('');
        const place = inner || `<span data-hfseg="${si}" data-hfalign="${a}"></span>`;
        return `<span class="hf-ptseg" data-hfseg="${si}" data-hfalign="${a}">${place}</span>`;
      }).join('');
      return `<div class="hf-p hf-ptab-row" style="text-align:left">${segHtml}</div>`;
    }).join('');
  }

  _hfColorHex(c) {
    if (!c) return null;
    const s = String(c).trim();
    let m = /^#([0-9a-f]{3}|[0-9a-f]{6})$/i.exec(s);
    if (m) return '#' + (m[1].length === 3 ? m[1].split('').map(x => x + x).join('') : m[1]).toLowerCase();
    m = /^rgba?\(\s*(\d+)[\s,]+(\d+)[\s,]+(\d+)/i.exec(s);
    if (m) return '#' + [m[1], m[2], m[3]].map(n => (+n).toString(16).padStart(2, '0')).join('');
    return null;
  }

  // 把元素上的显式样式叠加到累计样式（b/i/u/font/span style）
  _hfMergeElStyle(st, el) {
    if (!el || el.nodeType !== 1) return st;
    const tag = String(el.tagName || '').toLowerCase();
    if (tag === 'b' || tag === 'strong') st.bold = true;
    if (tag === 'i' || tag === 'em') st.italic = true;
    if (tag === 'u') st.underline = true;
    if (tag === 's' || tag === 'strike' || tag === 'del') st.strike = true;
    if (tag === 'font') {
      const c = el.getAttribute('color');
      if (c) st.color = this._hfColorHex(c) || c;
      const f = el.getAttribute('face');
      if (f) st.font = String(f).split(',')[0].replace(/["']/g, '').trim();
      const sz = parseInt(el.getAttribute('size'), 10);
      if (sz >= 1 && sz <= 7) st.size = [8, 10, 12, 14, 18, 24, 36][sz - 1];
    }
    const cs = el.style || {};
    if (cs.fontWeight === 'bold' || parseInt(cs.fontWeight, 10) >= 600) st.bold = true;
    else if (cs.fontWeight === 'normal' || cs.fontWeight === '400') st.bold = false;
    if (cs.fontStyle === 'italic' || cs.fontStyle === 'oblique') st.italic = true;
    else if (cs.fontStyle === 'normal') st.italic = false;
    const dec = String(cs.textDecorationLine || cs.textDecoration || '').toLowerCase();
    if (dec && dec !== 'none') {
      if (dec.indexOf('underline') >= 0) st.underline = true;
      if (dec.indexOf('line-through') >= 0) st.strike = true;
    } else if (dec === 'none') { st.underline = false; st.strike = false; }
    if (cs.color) st.color = this._hfColorHex(cs.color) || cs.color;
    const bg = String(cs.backgroundColor || '');
    if (bg && bg !== 'transparent' && bg !== 'rgba(0, 0, 0, 0)') st.hl = this._hfColorHex(bg) || bg;
    else if (bg) st.hl = null;
    const fs = String(cs.fontSize || '');
    if (fs) {
      const n = parseFloat(fs);
      if (!isNaN(n) && n >= 4 && n <= 120) {
        const pt = /pt\b/.test(fs) ? n : (/em\b/.test(fs) ? n * 12 : n * 0.75);
        st.size = Math.round(pt * 2) / 2;
      }
    }
    if (cs.fontFamily) st.font = String(cs.fontFamily).split(',')[0].replace(/["']/g, '').trim();
    return st;
  }

  _hfStyleAt(node, box) {
    const st = { bold: false, italic: false, underline: false, strike: false, color: null, size: null, font: null, hl: null };
    const chain = [];
    let el = node && node.nodeType === 3 ? node.parentElement : node;
    while (el && el !== box && el.nodeType === 1) { chain.unshift(el); el = el.parentElement; }
    chain.forEach(e => this._hfMergeElStyle(st, e));
    return st;
  }

  _hfSameStyle(a, b) {
    const K = ['bold', 'italic', 'underline', 'strike'];
    for (const k of K) if (!!a[k] !== !!b[k]) return false;
    for (const k of ['color', 'size', 'font', 'hl']) if ((a[k] || null) !== (b[k] || null)) return false;
    return true;
  }

  // DOM → text runs（相邻同样式字符合并，减少 run 碎片）。
  // 顶层块级元素（.hf-p div）= 段落，块与块之间写入 '\n' 分隔；
  // 空段落（仅占位 <br>）不产生额外换行。
  _hfHtmlToRuns(box) {
    const base = { bold: false, italic: false, underline: false, strike: false, color: null, size: null, font: null, hl: null };
    const runs = [];
    const pushNL = () => {
      const last = runs[runs.length - 1];
      if (last && this._hfSameStyle(last, base)) last.text += '\n';
      else runs.push(M.newRun('\n', base));
    };
    const isBlockEl = (n) => n.nodeType === 1 && /^(DIV|P|H[1-6]|LI)$/.test(n.tagName);
    const walk = (node, inherited) => {
      if (node.nodeType === 3) {
        const text = node.nodeValue || '';
        if (!text) return;
        const last = runs[runs.length - 1];
        if (last && this._hfSameStyle(last, inherited)) last.text += text;
        else runs.push(M.newRun(text, inherited));
        return;
      }
      if (node.nodeType !== 1) return;
      if (node.tagName === 'BR') {
        const last = runs[runs.length - 1];
        if (last && this._hfSameStyle(last, inherited)) last.text += '\n';
        else runs.push(M.newRun('\n', inherited));
        return;
      }
      const st = Object.assign({}, inherited);
      this._hfMergeElStyle(st, node);
      for (const c of node.childNodes) walk(c, st);
    };
    const kids = Array.from(box.childNodes);
    kids.forEach((c, i) => {
      if (i > 0) pushNL();                       // 段落分隔（块级边界）
      // 三段式行：按 data-hfseg 标记的最内层 span 还原 ptab。
      // 不用外层 hf-ptseg 容器：退格跨段时浏览器会把后段 span 搬进前段、外层标记失效，
      // 内层 span 自带 data-hfseg，段号递增=插 ptab、重复/回退=换行。
      if (isBlockEl(c) && (c as any).classList && (c as any).classList.contains('hf-ptab-row')) {
        // 按「段容器」聚合（不是按叶子 span）——段容器 data-hfseg 在编辑中稳定，
        // 而同一段内因原始多 run/不同样式会被拆成多个叶子 span（都带相同 data-hfseg）。
        // 旧逻辑把「段号重复」误判为换行 → 键入一个字就多出一堆 \n，run 结构彻底错乱。
        // 新逻辑：同一段容器内所有文字合并为一段（段内 <br> 才换行），段间插 ptab。
        const segEls = Array.from((c as any).children).filter((el: any) =>
          (el as any).nodeType === 1 && (el as any).classList && el.classList.contains('hf-ptseg'));
        segEls.forEach((seg, si) => {
          if (si > 0) {
            const ta = (seg as any).getAttribute('data-hfalign') || 'left';
            runs.push({ t: 'ptab', align: ta, leader: 'none' });
          }
          // 段内遍历：文本节点/样式 span 走 walk；BR → 换行；hf-field → 还原页码域原子 run
          const walkSeg = (node, inherited) => {
            if (node.nodeType === 3) {
              const text = node.nodeValue || '';
              if (!text) return;
              const last = runs[runs.length - 1];
              if (last && last.t === 'text' && this._hfSameStyle(last, inherited)) last.text += text;
              else runs.push(M.newRun(text, inherited));
              return;
            }
            if (node.nodeType !== 1) return;
            // 页码域原子节点：还原为结构 run（站位在段内正确位置），不解析其文字
            if (node.classList && node.classList.contains('hf-field')) {
              const t = node.getAttribute('data-hffield') === 'totalfield' ? 'totalfield' : 'pagefield';
              const fieldRun: any = { t };
              if (node.getAttribute('data-hfval')) fieldRun.style = { ...(fieldRun.style || {}) };
              runs.push(fieldRun);
              return;
            }
            if (node.tagName === 'BR') {
              const last = runs[runs.length - 1];
              if (last && last.t === 'text' && this._hfSameStyle(last, inherited)) last.text += '\n';
              else runs.push(M.newRun('\n', inherited));
              return;
            }
            const st = Object.assign({}, inherited);
            this._hfMergeElStyle(st, node);
            for (const ch of node.childNodes) walkSeg(ch, st);
          };
          const st0 = Object.assign({}, base);
          for (const ch of Array.from((seg as any).childNodes)) walkSeg(ch, st0);
        });
        return;
      }
      if (isBlockEl(c)) {
        if ((c as any).textContent) walk(c, base);        // 空段落（textContent 为空）跳过占位 <br>
      } else walk(c, base);
    });
    const tail = runs.length ? runs[runs.length - 1] : null;
    if (tail && tail.t === 'text' && typeof tail.text === 'string' && tail.text.endsWith('\n')) tail.text = tail.text.slice(0, -1);
    return runs.length ? runs : [M.newRun('')];
  }

  _hfSyncFromBox(box?: any, kind?: any) {
    const st = this._hfEdit || {};
    box = box || st.box;
    kind = kind || st.kind;
    if (!box || !kind) return;
    this.setHFRunsPreserve(kind, this._hfHtmlToRuns(box), false, true);
  }

  // 浮动菜单（kdocs 编辑域）：页码设置 / 分割线样式 / 分割线颜色 / 退出页眉|页脚。
  // 其余编辑工具（粗体/斜体/字体/字号/颜色/行距/对齐…）统一用顶部大菜单栏。
  // 页眉：菜单位于编辑域下方；页脚：菜单位于编辑域上方（垂直镜像对称）。
  // 两者结构完全一致：透明条 + 居中工具组 + 右侧「退出」按钮（kdocs 同款）。
  _makeHFMiniBar(box, top, regionBottom) {
    const isFooter = box.classList.contains('is-footer');
    const kind = isFooter ? 'footer' : 'header';
    const cfg = this.doc[kind] || {};
    const below = !isFooter && regionBottom != null;   // 页眉在编辑域下方，页脚在上方
    const bar = document.createElement('div');
    bar.className = 'hf-inline-bar is-below' + (isFooter ? ' is-footer' : '');
    bar.style.left = box.style.left;
    bar.style.width = box.style.width;
    if (below) {
      // 始终在编辑区（虚框）底边之下：kdocs 的菜单位于页眉编辑域下方
      // （会浮在正文首行上，kdocs 同款白底圆角面板）；输入增删行时由 _syncHFMiniBar 跟随
      bar.style.top = (box.offsetTop + box.offsetHeight + 2) + 'px';
    } else {
      // 页脚镜像：菜单浮在编辑域上方，留 4px 间隙（高度 30 + 2px 间距）
      bar.style.top = Math.max(2, top - 32) + 'px';
    }
    // 工具按钮居中成组（kdocs 白底圆角小面板）；页眉/页脚同款
    const center = document.createElement('span');
    center.className = 'hf-bar-center';
    bar.appendChild(center);
    // 点击浮动条背景/空白处不转移焦点（编辑框保持焦点，Esc/继续输入不中断；kdocs 行为）
    bar.addEventListener('mousedown', e => e.preventDefault());
    const tools = center || bar;

    // ① 页码设置 → 打开 kdocs 风格「页码设置」面板
    const pn = document.createElement('span');
    pn.className = 'hf-bar-btn hf-bar-pagenum';
    pn.textContent = '页码设置';
    pn.title = '页码样式 / 位置 / 应用范围 / 重设页码';
    pn.addEventListener('mousedown', e => { e.preventDefault(); e.stopPropagation(); this._hfSaveRange(); });
    pn.addEventListener('click', e => {
      e.preventDefault(); e.stopPropagation();
      this.hfOpenPageNum();
    });
    tools.appendChild(pn);

    // ② 分割线样式：kdocs 式下拉面板，每种线型用真实样例直观呈现（当前样式打勾）
    const lineBtn = document.createElement('span');
    lineBtn.className = 'hf-bar-btn hf-bar-line';
    lineBtn.title = '分割线样式';
    lineBtn.innerHTML = '分割线 <i class="ri-arrow-down-s-line"></i>';
    lineBtn.addEventListener('mousedown', e => { e.preventDefault(); e.stopPropagation(); this._hfSaveRange(); });
    lineBtn.addEventListener('click', e => {
      e.preventDefault(); e.stopPropagation();
      this._hfToggleLineMenu(lineBtn, box);
    });
    tools.appendChild(lineBtn);

    // ③ 分割线颜色：复用字体颜色的下拉色板组件（主题色 + 标准色 + 其他颜色）
    // 图标短横线跟随当前线条颜色变化（kdocs 同款）
    const curColor = /^#[0-9a-f]{6}$/i.test(cfg.borderColor || '') ? cfg.borderColor : DEFAULT_LINE_COLOR;
    const colorBtn = document.createElement('span');
    colorBtn.className = 'hf-bar-btn hf-bar-linecolor';
    colorBtn.title = '分割线颜色';
    colorBtn.innerHTML = '<span class="line-color-ico"><i style="background:' + curColor + '"></i></span>';
    colorBtn.addEventListener('mousedown', e => { e.preventDefault(); e.stopPropagation(); this._hfSaveRange(); });
    colorBtn.addEventListener('click', e => {
      e.preventDefault(); e.stopPropagation();
      this._hfToggleLineColorMenu(colorBtn, box);
    });
    tools.appendChild(colorBtn);

    // ④ 退出页眉 / 页脚
    const done = document.createElement('span');
    done.className = 'hf-bar-btn hf-bar-done';
    done.textContent = isFooter ? '退出页脚' : '退出页眉';
    done.title = '退出页眉/页脚编辑';
    done.addEventListener('mousedown', e => { e.preventDefault(); e.stopPropagation(); });
    done.addEventListener('click', e => {
      e.preventDefault(); e.stopPropagation();
      this.endHFInline(true);
      this.focusIME();
    });
    bar.appendChild(done);
    return bar;
  }

  // ---------- 浮动条下拉面板（分割线样式 / 分割线颜色） ----------
  // 面板挂在 bar 内：_hfIsEditUI 视 bar 子树为编辑域 UI，点面板不会退出编辑态；
  // 打开时挂 document 捕获监听，点击面板/按钮之外关闭面板（编辑态本身不受影响）。
  _hfToggleBarPanel(btn, build) {
    const bar = btn.parentElement.closest('.hf-inline-bar') || btn.parentElement;
    const old = bar.querySelector('.hf-dd-panel');
    if (old) { this._hfCloseBarPanel(old); return null; }
    const panel = build();
    if (!panel) return null;
    bar.appendChild(panel);
    // 面板对准触发按钮（按钮可能在居中的工具组里），并夹在条宽范围内
    const w = panel.offsetWidth || 220;
    panel.style.left = Math.max(0, Math.min(btn.offsetLeft, (bar.clientWidth || 800) - w - 4)) + 'px';
    panel._closer = (e) => {
      if (panel.contains(e.target) || btn.contains(e.target)) return;
      this._hfCloseBarPanel(panel);
    };
    document.addEventListener('mousedown', panel._closer, true);
    return panel;
  }

  _hfCloseBarPanel(panel) {
    if (!panel) return;
    if (panel._closer) document.removeEventListener('mousedown', panel._closer, true);
    panel.remove();
  }

  // 选完回到编辑框并恢复选区（格式/样式操作不打断编辑）
  _hfBackToBox(box) {
    box.focus({ preventScroll: true });
    this._hfRestoreRange();
  }

  // 线型样例：与 render.js drawHFDivider 同一套线型参数，直观看到样式
  _hfLineSampleSvg(style, color) {
    const NS = 'http://www.w3.org/2000/svg';
    const svg = document.createElementNS(NS, 'svg');
    svg.setAttribute('width', '150');
    svg.setAttribute('height', '12');
    svg.setAttribute('viewBox', '0 0 150 12');
    const line = (y?: any, w?: any, dash?: any) => {
      const l = document.createElementNS(NS, 'line');
      l.setAttribute('x1', '2'); l.setAttribute('x2', '148');
      l.setAttribute('y1', y); l.setAttribute('y2', y);
      l.setAttribute('stroke', color); l.setAttribute('stroke-width', w);
      if (dash) l.setAttribute('stroke-dasharray', dash);
      svg.appendChild(l);
    };
    if (style === 'double') { line(4, 1.2); line(8, 1.2); }
    else if (style === 'thick') line(6, 3);
    else if (style === 'wavy') {
      const pts = [];
      for (let x = 2; x <= 148; x += 2) pts.push(x + ',' + (6 + Math.sin((x - 2) / 2) * 1.2).toFixed(2));
      const p = document.createElementNS(NS, 'polyline');
      p.setAttribute('points', pts.join(' '));
      p.setAttribute('fill', 'none'); p.setAttribute('stroke', color); p.setAttribute('stroke-width', '1');
      svg.appendChild(p);
    } else {
      const dash = { dotted: '1.2 3', dashed: '6 4', dashDot: '6 3 1.2 3', dashDotDot: '6 3 1.2 3 1.2 3' }[style];
      line(6, 1.2, dash);
    }
    return svg;
  }

  // 分割线样式下拉（kdocs 式）：顶部「删除横线」，下方各线型真实样例，当前样式打勾
  _hfToggleLineMenu(btn, box) {
    return this._hfToggleBarPanel(btn, () => {
      const st = this._hfEdit;
      if (!st) return null;
      const cfg = this.doc[st.kind] || {};
      const cur = cfg.border === false ? 'none' : (cfg.borderStyle || 'single');
      // 线型样例固定黑色（kdocs 同款），不跟随所选线条颜色；颜色只在「分割线颜色」里体现
      const color = '#333333';
      const panel = document.createElement('div');
      panel.className = 'dd-panel hf-dd-panel hf-line-panel';
      const del = document.createElement('div');
      del.className = 'hf-line-del';
      del.dataset.style = 'none';
      del.innerHTML = '<i class="ri-delete-bin-line"></i>删除横线';
      del.addEventListener('mousedown', e => e.stopPropagation());
      del.addEventListener('click', e => {
        e.stopPropagation();
        this.hfSetBorder({ border: false });
        this._hfCloseBarPanel(panel);
        this._hfBackToBox(box);
      });
      panel.appendChild(del);
      for (const s of ['single', 'dotted', 'dashed', 'dashDot', 'dashDotDot', 'double', 'thick', 'wavy']) {
        const item = document.createElement('div');
        item.className = 'hf-line-item' + (cur === s ? ' checked' : '');
        item.dataset.style = s;
        item.innerHTML = '<i class="ri-check-line check"></i>';
        item.appendChild(this._hfLineSampleSvg(s, color));
        item.addEventListener('mousedown', e => e.stopPropagation());
        item.addEventListener('click', e => {
          e.stopPropagation();
          this.hfSetBorder({ border: true, borderStyle: s });
          this._hfCloseBarPanel(panel);
          this._hfBackToBox(box);
        });
        panel.appendChild(item);
      }
      return panel;
    });
  }

  // 分割线颜色下拉：复用字体颜色的色板组件（同一份 themeRows / 标准色，src/colorPalette.js）
  _hfToggleLineColorMenu(btn, box) {
    return this._hfToggleBarPanel(btn, () => {
      const st = this._hfEdit;
      if (!st) return null;
      const cfg = this.doc[st.kind] || {};
      const cur = (/^#[0-9a-f]{6}$/i.test(cfg.borderColor || '') ? cfg.borderColor : DEFAULT_LINE_COLOR).toUpperCase();
      // 选色后同步刷新按钮图标（图标跟随线条颜色，kdocs 同款）
      const refreshBtn = (hex) => {
        const ico = btn.querySelector('.line-color-ico i');
        if (ico) ico.style.background = hex || DEFAULT_LINE_COLOR;
      };
      let panel;
      const pick = (hex) => {
        this.hfSetBorder(hex ? { border: true, borderColor: hex } : { border: true, borderColor: null });
        refreshBtn(hex);
        this._hfCloseBarPanel(panel);
        this._hfBackToBox(box);
      };
      panel = document.createElement('div');
      panel.className = 'dd-panel color-panel hf-dd-panel';
      const auto = document.createElement('div');
      auto.className = 'dd-item auto-item';
      auto.innerHTML = '<span class="sw big" style="background:' + DEFAULT_LINE_COLOR + '"></span>自动';
      auto.addEventListener('mousedown', e => e.stopPropagation());
      auto.addEventListener('click', e => { e.stopPropagation(); pick(null); });
      panel.appendChild(auto);
      const mkSw = (c) => {
        const sw = document.createElement('span');
        sw.className = 'sw' + (('#' + c).toUpperCase() === cur ? ' on' : '');
        sw.style.background = '#' + c;
        sw.title = '#' + c;
        sw.dataset.color = c;
        sw.addEventListener('mousedown', e => e.stopPropagation());
        sw.addEventListener('click', e => { e.stopPropagation(); pick('#' + c); });
        return sw;
      };
      const grid = document.createElement('div');
      grid.className = 'color-grid';
      for (const row of themeRows) for (const c of row) grid.appendChild(mkSw(c));
      panel.appendChild(grid);
      const sec = document.createElement('div');
      sec.className = 'dd-sec'; sec.textContent = '标准色';
      panel.appendChild(sec);
      const std = document.createElement('div');
      std.className = 'color-grid std';
      for (const c of STD_COLORS) std.appendChild(mkSw(c));
      panel.appendChild(std);
      // 其他颜色：隐藏的原生取色器（任意色，输入即时生效）
      const other = document.createElement('div');
      other.className = 'dd-item other-color';
      other.innerHTML = '<span class="wheel"></span>其他颜色…';
      const inp = document.createElement('input');
      inp.type = 'color';
      inp.className = 'other-color-input';
      inp.value = cur.toLowerCase();
      inp.addEventListener('mousedown', e => e.stopPropagation());
      inp.addEventListener('input', e => { e.stopPropagation(); this.hfSetBorder({ border: true, borderColor: (e.target as any).value }); refreshBtn((e.target as any).value); });
      inp.addEventListener('change', e => { e.stopPropagation(); this._hfCloseBarPanel(panel); this._hfBackToBox(box); });
      other.appendChild(inp);
      other.addEventListener('mousedown', e => e.stopPropagation());
      panel.appendChild(other);
      return panel;
    });
  }

  // 统一写 HF 配置补丁：节级 sectbreak.hf / sectPr.hf 覆盖会遮蔽 doc[kind]，
  // 行距、分割线等非文本字段也必须同步进各节副本，否则渲染仍取旧值。
  _hfPatchCfg(kind, patch) {
    this.doc[kind] = { ...(this.doc[kind] || {}), ...patch };
    for (const b of this.doc.body || []) {
      if (b.type === 'sectbreak' && b.hf && b.hf[kind]) b.hf[kind] = { ...b.hf[kind], ...patch };
    }
    if (this.doc.sectPr && this.doc.sectPr.hf && this.doc.sectPr.hf[kind]) {
      this.doc.sectPr.hf[kind] = { ...this.doc.sectPr.hf[kind], ...patch };
    }
    this.flatCache = null;
  }

  // 分割线样式/颜色：只改内存 + 即时重画当前页分割线（不 relayout，避免销毁编辑框）
  hfSetBorder(patch) {
    const st = this._hfEdit;
    if (!st) return;
    this._hfPatchCfg(st.kind, patch);
    this._hfRepaintDivider();
    this.onStateChange && this.onStateChange();
  }

  // 重画编辑态的页眉/页脚分割线（与 render.js 的 drawHFDivider 同一套逻辑）。
  // 页眉：当前编辑页按编辑框「实际行数」动态定位——在编辑域内换行时分割线实时下移；
  // 页脚：上框线位置只由排版行数决定（多行从下往上堆叠），按 pg.footLines 计算，与渲染同口径。
  // 其余页仍按排版行数定位。
  _hfRepaintDivider() {
    const st = this._hfEdit;
    if (!st) return;
    const isFooter = st.kind === 'footer';
    // 分割线是全篇生效的：重画所有页，避免编辑态滚动到其他页时样式不一致
    const cfg = this.doc[st.kind];
    const els = this.renderer.pageEls || [];
    for (let i = 0; i < els.length; i++) {
      const pageEl = els[i], pg = this.layout && this.layout.pages[i];
      if (!pageEl || !pg) continue;
      // 页眉线在 .hf-layer，页脚线在 .hf-foot-layer（各自独立容器，互不干扰）
      const layer = pageEl.querySelector(isFooter ? '.hf-foot-layer' : '.hf-layer');
      if (!layer) continue;
      for (const n of Array.from(layer.querySelectorAll('[data-hf-divider]')) as any[]) n.remove();
      const m = pg.margins || {}, pw = pg.w || PAGE_W;
      let divY;
      let lastTop = hfHeaderTop(pg.margins || {}), lastLn = { height: 20 };
      if (isFooter) {
        // 页脚上框线：与 render.js footerCfg 分支同一公式
        const lns = pg.footLines || [];
        if (!lns.length) continue;
        const ph = pg.h || PAGE_H;
        const fbase = ph - hfFooterMargin(m) + 10;
        const n = lns.length, h0 = lns[0].height;
        const asc = lns[0]._asc != null ? lns[0]._asc : h0 * 0.82;
        divY = fbase - (n - 1) * (h0 + 4) - asc - 5;
        // 当前编辑页：编辑框底边锚定，回车增行时整框向上长高；分割线随之同步上移，
        // 始终紧贴编辑框第一行文字上方（否则多行时线仍停在旧位置、压在中间行上）。
        if (i === st.pageIdx && st.box && st.footerDivBase != null && st.footerTop0 != null) {
          divY += (st.box.offsetTop - st.footerTop0);
        }
      } else {
        if (i === st.pageIdx && st.box) {
          // 当前编辑页：按编辑框实际行盒数动态定位——换行时分割线实时下移。
          // 编辑框是段落块（.hf-p div）结构：逐段用 Range.getClientRects 按可视行计数
          // （同一行内多个 span 会各返回一个 rect，按行盒 top 去重）；空段落（占位 <br>）计 1 行
          const lineStep = st.lineStep || ((pg.headLines && pg.headLines[0]) ? pg.headLines[0].height + 4 : 20);
          let lines = 0;
          const kids = st.box.children;
          // 行盒 top 聚类（容差 4px）：同一行内多个 span 的 rect top 有亚像素差，
          // 直接取整去重会把一行误判成两行
          const clusterTops = (rects) => {
            const ts = rects.map(r => r.top).sort((a, b) => a - b);
            const out = [];
            for (const t of ts) if (!out.length || t - out[out.length - 1] > 4) out.push(t);
            return out;
          };
          if (kids.length) {
            for (const d of kids) {
              // ptab 三段行：flex 列的 span top 有 4px 亚像素差，getClientRects 聚类会误判成两行；
              // 直接按文本换行符数行（<br> / 段落拆分都会进 textContent 的 \n）
              if (d.classList && d.classList.contains('hf-ptab-row')) {
                const t = d.innerText || d.textContent || '';   // innerText 把 <br> 体现为 \n
                const nl = (t.match(/\n/g) || []).length;
                lines += nl + 1;
              } else if (d.textContent) {
                const r2 = document.createRange();
                r2.selectNodeContents(d);
                const tops = clusterTops(Array.from(r2.getClientRects()).filter(x => x.height > 2));
                lines += Math.max(1, tops.length);
              } else lines += 1;
            }
          } else {
            const rng = document.createRange();
            rng.selectNodeContents(st.box);
            const tops = clusterTops(Array.from(rng.getClientRects()).filter(x => x.height > 2));
            lines = Math.max(1, tops.length);
            if (/<br\s*\/?>\s*$/i.test(st.box.innerHTML)) lines += 1;
          }
          lines = Math.max(1, lines);
          const lns = pg.headLines || [];
          if (lines === lns.length) {
            // 行数与排版一致：直接用排版行度量（与 render.js 完全同口径，进出编辑态不跳动）
            lastTop = hfHeaderTop(pg.margins || {});
            for (let k = 0; k < lns.length - 1; k++) lastTop += lns[k].height + 4;
            lastLn = lns[lns.length - 1];
          } else {
            // 行数有变化（编辑中增删行）：用编辑框行盒步进合成末行
            lastTop = hfHeaderTop(pg.margins || {}) + (lines - 1) * lineStep;
            lastLn = { height: Math.max(12, lineStep - 4) };   // 无 _asc → hfDividerYAt 走 0.82h 回退
          }
        } else {
          const lns = pg.headLines || [];
          for (let k = 0; k < lns.length - 1; k++) lastTop += lns[k].height + 4;
          if (lns.length) lastLn = lns[lns.length - 1];
        }
        // 分割线紧贴末行墨迹底——与 render.js 同一公式（hfDividerYAt）。
        // 页眉页码是浮层（不占排版行），分割线位置不受页码影响
        divY = hfDividerYAt(lastTop, lastLn);
      }
      drawHFDivider(layer, cfg, m, pw, divY);
      // 页边距角标是固定几何（纸张宽高 + 四边页边距），不随页眉/页脚分割线或
      // 编辑中增删行变化；只有页面几何变化触发的整页重绘才会重新生成，此处不做同步。
      // 编辑中页码实时重定位（基线与末行文字对齐，与 render.js 同口径）；
      // 位置跟随 pageNumPos（左/中/右/奇偶镜像）。其余页保持渲染时的位置不变。
      // 页脚页码在独立 SVG text（非 .hf-layer），此处只处理页眉浮层页码。
      if (!isFooter && i === st.pageIdx && (pg.headLines || []).length) {
        const pn = layer.querySelector('[data-hf-pn]');
        if (pn && cfg.pageNum) {
          const pos = cfg.pageNumPos || '';
          let al = pos === 'left' || pos === 'center' || pos === 'right' ? pos : (cfg.align || 'center');
          if (pos === 'mirrorOuter') al = pg.even ? 'left' : 'right';
          else if (pos === 'mirrorInner') al = pg.even ? 'right' : 'left';
          const anchor = al === 'center' ? 'middle' : (al === 'right' ? 'end' : 'start');
          const ax = al === 'center' ? pw / 2 : (al === 'right' ? pw - m.right : m.left);
          const asc = (lastLn as any)._asc != null ? (lastLn as any)._asc : (lastLn.height || 20) * 0.82;
          pn.setAttribute('x', Math.round((ax) * 100) / 100);
          pn.setAttribute('y', Math.round((lastTop + asc) * 100) / 100);
          pn.setAttribute('text-anchor', anchor);
        }
      }
    }
  }

  // 行间距（顶部大菜单栏「行间距」在页眉/页脚编辑态下的落地入口）
  // mode='auto' 倍数；mode='exact' 固定值磅数。与 layout.js 的 lineHeight() 口径一致。
  hfSetLineSpacing(mode, value) {
    const st = this._hfEdit;
    if (!st || !st.box) return;
    const v = parseFloat(value);
    if (!isFinite(v) || v <= 0) return;
    const patch = mode === 'exact'
      ? { lineRule: 'exact', linePitchPt: v, lineSpacing: 1.0 }
      : { lineRule: null, linePitchPt: null, lineSpacing: v };
    this._hfPatchCfg(st.kind, patch);
    // 编辑框行高即时跟随（与退出后 SVG 排版用同一个 lineHeight 公式）
    const para = { lineSpacing: patch.lineSpacing, lineRule: patch.lineRule, linePitchPt: patch.linePitchPt };
    st.lineStep = lineHeight(st.fontPx || HF_FONT_PX, para) + 4;   // 分割线动态定位同步行盒步进
    st.box.style.lineHeight = st.lineStep + 'px';
    this._hfRepaintDivider();
    this.onStateChange && this.onStateChange();
  }

  // 打开 kdocs「页码设置」面板（由 useKwebEditor 绑定）
  hfOpenPageNum() {
    const st = this._hfEdit;
    if (!st) return;
    this._hfSaveRange();
    this.onRequestPageNum && this.onRequestPageNum(st.kind, st.pageIdx);
  }

  _syncHFMiniBar() {
    const st = this._hfEdit;
    if (!st || !st.bar) return;
    // 菜单跟随编辑框：页眉在下方（输入换行 → 编辑区长高 → 菜单始终在其下方），
    // 页脚镜像在上方（编辑框顶边上移时菜单跟随）
    if (st.box && st.box.isConnected) {
      if (st.bar.classList.contains('is-footer')) {
        st.bar.style.top = Math.max(2, st.box.offsetTop - (st.bar.offsetHeight || 30) - 2) + 'px';
      } else {
        st.bar.style.top = (st.box.offsetTop + st.box.offsetHeight + 2) + 'px';
      }
    }
    const cur = this.hfCurrentStyle() || {};
    // 浮动条现在只留 4 项（无格式按钮），仅同步带 data-hf-cmd 的按钮，避免误清样式
    for (const b of st.bar.querySelectorAll('.hf-bar-btn[data-hf-cmd]')) {
      b.classList.toggle('on', !!cur[b.dataset.hfCmd]);
    }
  }

  hfCurrentStyle() {
    const st = this._hfEdit;
    if (!st || !st.box) return {};
    const sel = window.getSelection();
    const node = sel && sel.anchorNode && st.box.contains(sel.anchorNode) ? sel.anchorNode : (st.box.firstChild || st.box);
    return this._hfStyleAt(node, st.box);
  }

  // 顶部工具栏的命令在页眉就地编辑态下也作用于编辑框选区
  hfApplyStyle(cmd, arg) {
    const st = this._hfEdit;
    if (!st || !st.box || !st.box.isConnected) return false;
    const box = st.box;
    // 焦点可能已被字体下拉 / 搜索框 / 取色器抢走：先把焦点还给编辑域，
    // 再恢复用户此前选中的 Range（在 mousedown 捕获阶段/blur 时保存），
    // 这样格式作用于「选中的文字」，而不是全选或误改正文。
    box.focus({ preventScroll: true });
    // 调用方刚建立的「有效非空选区」优先（鼠标拖选、编程入口 selectText 等）；
    // 只有当焦点被字体下拉/搜索框/取色器抢走、选区收起或失效时，才恢复保存的 Range。
    // 不能无条件恢复：否则上一次保存的旧选区会覆盖用户当前刚选中的文字。
    let sel = window.getSelection();
    const curOk = sel && sel.rangeCount && box.contains(sel.anchorNode) && !sel.isCollapsed;
    if (!curOk && this._hfRestoreRange()) sel = window.getSelection();
    if (!sel || !sel.rangeCount || !box.contains(sel.anchorNode)) {
      const r = document.createRange(); r.selectNodeContents(box);
      const s = window.getSelection();
      if (s) { s.removeAllRanges(); s.addRange(r); }
    }
    let done = false;
    try {
      if (cmd === 'size' || cmd === 'size-up' || cmd === 'size-down') {
        const cur = this.hfCurrentStyle() || {};
        const base = (cur as any).size || HF_FONT_PX / PT2PX;
        // 'size' 来自顶部工具栏字号下拉（绝对磅值）；A−/A+ 是相对 ±1 磅
        const pt = cmd === 'size'
          ? Math.max(6, Math.min(72, parseFloat(arg) || base))
          : Math.max(6, Math.min(72, base + (cmd === 'size-up' ? 1 : -1)));
        const htmlSize = [8, 10, 12, 14, 18, 24, 36].reduce((best, v, i) => Math.abs(v - pt) < Math.abs([8, 10, 12, 14, 18, 24, 36][best] - pt) ? i : best, 2) + 1;
        done = document.execCommand('fontSize', false, String(htmlSize));
        if (!done && sel && !sel.isCollapsed) {
          const span = document.createElement('span');
          span.style.fontSize = (pt * PT2PX) + 'px';
          try { sel.getRangeAt(0).surroundContents(span); done = true; } catch (_) { /* ignore */ }
        }
      } else {
        const map = { bold: ['bold'], italic: ['italic'], underline: ['underline'], strike: ['strikeThrough'],
                      font: ['fontName', arg || '宋体'], color: ['foreColor', arg || '#000000'],
                      hl: ['hiliteColor', arg || 'transparent'], clear: ['removeFormat'] };
        const m = map[cmd];
        if (m) done = document.execCommand(m[0], false, m[1]);
      }
    } catch (_) { /* 浏览器不支持时静默 */ }
    if (done) {
      this._hfSyncFromBox();
      this._syncHFMiniBar();
      this._hfSaveRange();
      this.onStateChange && this.onStateChange();
    }
    return done;
  }

  // 对齐（kdocs 行为）：只作用于选区/光标覆盖的段落（多行页眉可逐行设置对齐），
  // 选区覆盖全部段落时同步写回默认 align（新增段落继承）。
  hfSetAlign(align) {
    const st = this._hfEdit;
    if (!st) return;
    const box = st.box;
    // 选区覆盖的段落区间：顶层 .hf-p 块的下标
    let p0 = 0, p1 = 0;
    const sel = window.getSelection();
    if (box && sel && sel.rangeCount) {
      const r = sel.getRangeAt(0);
      const childIdx = (node, off) => {
        if (node === box) return Math.min(Math.max(off, 0), Math.max(0, box.children.length - 1));
        let el = node.nodeType === 1 ? node : node.parentElement;
        while (el && el.parentNode !== box) el = el.parentNode;
        return el ? Math.max(0, Array.prototype.indexOf.call(box.children, el)) : 0;
      };
      p0 = childIdx(r.startContainer, r.startOffset);
      p1 = r.collapsed ? p0 : childIdx(r.endContainer, r.endOffset);
      if (p0 > p1) { const t = p0; p0 = p1; p1 = t; }
    }
    // 写回模型：paraAligns[pi] 覆盖默认 align
    const cfg = this.doc[st.kind] || {};
    const text = (cfg.runs || []).map(x => (x.t === 'text' ? x.text : '')).join('');
    const paraCount = Math.max(1, text.split('\n').length);
    const pa = (cfg.paraAligns || []).slice();
    while (pa.length < paraCount) pa.push(null);
    for (let i = p0; i <= p1 && i < paraCount; i++) pa[i] = align;
    const next = { ...cfg, paraAligns: pa };
    // 全部段落都是同一对齐时，写回默认值（其余变体/新增段落继承）
    const allSame = Array.from({ length: paraCount }, (_, i) => pa[i] || cfg.align || 'center').every(a => a === align);
    if (allSame) next.align = align;
    this.doc[st.kind] = next;
    st.align = align;
    // 编辑框 DOM：直接改受影响段落的 text-align（不动结构、不丢光标）
    if (box) {
      const divs = box.children;
      for (let i = p0; i <= p1 && i < divs.length; i++) divs[i].style.textAlign = align;
    }
    // SVG 页眉实时重绘（对齐变化不断行，只影响定位）
    this._hfRepaintHeaderText();
    this.onStateChange && this.onStateChange();
  }

  // 编辑态对齐变化后重排页眉/页脚：各页重新 hfLines 并整页重建 SVG（不动编辑框/浮动条 DOM）。
  // 对齐变化不影响断行，只影响行内定位，因此无需全篇 relayout（那会销毁编辑框）。
  _hfRepaintHeaderText() {
    const st = this._hfEdit;
    if (!st || (st.kind !== 'header' && st.kind !== 'footer') || !this.layout || !this.renderer) return;
    const els = this.renderer.pageEls || [];
    // pg.headCfg 是 layout 时的引用快照（节覆盖会在编辑写回时被换成新对象），
    // 这里按 splitSections/sectionHF 现取现用，保证拿到最新配置
    const secs = M.splitSections(this.doc);
    for (let i = 0; i < els.length; i++) {
      const pg = this.layout.pages[i], pageEl = els[i];
      if (!pg || !pageEl) continue;
      const sec = secs[Math.min(Math.max(pg.sectIdx || 0, 0), secs.length - 1)];
      const hf = M.sectionHF(this.doc, sec);
      const cfg = st.kind === 'header' ? hf.header : hf.footer;
      const m = pg.margins || {};
      const pw = pg.w || PAGE_W;
      if (cfg && cfg.show) {
        const headW = Math.max(40, pw - (m.left || 0) - (m.right || 0));
        const lines = hfLinesPg(cfg, pg, headW);
        if (st.kind === 'header') pg.headLines = lines; else pg.footLines = lines;
      }
      const svg = pageEl.querySelector('svg');
      if (!svg) continue;
      const fresh = this.renderer.renderPage(this.doc, pg, i, pg.pageTotal || els.length, null, null, '', null, null);
      // 编辑页的 SVG 文字要保持隐藏（编辑框内是权威显示），分割线保留
      if (i === st.pageIdx) {
        if (st.kind === 'header') {
          const layer = fresh.querySelector('.hf-layer');
          if (layer) for (const n of layer.querySelectorAll('text, image')) n.style.display = 'none';
        } else {
          for (const n of fresh.querySelectorAll('svg > .hf-texts')) n.style.display = 'none';
          for (const n of fresh.querySelectorAll('svg > text')) {
            const y = parseFloat(n.getAttribute('y') || '0');
            if (y >= (pg.h || PAGE_H) - hfFooterMargin(m) - 40) n.style.display = 'none';
          }
        }
      }
      svg.replaceWith(fresh);
    }
  }

  // 退出就地编辑；富文本格式已在输入时实时写回，这里兜底并清理
  endHFInline(commit) {
    const st = this._hfEdit;
    if (!st) return;
    this._hfEdit = null;                       // 先置空：清理/重绘期间不再响应外部点击
    // 恢复页眉/页脚内容灰显（kdocs 退出编辑域后内容呈灰色）
    if (this.renderer && this.renderer.pageEls) for (const pe of this.renderer.pageEls) pe.classList && pe.classList.remove('hf-editing');
    if (st._outsideHandler) document.removeEventListener('mousedown', st._outsideHandler, true);
    if (st._docKeyHandler) document.removeEventListener('keydown', st._docKeyHandler, true);
    const box = st.box;
    if (box) {
      if (st._blurHandler) box.removeEventListener('blur', st._blurHandler);
      if (st._keydownHandler) box.removeEventListener('keydown', st._keydownHandler);
      if (st._inputHandler) box.removeEventListener('input', st._inputHandler);
      if (st._caretHandler) {
        box.removeEventListener('keyup', st._caretHandler);
        box.removeEventListener('mouseup', st._caretHandler);
      }
      if (st._clickHandler) box.removeEventListener('click', st._clickHandler);
      else if (st._caretHandler) box.removeEventListener('click', st._caretHandler);
    }
    if (commit) this._hfSyncFromBox(box, st.kind);
    // 退出编辑域：还原进入前的正文光标（正文段落可能已被删除，找不到则回退到首段）
    if (st.bodyCaret && st.bodyCaret.pid && M.findPara(this.doc, st.bodyCaret.pid)) {
      this.caret = { ...st.bodyCaret };
      this.sel = this.collapsedSel();
    } else if (this.caret && !this.caret.pid && this.doc.body && this.doc.body[0]) {
      this.caret = { pid: this.doc.body[0].uid, off: 0 };
      this.sel = this.collapsedSel();
    }
    if (box && box.parentNode) box.parentNode.removeChild(box);
    if (st.bar && st.bar.parentNode) st.bar.parentNode.removeChild(st.bar);
    if (commit) { this.relayout(); this.autoSave(); }
    this.onStateChange && this.onStateChange({ hfEditing: null });
  }

  // 按原结构重建 runs：
  // - fresh 是编辑框还原出的完整「text + ptab」流（kdocs 模型：制表位是段落里的真实 run）；
  // - old 里的结构 run（img 浮动 logo / pagefield / 脚注引用等）按锚点原位插回。
  // 旧实现把全部新文字塞进首个 text 槽位，导致两段文字合并、ptab 相对顺序错乱——
  // 退出后「ZZH … [tab居中] 除冰防冰大纲」塌成一行，中间标题丢失。
  _hfRebuildRuns(old, fresh) {
    const freshFlow = (fresh || []).filter(r => r && r.t === 'text');
    const freshHasPtab = (fresh || []).some(r => r && r.t === 'ptab');
    // A) 编辑框来源：fresh 自带 ptab（三段编辑框还原）——以 fresh 的 text+ptab 流为准，
    //    仅把 old 里的结构 run（img/pagefield/脚注等）按锚点插回。
    if (freshHasPtab) {
      // pagefield/totalfield 现在由编辑框以只读原子节点往返，fresh 已按正确位置携带它们，
      // 归入「流」不再从 old 重复锚定插入；img 等真正的结构 run 仍按锚点原位插回。
      const isFlow = r => r.t === 'text' || r.t === 'ptab' || r.t === 'pagefield' || r.t === 'totalfield';
      const anchored = [];
      let flowIdx = 0;
      for (const r of old || []) {
        if (isFlow(r)) { flowIdx++; continue; }
        // 保持结构 run 的对象身份：imgSel.run 指向它，浅拷贝会让选中框/拖动立刻失效
        anchored.push({ idx: flowIdx, run: r });
      }
      const next = [];
      for (let i = 0; i <= (fresh || []).length; i++) {
        for (const a of anchored) if (a.idx === i) next.push(a.run);
        if (i < (fresh || []).length) next.push({ ...fresh[i] });
      }
      return next.length ? next : [M.newRun('')];
    }
    // B) 外部调用（弹窗/测试，fresh 为纯 text runs）——保留 old 的非文字结构 run
    //    （img + ptab + pagefield）原顺序，只把 text run 逐个回填到原 text 槽位。
    const next = [];
    let ti = 0;
    for (const r of old || []) {
      if (r.t === 'text') {
        if (ti < freshFlow.length) next.push({ ...freshFlow[ti++] });
      } else next.push(r);   // 结构 run 保持身份，imgSel.run 才能持续有效
    }
    // 新文字多于原 text 槽位：余下的追加到末尾（结构 run 之前由最后一个槽位吸收）
    while (ti < freshFlow.length) next.push({ ...freshFlow[ti++] });
    // old 无结构、且无 text 槽（空页眉）：直接给 fresh
    if (!next.length) return freshFlow.length ? freshFlow.map(r => ({ ...r })) : [M.newRun('')];
    return next;
  }

  // 页眉/页脚就地编辑态插入图片（顶部「插入图片」入口在 runCmd 放行到这里）。
  // 图片是 hfFloat 锚定浮动 run：不占文字流位置，插入后立即选中以复用正文图片浮动工具。
  hfInsertImage(dataURL, w, h) {
    const st = this._hfEdit;
    if (!st || !dataURL) return false;
    const kind = st.kind;
    const maxW = Math.max(80, Math.round(this.contentWidth() * 0.35));
    const maxH = 46;   // 页眉可视高度有限：过高会压住正文，按高度再收一次
    const scale = Math.min(1, maxW / Math.max(1, w || 100), maxH / Math.max(1, h || 60));
    const iw = Math.max(24, Math.round((w || 100) * scale));
    const ih = Math.max(16, Math.round((h || 60) * scale));
    this.pushUndo(this.snapshotOp(kind === 'header' ? '页眉插入图片' : '页脚插入图片'));
    // 节级 hf 配置常共享同一对象引用（导入的 docx 里多处 sectbreak.hf.header 指向同一对象），
    // 必须按对象身份去重，否则同一张图被插入十几次
    const targets = [];
    const pushCfg = (cfg) => { if (cfg && targets.indexOf(cfg) < 0) targets.push(cfg); };
    pushCfg(this.doc[kind]);
    for (const b of this.doc.body || []) if (b.type === 'sectbreak' && b.hf && b.hf[kind]) pushCfg(b.hf[kind]);
    if (this.doc.sectPr && this.doc.sectPr.hf && this.doc.sectPr.hf[kind]) pushCfg(this.doc.sectPr.hf[kind]);
    let others = 0;
    for (const cfg of targets) others += ((cfg && cfg.runs) || []).filter(r => r.t === 'img').length;
    const x = Math.max(0, this.contentWidth() - iw - 6 - (others % 3) * (iw + 10));
    const run = { t: 'img', src: dataURL, width: iw, height: ih,
      hfFloat: { x, y: -15, pageAbs: false } };
    const applied = [];
    for (const cfg of targets) {
      if (!cfg) continue;
      if (!cfg.runs || !cfg.runs.length) cfg.runs = [M.newRun('')];
      const r = { ...run, hfFloat: { ...run.hfFloat } };
      cfg.runs.push(r);
      cfg.show = true;
      delete cfg.text;
      applied.push(r);
    }
    this.imgSel = { pid: null, off: 0, run: applied[0] || run, hf: true, hfKind: kind };
    this.imgCrop = null;
    this.flatCache = null;
    this.relayout();
    this.autoSave();
    this.onStateChange();
    return true;
  }

  // 用带样式的 runs 整体替换 text runs；ptab / img / pagefield 等非文字 run 原位保留
  setHFRunsPreserve(kind, runs, withUndo, skipLayout) {
    const cfg = this.doc[kind] || {};
    const old = cfg.runs || [];
    // 保留编辑框还原出的 text + ptab + 页码域：它们的位置是权威的（尤其三段定位与页码域）。
    // 旧版只留 text 会让 _hfRebuildRuns 退回按 old 槽位猜结构，pagefield 与 ptab 随即错位。
    const fresh = (runs || []).filter(r => r &&
      (r.t === 'text' || r.t === 'ptab' || r.t === 'pagefield' || r.t === 'totalfield'));
    const sig = r => [r.text || '', !!r.bold, !!r.italic, !!r.underline, !!r.strike,
                      r.color || '', r.size || '', r.font || '', r.hl || ''].join('\u0001');
    const oldSig = old.filter(r => r.t === 'text' && r.text).map(sig).join('\u0002');
    const newSig = fresh.filter(r => r.t === 'text' && r.text).map(sig).join('\u0002');
    if (oldSig === newSig) return;
    if (withUndo) this.pushUndo(this.snapshotOp(kind === 'header' ? '页眉' : '页脚'));
    this.doc[kind] = { ...cfg, runs: this._hfRebuildRuns(old, fresh), show: true };
    delete this.doc[kind].text;
    // 节级 hf 覆盖会遮蔽全局配置：把新文本同步进各节覆盖（保留各节自身的结构 run），
    // 否则编辑写进 doc[kind] 后渲染仍取旧副本，用户看不到修改
    for (const b of this.doc.body || []) {
      const oc = b.type === 'sectbreak' && b.hf && b.hf[kind];
      if (oc) b.hf[kind] = { ...oc, runs: this._hfRebuildRuns(oc.runs || [], fresh), show: true };
    }
    const oc = this.doc.sectPr && this.doc.sectPr.hf && this.doc.sectPr.hf[kind];
    if (oc) this.doc.sectPr.hf[kind] = { ...oc, runs: this._hfRebuildRuns(oc.runs || [], fresh), show: true };
    this.flatCache = null;
    if (!skipLayout) this.relayout();
    if (withUndo) this.autoSave();
  }

  // 兼容旧调用：弹窗表单只改文字（会清掉原文字 run 的富文本格式）
  setHFTextPreserve(kind, text, withUndo, skipLayout) {
    this.setHFRunsPreserve(kind, [M.newRun(text)], withUndo, skipLayout);
  }

  // ---------- 页眉/页脚（兼容旧调用：只改文字） ----------
  editHeader(text) {
    this.setHFConfig('header', { show: true, text });
  }
  editFooter(text, pageNum) {
    const patch: any = { show: true };
    if (text !== undefined) patch.text = text;
    if (pageNum !== undefined) patch.pageNum = pageNum;
    this.setHFConfig('footer', patch);
  }

  // ---------- 状态同步 ----------
  syncState() { this.onStateChange(); }
  autoSave() {
    if (this._saveTimer) clearTimeout(this._saveTimer);
    this._saveTimer = setTimeout(() => this.onStateChange({ action: 'autosave' }), 800);
  }

  focusIME() { this.ime.focus({ preventScroll: true }); }
}

function sameRunStyle(a, b) {
  const s = b || {};
  return (!a.bold === !s.bold) && (!a.italic === !s.italic) && (!a.underline === !s.underline) &&
         (!a.strike === !s.strike) && a.color === (s.color || null) && a.size === (s.size || null) && a.font === (s.font || null) &&
         (a.hl || null) === (s.hl || null);
}
