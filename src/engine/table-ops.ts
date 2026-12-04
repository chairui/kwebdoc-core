// ============================================================
// 表格网格运算（纯函数，不碰 DOM / 测量）
// 参考 kdocs 的表格模型：内部按「网格坐标」操作，合并单元格占多维格
// ============================================================
import * as M from './model.ts';

// 构建网格：cells[r][c] = { cell, startRow, startCol, cont, rowIdx, colIdx } | null
// cont=true 表示该格被上方 rowSpan 单元格覆盖（无独立模型节点）
export function buildGrid(tb) {
  const nCols = tb.colWidths.length;
  const grid = [];
  const pending = new Array(nCols).fill(null); // { cell, startRow, startCol, remain }
  for (let r = 0; r < tb.rows.length; r++) {
    const row = tb.rows[r];
    grid[r] = new Array(nCols).fill(null);
    let ci = 0;
    for (let c = 0; c < nCols; ) {
      const p = pending[c];
      if (p) {
        grid[r][c] = { cell: p.cell, startRow: p.startRow, startCol: p.startCol, cont: true, rowIdx: r, colIdx: c };
        p.remain--;
        if (p.remain <= 0) pending[c] = null;
        c++;
        continue;
      }
      if (ci >= row.cells.length) { c++; continue; }
      const cell = row.cells[ci];
      const cs = cell.colSpan || 1, rs = cell.rowSpan || 1;
      for (let k = 0; k < cs && c + k < nCols; k++) {
        grid[r][c + k] = { cell, startRow: r, startCol: c, cont: false, rowIdx: r, colIdx: c + k };
        if (rs > 1) pending[c + k] = { cell, startRow: r, startCol: c, remain: rs - 1 };
      }
      c += cs; ci++;
    }
  }
  return grid;
}

// 取单元格的网格范围（右下角为开区间）
export function cellRect(tb, cell) {
  const grid = buildGrid(tb);
  for (let r = 0; r < grid.length; r++) {
    for (let c = 0; c < grid[r].length; c++) {
      const g = grid[r][c];
      if (g && g.cell === cell) {
        return {
          rowIdx: g.startRow,
          colIdx: g.startCol,
          rowSpan: cell.rowSpan || 1,
          colSpan: cell.colSpan || 1
        };
      }
    }
  }
  return null;
}

export function cellAt(tb, r, c) {
  const grid = buildGrid(tb);
  return (grid[r] && grid[r][c]) || null;
}

// 合并矩形区域（自动扩边把被部分覆盖的合并格完整纳入）
// 返回实际生效的范围或 null
export function mergeRange(tb, r0, c0, r1, c1) {
  const nCols = tb.colWidths.length;
  let a = Math.max(0, Math.min(r0, r1));
  let b = Math.min(tb.rows.length - 1, Math.max(r0, r1));
  let x = Math.max(0, Math.min(c0, c1));
  let y = Math.min(nCols - 1, Math.max(c0, c1));
  if (a === b && x === y) return null; // 单格无需合并

  let grid = buildGrid(tb);
  // 扩边：范围内若含跨出边界的合并格，把边界拉齐
  for (let guard = 0; guard < 20; guard++) {
    let changed = false;
    grid = buildGrid(tb);
    for (let r = a; r <= b && !changed; r++) {
      for (let c = x; c <= y && !changed; c++) {
        const g = grid[r] && grid[r][c];
        if (!g) continue;
        const endR = g.startRow + (g.cell.rowSpan || 1) - 1;
        const endC = g.startCol + (g.cell.colSpan || 1) - 1;
        if (g.startRow < a) { a = g.startRow; changed = true; }
        if (g.startCol < x) { x = g.startCol; changed = true; }
        if (endR > b) { b = Math.min(endR, tb.rows.length - 1); changed = true; }
        if (endC > y) { y = Math.min(endC, nCols - 1); changed = true; }
      }
    }
    if (!changed) break;
  }

  const anchor = grid[a] && grid[a][x];
  if (!anchor || anchor.cont) return null;
  const keep = anchor.cell;

  // 收集范围内除 anchor 外的所有单元格（唯一）
  const victims = new Set();
  for (let r = a; r <= b; r++) {
    for (let c = x; c <= y; c++) {
      const g = grid[r] && grid[r][c];
      if (g && g.cell !== keep) victims.add(g.cell);
    }
  }
  // 段落按行优先并入 anchor
  for (let r = a; r <= b; r++) {
    const row = tb.rows[r];
    for (const cell of row.cells) {
      if (!victims.has(cell)) continue;
      for (const p of cell.paras) keep.paras.push(p);
    }
    row.cells = row.cells.filter(cell => !victims.has(cell));
  }

  keep.colSpan = y - x + 1;
  let span = b - a + 1;
  // 区域内被完全吞并的空行删掉（anchor 所在行保留）
  for (let r = Math.min(b, tb.rows.length - 1); r > a; r--) {
    if (tb.rows[r] && tb.rows[r].cells.length === 0) { tb.rows.splice(r, 1); span--; }
  }
  keep.rowSpan = Math.max(1, span);
  return { r0: a, c0: x, r1: a + span - 1, c1: y };
}

// 拆分单元格：横纵均可（默认都拆）
export function splitCellAt(tb, rowIdx, colIdx) {
  const grid = buildGrid(tb);
  const g = grid[rowIdx] && grid[rowIdx][colIdx];
  if (!g) return false;
  const cell = g.cell;
  const cs = cell.colSpan || 1, rs = cell.rowSpan || 1;
  if (cs === 1 && rs === 1) return false;
  const startRow = g.startRow, startCol = g.startCol;
  const row = tb.rows[startRow];
  const idx = row.cells.indexOf(cell);
  if (cs > 1) {
    cell.colSpan = 1;
    const add = [];
    for (let i = 1; i < cs; i++) add.push(M.newCell(1, rs));
    row.cells.splice(idx + 1, 0, ...add);
  }
  if (rs > 1) {
    cell.rowSpan = 1;
    for (let r = startRow + 1; r < startRow + rs && r < tb.rows.length; r++) {
      const rr = tb.rows[r];
      const rg = buildGrid(tb)[r];
      // 找该行中起始列 >= startCol 的第一个单元格，插到它前面
      let insertAt = rr.cells.length;
      for (let c = 0; c < rr.cells.length; c++) {
        const rr2 = cellRect(tb, rr.cells[c]);
        if (rr2 && rr2.colIdx >= startCol + cs) { insertAt = c; break; }
      }
      rr.cells.splice(insertAt, 0, M.newCell(cs, 1));
    }
  }
  return true;
}

// 在指定网格列右侧插入一列；跨列单元格自动扩 colSpan（与 Editor.insertTableCol 同口径）
function insertGridCol(tb, at, width) {
  const nCols = tb.colWidths.length;
  const pending = new Array(nCols).fill(0);
  for (const row of tb.rows) {
    const next = [];
    let ci = 0, c = 0, placed = false;
    while (ci < row.cells.length || c < nCols) {
      if (c >= nCols) { next.push(row.cells[ci++]); continue; }
      if (pending[c] > 0) { pending[c]--; c++; continue; }
      if (ci >= row.cells.length) { c++; continue; }
      const cell = row.cells[ci];
      const cs = cell.colSpan || 1, rs = cell.rowSpan || 1;
      if (rs > 1) for (let k = 0; k < cs && c + k < nCols; k++) pending[c + k] = rs - 1;
      if (!placed && at === c) { next.push(M.newCell(1)); placed = true; }
      else if (!placed && at > c && at < c + cs) { cell.colSpan = cs + 1; placed = true; }
      next.push(cell);
      c += cs; ci++;
    }
    if (!placed) next.push(M.newCell(1));
    row.cells = next;
  }
  tb.colWidths.splice(Math.min(at, tb.colWidths.length), 0, width);
}

// 拆分单元格：把 (rowIdx,colIdx) 处的单元格拆成 rows × cols 个。
// kdocs/Word 语义：列拆分会给整表增加列，行拆分会给整表增加行；
// 已合并的单元格先还原再拆。局部工具函数，供 Editor.splitCellInto 调用。
export function splitCellInto(tb, rowIdx, colIdx, rows, cols) {
  rows = Math.max(1, Math.min(9, Math.floor(Number(rows) || 1)));
  cols = Math.max(1, Math.min(9, Math.floor(Number(cols) || 1)));
  if (rows === 1 && cols === 1) return false;
  let g = (buildGrid(tb)[rowIdx] || [])[colIdx];
  if (!g || g.cont) return false;
  if ((g.cell.colSpan || 1) > 1 || (g.cell.rowSpan || 1) > 1) {
    if (!splitCellAt(tb, rowIdx, colIdx)) return false;
    g = (buildGrid(tb)[rowIdx] || [])[colIdx];
    if (!g || g.cont) return false;
  }
  const r0 = g.startRow, c0 = g.startCol;

  // 列：原列宽按比例拆给 cols 列，其它行的跨列格由 insertGridCol 自动扩边
  const baseW = tb.colWidths[c0] || 80;
  const part = Math.max(24, Math.floor(baseW / cols));
  for (let k = 1; k < cols; k++) insertGridCol(tb, c0 + k, part);
  tb.colWidths[c0] = part;
  tb.colWidths[c0 + cols - 1] = Math.max(24, baseW - part * (cols - 1));

  // 行：目标格纵向跨 rows 行，中间插入的行跳过被 rowSpan 覆盖的列
  const cell = ((buildGrid(tb)[r0] || [])[c0] || {}).cell;
  if (!cell) return false;
  cell.rowSpan = rows;
  for (let k = 1; k < rows; k++) {
    const at = r0 + k;
    const nCols = tb.colWidths.length;
    const pending = new Array(nCols).fill(0);
    for (let ri = 0; ri < at && ri < tb.rows.length; ri++) {
      const row = tb.rows[ri];
      let ci = 0, c = 0;
      while (c < nCols && ci < row.cells.length) {
        if (pending[c] > 0) { pending[c]--; c++; continue; }
        const cl = row.cells[ci];
        const cs = cl.colSpan || 1, rs = cl.rowSpan || 1;
        if (rs > 1) for (let q = 0; q < cs && c + q < nCols; q++) pending[c + q] = rs - 1;
        c += cs; ci++;
      }
      while (c < nCols && pending[c] > 0) { pending[c]--; c++; }
    }
    const cells = [];
    for (let c = 0; c < nCols; c++) if (pending[c] <= 0) cells.push(M.newCell(1));
    tb.rows.splice(at, 0, { cells: cells.length ? cells : [M.newCell(1)] });
  }
  return true;
}

// 平均分布列宽（区间 [c0, c1]，默认全表）
export function distributeColumns(tb, c0 = 0, c1 = tb.colWidths.length - 1) {
  const a = Math.min(c0, c1), b = Math.max(c0, c1);
  let total = 0;
  for (let k = a; k <= b; k++) total += tb.colWidths[k] || 0;
  const n = b - a + 1;
  if (n <= 1) return false;
  const each = Math.floor(total / n);
  for (let k = a; k <= b; k++) tb.colWidths[k] = each;
  tb.colWidths[b] += total - each * n;
  return true;
}

// 表格宽度适应版心：左缘贴版心左缘（清除 docx tblInd 带来的 tb.indLeftPx），
// 右缘贴版心右缘（列宽等比缩放至 contentW）。
export function fitTableWidth(tb, contentW) {
  const total = tb.colWidths.reduce((s, w) => s + w, 0);
  if (!total) return false;
  tb.indLeftPx = 0;
  const k = contentW / total;
  let acc = 0;
  tb.colWidths = tb.colWidths.map((w, i) => {
    if (i === tb.colWidths.length - 1) return Math.max(24, Math.round(contentW - acc));
    const nw = Math.max(24, Math.round(w * k));
    acc += nw;
    return nw;
  });
  return true;
}

// 固定某列宽度后，把超出版心的部分从其它列等比压缩（列宽自适应时用）
export function shrinkOthersToFit(tb, contentW, fixedCol) {
  const total = tb.colWidths.reduce((s, w) => s + w, 0);
  if (total <= contentW) return false;
  const fixed = tb.colWidths[fixedCol] || 0;
  const others = tb.colWidths.length - 1;
  const need = Math.max(others * 24, contentW - fixed);
  let othersTotal = total - fixed;
  if (others <= 0 || othersTotal <= need) {
    // 已无可压缩空间：整体缩放兜底
    return fitTableWidth(tb, contentW);
  }
  const k = need / othersTotal;
  let acc = 0;
  tb.colWidths = tb.colWidths.map((w, i) => {
    if (i === fixedCol) { acc += w; return w; }
    const nw = Math.max(24, Math.round(w * k));
    acc += nw;
    return nw;
  });
  return true;
}
