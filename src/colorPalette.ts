// ============================================================
// kdocs/Word 主题调色板 —— 字体颜色（Toolbar.vue）与分割线颜色
// （页眉/页脚就地编辑浮动条）共用的同一份色板，改一处两处生效
// ============================================================
function mix(hex, k, lighter) {
  const n = parseInt(hex, 16)
  const r = (n >> 16) & 255, g = (n >> 8) & 255, b = n & 255
  const t = lighter ? 255 : 0
  const f = (v) => Math.round(v + (t - v) * k).toString(16).padStart(2, '0').toUpperCase()
  return f(r) + f(g) + f(b)
}
const THEME_BASES = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D32', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47']
const GRAY_LIGHT = ['FFFFFF', 'F2F2F2', 'D9D9D9', 'AFAFAF', '808080', '595959']
const GRAY_DARK = ['000000', '262626', '3B3B3B', '595959', '7F7F7F', 'A6A6A6']

// 6 行 × 10 列：白/黑两列为灰阶，其余为基础色的明暗渐变
export const themeRows = (() => {
  const rows = Array.from({ length: 6 }, () => [])
  for (let c = 0; c < THEME_BASES.length; c++) {
    const base = THEME_BASES[c]
    let col
    if (c === 0) col = GRAY_LIGHT
    else if (c === 1) col = GRAY_DARK
    else col = [base, mix(base, 0.8, true), mix(base, 0.6, true), mix(base, 0.4, true), mix(base, 0.25, false), mix(base, 0.5, false)]
    for (let r = 0; r < 6; r++) rows[r].push(col[r])
  }
  return rows
})()

export const STD_COLORS = ['C00000', 'FF0000', 'FFC000', 'FFFF00', '92D050', '00B050', '00B0F0', '0070C0', '002060', '7030A0']

// 分割线默认色（render.js drawHFDivider 的 borderColor 回退值一致）
export const DEFAULT_LINE_COLOR = '#999999'
