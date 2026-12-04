// ============================================================
// kdocs 预设编号：样式定义、编号文本生成与列表计数
// 与项目符号一样，编号只作为行附着标记，不进入 runs（光标/选区偏移保持纯文本口径）
// ============================================================
import { isParaBlock, paraText } from './model.ts';

const CN_DIGITS = ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九'];
function cnNumber(n) {
  n = Math.max(1, n | 0);
  if (n < 10) return CN_DIGITS[n];
  if (n < 20) return '十' + (n % 10 ? CN_DIGITS[n % 10] : '');
  if (n < 100) return CN_DIGITS[Math.floor(n / 10)] + '十' + (n % 10 ? CN_DIGITS[n % 10] : '');
  return String(n);
}

function alphaNumber(n) {
  let s = '';
  n = Math.max(1, n | 0);
  while (n > 0) { n--; s = String.fromCharCode(97 + (n % 26)) + s; n = Math.floor(n / 26); }
  return s;
}

function romanNumber(n) {
  const table = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'],
    [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
  let out = '';
  n = Math.max(1, n | 0);
  for (const [v, s] of table) while (n >= Number(v)) { out += s; n -= Number(v); }
  return out;
}

function circledNumber(n) {
  if (n >= 1 && n <= 20) return String.fromCharCode(0x2460 + n - 1);
  if (n >= 21 && n <= 35) return String.fromCharCode(0x2474 + n - 21);
  return '(' + n + ')';
}

// 编号项的显示格式（levels 与 word 一一对应；word 用于 docx numbering.xml 往返）
export const NUMBERING_STYLES = [
  {
    id: 'mixed', label: '1.(1).①.', preview: ['1.', '(1)', '①'],
    levels: ['decimalDot', 'parenDecimal', 'circled'],
    word: [
      { fmt: 'decimal', text: '%1.' },
      { fmt: 'decimal', text: '(%2)' },
      { fmt: 'decimalEnclosedCircle', text: '%3' },
    ],
  },
  {
    // kdocs id 6：公文多级编号（nfc=28，编号后接全角空格），层级缩进更宽
    id: 'decimalMulti', label: '公文多级编号（全角空格）', preview: ['1.', '1.1.', '1.1.1.'],
    levels: ['multiDecimal', 'multiDecimal', 'multiDecimal'], indent: 14, suffix: '\u3000',
    word: [
      { fmt: 'decimal', text: '%1.\u3000' },
      { fmt: 'decimal', text: '%1.%2.\u3000' },
      { fmt: 'decimal', text: '%1.%2.%3.\u3000' },
    ],
  },
  {
    // kdocs id 5：普通多级编号（nfc=0，编号后仅普通间隔），层级缩进较窄
    id: 'decimalMultiAlt', label: '多级编号（普通空格）', preview: ['1.', '1.1.', '1.1.1.'],
    levels: ['multiDecimal', 'multiDecimal', 'multiDecimal'], indent: 8,
    word: [
      { fmt: 'decimal', text: '%1.' },
      { fmt: 'decimal', text: '%1.%2.' },
      { fmt: 'decimal', text: '%1.%2.%3.' },
    ],
  },
  {
    id: 'circledMixed', label: '① 1) a.', preview: ['①', '1)', 'a.'],
    levels: ['circled', 'rightParenDecimal', 'lowerAlphaDot'],
    word: [
      { fmt: 'decimalEnclosedCircle', text: '%1' },
      { fmt: 'decimal', text: '%2)' },
      { fmt: 'lowerLetter', text: '%3.' },
    ],
  },
  {
    // kdocs id 1 / galleryType 2：单级编号，三种格式按段落轮换（一、→1.→(1)→二、…）
    id: 'cnDecimalParen', label: '单级编号（一、/1./(1) 轮换）', preview: ['一、', '1.', '(1)'],
    cycle: true, levels: ['cnDot', 'decimalDot', 'parenDecimal'],
    word: [
      { fmt: 'chineseCounting', text: '%1、' },
      { fmt: 'decimal', text: '%1.' },
      { fmt: 'decimal', text: '(%1)' },
    ],
  },
  {
    id: 'parenMixed', label: '(1) ① 1)', preview: ['(1)', '①', '1)'],
    levels: ['parenDecimal', 'circled', 'rightParenDecimal'],
    word: [
      { fmt: 'decimal', text: '(%1)' },
      { fmt: 'decimalEnclosedCircle', text: '%2' },
      { fmt: 'decimal', text: '%3)' },
    ],
  },
  {
    id: 'cnParenMixed', label: '(一) 1. (1)', preview: ['(一)', '1.', '(1)'],
    levels: ['parenCn', 'decimalDot', 'parenDecimal'],
    word: [
      { fmt: 'chineseCounting', text: '(%1)' },
      { fmt: 'decimal', text: '%2.' },
      { fmt: 'decimal', text: '(%3)' },
    ],
  },
  {
    id: 'rightParenAlpha', label: '1) a. a)', preview: ['1)', 'a.', 'a)'],
    levels: ['rightParenDecimal', 'lowerAlphaDot', 'lowerAlphaParen'],
    word: [
      { fmt: 'decimal', text: '%1)' },
      { fmt: 'lowerLetter', text: '%2.' },
      { fmt: 'lowerLetter', text: '%3)' },
    ],
  },
  {
    // 外部 docx（sample.docx）常见：一级 1. / 二级 a. / 三级 i.（decimal→lowerLetter→lowerRoman）
    id: 'decimalAlphaRoman', label: '1. a. i.', preview: ['1.', 'a.', 'i.'], internal: true,
    levels: ['decimalDot', 'lowerAlphaDot', 'lowerRomanDot'],
    word: [
      { fmt: 'decimal', text: '%1.' },
      { fmt: 'lowerLetter', text: '%2.' },
      { fmt: 'lowerRoman', text: '%3.' },
    ],
  },
  {
    // 外部 docx 单级小写罗马编号（sample.docx 的 lowerRoman abstract）
    id: 'lowerRomanSingle', label: 'i. a. i.', preview: ['i.', 'a.', 'i.'], internal: true,
    levels: ['lowerRomanDot', 'lowerAlphaDot', 'lowerRomanDot'],
    word: [
      { fmt: 'lowerRoman', text: '%1.' },
      { fmt: 'lowerLetter', text: '%2.' },
      { fmt: 'lowerRoman', text: '%3.' },
    ],
  },
  {
    id: 'alphaMixed', label: 'a. a) i.', preview: ['a.', 'a)', 'i.'],
    levels: ['lowerAlphaDot', 'lowerAlphaParen', 'lowerRomanDot'],
    word: [
      { fmt: 'lowerLetter', text: '%1.' },
      { fmt: 'lowerLetter', text: '%2)' },
      { fmt: 'lowerRoman', text: '%3.' },
    ],
  },
  {
    // kdocs id 1 / galleryType 3：多级编号，层级切换格式（一、→(一)→1.）
    id: 'cnMulti', label: '多级编号（一、/(一)/1.）', preview: ['一、', '(一)', '1.'],
    levels: ['cnDot', 'parenCn', 'decimalDot'],
    word: [
      { fmt: 'chineseCounting', text: '%1、' },
      { fmt: 'chineseCounting', text: '(%2)' },
      { fmt: 'decimal', text: '%3.' },
    ],
  },
];

export const NUMBERING_BY_ID = Object.fromEntries(NUMBERING_STYLES.map(s => [s.id, s]));
export const DEFAULT_NUMBERING = 'mixed';

export function formatNumberItem(kind, n, counters, level) {
  switch (kind) {
    case 'decimalDot': return n + '.';
    case 'parenDecimal': return '(' + n + ')';
    case 'circled': return circledNumber(n);
    case 'rightParenDecimal': return n + ')';
    case 'lowerAlphaDot': return alphaNumber(n) + '.';
    case 'lowerAlphaParen': return alphaNumber(n) + ')';
    case 'lowerRomanDot': return romanNumber(n) + '.';
    case 'cnDot': return cnNumber(n) + '、';
    case 'parenCn': return '(' + cnNumber(n) + ')';
    case 'multiDecimal': return counters.slice(0, level + 1).join('.') + '.';
    default: return n + '.';
  }
}

export function formatNumberingText(styleId, level, counters) {
  const st = NUMBERING_BY_ID[styleId] || NUMBERING_BY_ID[DEFAULT_NUMBERING];
  const lv = Math.max(0, Math.min(level || 0, st.levels.length - 1));
  return formatNumberItem(st.levels[lv], counters[lv] || 1, counters, lv) + (st.suffix || '');
}

// 连续同样式段落属于同一列表；换样式 / 非编号段 / 分节分页均重置计数
export function computeNumbering(blocks) {
  let lastKey = null;
  let counters = [];
  let seq = 0;
  for (const b of blocks || []) {
    if (!isParaBlock(b)) { lastKey = null; continue; }
    const np = b.numPr;
    const st = np && NUMBERING_BY_ID[np.style];
    if (!st) { delete b._numText; delete b._numLevel; lastKey = null; continue; }
    const key = np.style + '|' + (np.listId || '');
    if (key !== lastKey) { counters = []; seq = 0; lastKey = key; }
    // 单级编号（kdocs galleryType 2）：三种格式按段落轮换，各自维护计数，不按 Tab 层级切换
    if (st.cycle) {
      const lv = seq % st.levels.length;
      counters[lv] = (counters[lv] || 0) + 1;
      b._numText = formatNumberItem(st.levels[lv], counters[lv], counters, lv) + (st.suffix || '');
      b._numLevel = lv;
      seq++;
      continue;
    }
    const lv = Math.max(0, Math.min(np.level != null ? np.level : (np.ilvl || 0), st.levels.length - 1));
    counters[lv] = (counters[lv] || 0) + 1;
    for (let i = lv + 1; i < st.levels.length; i++) counters[i] = 0;
    b._numText = formatNumberingText(np.style, lv, counters);
    b._numLevel = lv;
  }
}

// docx 导入：按 numbering.xml 的 numFmt / lvlText 签名反查预设样式
// lvlText 里的层级占位符（%1/%2/%3）归一化后再比对：本预设二三级已改为引用各自计数
// （%2/%3，与编辑器渲染一致），而历史版本一律写 %1。归一化后新旧导出的 docx 都能反查到同一预设。
function levelSignature(levels) {
  return levels.map(l => [l.fmt || '', normLvlText(l.text), l.suff || 'tab'].join('|')).join('||');
}
function normLvlText(t) {
  return String(t || '').replace(/%\d+/g, '%N');
}
const STYLE_SIGNATURES = NUMBERING_STYLES.map(s => ({ id: s.id, sig: levelSignature(s.word) }));

export function inferNumberingStyle(levels) {
  if (!levels || !levels.length) return null;
  // 预设只定义 3 级；外部 docx（Word 2008 sample 等）常完整写出 9 级 lvl。
  // 只取前 3 级比对，避免因级别数量不同而整体匹配失败。
  const head = levels.slice(0, 3);
  const sig = levelSignature(head);
  const exact = STYLE_SIGNATURES.find(s => s.sig === sig);
  if (exact) return exact.id;
  // 外部 docx 常见写法：忽略 suff / 层级数量差异，按格式与文本模板匹配
  const loose = head.map(l => [l.fmt || '', l.text || ''].join('|')).join('||');
  const hit = STYLE_SIGNATURES.find(s => s.sig.split('||').slice(0, head.length)
    .map((x, i) => x.split('|').slice(0, 2).join('|')).join('||') === loose);
  return hit ? hit.id : null;
}
