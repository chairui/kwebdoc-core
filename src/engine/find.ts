// ============================================================
// 查找 / 替换 —— 纯逻辑层
// 与 kdocs 面板一致：区分大小写 / 全字匹配 / 使用通配符 / 忽略全半角
// 匹配位置以 paraText 的字符偏移表示，与编辑器 setSel / deleteInPara 同口径
// ============================================================
import * as M from './model.ts';

export const FIND_OPTIONS_DEFAULT = {
  caseSensitive: false,
  wholeWord: false,
  wildcard: false,
  ignoreWidth: false,
};

const MAX_MATCHES = 5000;

// 全角 → 半角：逐字符一对一转换，保证归一化前后字符偏移不变
function normalizeOne(ch) {
  const c = ch.charCodeAt(0);
  if (c >= 0xFF01 && c <= 0xFF5E) return String.fromCharCode(c - 0xFEE0);
  if (c === 0x3000) return ' ';
  return ch;
}
export function normalizeText(text, opts) {
  let s = String(text == null ? '' : text);
  if (opts && opts.ignoreWidth) s = Array.from(s).map(normalizeOne).join('');
  return s;
}

function escapeRegExp(s) { return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); }

// 精确 / 模糊（顺序包含）两种模式；通配符开启时 * ? 作为 glob 元字符
export function buildPattern(query, opts, mode) {
  let src;
  if (opts && opts.wildcard) {
    src = Array.from(query).map(ch => {
      if (ch === '*') return '[\\s\\S]*?';
      if (ch === '?') return '[\\s\\S]?';
      return escapeRegExp(normalizeText(ch, opts));
    }).join('');
  } else if (mode === 'fuzzy') {
    // 模糊查找：查询字符按顺序出现即可（中间允许任意内容）
    src = Array.from(query).filter((ch: any) => ch.trim()).map(ch => escapeRegExp(normalizeText(ch, opts))).join('[\\s\\S]*?');
  } else {
    src = escapeRegExp(normalizeText(query, opts));
  }
  const flags = 'g' + ((opts && opts.caseSensitive) ? '' : 'i');
  try { return new RegExp(src, flags); } catch (e) { return null; }
}

const WORD_CHAR = /[\p{L}\p{N}_]/u;
function isWordChar(ch) { return !!ch && WORD_CHAR.test(ch); }

// 预览：结果项文本区约 25 个汉字，命中词必须完整落在可见区内。
// 取命中前 10 / 后 8 字，总长约 20 字；命中词靠前时多留后文，靠后时多留前文。
const PREVIEW_CONTEXT = { before: 10, after: 8 };
export function matchPreview(raw, start, end) {
  const hitLen = Math.max(1, end - start);
  const room = Math.max(0, PREVIEW_CONTEXT.before + PREVIEW_CONTEXT.after + 2 - hitLen);
  let nb = PREVIEW_CONTEXT.before, na = PREVIEW_CONTEXT.after;
  // 正文不足时把额度让给另一侧，保证命中词两侧都有上下文且总长可控
  if (start < nb) na += nb - start;
  if (raw.length - end < na) nb += na - (raw.length - end);
  const a = Math.max(0, start - nb);
  const b = Math.min(raw.length, end + na);
  return {
    before: (a > 0 ? '…' : '') + raw.slice(a, start),
    hit: raw.slice(start, end),
    after: raw.slice(end, b) + (b < raw.length ? '…' : ''),
  };
}

/**
 * 在整篇文档查找，返回 [{pid, start, end, text, paraText, preview}]
 * pid 为段落 uid；非正文段落（表格单元格）同样收录（flatParas 自然覆盖）
 */
export function findAll(doc, query, opts = FIND_OPTIONS_DEFAULT, mode = 'exact') {
  if (!doc || !query) return [];
  const re = buildPattern(query, opts, mode);
  if (!re) return [];
  const out = [];
  for (const { para } of M.flatParas(doc, false)) {
    if (!para || !para.uid || !para.runs) continue;
    const raw = M.paraText(para);
    if (!raw) continue;
    const norm = normalizeText(raw, opts);
    re.lastIndex = 0;
    let m;
    while ((m = re.exec(norm)) !== null) {
      const start = m.index, end = start + m[0].length;
      if (end <= start) { re.lastIndex++; continue; }
      if (opts && opts.wholeWord) {
        const prev = norm[start - 1], next = norm[end];
        if (isWordChar(prev) || isWordChar(next)) continue;
      }
      out.push({
        pid: para.uid,
        start,
        end,
        text: raw.slice(start, end),
        paraText: raw,
        preview: matchPreview(raw, start, end),
      });
      if (out.length >= MAX_MATCHES) return out;
    }
  }
  return out;
}
