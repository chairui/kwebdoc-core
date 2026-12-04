// @kwebdoc/core 公共入口
export { createKwebDoc } from './createKwebDoc.ts'

export {
  defaultDoc, newDoc, newPara, newRun, newTable, newCell,
  serialize, deserialize, cloneDoc, docStats, findPara, paraText, flatParas,
  isParaBlock, PAGE_PRESETS,
} from './engine/model.ts'

export { themeRows, STD_COLORS, DEFAULT_LINE_COLOR } from './colorPalette.ts'
export {
  KD_BULLETS, KD_PAGE_BREAK, KD_SECTION_BREAK,
  KD_FONT_SIZE_INC, KD_FONT_SIZE_DEC, KD_TABLE_DISTRIBUTE_COL,
} from './data/kdocsIcons.ts'

export { Editor, FONT_SIZE_STEPS, stepFontSizeValue } from './engine/editor.ts'
export { Renderer, PAGE_W, PAGE_H, hitTest } from './engine/render.ts'
export { layoutDocument, measureText, clearMeasureCache } from './engine/layout.ts'
export { importDocx, exportDocx, buildDocxBlob } from './io.ts'
export {
  fetchDocxFile, postDocxAttachment, readIntegrationParams, attachmentName,
  DOCUMENT_URL_QUERY_KEYS, SAVE_CALLBACK_QUERY_KEY,
} from './integration.ts'
export { findAll, FIND_OPTIONS_DEFAULT } from './engine/find.ts'
export { NUMBERING_STYLES, NUMBERING_BY_ID, DEFAULT_NUMBERING, computeNumbering } from './engine/numbering.ts'
export { buildGrid, cellAt, mergeRange, splitCellAt, splitCellInto, distributeColumns } from './engine/table-ops.ts'

export { createInitialState, applyStatePatch } from './state.ts'
export { createEmitter } from './events.ts'
export {
  DEFAULT_CONFIG, READONLY_ALLOW, normalizeConfig,
  isMenuVisible, isMenuEnabled, isCommandAllowed,
} from './config.ts'
export { MENU_REGISTRY, MENU_BY_ID } from './menu-registry.ts'
export { createI18n } from './i18n/index.ts'
export { BUILTIN_MESSAGES } from './i18n/messages.ts'
