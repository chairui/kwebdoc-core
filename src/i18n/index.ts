import { BUILTIN_MESSAGES } from './messages.ts'

const MENU_LABELS = {
  'zh-CN': {
    'menu.save': '保存', 'menu.import': '导入 docx', 'menu.export': '导出 docx',
    'menu.undo': '撤销', 'menu.redo': '重做', 'menu.formatPainter': '格式刷', 'menu.clearFormat': '清除格式',
    'menu.bold': '加粗', 'menu.italic': '斜体', 'menu.underline': '下划线', 'menu.strike': '删除线',
    'menu.font': '字体', 'menu.size': '字号', 'menu.fontSizeInc': '增大字号', 'menu.fontSizeDec': '减小字号',
    'menu.color': '字体颜色', 'menu.highlight': '突出显示', 'menu.heading': '段落样式',
    'menu.bullet': '项目符号', 'menu.numbering': '编号', 'menu.autoNumbering': '输入时应用自动编号',
    'menu.lineSpacing': '行间距', 'menu.alignLeft': '左对齐', 'menu.alignCenter': '居中对齐',
    'menu.alignRight': '右对齐', 'menu.alignJustify': '两端对齐',
    'menu.indentInc': '增加缩进', 'menu.indentDec': '减少缩进',
    'menu.image': '插入图片', 'menu.table': '插入表格', 'menu.pageBreak': '分页符',
    'menu.sectionBreak': '分节符', 'menu.header': '页眉', 'menu.footer': '页脚', 'menu.pageNumber': '页码设置',
    'menu.find': '查找替换', 'menu.replace': '替换', 'menu.outline': '大纲面板',
    'menu.zoomIn': '放大', 'menu.zoomOut': '缩小',
    'menu.tableRowAbove': '在上方插入行', 'menu.tableRowBelow': '在下方插入行',
    'menu.tableColLeft': '在左侧插入列', 'menu.tableColRight': '在右侧插入列',
    'menu.tableDelRow': '删除行', 'menu.tableDelCol': '删除列', 'menu.tableDel': '删除表格',
    'menu.tableMerge': '合并单元格', 'menu.tableSplit': '拆分单元格',
    'menu.tableAlign': '水平对齐', 'menu.tableVAlign': '垂直对齐', 'menu.tableShade': '底纹',
    'menu.tableDistribute': '平均分布列宽', 'menu.tableFit': '适应页面宽度',
    'menu.tableSelectRow': '选择行', 'menu.tableSelectCol': '选择列', 'menu.tableSelectAll': '选择整个表格',
    'menu.imgReplace': '替换图片', 'menu.imgRotate': '旋转', 'menu.imgDelete': '删除图片',
    'menu.imgSize': '图片大小', 'menu.imgAlign': '对齐方式', 'menu.imgWrap': '文字环绕',
    'menu.imgCompress': '压缩图片', 'menu.imgCrop': '裁剪', 'menu.imgCropApply': '完成裁剪', 'menu.imgCropCancel': '取消裁剪',
  },
  'en-US': {
    'menu.save': 'Save', 'menu.import': 'Import docx', 'menu.export': 'Export docx',
    'menu.undo': 'Undo', 'menu.redo': 'Redo', 'menu.formatPainter': 'Format painter', 'menu.clearFormat': 'Clear formatting',
    'menu.bold': 'Bold', 'menu.italic': 'Italic', 'menu.underline': 'Underline', 'menu.strike': 'Strikethrough',
    'menu.font': 'Font', 'menu.size': 'Font size', 'menu.fontSizeInc': 'Increase font size', 'menu.fontSizeDec': 'Decrease font size',
    'menu.color': 'Font color', 'menu.highlight': 'Highlight', 'menu.heading': 'Paragraph style',
    'menu.bullet': 'Bullets', 'menu.numbering': 'Numbering', 'menu.autoNumbering': 'Apply automatic numbering',
    'menu.lineSpacing': 'Line spacing', 'menu.alignLeft': 'Align left', 'menu.alignCenter': 'Align center',
    'menu.alignRight': 'Align right', 'menu.alignJustify': 'Justify',
    'menu.indentInc': 'Increase indent', 'menu.indentDec': 'Decrease indent',
    'menu.image': 'Insert image', 'menu.table': 'Insert table', 'menu.pageBreak': 'Page break',
    'menu.sectionBreak': 'Section break', 'menu.header': 'Header', 'menu.footer': 'Footer', 'menu.pageNumber': 'Page number',
    'menu.find': 'Find and replace', 'menu.replace': 'Replace', 'menu.outline': 'Outline panel',
    'menu.zoomIn': 'Zoom in', 'menu.zoomOut': 'Zoom out',
    'menu.tableRowAbove': 'Insert row above', 'menu.tableRowBelow': 'Insert row below',
    'menu.tableColLeft': 'Insert column left', 'menu.tableColRight': 'Insert column right',
    'menu.tableDelRow': 'Delete row', 'menu.tableDelCol': 'Delete column', 'menu.tableDel': 'Delete table',
    'menu.tableMerge': 'Merge cells', 'menu.tableSplit': 'Split cells',
    'menu.tableAlign': 'Horizontal alignment', 'menu.tableVAlign': 'Vertical alignment', 'menu.tableShade': 'Shading',
    'menu.tableDistribute': 'Distribute columns', 'menu.tableFit': 'Fit to page width',
    'menu.tableSelectRow': 'Select row', 'menu.tableSelectCol': 'Select column', 'menu.tableSelectAll': 'Select table',
    'menu.imgReplace': 'Replace image', 'menu.imgRotate': 'Rotate', 'menu.imgDelete': 'Delete image',
    'menu.imgSize': 'Image size', 'menu.imgAlign': 'Alignment', 'menu.imgWrap': 'Text wrapping',
    'menu.imgCompress': 'Compress image', 'menu.imgCrop': 'Crop', 'menu.imgCropApply': 'Apply crop', 'menu.imgCropCancel': 'Cancel crop',
  },
}

export function createI18n(language = 'zh-CN', overrides = {}) {
  let lang = language
  const extra = overrides && typeof overrides === 'object' ? overrides : {}

  function dictionary(locale) {
    return {
      ...(BUILTIN_MESSAGES[locale] || {}),
      ...(MENU_LABELS[locale] || {}),
      ...(extra[locale] || {}),
    }
  }

  function t(key: any, params?: any) {
    const text = dictionary(lang)[key] ?? dictionary('zh-CN')[key] ?? key
    if (!params) return text
    return String(text).replace(/\{(\w+)\}/g, (m, name) => (name in params ? String(params[name]) : m))
  }

  function setLocale(next) {
    if (typeof next === 'string' && next) lang = next
    return lang
  }

  function getLocale() { return lang }
  function getMessages(locale) { return dictionary(locale || lang) }

  return { t, setLocale, getLocale, getMessages }
}
