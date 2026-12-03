// 合同模板库模型：移植自合同管理平台的 contractTemplate.js，
// 覆盖模板字段表格解析、区域字段同步、变量回填与提交时红字清理。

import { normalizeRegions } from '../../../shared/regions.js'

const WORDPROCESSING_NAMESPACE = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

/** 校验模板表格结构，只读取约定的字段、默认值和区域类型。 */
export function parseTemplateRows(rows) {
  if (rows[0]?.[0] !== '字段' || rows[0]?.[1] !== '默认值' || rows[0]?.[2] !== '区域类型') {
    throw new Error('模板首行须为：字段、默认值、区域类型')
  }
  const fields = rows.slice(1).filter(row => row[0]).map(row => ({
    prop: String(row[0]).trim(),
    value: String(row[1] ?? ''),
    locked: row[2] === '核心条款',
  }))
  if (!fields.length) throw new Error('模板中没有可读取的字段')
  if (new Set(fields.map(field => field.prop)).size !== fields.length) throw new Error('模板字段不能重复')
  return fields
}

/** 读取 DOCX 中的字段表格，按原始 XML 提取文字，避免分页影响字段完整性。 */
export async function readContractTemplate(file, fileName) {
  if (!/\.docx$/i.test(fileName)) throw new Error('模板文件仅支持 DOCX 格式')
  const { parseAsync } = await import('docx-preview')
  const doc = await parseAsync(file, { keepOrigin: true })
  const tables = Array.from(doc.documentPart._xmlDocument.getElementsByTagNameNS(WORDPROCESSING_NAMESPACE, 'tbl'))
  const tableRows = tables.map(table => Array.from(table.getElementsByTagNameNS(WORDPROCESSING_NAMESPACE, 'tr'), row =>
    Array.from(row.getElementsByTagNameNS(WORDPROCESSING_NAMESPACE, 'tc'), cell =>
      Array.from(cell.getElementsByTagNameNS(WORDPROCESSING_NAMESPACE, 'p'), paragraph =>
        Array.from(paragraph.getElementsByTagNameNS(WORDPROCESSING_NAMESPACE, 't'), text => text.textContent).join('')).join('\n').trim())))
  const rows = tableRows.find(items => items[0]?.[0] === '字段')
  if (!rows) throw new Error('DOCX 中须包含字段、默认值、区域类型表格')
  return parseTemplateRows(rows)
}

/** 判断 DOCX 六位 RGB 字体颜色是否属于红色。 */
export function isRedFontColor(value) {
  if (/^(red|darkred|lightred)$/i.test(value)) return true
  const hex = String(value || '').replace(/^#/, '')
  if (!/^[0-9a-f]{6}$/i.test(hex)) return false
  const [red, green, blue] = [0, 2, 4].map(index => Number.parseInt(hex.slice(index, index + 2), 16))
  const max = Math.max(red, green, blue)
  const min = Math.min(red, green, blue)
  if (!max || (max - min) / max < 0.12) return false
  let hue = 0
  if (max === red) hue = 60 * (((green - blue) / (max - min)) % 6)
  else if (max === green) hue = 60 * ((blue - red) / (max - min) + 2)
  else hue = 60 * ((red - green) / (max - min) + 4)
  if (hue < 0) hue += 360
  return hue <= 15 || hue >= 345
}

/** 获取 WordprocessingML 节点的直接子节点，避免读入嵌套属性。 */
function getWordChild(node, localName) {
  return Array.from(node?.childNodes || []).find(child => child.nodeType === 1
    && child.namespaceURI === WORDPROCESSING_NAMESPACE && child.localName === localName)
}

/** 安全解析 DOCX XML，拒绝 DTD、实体声明及格式错误的文档。 */
async function parseTemplateXml(zip, path) {
  const xmlText = await zip.file(path).async('string')
  if (/<!DOCTYPE\b|<!ENTITY\b/.test(xmlText)) throw new Error('模板文档包含不支持的 XML 声明')
  const document = new DOMParser().parseFromString(xmlText, 'application/xml')
  if (!document.documentElement || document.documentElement.localName === 'parsererror' || document.getElementsByTagName('parsererror').length) {
    throw new Error('模板文档 XML 格式无效')
  }
  return document
}

/** 读取 DOCX 字符样式、段落样式和默认字体颜色。 */
function getTemplateStyleColors(document) {
  const styleMap = new Map()
  const styles = Array.from(document?.getElementsByTagNameNS(WORDPROCESSING_NAMESPACE, 'style') || [])
  for (const style of styles) {
    const styleId = style.getAttributeNS(WORDPROCESSING_NAMESPACE, 'styleId')
    const color = getWordChild(getWordChild(style, 'rPr'), 'color')
    const baseStyle = getWordChild(style, 'basedOn')?.getAttributeNS(WORDPROCESSING_NAMESPACE, 'val')
    if (styleId) styleMap.set(styleId, { color: color?.getAttributeNS(WORDPROCESSING_NAMESPACE, 'val'), hasColor: Boolean(color), baseStyle })
  }
  const defaults = getWordChild(getWordChild(getWordChild(document?.documentElement, 'docDefaults'), 'rPrDefault'), 'rPr')
  const defaultColor = getWordChild(defaults, 'color')?.getAttributeNS(WORDPROCESSING_NAMESPACE, 'val')
  return { styleMap, defaultColor }
}

/** 沿样式继承链查找首个指定的字体颜色。 */
function resolveTemplateStyleColor(styleId, styleMap, visited = new Set()) {
  if (!styleId || visited.has(styleId)) return undefined
  const style = styleMap.get(styleId)
  if (!style) return undefined
  if (style.hasColor) return style.color
  visited.add(styleId)
  return resolveTemplateStyleColor(style.baseStyle, styleMap, visited)
}

/** 从可见 DOCX 文本部件中移除直接或经字符、段落样式设置的红色文字。 */
async function removeRedTemplateText(zip) {
  const textPartPattern = /^word\/(document|header\d+|footer\d+|footnotes|endnotes)\.xml$/
  const textPartPaths = Object.keys(zip.files).filter(path => textPartPattern.test(path))
  if (!textPartPaths.includes('word/document.xml')) throw new Error('模板文档内容缺失')
  const stylesFile = zip.file('word/styles.xml')
  const stylesDocument = stylesFile ? await parseTemplateXml(zip, 'word/styles.xml') : null
  const { styleMap, defaultColor } = getTemplateStyleColors(stylesDocument)

  for (const path of textPartPaths) {
    const document = await parseTemplateXml(zip, path)
    const runs = Array.from(document.getElementsByTagNameNS(WORDPROCESSING_NAMESPACE, 'r'))
    for (const run of runs) {
      const runProperties = getWordChild(run, 'rPr')
      const directColor = getWordChild(runProperties, 'color')
      let paragraph = run.parentNode
      while (paragraph && !(paragraph.nodeType === 1 && paragraph.namespaceURI === WORDPROCESSING_NAMESPACE && paragraph.localName === 'p')) {
        paragraph = paragraph.parentNode
      }
      const paragraphStyleId = getWordChild(getWordChild(paragraph, 'pPr'), 'pStyle')?.getAttributeNS(WORDPROCESSING_NAMESPACE, 'val')
      const characterStyleId = getWordChild(runProperties, 'rStyle')?.getAttributeNS(WORDPROCESSING_NAMESPACE, 'val')
      const fontColor = directColor
        ? directColor.getAttributeNS(WORDPROCESSING_NAMESPACE, 'val')
        : resolveTemplateStyleColor(characterStyleId, styleMap)
          ?? resolveTemplateStyleColor(paragraphStyleId, styleMap)
          ?? defaultColor
      if (!isRedFontColor(fontColor)) continue
      for (const text of Array.from(run.getElementsByTagNameNS(WORDPROCESSING_NAMESPACE, 't'))) {
        text.parentNode.removeChild(text)
      }
    }
    zip.file(path, new XMLSerializer().serializeToString(document))
  }
}

/** 将区域写入 DOCX 元数据，并按需在提交副本中移除红色字体说明文字。 */
export async function embedTemplateRegions(file, regions = [], fileName = '合同模板.docx', { stripRedText = false } = {}) {
  const { default: jsZip } = await import('jszip')
  const zip = await jsZip.loadAsync(await file.arrayBuffer())
  if (stripRedText) await removeRedTemplateText(zip)
  zip.file('word/contract-regions.json', JSON.stringify({ version: 1, regions: normalizeRegions(regions) }))
  const blob = await zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  })
  return new File([blob], String(fileName).replace(/\.docx$/i, '') + '.docx', {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  })
}

/** 同步额外禁用区域与已有关联字段，原文默认保护不需要单独配置。 */
export function syncTemplateRegionFields(regions) {
  const normalizedRegions = normalizeRegions(regions)
  const fields = normalizedRegions.filter(region => region.prop).map(region => ({
    prop: region.prop,
    value: region.value,
    locked: region.disabled,
  }))
  const regionFields = normalizedRegions.map(region => ({
    id: region.id,
    label: region.content || region.name,
    value: region.value,
    locked: region.disabled,
  }))
  return {
    regions: normalizedRegions,
    fields,
    regionFields,
    editable: fields.filter(field => !field.locked).map(field => field.prop),
  }
}

/** 按表单已有字段精确回填，未知字段及流程元数据不参与赋值。 */
export function applyTemplateFields(target, fields, allowedProps) {
  for (const field of fields) {
    if (!allowedProps.includes(field.prop)) continue
    const keys = field.prop.split('.')
    const key = keys.pop()
    const parent = keys.reduce((value, part) => value?.[part], target)
    if (parent && Object.hasOwn(parent, key)) parent[key] = field.value
  }
}

/** 生成与签署区域绑定的字段名，角色与类型组合保证唯一可读。 */
export const signingRoles = ['甲方', '乙方', '丙方', '见证方']
export const signingTypes = [
  { value: 'signature', label: '签名' },
  { value: 'seal', label: '盖章' },
  { value: 'date', label: '日期' },
]
export const getSigningTypeLabel = (value) => String(signingTypes.find(item => item.value === value)?.label ?? value)
// 合同用印类别：基础三类与崇明、金山流程追加的印章选项，与合同管理平台 enumeration 保持一致。
export const sealTypeOptions = [
  { label: '公章', value: '公章' },
  { label: '合同章', value: '合同章' },
  { label: '法人章', value: '法人章' },
  { label: '授权代表章', value: '授权代表章' },
  { label: '上海燃气供用气合同章', value: '上海燃气供用气合同章' },
]
