const wordNamespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

/** 只查找 Word 当前层属性，避免把其他运行或嵌套段落样式一起修改。 */
const directChild = (node, name) => Array.from(node.children).find(child => child.namespaceURI === wordNamespace && child.localName === name)

/** 创建或更新明确指定的 Word 属性，保留未修改的原有格式。 */
const setProperty = (xml, parent, name, attributes) => {
  directChild(parent, name)?.remove()
  const node = xml.createElementNS(wordNamespace, `w:${name}`)
  for (const [key, value] of Object.entries(attributes)) node.setAttributeNS(wordNamespace, `w:${key}`, String(value))
  parent.append(node)
}

/** 将界面文字格式写为标准 OOXML，任意高亮颜色使用底纹而非有限色枚举。 */
export const createRunProperties = (xml, original, format = {}) => {
  const properties = original?.cloneNode(true) || xml.createElementNS(wordNamespace, 'w:rPr')
  for (const [key, name] of [['bold', 'b'], ['italic', 'i'], ['strike', 'strike']]) {
    if (format[key] !== undefined) setProperty(xml, properties, name, { val: format[key] ? 1 : 0 })
  }
  if (format.underline !== undefined) setProperty(xml, properties, 'u', { val: format.underline ? 'single' : 'none' })
  if (format.color) setProperty(xml, properties, 'color', { val: format.color.replace('#', '') })
  if (format.fontSize) {
    setProperty(xml, properties, 'sz', { val: format.fontSize * 2 })
    setProperty(xml, properties, 'szCs', { val: format.fontSize * 2 })
  }
  if (format.fontFamily) setProperty(xml, properties, 'rFonts', { ascii: format.fontFamily, hAnsi: format.fontFamily, eastAsia: format.fontFamily, cs: format.fontFamily })
  if (format.highlight) setProperty(xml, properties, 'shd', { val: 'clear', fill: format.highlight.replace('#', '') })
  if (format.verticalAlign) setProperty(xml, properties, 'vertAlign', { val: format.verticalAlign })
  return properties
}

/** 将段落格式写回原段落，保留页码域、表格、图片和未修改的属性。 */
export const applyParagraphFormat = (xml, paragraph, format, numId) => {
  if (!paragraph) return
  const keys = ['alignment', 'indent', 'firstLine', 'lineHeight', 'spaceAfter', 'heading', 'listStyle']
  if (!keys.some(key => format[key] !== undefined)) return
  let properties = directChild(paragraph, 'pPr')
  if (!properties) { properties = xml.createElementNS(wordNamespace, 'w:pPr'); paragraph.prepend(properties) }
  if (format.alignment) setProperty(xml, properties, 'jc', { val: format.alignment })
  if (format.heading !== undefined) {
    directChild(properties, 'pStyle')?.remove()
    directChild(properties, 'outlineLvl')?.remove()
    if (Number(format.heading) > 0) setProperty(xml, properties, 'outlineLvl', { val: Number(format.heading) - 1 })
  }
  if (format.indent !== undefined || format.firstLine !== undefined) {
    let indent = directChild(properties, 'ind')
    if (!indent) { indent = xml.createElementNS(wordNamespace, 'w:ind'); properties.append(indent) }
    if (format.indent !== undefined) indent.setAttributeNS(wordNamespace, 'w:left', String(Math.max(0, format.indent) * 20))
    if (format.firstLine !== undefined) { indent.removeAttributeNS(wordNamespace, 'hanging'); indent.setAttributeNS(wordNamespace, 'w:firstLine', String(Math.max(0, format.firstLine) * 20)) }
  }
  if (format.lineHeight !== undefined || format.spaceAfter !== undefined) {
    let spacing = directChild(properties, 'spacing')
    if (!spacing) { spacing = xml.createElementNS(wordNamespace, 'w:spacing'); properties.append(spacing) }
    if (format.lineHeight !== undefined) { spacing.setAttributeNS(wordNamespace, 'w:line', String(Math.round(Number(format.lineHeight) * 240))); spacing.setAttributeNS(wordNamespace, 'w:lineRule', 'auto') }
    if (format.spaceAfter !== undefined) spacing.setAttributeNS(wordNamespace, 'w:after', String(Number(format.spaceAfter) * 20))
  }
  if (format.listStyle !== undefined) {
    directChild(properties, 'numPr')?.remove()
    if (numId !== undefined && format.listStyle !== 'none') {
      const numbering = xml.createElementNS(wordNamespace, 'w:numPr')
      setProperty(xml, numbering, 'ilvl', { val: 0 }); setProperty(xml, numbering, 'numId', { val: numId }); properties.append(numbering)
    }
  }
}

/** 在文档自身编号定义中追加列表，不覆盖已有编号及其关系。 */
export const addDocumentNumbering = async (zip, kind) => {
  const parse = (text) => new DOMParser().parseFromString(text, 'application/xml')
  const existing = zip.file('word/numbering.xml')
  const xml = parse(existing ? await existing.async('string') : `<w:numbering xmlns:w="${wordNamespace}"/>`)
  const nextId = (name, attribute) => Math.max(0, ...Array.from(xml.getElementsByTagNameNS(wordNamespace, name), node => Number(node.getAttributeNS(wordNamespace, attribute)))) + 1
  const abstractId = nextId('abstractNum', 'abstractNumId'), numId = nextId('num', 'numId')
  const abstract = xml.createElementNS(wordNamespace, 'w:abstractNum'); abstract.setAttributeNS(wordNamespace, 'w:abstractNumId', String(abstractId))
  const level = xml.createElementNS(wordNamespace, 'w:lvl'); level.setAttributeNS(wordNamespace, 'w:ilvl', '0')
  setProperty(xml, level, 'start', { val: 1 }); setProperty(xml, level, 'numFmt', { val: kind === 'disc' ? 'bullet' : 'decimal' }); setProperty(xml, level, 'lvlText', { val: kind === 'disc' ? '•' : '%1.' })
  abstract.append(level); xml.documentElement.append(abstract)
  const number = xml.createElementNS(wordNamespace, 'w:num'); number.setAttributeNS(wordNamespace, 'w:numId', String(numId)); setProperty(xml, number, 'abstractNumId', { val: abstractId }); xml.documentElement.append(number)
  zip.file('word/numbering.xml', new XMLSerializer().serializeToString(xml))
  if (!existing) {
    const types = parse(await zip.file('[Content_Types].xml').async('string'))
    const override = types.createElementNS(types.documentElement.namespaceURI, 'Override')
    override.setAttribute('PartName', '/word/numbering.xml'); override.setAttribute('ContentType', 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml'); types.documentElement.append(override)
    zip.file('[Content_Types].xml', new XMLSerializer().serializeToString(types))
    const relations = parse(await zip.file('word/_rels/document.xml.rels').async('string'))
    const relation = relations.createElementNS(relations.documentElement.namespaceURI, 'Relationship')
    relation.setAttribute('Id', 'rIdWorkbenchNumbering'); relation.setAttribute('Type', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering'); relation.setAttribute('Target', 'numbering.xml'); relations.documentElement.append(relation)
    zip.file('word/_rels/document.xml.rels', new XMLSerializer().serializeToString(relations))
  }
  return numId
}
