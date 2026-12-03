/** 根据明确的 XML 元素名读取当前层子节点，支持文档声明的命名空间前缀。 */
const children = (node, name) => (node?.elements || []).filter(child => child.type === 'element' && child.name.split(':').at(-1) === name)
/** 读取明确存在的第一个 XML 子元素，不猜测备用字段。 */
const child = (node, name) => children(node, name)[0]

/** 浏览器使用原生 XML 解析，仅提取样式和关系所需的元素与属性。 */
const parseStyleXml = async (source) => {
  if (typeof DOMParser === 'undefined') {
    // Node 文件服务与回归测试没有浏览器 DOM，复用现有解析库。
    const { default: xml } = await import('xml-js')
    return xml.xml2js(source, { compact: false })
  }
  const document = new DOMParser().parseFromString(source, 'application/xml')
  if (document.querySelector('parsererror')) throw new Error('工作簿样式或关系 XML 无法读取')
  /** 按实际 XML 层级保留元素名和明确属性，不读取推测字段。 */
  const readElement = (node) => ({ type: 'element', name: node.nodeName, attributes: Object.fromEntries([...node.attributes].map(attribute => [attribute.name, attribute.value])), elements: [...node.children].map(readElement) })
  return { elements: [readElement(document.documentElement)] }
}

/** 恢复读取器未挂到单元格的字体、对齐和边框，避免二次导出丢失原样式。 */
export const restoreWorkbookStyles = async (workbook, bytes) => {
  const { default: JSZip } = await import('jszip'), zip = await JSZip.loadAsync(bytes)
  if (!zip.file('xl/styles.xml')) return
  /** 按 OOXML 包路径读取已存在的 XML 部件。 */
  const readPart = async (name) => parseStyleXml(await zip.file(name).async('string'))
  const styles = child(await readPart('xl/styles.xml'), 'styleSheet')
  const borders = children(child(styles, 'borders'), 'border').map(border => {
    const result = {}
    for (const side of ['top', 'bottom', 'left', 'right', 'diagonal']) {
      const node = child(border, side)
      if (!node?.attributes?.style) continue
      const color = child(node, 'color')?.attributes
      result[side] = { style: node.attributes.style }
      if (color) result[side].color = Object.fromEntries(Object.entries(color).map(([key, value]) => [key, key === 'rgb' ? String(value).slice(-6) : Number(value)]))
    }
    return result
  })
  const resolved = (workbook.Styles?.CellXf || []).map(style => ({
    font: workbook.Styles.Fonts[style.fontId] || {}, fill: workbook.Styles.Fills[style.fillId] || {},
    border: borders[style.borderId] || {}, ...(style.alignment ? { alignment: style.alignment } : {}),
  }))
  const packageWorkbook = child(await readPart('xl/workbook.xml'), 'workbook')
  const relations = children(child(await readPart('xl/_rels/workbook.xml.rels'), 'Relationships'), 'Relationship')
  for (const sheet of children(child(packageWorkbook, 'sheets'), 'sheet')) {
    const relationId = sheet.attributes['r:id']
    const relation = relations.find(item => item.attributes.Id === relationId)
    if (!relation || relation.attributes.TargetMode === 'External') continue
    const name = sheet.attributes.name, target = new URL(relation.attributes.Target, 'https://workbook/xl/').pathname.slice(1)
    if (!workbook.Sheets[name] || !zip.file(target)) continue
    const worksheet = child(await readPart(target), 'worksheet')
    for (const row of children(child(worksheet, 'sheetData'), 'row')) {
      for (const cell of children(row, 'c')) {
        const address = cell.attributes?.r, index = Number(cell.attributes?.s || 0)
        if (workbook.Sheets[name][address] && resolved[index]) workbook.Sheets[name][address].s = structuredClone(resolved[index])
      }
    }
  }
}
