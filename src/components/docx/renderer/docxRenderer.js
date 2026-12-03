import { materializeTemplateNumbering } from './docxNumbering.js'
import { createRunProperties, applyParagraphFormat, addDocumentNumbering } from './docxFormatting.js'

/** 使用原版式渲染 DOCX，并隔离不同工作区的文档样式。 */
export const renderDocx = async (file, host, className) => {
  const { renderAsync } = await import('docx-preview')
  const model = await renderAsync(file, host, host, {
    className,
    inWrapper: true,
    breakPages: true,
    ignoreLastRenderedPageBreak: false,
    renderHeaders: true,
    renderFooters: true,
    useBase64URL: true,
  })
  materializeTemplateNumbering(host, model, className)
  // Word 列网格决定表格宽度；固定网格避免字段标识与填写值改变编辑区列宽。
  host.querySelectorAll('table').forEach((table) => {
    if (table.querySelector('colgroup')) table.style.tableLayout = 'fixed'
  })
  await document.fonts.ready
  return Array.from(host.querySelectorAll(`.${className}-wrapper > section`))
}

/** 将 Word 正文的文字与填写占位转换为可追踪的字段，保留原 XML 结构。 */
export const prepareEditableDocument = async (file) => {
  const { default: jsZip } = await import('jszip')
  const zip = await jsZip.loadAsync(await file.arrayBuffer())
  const documentFile = zip.file('word/document.xml')
  if (!documentFile) throw new Error('DOCX 缺少正文 XML')
  const namespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  const xml = new DOMParser().parseFromString(await documentFile.async('string'), 'application/xml')
  if (xml.querySelector('parsererror')) throw new Error('DOCX 正文 XML 无法读取')
  const fields = []
  /** 为文字片段创建可回写的唯一标识。 */
  const addField = (text, blank, textNode) => {
    const key = `field-${fields.length}`
    const token = `docxfieldtoken${fields.length}end`
    const color = textNode.parentElement?.getElementsByTagNameNS(namespace, 'color')[0]?.getAttributeNS(namespace, 'val') || ''
    const red = /^[a-f\d]{6}$/i.test(color) && parseInt(color.slice(0, 2), 16) > 140 && parseInt(color.slice(0, 2), 16) > parseInt(color.slice(2, 4), 16) * 1.4 && parseInt(color.slice(0, 2), 16) > parseInt(color.slice(4, 6), 16) * 1.4
    fields.push({ key, token, original: text, value: blank ? '' : text, blank, red, textNode, format: {} })
    return token
  }
  Array.from(xml.getElementsByTagNameNS(namespace, 't')).forEach((node) => {
    // 连续下划线和至少三个连续空格属于填写占位；其余为模板原文。
    const segments = (node.textContent || '').split(/(_{2,}|[ \u00a0]{3,})/).filter(Boolean)
    node.textContent = segments
      .map((text) => {
        const underline = node.parentElement.getElementsByTagNameNS(namespace, 'u')[0]
        const blank = /^_{2,}$|^[ \u00a0]{3,}$/.test(text) || (/^[ \u00a0]+$/.test(text) && underline && underline.getAttributeNS(namespace, 'val') !== 'none')
        return addField(text, Boolean(blank), node)
      })
      .join('')
  })
  Array.from(xml.getElementsByTagNameNS(namespace, 'p')).forEach((paragraph) => {
    // 空表格可能包含空文字运行，按实际文字判断，不把占位运行误判为已有内容。
    let cell = paragraph.parentElement
    while (cell && cell.localName !== 'tc') cell = cell.parentElement
    if (
      !cell ||
      Array.from(paragraph.getElementsByTagNameNS(namespace, 't')).some(node => node.textContent.length > 0) ||
      ['drawing', 'pict', 'br', 'fldChar'].some(
        (name) => paragraph.getElementsByTagNameNS(namespace, name).length
      )
    )
      return
    const run = xml.createElementNS(namespace, 'w:r')
    const textNode = xml.createElementNS(namespace, 'w:t')
    textNode.setAttribute('xml:space', 'preserve')
    textNode.textContent = addField('', true, textNode)
    run.append(textNode)
    paragraph.append(run)
  })
  zip.file('word/document.xml', new XMLSerializer().serializeToString(xml))
  const previewFile = await zip.generateAsync({ type: 'blob' })
  return { zip, xml, fields, previewFile }
}

/** 将渲染出的标识替换为独立文字字段，原文和填写项使用明确的权限。 */
export const mountDocumentFields = (host, fields) => {
  const walker = document.createTreeWalker(host, NodeFilter.SHOW_TEXT)
  const nodes = []
  while (walker.nextNode()) nodes.push(walker.currentNode)
  const fieldMap = new Map(fields.map((field) => [field.token, field]))
  nodes.forEach((node) => {
    const text = node.textContent || ''
    if (!/docxfieldtoken\d+end/.test(text)) return
    const fragment = document.createDocumentFragment()
    text
      .split(/(docxfieldtoken\d+end)/)
      .filter(Boolean)
      .forEach((part) => {
        const field = fieldMap.get(part)
        if (!field) {
          fragment.append(document.createTextNode(part))
          return
        }
        const span = document.createElement('span')
        span.dataset.fieldKey = field.key
        span.textContent = field.value
        span.className = field.blank ? 'docx-fill-field' : 'docx-original-field'
        span.style.font = 'inherit'
        span.style.color = 'inherit'
        span.style.whiteSpace = 'pre-wrap'
        fragment.append(span)
      })
    node.replaceWith(fragment)
  })
}

/** 按字段回写 Word XML，保留表格、图片、页眉页脚和未修改的内容。 */
export const exportEditedDocument = async (prepared, values, formats, regions) => {
  const { default: jsZip } = await import('jszip')
  const zip = await jsZip.loadAsync(await prepared.previewFile.arrayBuffer())
  const xml = new DOMParser().parseFromString(
    await zip.file('word/document.xml').async('string'),
    'application/xml'
  )
  const namespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  const fields = new Map(prepared.fields.map((field) => [field.token, field]))
  const numbering = new Map()
  // 按原运行内的子节点顺序回写，避免多文本、分页符和图片在拆分时移动或重复。
  for (const originalRun of Array.from(xml.getElementsByTagNameNS(namespace, 'r'))) {
    if (!Array.from(originalRun.children).some(child => child.localName === 't' && /docxfieldtoken\d+end/.test(child.textContent))) continue
    const originalProperties = Array.from(originalRun.children).find(child => child.localName === 'rPr')
    const fragment = xml.createDocumentFragment()
    for (const child of Array.from(originalRun.children)) {
      if (child.localName === 'rPr') continue
      if (child.localName !== 't') {
        const run = xml.createElementNS(namespace, 'w:r')
        if (originalProperties) run.append(originalProperties.cloneNode(true))
        run.append(child.cloneNode(true)); fragment.append(run); continue
      }
      for (const token of child.textContent.split(/(docxfieldtoken\d+end)/).filter(Boolean)) {
        const field = fields.get(token), format = field ? formats[field.key] || {} : {}
        const text = field ? (Object.hasOwn(values, field.key) ? String(values[field.key]) : field.original) : token
        // 源格式粘贴只使用已经提取的文字和格式，不把外部 HTML 写进 DOCX。
        const pieces = format.runs?.map(item => item.text).join('') === text ? format.runs : [{ text, format: {} }]
        for (const piece of pieces) {
          const run = xml.createElementNS(namespace, 'w:r')
          run.append(createRunProperties(xml, originalProperties, { ...piece.format, ...format }))
          String(piece.text).split('\n').forEach((line, index) => {
            if (index) run.append(xml.createElementNS(namespace, 'w:br'))
            const node = xml.createElementNS(namespace, 'w:t'); node.setAttribute('xml:space', 'preserve'); node.textContent = line; run.append(node)
          })
          fragment.append(run)
        }
        if (field) {
          let paragraph = originalRun.parentElement
          while (paragraph && paragraph.localName !== 'p') paragraph = paragraph.parentElement
          let numId
          if (format.listStyle && format.listStyle !== 'none') {
            if (!numbering.has(format.listStyle)) numbering.set(format.listStyle, await addDocumentNumbering(zip, format.listStyle))
            numId = numbering.get(format.listStyle)
          }
          applyParagraphFormat(xml, paragraph, format, numId)
        }
      }
    }
    originalRun.replaceWith(fragment)
  }
  zip.file('word/document.xml', new XMLSerializer().serializeToString(xml))
  zip.file('word/contract-regions.json', JSON.stringify({ version: 1, regions }))
  return zip.generateAsync({
    type: 'blob',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  })
}
