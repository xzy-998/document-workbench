import { parseRegionFile } from '../../shared/regionFile.js'

/** 从真实 PDF AcroForm 读取可填写字段及其页面坐标。 */
export const readPdfDocument = async (file) => {
  const { PDFDocument, PDFTextField, PDFCheckBox, PDFDropdown } = await import('pdf-lib')
  const bytes = await file.arrayBuffer(),
    document = await PDFDocument.load(bytes)
  const pages = document.getPages()
  const fields = [], widgetPages = new Map()
  // 以原表单控件对象精确关联页面，不从字段名称推测位置。
  pages.forEach((page, index) => page.node.Annots()?.asArray().forEach(reference => widgetPages.set(document.context.lookup(reference), index)))
  document
    .getForm()
    .getFields()
    .forEach((field) => {
      // 字段类型映射：text 为文字，checkbox 为复选框，dropdown 为下拉框，空值表示未开放的类型。
      const type =
        field instanceof PDFTextField
          ? 'text'
          : field instanceof PDFCheckBox
          ? 'checkbox'
          : field instanceof PDFDropdown
          ? 'dropdown'
          : ''
      // 仅展示有明确读写 API 的字段类型，其他 PDF 对象保持原样。
      if (!type) return
      const value =
        type === 'text'
          ? field.getText() || ''
          : type === 'checkbox'
          ? field.isChecked()
          : field.getSelected()[0] || ''
      const widgets = field.acroField.getWidgets()
      // 同一字段若有旋转页控件，整体保持只读，避免移除字段时破坏未展示的控件。
      if (widgets.some(widget => { const index = widgetPages.get(widget.dict); return index === undefined || pages[index].getRotation().angle % 360 !== 0 })) return
      widgets.forEach((widget, widgetIndex) => {
        const pageIndex = widgetPages.get(widget.dict)
        if (pageIndex < 0) return
        const rectangle = widget.getRectangle(),
          page = pages[pageIndex]
        // 非旋转页面的表单按 PDF 坐标换算到页面左上角，旋转页面暂时保持只读预览。
        if (page.getRotation().angle % 360 !== 0) return
        fields.push({
          key: field.getName(),
          widgetIndex,
          type,
          readOnly: field.isReadOnly(),
          multiline: type === 'text' && field.isMultiline(),
          value,
          options: type === 'dropdown' ? field.getOptions() : [],
          page: pageIndex,
          rectangle,
          x: rectangle.x / page.getWidth(),
          y: 1 - (rectangle.y + rectangle.height) / page.getHeight(),
          width: rectangle.width / page.getWidth(),
          height: rectangle.height / page.getHeight(),
        })
      })
    })
  const keywords = document.getKeywords() || ''
  const marker = keywords.match(/documentWorkbenchRegions:([A-Za-z0-9+/=]+)/)
  // 内嵌权限与区域 JSON 采用相同校验，无效配置不能作为无权限模板继续编辑。
  const regions = marker ? parseRegionFile(JSON.stringify({ version: 1, format: 'pdf', regions: JSON.parse(decodeURIComponent(escape(atob(marker[1])))) }), 'pdf', { pageCount: pages.length }) : []
  return {
    bytes,
    document,
    pages: pages.map((page) => ({
      width: page.getWidth(),
      height: page.getHeight(),
      rotation: page.getRotation().angle,
    })),
    fields,
    regions,
  }
}
/** 提取当前页用于独立预览，避免将大 PDF 的所有页同时渲染。 */
export const extractPdfPage = async (document, pageIndex) => {
  const { PDFDocument } = await import('pdf-lib')
  const output = await PDFDocument.create()
  const [page] = await output.copyPages(document, [pageIndex])
  output.addPage(page)
  return new Blob([await output.save()], { type: 'application/pdf' })
}
/** 生成有文字、复选框和下拉选择的 PDF 表单示例。 */
export const createSamplePdf = async (features) => {
  const { PDFDocument, StandardFonts, rgb } = await import('pdf-lib')
  const document = await PDFDocument.create(),
    font = await document.embedFont(StandardFonts.Helvetica),
    page = document.addPage([595, 842]),
    form = document.getForm()
  page.drawText('CONTRACT DOCUMENT', { x: 65, y: 755, size: 23, font, color: rgb(0.15, 0.25, 0.4) })
  page.drawText('Fixed original content / Fill the form below', { x: 65, y: 723, size: 12, font })
  if (features.textFields)
    ['Contract number', 'Supplier name', 'Signing date'].forEach((name, index) => {
      page.drawText(name, { x: 65, y: 640 - index * 85, size: 12, font })
      form.createTextField(name).addToPage(page, { x: 65, y: 597 - index * 85, width: 450, height: 30, font })
    })
  if (features.checkbox) {
    page.drawText('I confirm the contract terms', { x: 90, y: 300, size: 12, font })
    form.createCheckBox('Terms confirmed').addToPage(page, { x: 65, y: 297, width: 17, height: 17 })
  }
  if (features.dropdown) {
    page.drawText('Contract type', { x: 65, y: 365, size: 12, font })
    const field = form.createDropdown('Contract type')
    field.addOptions(['Service', 'Goods', 'Construction'])
    field.addToPage(page, { x: 220, y: 354, width: 200, height: 28, font })
  }
  if (features.multiPage) {
    const appendix = document.addPage([595, 842])
    appendix.drawText('APPENDIX', { x: 65, y: 755, size: 23, font })
    if (features.textFields) {
      appendix.drawText('Additional terms', { x: 65, y: 650, size: 12, font })
      form
        .createTextField('Additional terms')
        .addToPage(appendix, { x: 65, y: 450, width: 450, height: 160, font })
    }
  }
  return new Blob([await document.save()], { type: 'application/pdf' })
}
/** 将本次表单填写值绘成图片写入 PDF，保证中文无需外部字体即可显示。 */
export const exportPdfDocument = async (bytes, fields, values, regions) => {
  const { PDFDocument } = await import('pdf-lib')
  const output = await PDFDocument.load(bytes),
    form = output.getForm(),
    pages = output.getPages()
  for (const key of Object.keys(values)) {
    const positions = fields.filter((field) => field.key === key)
    if (!positions.length) continue
    if (positions.some(field => field.readOnly)) throw new Error(`字段 ${key} 为只读字段`)
    if (positions[0].type === 'checkbox' && typeof values[key] !== 'boolean') throw new Error(`字段 ${key} 必须为布尔值`)
    if (positions[0].type === 'dropdown' && values[key] !== '' && !positions[0].options.includes(values[key])) throw new Error(`字段 ${key} 的选项无效`)
    const formField = form.getField(key)
    // 只移除本次修改字段的表单控件，其他原始 PDF 内容继续保留。
    form.removeField(formField)
    for (const field of positions) {
      const { x, y, width, height } = field.rectangle
      const canvas = document.createElement('canvas')
      canvas.width = Math.ceil(width * 3)
      canvas.height = Math.ceil(height * 3)
      const context = canvas.getContext('2d')
      context.scale(3, 3)
      context.fillStyle = '#ffffff'
      context.fillRect(0, 0, width, height)
      context.strokeStyle = '#8091a7'
      context.strokeRect(0.5, 0.5, width - 1, height - 1)
      context.fillStyle = '#25364b'
      context.font = `${Math.min(13, height * 0.55)}px Microsoft YaHei, sans-serif`
      context.textBaseline = 'middle'
      if (field.type === 'checkbox') {
        if (values[key]) {
          context.beginPath()
          context.moveTo(width * 0.2, height * 0.5)
          context.lineTo(width * 0.45, height * 0.75)
          context.lineTo(width * 0.8, height * 0.2)
          context.lineWidth = 1.6
          context.stroke()
        }
      } else
        String(values[key])
          .split('\n')
          .forEach((line, index) =>
            context.fillText(line, 4, Math.min(height / 2, 12) + index * 17, width - 8)
          )
      const image = await output.embedPng(canvas.toDataURL('image/png'))
      pages[field.page].drawImage(image, { x, y, width, height })
    }
  }
  const oldKeywords = (output.getKeywords() || '')
    .replace(/documentWorkbenchRegions:[A-Za-z0-9+/=]+/g, '')
    .trim()
  output.setKeywords(
    [
      oldKeywords,
      `documentWorkbenchRegions:${btoa(unescape(encodeURIComponent(JSON.stringify(regions))))}`,
    ].filter(Boolean)
  )
  return new Blob([await output.save({ updateFieldAppearances: false })], { type: 'application/pdf' })
}
