/** 生成原排班表，并用有效的 Word 段落、样式和合并结构展示 docx.js 能力。 */
export const generateScheduleDocument = async (form, features, image) => {
  const d = await import('docx')
  const color = form.color.replace('#', ''), fill = form.fill.replace('#', '')
  /** 将每段文字包在 Paragraph 中，使用 docx.js 正确的字体字段。 */
  const paragraph = (text, options = {}) => new d.Paragraph({
    alignment: form.alignment,
    spacing: { before: 0, after: 100 },
    indent: { left: form.indent },
    children: [new d.TextRun({ text, font: form.font, size: form.fontSize * 2, color, ...options })],
  })
  /** 按开关处理单元格换行和样式，纯转换不修改原始排班数据。 */
  const cell = (text, options = {}) => new d.TableCell({
    children: (features.multiline ? String(text).split('\n') : [String(text).replace(/\n/g, ' ')]).map((line) => paragraph(line)),
    margins: { top: form.cellPadding, bottom: form.cellPadding, left: form.cellPadding, right: form.cellPadding },
    verticalAlign: d.VerticalAlign.CENTER,
    ...(features.styles ? { shading: { fill } } : {}),
    ...options,
  })
  const border = { style: features.borders ? d.BorderStyle.SINGLE : d.BorderStyle.NONE, size: 4, color: form.borderColor.replace('#', '') }
  /** 将表头、工作日和周末放在同一个固定列宽表格中，避免原示例表格宽度不一致。 */
  const scheduleTable = () => new d.Table({
    columnWidths: [1500, 1800, 1800, 1800, 1800],
    layout: d.TableLayoutType.FIXED,
    borders: { top: border, bottom: border, left: border, right: border, insideHorizontal: border, insideVertical: border },
    rows: [
      new d.TableRow({ tableHeader: true, cantSplit: true, children: form.periods.map((text) => cell(text)) }),
      ...form.weekdays.map((row) => new d.TableRow({ cantSplit: true, height: { value: form.rowHeight, rule: d.HeightRule.ATLEAST }, children: row.map((text) => cell(text)) })),
      ...form.weekends.map(([day, content]) => new d.TableRow({ cantSplit: true, children: features.weekendMerge
        ? [cell(day), cell(content, { columnSpan: 4 })]
        : [cell(day), cell(content), cell(''), cell(''), cell('')] })),
    ],
  })
  const children = [paragraph(form.title, { bold: true, size: 36 }), paragraph(form.subtitle, { size: 24 })]
  // 每项示例只在开启时写入文档；关闭表格不会输出纵向合并的附加表。
  if (features.tables) children.push(scheduleTable())
  if (features.images && image) children.push(new d.Paragraph({ alignment: d.AlignmentType.CENTER, children: [new d.ImageRun({ data: image.bytes, transformation: { width: image.width, height: image.height } })] }))
  if (features.secondPage) {
    children.push(new d.Paragraph({ children: [new d.PageBreak()] }), paragraph('第二张排班表'))
    if (features.tables) children.push(scheduleTable())
  }
  if (features.tables && features.verticalMerge) children.push(
    paragraph('纵向与横向合并示例'),
    new d.Table({ columnWidths: [3000, 3000, 3000], layout: d.TableLayoutType.FIXED, rows: [
      new d.TableRow({ children: [cell('纵向跨两行', { rowSpan: 2 }), cell('第一行 · 1'), cell('第一行 · 2')] }),
      new d.TableRow({ children: [cell('第二行 · 1'), cell('第二行 · 2')] }),
    ] })
  )
  if (features.links) children.push(
    new d.Paragraph({ children: [new d.ExternalHyperlink({ link: 'https://docx.js.org/', children: [new d.TextRun({ text: 'docx.js 文档', style: 'Hyperlink' })] })] }),
    new d.Paragraph({ children: [new d.InternalHyperlink({ anchor: 'scheduleEnd', children: [new d.TextRun({ text: '跳转到排班说明', style: 'Hyperlink' })] })] }),
    new d.Paragraph({ children: [new d.Bookmark({ id: 'scheduleEnd', children: [new d.TextRun({ text: '排班说明：可按实际工作内容修改示例。' })] })] })
  )
  const section = { properties: { page: { size: { orientation: features.landscape ? d.PageOrientation.LANDSCAPE : d.PageOrientation.PORTRAIT }, margin: { top: 1440, bottom: 1200, left: 1440, right: 1440 } } }, children }
  if (features.header) {
    const headerChildren = [paragraph(form.header)]
    // 浮动图片只应用于图片运行，避免原代码把 floating 放在 TextRun 上而无效。
    if (features.headerImage && image) headerChildren.push(new d.Paragraph({ children: [new d.ImageRun({
      data: image.bytes, transformation: { width: 60, height: Math.round(60 * image.height / image.width) },
      floating: { horizontalPosition: { relative: d.HorizontalPositionRelativeFrom.MARGIN, align: d.HorizontalPositionAlign.RIGHT }, verticalPosition: { relative: d.VerticalPositionRelativeFrom.PARAGRAPH, offset: 0 }, wrap: { type: d.TextWrappingType.NONE } },
    })] }))
    section.headers = { default: new d.Header({ children: headerChildren }) }
  }
  if (features.footer) section.footers = { default: new d.Footer({ children: [new d.Paragraph({ alignment: d.AlignmentType.CENTER, children: [new d.TextRun(form.footer + ' · 第 '), new d.TextRun({ children: [d.PageNumber.CURRENT] }), new d.TextRun(' 页 / 共 '), new d.TextRun({ children: [d.PageNumber.TOTAL_PAGES] }), new d.TextRun(' 页')] })] }) }
  return d.Packer.toBlob(new d.Document({ title: form.title, sections: [section] }))
}
