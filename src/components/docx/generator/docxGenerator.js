/** 按控制项生成覆盖常用 docx.js 能力的合同示例文件。 */
export const generateDocument = async (form, features, image) => {
  const d = await import('docx')
  /** 统一生成合同正文的文字运行。 */
  const textRun = (text, options = {}) =>
    new d.TextRun({ text, font: form.font, size: form.fontSize * 2, ...options })
  /** 统一生成普通段落并沿用用户设置的正文样式。 */
  const paragraph = (text, options = {}) =>
    new d.Paragraph({ children: [textRun(text)], spacing: { after: 160, line: 360 }, ...options })
  const children = [
    new d.Paragraph({
      children: [textRun(form.title, { bold: true, size: 40 })],
      alignment: d.AlignmentType.CENTER,
    }),
  ]
  // 标题与目录分别控制，目录由 Word 打开文件后更新显示。
  if (features.toc)
    children.push(new d.TableOfContents('合同目录', { hyperlink: true, headingStyleRange: '1-3' }))
  if (features.headings)
    children.push(new d.Paragraph({ text: '一、合同基本信息', heading: d.HeadingLevel.HEADING_1 }))
  children.push(
    paragraph(`合同编号：${form.contractNo}`),
    paragraph(`甲方：${form.partyA}`),
    paragraph('乙方：________________________')
  )
  // 字符样式示例包含加粗、斜体、下划线、颜色、删除线、上下标。
  if (features.textStyles)
    children.push(
      new d.Paragraph({
        children: [
          textRun('重点条款 ', { bold: true, color: '2563EB' }),
          textRun('斜体说明 ', { italics: true }),
          textRun('下划线 ', { underline: {} }),
          textRun('删除线 ', { strike: true }),
          textRun('m'),
          textRun('3 ', { superScript: true }),
          textRun('CO'),
          textRun('2', { subScript: true }),
        ],
      })
    )
  if (features.tables) {
    /** 创建表格单元格，支持横向和纵向合并。 */
    const cell = (text, options = {}) => new d.TableCell({ children: [paragraph(text)], ...options })
    const rows = [
      new d.TableRow({ children: [cell('合同字段'), cell('填写内容')] }),
      new d.TableRow({ children: [cell('供应商名称'), cell('')] }),
      new d.TableRow({ children: [cell('签署日期'), cell('')] }),
      new d.TableRow({ children: [cell('履约地址'), cell('')] }),
    ]
    if (features.mergedCells)
      rows.push(new d.TableRow({ children: [cell('合并单元格：补充协议说明', { columnSpan: 2 })] }))
    children.push(new d.Table({ rows, width: { size: 100, type: d.WidthType.PERCENTAGE } }))
  }
  if (features.headings)
    children.push(new d.Paragraph({ text: '二、履约要求', heading: d.HeadingLevel.HEADING_1 }))
  children.push(paragraph(form.description))
  if (features.lists)
    children.push(
      paragraph('双方按照合同约定履行责任。', { bullet: { level: 0 } }),
      paragraph('如有变更，双方书面确认。', { numbering: { reference: 'contractNumbering', level: 0 } })
    )
  if (features.hyperlinks)
    children.push(
      new d.Paragraph({
        children: [
          new d.ExternalHyperlink({
            link: 'https://docx.js.org/',
            children: [textRun('docx.js 官方文档', { style: 'Hyperlink' })],
          }),
        ],
      })
    )
  if (features.bookmarks)
    children.push(
      new d.Paragraph({
        children: [new d.Bookmark({ id: 'signature', children: [textRun('签署信息书签')] })],
      }),
      new d.Paragraph({
        children: [
          new d.InternalHyperlink({
            anchor: 'signature',
            children: [textRun('跳转至签署信息', { style: 'Hyperlink' })],
          }),
        ],
      })
    )
  if (features.images && image)
    children.push(
      new d.Paragraph({
        children: [
          new d.ImageRun({ data: image.bytes, transformation: { width: image.width, height: image.height } }),
        ],
        alignment: d.AlignmentType.CENTER,
      })
    )
  if (features.pageBreak)
    children.push(
      new d.Paragraph({ children: [new d.PageBreak()] }),
      paragraph('补充条款'),
      paragraph('双方补充约定：________________________')
    )
  const section = {
    properties: {
      page: {
        size: { orientation: features.landscape ? d.PageOrientation.LANDSCAPE : d.PageOrientation.PORTRAIT },
        margin: { top: 1200, bottom: 1200, left: 1200, right: 1200 },
      },
    },
    children,
  }
  if (features.header)
    section.headers = {
      default: new d.Header({
        children: [paragraph('合同管理 · 文档工作台', { alignment: d.AlignmentType.RIGHT })],
      }),
    }
  if (features.footer)
    section.footers = {
      default: new d.Footer({
        children: [
          new d.Paragraph({
            children: [
              textRun('第 '),
              new d.TextRun({ children: [d.PageNumber.CURRENT] }),
              textRun(' 页 / 共 '),
              new d.TextRun({ children: [d.PageNumber.TOTAL_PAGES] }),
              textRun(' 页'),
            ],
            alignment: d.AlignmentType.CENTER,
          }),
        ],
      }),
    }
  const document = new d.Document({
    creator: '文档工作台',
    title: form.title,
    description: '可配置的 docx.js 功能示例',
    numbering: {
      config: [
        {
          reference: 'contractNumbering',
          levels: [{ level: 0, format: d.LevelFormat.DECIMAL, text: '%1.', alignment: d.AlignmentType.LEFT }],
        },
      ],
    },
    sections: [section],
  })
  return d.Packer.toBlob(document)
}
