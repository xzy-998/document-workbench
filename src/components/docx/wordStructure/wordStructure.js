/** 重现原 MicrosoftDocx 正误示例；错误样本仅用于结构对照。 */
export const createStructureExample = async (mode) => {
  const d = await import('docx')
  const children = [new d.Table({ rows: [new d.TableRow({ children: [new d.TableCell({ children: [new d.Paragraph('原 Word 兼容性示例')] })] })] })]
  if (mode === 'broken') children.push(new d.TextRun('错误示范：文字运行直接放在正文根节点'))
  else children.push(new d.Paragraph({ children: [new d.TextRun('正确示范：文字运行放在段落中')] }))
  return d.Packer.toBlob(new d.Document({ sections: [{ children }] }))
}

/** 检查正文根节点的文字运行数量，不把此局部检查当成完整 Word 兼容认证。 */
export const inspectDocumentStructure = async (file) => {
  const { default: JSZip } = await import('jszip')
  const zip = await JSZip.loadAsync(await file.arrayBuffer())
  const document = zip.file('word/document.xml')
  if (!document) throw new Error('文件缺少 Word 正文 XML')
  const xml = await document.async('string')
  const body = xml.match(/<w:body\b[^>]*>([\s\S]*?)<\/w:body>/)?.[1]
  if (body === undefined) throw new Error('文件缺少 Word 正文节点')
  let depth = 0, invalidRuns = 0
  // 仅统计根层级的 w:r；段落和表格中的合法运行不计入错误。
  for (const match of body.matchAll(/<(\/?)([\w:]+)\b[^>]*?(\/?)>/g)) {
    if (match[1]) depth--
    else {
      if (depth === 0 && match[2] === 'w:r') invalidRuns++
      if (!match[3]) depth++
    }
  }
  return { invalidRuns }
}
