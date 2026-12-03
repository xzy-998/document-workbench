/** 校验明确的文件后缀、内容标识和大小，Office 包内必须有相应业务 XML。 */
export const validateDocumentFile = async (file, { format, maxBytes = 20 * 1024 * 1024, inspectPackage = true } = {}) => {
  if (!file?.size) throw new Error('请选择非空文件')
  if (file.size > maxBytes) throw Object.assign(new Error('文件不能超过 20 MB'), { status: 413 })
  if (!['docx', 'xlsx', 'pdf'].includes(format) || !String(file.name || '').toLowerCase().endsWith(`.${format}`)) throw new Error('文件后缀与所选格式不一致')
  const header = new Uint8Array(await file.slice(0, 1024).arrayBuffer())
  if (format === 'pdf') {
    if (!new TextDecoder('latin1').decode(header).includes('%PDF-')) throw new Error('文件不是有效 PDF')
    if (inspectPackage) { const { PDFDocument } = await import('pdf-lib'); await PDFDocument.load(await file.arrayBuffer()) }
  } else {
    if (header[0] !== 0x50 || header[1] !== 0x4b) throw new Error('文件不是有效 Office 文档')
    if (inspectPackage) {
      const { default: JSZip } = await import('jszip'), zip = await JSZip.loadAsync(await file.arrayBuffer())
      const part = format === 'docx' ? 'word/document.xml' : 'xl/workbook.xml'
      if (!zip.file('[Content_Types].xml') || !zip.file(part)) throw new Error(`文件缺少 ${format.toUpperCase()} 文档结构`)
    }
  }
}
