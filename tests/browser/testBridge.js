import * as docx from 'docx'
import JSZip from 'jszip'
import { PDFDocument } from 'pdf-lib'
import { prepareEditableDocument, exportEditedDocument } from '../../src/components/docx/renderer/docxRenderer.js'

/** 构造包含保护文字、红字、占位、空表格和多文本运行的真实 DOCX。 */
export const inspectDocumentEditing = async () => {
  const imageBytes = await (await fetch('/examples/report-image.png')).arrayBuffer()
  const input = new docx.Document({ sections: [{ children: [
    new docx.Paragraph({ children: [new docx.TextRun('固定文字'), new docx.TextRun('____'), new docx.TextRun({ text: '可删红字', color: 'FF0000' })] }),
    new docx.Paragraph({ children: [new docx.TextRun({ text: ' ', underline: {} })] }),
    new docx.Paragraph({ children: [new docx.TextRun({ text: '尾段', break: 1 })] }),
    new docx.Paragraph({ children: [new docx.ImageRun({ data: imageBytes, transformation: { width: 90, height: 45 } })] }),
    new docx.Table({ rows: [new docx.TableRow({ children: [new docx.TableCell({ children: [new docx.Paragraph('')] })] })] }),
  ] }] })
  const file = await docx.Packer.toBlob(input)
  const prepared = await prepareEditableDocument(file)
  const blank = prepared.fields.find(field => field.original === '____')
  const red = prepared.fields.find(field => field.original === '可删红字')
  const values = { [blank.key]: '中文填写\n第二行' }
  const formats = { [blank.key]: { bold: true, strike: true, fontFamily: '仿宋', fontSize: 16, highlight: 'FFFF00', verticalAlign: 'superscript' } }
  const output = await exportEditedDocument(prepared, values, formats, [])
  const zip = await JSZip.loadAsync(await output.arrayBuffer())
  const originalZip = await JSZip.loadAsync(await file.arrayBuffer()), mediaNames = Object.keys(originalZip.files).filter(name => name.startsWith('word/media/') && !originalZip.files[name].dir)
  const mediaPreserved = (await Promise.all(mediaNames.map(async name => zip.file(name) && String(await zip.file(name).async('uint8array')) === String(await originalZip.file(name).async('uint8array'))))).every(Boolean)
  const xml = new DOMParser().parseFromString(await zip.file('word/document.xml').async('string'), 'application/xml')
  const namespace = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  const texts = [...xml.getElementsByTagNameNS(namespace, 't')].map(node => node.textContent)
  const editedRun = [...xml.getElementsByTagNameNS(namespace, 'r')].find(run => run.textContent.includes('中文填写'))
  const value = (name, attribute = 'val') => editedRun?.getElementsByTagNameNS(namespace, name)[0]?.getAttributeNS(namespace, attribute)
  return {
    redEditable: red?.red === true,
    underlinedSpace: prepared.fields.some(field => field.original === ' ' && field.blank),
    hasEmptyCell: prepared.fields.some(field => field.original === '' && field.blank),
    texts, bold: value('b'), strike: value('strike'), fontFamily: value('rFonts', 'eastAsia'),
    highlight: value('shd', 'fill'), verticalAlign: value('vertAlign'),
    hasTokens: texts.some(text => /docxfieldtoken\d+end/.test(text)),
    hasTable: xml.getElementsByTagNameNS(namespace, 'tbl').length > 0,
    validXml: !xml.querySelector('parsererror'),
    mediaPreserved: mediaNames.length > 0 && mediaPreserved,
  }
}

/** 对真实多页 DOCX 执行浏览器渲染和 PDF 回读。 */
export const inspectPdfConversion = async () => {
  const input = new docx.Document({ sections: [{ children: [new docx.Paragraph('中文合同转换第一页'), new docx.Paragraph({ children: [new docx.PageBreak()] }), new docx.Paragraph('中文合同转换第二页')] }] })
  const { convertDocxToPdf } = await import('../../src/components/pdf/documentOutput/docxToPdf.js')
  const blob = await convertDocxToPdf(await docx.Packer.toBlob(input), {})
  const output = await PDFDocument.load(await blob.arrayBuffer())
  return { pages: output.getPageCount(), size: blob.size, hasArtifacts: Boolean(document.querySelector('iframe.document-output-frame')) }
}

/** 检查没有显式分页符的长表格，转换按完整表格行自动分页。 */
export const inspectLongTableConversion = async () => {
  const rows = Array.from({ length: 110 }, (_, index) => new docx.TableRow({ height: { value: 400, rule: docx.HeightRule.ATLEAST }, children: [new docx.TableCell({ children: [new docx.Paragraph(`中文合同明细第 ${index + 1} 行`)] }), new docx.TableCell({ children: [new docx.Paragraph(`金额 ${index + 1}`)] })] }))
  const input = new docx.Document({ sections: [{ children: [new docx.Paragraph('长表格分页回归'), new docx.Table({ rows, width: { size: 100, type: docx.WidthType.PERCENTAGE } })] }] })
  const { convertDocxToPdf } = await import('../../src/components/pdf/documentOutput/docxToPdf.js')
  const result = await convertDocxToPdf(await docx.Packer.toBlob(input))
  return { pages: (await PDFDocument.load(await result.arrayBuffer())).getPageCount(), hasArtifacts: Boolean(document.querySelector('iframe.document-output-frame')) }
}
