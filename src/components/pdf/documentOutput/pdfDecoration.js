/** 按用户明确填写的内容附加条形码或水印；未开启装饰时不重写原 PDF。 */
export const decoratePdf = async (bytes, { barcodeEnabled = false, barcodeText = '', watermarkEnabled = false, watermarkText = '', signal } = {}) => {
  signal?.throwIfAborted()
  let source = bytes instanceof Blob ? new Uint8Array(await bytes.arrayBuffer()) : new Uint8Array(bytes)
  if (!barcodeEnabled && !watermarkEnabled) return new Blob([source], { type: 'application/pdf' })
  if (barcodeEnabled) {
    const { encodeCode128, stampBarcodeOnPdf } = await import('./pdfBarcode.js')
    const text = String(barcodeText).trim(); encodeCode128(text)
    source = await stampBarcodeOnPdf(source, text)
  }
  signal?.throwIfAborted()
  if (!watermarkEnabled) return new Blob([source], { type: 'application/pdf' })
  const text = String(watermarkText).trim()
  if (!text || text.length > 100) throw new Error('请填写不超过 100 字的水印文字')
  const { PDFDocument, degrees, rgb, StandardFonts } = await import('pdf-lib')
  const output = await PDFDocument.load(source)
  if (/^[\x20-\x7e]+$/.test(text)) {
    const font = await output.embedFont(StandardFonts.Helvetica)
    for (const page of output.getPages()) { signal?.throwIfAborted(); page.drawText(text, { x: Math.max(20, page.getWidth() / 4), y: page.getHeight() / 2, size: Math.min(42, page.getWidth() / text.length), font, color: rgb(0.45, 0.45, 0.45), opacity: 0.2, rotate: degrees(30) }) }
  } else {
    const canvas = document.createElement('canvas')
    try {
      canvas.width = 1200; canvas.height = 160
      const context = canvas.getContext('2d')
      if (!context) throw new Error('无法创建中文水印画布')
      context.font = '56px "Microsoft YaHei", sans-serif'; context.fillStyle = 'rgba(100,100,100,0.2)'; context.textBaseline = 'middle'; context.textAlign = 'center'
      context.fillText(text, 600, 80, 1150)
      const image = await output.embedPng(canvas.toDataURL('image/png'))
      for (const page of output.getPages()) { signal?.throwIfAborted(); const width = Math.min(450, page.getWidth() * 0.75); page.drawImage(image, { x: page.getWidth() * 0.12, y: page.getHeight() * 0.45, width, height: width * canvas.height / canvas.width, rotate: degrees(30) }) }
    } finally { canvas.width = canvas.height = 0 }
  }
  signal?.throwIfAborted()
  return new Blob([await output.save({ updateFieldAppearances: false })], { type: 'application/pdf' })
}
