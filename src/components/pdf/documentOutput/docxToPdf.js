import { paginateContractPdfBands, measureContractPdfContent, isContractPdfCanvasBlank } from './pdfPagination.js'
import { getPdfMemoryStatus } from './pdfBatch.js'

/** 按原 Word 单页尺寸获取纸张和边距，长表格高度不改变纸张尺寸。 */
const getPageBox = (element) => {
  const style = element.ownerDocument.defaultView.getComputedStyle(element)
  return {
    width: Math.max(1, parseFloat(style.width) || element.offsetWidth),
    height: Math.max(1, parseFloat(style.minHeight) || parseFloat(style.height) || element.offsetHeight),
    paddingTop: Math.max(0, parseFloat(style.paddingTop) || 0),
    paddingBottom: Math.max(0, parseFloat(style.paddingBottom) || 0),
  }
}

/** 转换已经包含填写结果的 DOCX，按完整文字行和表格边框分页后逐页释放画布。 */
export const convertDocxToPdf = async (file, { signal, onProgress = () => {} } = {}) => {
  const [{ renderAsync }, { default: html2canvas }, { PDFDocument }, { materializeTemplateNumbering }] = await Promise.all([
    import('docx-preview'), import('html2canvas-pro'), import('pdf-lib'), import('../../docx/renderer/docxNumbering.js'),
  ])
  /** 每次分配画布前校验取消和内存，禁止后台继续处理关闭的任务。 */
  const checkpoint = (reserve = 0) => {
    signal?.throwIfAborted()
    const memory = getPdfMemoryStatus(0, reserve)
    if (memory.pauseReason) throw new Error(memory.pauseReason)
  }
  checkpoint()
  const frame = document.createElement('iframe')
  frame.className = 'document-output-frame'; frame.setAttribute('aria-hidden', 'true')
  frame.style.cssText = 'position:fixed;left:0;top:0;width:210mm;height:297mm;border:0;opacity:0;pointer-events:none;z-index:-1;background:#fff;'
  document.body.append(frame)
  let imageBytes = 0
  try {
    const target = frame.contentDocument
    if (!target) throw new Error('无法创建 PDF 转换页面')
    const style = target.createElement('style')
    style.textContent = 'html,body{margin:0;padding:0;background:#fff;font-size:16px;line-height:normal}.output-docx-wrapper{padding:0!important;margin:0!important;background:#fff!important}.output-docx-wrapper>section{margin:0!important;box-shadow:none!important;overflow:visible!important}'
    target.head.append(style)
    const model = await renderAsync(await file.arrayBuffer(), target.body, target.head, { className: 'output-docx', inWrapper: true, breakPages: true, ignoreLastRenderedPageBreak: false, renderHeaders: true, renderFooters: true, useBase64URL: true })
    materializeTemplateNumbering(target.body, model, 'output-docx')
    target.querySelectorAll('table').forEach(table => { if (table.querySelector('colgroup')) table.style.tableLayout = 'fixed' })
    await target.fonts.ready
    await Promise.all(Array.from(target.images).map(async image => { if (!image.complete) await image.decode(); if (!image.naturalWidth) throw new Error('文档图片加载失败') }))
    checkpoint()
    const elements = Array.from(target.querySelectorAll('.output-docx-wrapper > section'))
    if (!elements.length) throw new Error('文档没有可导出的页面')
    frame.style.width = `${Math.ceil(Math.max(...elements.map(element => element.scrollWidth)))}px`
    frame.style.height = `${Math.ceil(target.body.scrollHeight)}px`
    const measured = []
    const probe = await html2canvas(elements[0], {
      scale: 1, width: 1, height: 1, logging: false, useCORS: true,
      /** 在截图使用的克隆文档中测量，避免字体重排导致页面底部裁断。 */
      onclone(clone) { clone.querySelectorAll('.output-docx-wrapper > section').forEach(element => measured.push({ box: getPageBox(element), content: measureContractPdfContent(element) })) },
    })
    probe.width = probe.height = 0
    if (measured.length !== elements.length) throw new Error('PDF 页面测量失败')
    const pages = elements.map((element, index) => {
      const { box, content } = measured[index]
      const slices = content.bodyBands.length ? paginateContractPdfBands(content.bands, box).filter(slice => content.bodyBands.some(band => band.bottom > slice.start && band.top < slice.end)) : []
      return { element, box, content, slices }
    })
    const output = await PDFDocument.create(), scale = 2
    let completed = 0, total = pages.reduce((sum, page) => sum + page.slices.length, 0)
    onProgress(0, total)
    for (const { element, box, content, slices } of pages) {
      const renderBytes = Math.ceil(box.width * box.height * scale * scale * 16)
      if (renderBytes > 128 * 1024 * 1024) throw new Error('单页尺寸过大，请调整文档后重试')
      for (const slice of slices) {
        checkpoint(renderBytes + imageBytes * 2)
        const border = (position) => content.borders.reduce((width, item) => Math.abs(item.y - position) < 0.5 ? Math.max(width, item.width / 2 + 0.5) : width, 0)
        const sourceY = Math.max(0, slice.start - border(slice.start)), sourceHeight = slice.end + border(slice.end) - sourceY
        let sourceCanvas
        const canvas = target.createElement('canvas')
        try {
          sourceCanvas = await html2canvas(element, {
            scale, width: box.width, height: sourceHeight, y: sourceY, useCORS: true, backgroundColor: '#ffffff', logging: false,
            /** 克隆页面恢复可见性，源页面仍保持隔离。 */
            onclone(_document, clone) { clone.style.opacity = '1'; clone.style.overflow = 'visible' },
          })
          checkpoint(imageBytes * 2)
          canvas.width = Math.ceil(box.width * scale); canvas.height = Math.ceil(box.height * scale)
          const context = canvas.getContext('2d')
          if (!context) throw new Error('无法创建 PDF 页面画布')
          context.fillStyle = '#ffffff'; context.fillRect(0, 0, canvas.width, canvas.height)
          context.drawImage(sourceCanvas, 0, (slice.targetY - (slice.start - sourceY)) * scale)
          if (isContractPdfCanvasBlank(canvas)) { total--; onProgress(completed, total); continue }
          const blob = await new Promise((resolve, reject) => canvas.toBlob(value => value ? resolve(value) : reject(new Error('PDF 图片编码失败')), 'image/jpeg', 0.95))
          imageBytes += blob.size
          if (imageBytes > 64 * 1024 * 1024) throw new Error('单份 PDF 超过 64 MB，请减少文档页数')
          const image = await output.embedJpg(await blob.arrayBuffer()), page = output.addPage([box.width * 0.75, box.height * 0.75])
          page.drawImage(image, { x: 0, y: 0, width: page.getWidth(), height: page.getHeight() })
          await output.flush(); completed++; onProgress(completed, total)
        } finally { if (sourceCanvas) sourceCanvas.width = sourceCanvas.height = 0; canvas.width = canvas.height = 0 }
      }
    }
    if (!output.getPageCount()) throw new Error('文档没有可导出的内容')
    checkpoint(imageBytes * 3)
    return new Blob([await output.save()], { type: 'application/pdf' })
  } finally { frame.remove() }
}
