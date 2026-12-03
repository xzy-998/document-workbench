// 迁自合同项目同名工具，保留分页或批量处理规则。
/** 文字行、表格行或图片在源页面中的不可拆分纵向范围。 */
                          
             
                
 

/** PDF 每页截取的源范围，以及在纸张中的起始位置。 */
                        
               
             
                 
 

/** 根据不可拆分内容规划分页；放不下的整行移到下一页，当前页剩余区域留白。 */
export function paginateContractPdfBands(
  bands                  ,
  box                                                               ,)                 {
  const bodyHeight = box.height - box.paddingTop - box.paddingBottom
  // 纸张没有可用正文高度时停止，避免无法前进的分页循环。
  if (bodyHeight <= 0) throw new Error('页面上下边距超过纸张可用高度，请调整文档后重新生成。')
  const groups                   = []
  // 重叠的文字片段及跨行单元格合并处理，相接的普通表格行仍允许从共同边框分页。
  for (const band of [...bands].sort((left, right) => left.top - right.top)) {
    const previous = groups[groups.length - 1]
    if (previous && band.top < previous.bottom - 0.01) previous.bottom = Math.max(previous.bottom, band.bottom)
    else groups.push({ ...band })
  }
  const slices                 = []
  let index = 0
  let start = 0
  while (index < groups.length) {
    const first = groups[index] 
    const targetY = start === 0 ? 0 : box.paddingTop
    const limit = start + box.height - box.paddingBottom - targetY
    // 空段落造成的整页留白不输出，直接从下一处实际内容开始。
    if (first.top >= limit) {
      start = first.top
      continue
    }
    let endIndex = index
    while (endIndex < groups.length && groups[endIndex] .bottom <= limit) endIndex += 1
    // 单个表格行、合并单元格或图片超过整页可用高度时明确提示，禁止强行裁断。
    if (endIndex === index) {
      if (first.bottom - first.top > bodyHeight) throw new Error('单个表格行、合并单元格或图片超过一页可用高度，请调整文档后重新生成。')
      start = first.top
      continue
    }
    const next = groups[endIndex]
    const end = next ? Math.min(limit, next.top) : groups[endIndex - 1] .bottom
    slices.push({ start, end, targetY })
    start = end
    index = endIndex
  }
  return slices
}

/** 在截图克隆文档的最终字体布局中测量完整文字行、表格行及图片，避免按固定像素裁断。 */
export function measureContractPdfContent(page             ) {
  const doc = page.ownerDocument
  const view = doc.defaultView 
  const pageTop = page.getBoundingClientRect().top
  const bands                   = []
  const bodyBands                   = []
  const borders                                 = []
  /** 忽略不显示的元素，保留真实可见的文字、表格和图片页。 */
  function isVisible(element         ) {
    const style = view.getComputedStyle(element)
    return style.display !== 'none' && style.visibility !== 'hidden' && style.opacity !== '0'
  }
  /** 将元素或文字行的矩形转换为页面内坐标，文字额外留出抗锯齿边缘。 */
  function addRect(rect         , isBody         , padding = 0) {
    if (rect.width > 0 && rect.height > 0) {
      const band = { top: Math.max(0, rect.top - pageTop - padding), bottom: rect.bottom - pageTop + padding }
      bands.push(band)
      // 页眉、页脚和页码不能让没有正文的页单独保留下来。
      if (isBody) bodyBands.push(band)
    }
  }
  const walker = doc.createTreeWalker(page, NodeFilter.SHOW_TEXT)
  const range = doc.createRange()
  let node             
  while ((node = walker.nextNode())) {
    const parent = node.parentElement
    // 空白字符和隐藏内容不单独产生 PDF 页；同一段文字按实际换行矩形测量。
    if (!node.textContent?.trim() || !parent || !isVisible(parent)) continue
    range.selectNodeContents(node)
    for (const rect of Array.from(range.getClientRects())) addRect(rect, !parent.closest('header, footer'), 1)
  }
  // 每个单元格都参与保护，因此 rowspan 合并区域不会在没有横向边框的位置断开。
  page.querySelectorAll('tr, td, th, img, svg, canvas, video, object').forEach(element => {
    if (!isVisible(element)) return
    const rect = element.getBoundingClientRect()
    addRect(rect, !element.closest('header, footer'))
    // 记录表格真实横向边框宽度，分页后两侧均保留完整边框，避免只剩竖线。
    if (element.matches('td, th')) {
      const style = view.getComputedStyle(element)
      const topWidth = parseFloat(style.borderTopWidth)
      const bottomWidth = parseFloat(style.borderBottomWidth)
      if (topWidth > 0 && style.borderTopStyle !== 'none') borders.push({ y: rect.top - pageTop, width: topWidth })
      if (bottomWidth > 0 && style.borderBottomStyle !== 'none') borders.push({ y: rect.bottom - pageTop, width: bottomWidth })
    }
  })
  return { bands, bodyBands, borders }
}

/** 添加水印前分块检查像素，整页无内容时不写入 PDF；图片和空表格边框仍保留。 */
export function isContractPdfCanvasBlank(canvas                   ) {
  const context = canvas.getContext('2d')
  if (!context) throw new Error('无法检查 PDF 页面内容')
  // 每次只读取 32 行，避免为整页像素再次分配大块内存。
  for (let y = 0; y < canvas.height; y += 32) {
    const pixels = context.getImageData(0, y, canvas.width, Math.min(32, canvas.height - y)).data
    for (let index = 0; index < pixels.length; index += 4) {
      if (pixels[index + 3]  > 0 && (pixels[index]  < 250 || pixels[index + 1]  < 250 || pixels[index + 2]  < 250)) return false
    }
  }
  return true
}
