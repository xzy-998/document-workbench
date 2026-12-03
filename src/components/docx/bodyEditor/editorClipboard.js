/** 将浏览器颜色转为明确的六位 RGB，避免将 CSS 表达式写入文档。 */
const toHexColor = (value) => {
  if (/^#[\da-f]{6}$/i.test(value)) return value.slice(1).toUpperCase()
  const match = String(value).match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/)
  return match ? match.slice(1).map(part => Math.min(255, Number(part)).toString(16).padStart(2, '0')).join('').toUpperCase() : ''
}

/** 只保留剪贴板文字与常用字符样式，移除脚本、事件、链接和外部资源。 */
export const sanitizePastedHtml = (html) => {
  const source = new DOMParser().parseFromString(html, 'text/html'), holder = document.createElement('div')
  const blocked = new Set(['SCRIPT', 'STYLE', 'IFRAME', 'OBJECT', 'EMBED', 'IMG', 'VIDEO', 'AUDIO', 'LINK', 'META'])
  /** 逐节点转换为安全的本地文字节点与内联样式。 */
  const appendNode = (node, target) => {
    if (node.nodeType === Node.TEXT_NODE) { target.append(document.createTextNode(node.textContent)); return }
    if (node.nodeType !== Node.ELEMENT_NODE || blocked.has(node.tagName)) return
    if (node.tagName === 'BR') { target.append(document.createElement('br')); return }
    const span = document.createElement('span'), style = node.style
    if (['B', 'STRONG'].includes(node.tagName) || Number(style.fontWeight) >= 600 || style.fontWeight === 'bold') span.style.fontWeight = 'bold'
    if (['I', 'EM'].includes(node.tagName) || style.fontStyle === 'italic') span.style.fontStyle = 'italic'
    if (node.tagName === 'U' || style.textDecoration.includes('underline')) span.style.textDecoration = 'underline'
    if (['S', 'STRIKE', 'DEL'].includes(node.tagName) || style.textDecoration.includes('line-through')) span.style.textDecoration += ' line-through'
    if (['SUB', 'SUP'].includes(node.tagName)) span.style.verticalAlign = node.tagName === 'SUP' ? 'super' : 'sub'
    if (style.fontFamily && !/[;{}<>]|url\(/i.test(style.fontFamily)) span.style.fontFamily = style.fontFamily
    if (/^\d+(\.\d+)?(px|pt)$/.test(style.fontSize)) span.style.fontSize = style.fontSize
    for (const property of ['color', 'backgroundColor']) { const color = toHexColor(style[property]); if (color) span.style[property] = `#${color}` }
    Array.from(node.childNodes).forEach(child => appendNode(child, span))
    target.append(span)
    if (['P', 'DIV', 'LI', 'TR'].includes(node.tagName) && node.nextSibling) target.append(document.createElement('br'))
  }
  Array.from(source.body.childNodes).forEach(node => appendNode(node, holder))
  return holder.innerHTML
}

/** 从实际编辑节点读取文字和字符格式，导出不依赖保存外部 HTML。 */
export const readFormattedRuns = (root) => {
  const runs = []
  /** 递归读取文字与换行，保留粘贴和中文输入产生的实际内容。 */
  const collect = (node) => {
    if (node.nodeType === Node.TEXT_NODE) {
      if (!node.textContent) return
      const style = getComputedStyle(node.parentElement), format = {}
      if (Number(style.fontWeight) >= 600) format.bold = true
      if (style.fontStyle === 'italic') format.italic = true
      if (style.textDecorationLine.includes('underline')) format.underline = true
      if (style.textDecorationLine.includes('line-through')) format.strike = true
      if (style.verticalAlign === 'super' || style.verticalAlign === 'sub') format.verticalAlign = style.verticalAlign === 'super' ? 'superscript' : 'subscript'
      const color = toHexColor(style.color), highlight = toHexColor(style.backgroundColor)
      if (color) format.color = color
      if (highlight && style.backgroundColor !== 'rgba(0, 0, 0, 0)') format.highlight = highlight
      if (style.fontFamily) format.fontFamily = style.fontFamily.replace(/^['"]|['"]$/g, '').split(',')[0].replaceAll('"', '')
      if (style.fontSize) format.fontSize = Math.round(parseFloat(style.fontSize) * 0.75 * 10) / 10
      runs.push({ text: node.textContent, format }); return
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return
    if (node.tagName === 'BR') { runs.push({ text: '\n', format: {} }); return }
    if (node !== root && ['DIV', 'P'].includes(node.tagName) && runs.length && !runs[runs.length - 1].text.endsWith('\n')) runs.push({ text: '\n', format: {} })
    Array.from(node.childNodes).forEach(collect)
  }
  collect(root)
  return runs
}
