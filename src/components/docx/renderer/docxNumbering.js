// 迁自合同项目 contractTemplate.js，保留常用编号与中文章节编号处理。
/** 将常用 Word 编号格式转换为可选取文字。 */
function formatTemplateNumber(value, format) {
  if (format === 'decimal') return String(value)
  if (format === 'decimalZero') return String(value).padStart(2, '0')
  if (format === 'lowerLetter' || format === 'upperLetter') {
    let text = ''
    while (value > 0) {
      value -= 1
      text = String.fromCharCode(65 + value % 26) + text
      value = Math.floor(value / 26)
    }
    return format === 'lowerLetter' ? text.toLowerCase() : text
  }
  if (format === 'lowerRoman' || format === 'upperRoman') {
    let text = ''
    const digits = [[1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'], [100, 'C'],
      [90, 'XC'], [50, 'L'], [40, 'XL'], [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']]
    digits.forEach(([number, symbol]) => {
      while (value >= number) { text += symbol; value -= number }
    })
    return format === 'lowerRoman' ? text.toLowerCase() : text
  }
  // 本项目合同使用万以内的中文章节编号，按十、百、千分位保留中间的零。
  if (['chineseCounting', 'chineseCountingThousand', 'chineseLegalSimplified'].includes(format) && value < 10000) {
    const formal = format === 'chineseLegalSimplified'
    const digits = formal ? '零壹贰叁肆伍陆柒捌玖' : '零一二三四五六七八九'
    const units = formal ? ['', '拾', '佰', '仟'] : ['', '十', '百', '千']
    const text = String(value).split('').map((digit, index, all) => Number(digit)
      ? digits[Number(digit)] + units[all.length - index - 1] : '零').join('')
      .replace(/零+/g, '零').replace(/零$/, '')
    return formal ? text : text.replace(/^一十/, '十')
  }
  return null
}

/** 把 DOCX 自动编号变为原位文字，使编号也能选中和标记，保留原编号样式。 */
export function materializeTemplateNumbering(host, documentModel, className) {
  const definitions = documentModel.numberingPart?.domNumberings || []
  const counters = new Map()
  const style = host.ownerDocument.createElement('style')
  style.textContent = `.${className} p[data-contract-numbered]::before { content: none !important; }`
  host.appendChild(style)
  host.querySelectorAll('p').forEach(paragraph => {
    if (paragraph.hasAttribute('data-contract-numbered')) return
    const definition = definitions.find(item => paragraph.classList.contains(`${className}-num-${item.id}-${item.level}`))
    if (!definition?.levelText || definition.bullet) return
    const key = `${definition.id}-${definition.level}`
    counters.set(key, (counters.get(key) ?? definition.start - 1) + 1)
    definitions.filter(item => item.id === definition.id && item.level > definition.level)
      .forEach(item => counters.delete(`${item.id}-${item.level}`))
    let supported = true
    const text = definition.levelText.replace(/%(\d+)/g, (_, level) => {
      const number = counters.get(`${definition.id}-${Number(level) - 1}`) ?? 1
      const result = formatTemplateNumber(number, definition.format)
      if (result === null) supported = false
      return result || ''
    })
    // 未支持的特殊编号仍由原渲染器绘制，不猜测替换文字。
    if (!supported) return
    const before = host.ownerDocument.defaultView.getComputedStyle(paragraph, '::before')
    const marker = host.ownerDocument.createElement('span')
    marker.dataset.contractNumber = 'true'
    marker.style.font = before.font
    marker.style.color = before.color
    marker.style.whiteSpace = before.whiteSpace
    marker.textContent = text + (definition.suff === 'tab' ? '\t' : definition.suff === 'space' ? '\u00a0' : '')
    paragraph.dataset.contractNumbered = 'true'
    paragraph.prepend(marker)
  })
}

