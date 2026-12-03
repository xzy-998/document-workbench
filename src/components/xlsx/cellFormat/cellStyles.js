/** 展示 XLSX 库明确提供的字体、填充、对齐和边框，不推测缺失的样式。 */
export const getCellPresentation = (cell) => {
  const { font, fill, alignment, border } = cell.style
  const style = {
    fontFamily: font?.name,
    fontSize: font?.sz ? `${font.sz}pt` : undefined,
    fontWeight: font?.bold ? 'bold' : undefined,
    fontStyle: font?.italic ? 'italic' : undefined,
    textDecoration: font?.underline ? 'underline' : undefined,
    color: font?.color?.rgb ? `#${font.color.rgb.slice(-6)}` : undefined,
    backgroundColor: fill?.fgColor?.rgb ? `#${fill.fgColor.rgb.slice(-6)}` : undefined,
    textAlign: alignment?.horizontal,
    verticalAlign: alignment?.vertical === 'center' ? 'middle' : alignment?.vertical,
    whiteSpace: alignment?.wrapText ? 'pre-wrap' : undefined,
  }
  // 库边框 thin/medium/thick 对应不同粗细；虚线和双线按其声明显示。
  const borderWidths = { thin: 1, medium: 2, thick: 3, double: 3, dashed: 1, dotted: 1, hair: 1 }
  for (const side of ['top', 'right', 'bottom', 'left']) {
    const line = border?.[side]
    if (!line?.style || !line.color?.rgb) continue
    style[`border${side[0].toUpperCase() + side.slice(1)}`] = `${borderWidths[line.style] || 1}px ${['double', 'dashed', 'dotted'].includes(line.style) ? line.style : 'solid'} #${line.color.rgb.slice(-6)}`
  }
  return style
}
