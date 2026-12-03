/** 生成原样式表格并修正 size/color、零值丢失以及数字按字符串保存的问题。 */
export const createStyledTableWorkbook = async (rows, form, features) => {
  if (!form.sheetName || /[\\/?*\[\]:]/.test(form.sheetName) || form.sheetName.length > 31) throw new Error('工作表名称须为 1–31 个字符，且不能包含 \\ / ? * [ ] :')
  const { default: xlsx } = await import('xlsx-js-style')
  const values = [[form.title, '', '', '', ''], ['信息', '', '数值', '', ''], ['ID', '姓名', '数值 1', '数值 2', '数值 3'], ...rows.map((row) => [row.id, row.name, row.amount1, row.amount2, row.amount3])]
  const sheet = xlsx.utils.aoa_to_sheet(values)
  if (features.styles) Object.entries(sheet).forEach(([address, cell]) => {
    if (address.startsWith('!')) return
    cell.s = {
      font: { name: form.font, sz: form.fontSize, bold: features.bold, italic: features.italic, underline: features.underline, color: { rgb: form.fontColor.replace('#', '') } },
      alignment: { horizontal: form.horizontal, vertical: 'center', wrapText: features.wrap },
      fill: { patternType: 'solid', fgColor: { rgb: form.fill.replace('#', '') } },
    }
    if (features.borders) {
      const line = { style: 'thin', color: { rgb: '334155' } }
      cell.s.border = { top: line, bottom: line, left: line, right: line }
    }
  })
  if (features.merges) {
    sheet['!merges'] = [{ s: { r: 0, c: 0 }, e: { r: 0, c: 4 } }, { s: { r: 1, c: 0 }, e: { r: 1, c: 1 } }, { s: { r: 1, c: 2 }, e: { r: 1, c: 4 } }]
    // 合并 ID 与姓名前把二者放在左上角，避免原示例丢失姓名。
    rows.forEach((row, index) => {
      if (index % 2 !== 0) return
      sheet[`A${index + 4}`].v = `${row.id} / ${row.name}`
      sheet[`B${index + 4}`].v = ''
      sheet['!merges'].push({ s: { r: index + 3, c: 0 }, e: { r: index + 3, c: 1 } })
    })
  }
  if (features.dimensions) {
    sheet['!cols'] = Array.from({ length: 5 }, () => ({ wch: form.columnWidth }))
    sheet['!rows'] = values.map(() => ({ hpt: form.rowHeight }))
  }
  const workbook = xlsx.utils.book_new()
  xlsx.utils.book_append_sheet(workbook, sheet, form.sheetName)
  return workbook
}
