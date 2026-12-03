/** 从完整原生 HTML table 导出，保留指定文本类型和实际合并内容。 */
export const createHtmlTableWorkbook = async (table, sheetName) => {
  if (!table) throw new Error('表格尚未挂载完成')
  const { default: xlsx } = await import('xlsx-js-style')
  return xlsx.utils.table_to_book(table, { sheet: sheetName })
}
