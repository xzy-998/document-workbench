import { parseRegionFile } from '../../shared/regionFile.js'

/** 读取现有 XLSX 工作簿及本工作台写入的权限配置。 */
export const readWorkbook = async (file) => {
  const { default: xlsx } = await import('xlsx-js-style')
  const bytes = await file.arrayBuffer()
  const workbook = xlsx.read(bytes, { type: 'array', cellStyles: true })
  const saved = workbook.Custprops?.documentWorkbenchRegions
  let regions = []
  if (saved) {
    regions = parseRegionFile(JSON.stringify({ version: 1, format: 'xlsx', regions: JSON.parse(saved) }), 'xlsx', { sheetNames: workbook.SheetNames })
  }
  const { restoreWorkbookStyles } = await import('./workbookStyles.js')
  await restoreWorkbookStyles(workbook, bytes)
  return { workbook, regions }
}
/** 建立包含样式、合并、数字、日期和公式的示例工作簿。 */
export const createSampleWorkbook = async (features) => {
  const { default: xlsx } = await import('xlsx-js-style')
  const workbook = xlsx.utils.book_new()
  const rows = [
    ['合同字段', '填写内容', '说明'],
    ['合同编号', '', '可填写空白单元格'],
    ['供应商名称', '', '模板原有文字默认锁定'],
    ['签署日期', '', '填写合同日期'],
    ['含税金额', '', '请填写金额'],
  ]
  const sheet = xlsx.utils.aoa_to_sheet(rows)
  sheet['!cols'] = [{ wch: 22 }, { wch: 28 }, { wch: 35 }]
  if (features.styles)
    Object.keys(sheet)
      .filter((key) => !key.startsWith('!'))
      .forEach((key) => {
        sheet[key].s = {
          font: { name: '微软雅黑', sz: 11, bold: /1$/.test(key) },
          fill: { fgColor: { rgb: /1$/.test(key) ? 'E6EFFA' : 'FFFFFF' } },
          alignment: { vertical: 'center', wrapText: true },
          border: { bottom: { style: 'thin', color: { rgb: 'CBD5E1' } } },
        }
      })
  if (features.merges) {
    rows.push(['补充说明（合并单元格）', '', ''])
    sheet.A6 = { t: 's', v: rows[5][0] }
    sheet['!ref'] = 'A1:C6'
    sheet['!merges'] = [{ s: { r: 5, c: 0 }, e: { r: 5, c: 2 } }]
  }
  xlsx.utils.book_append_sheet(workbook, sheet, '合同信息')
  if (features.multiSheet) {
    const items = xlsx.utils.aoa_to_sheet([
      ['项目名称', '数量', '单价', '金额'],
      ['天然气服务', 12, 2000, 24000],
      ['运维服务', 6, 1500, 9000],
      ['合计', '', '', 33000],
    ])
    items['!cols'] = [{ wch: 22 }, { wch: 14 }, { wch: 16 }, { wch: 18 }]
    if (features.formulas) {
      items.D2 = { t: 'n', f: 'B2*C2', v: 24000 }
      items.D3 = { t: 'n', f: 'B3*C3', v: 9000 }
      items.D4 = { t: 'n', f: 'SUM(D2:D3)', v: 33000 }
    }
    if (features.numbers)
      ['C2', 'C3', 'D2', 'D3', 'D4'].forEach((key) => {
        items[key].z = '#,##0.00'
      })
    xlsx.utils.book_append_sheet(workbook, items, '金额明细')
  }
  return { workbook, regions: [] }
}
/** 按工作表实际引用范围读取单元格，保留公式和合并信息。 */
export const getSheetView = async (sheet) => {
  const { default: xlsx } = await import('xlsx-js-style')
  if (!sheet?.['!ref']) return { rows: [], columns: [], merges: [] }
  const range = xlsx.utils.decode_range(sheet['!ref'])
  const columns = Array.from({ length: range.e.c + 1 }, (_, column) => xlsx.utils.encode_col(column))
  const rows = Array.from({ length: range.e.r + 1 }, (_, row) =>
    columns.map((_, column) => {
      const address = xlsx.utils.encode_cell({ r: row, c: column }),
        cell = sheet[address]
      return {
        address,
        value: cell?.v ?? '',
        formula: cell?.f || '',
        style: cell?.s || {},
        numberFormat: cell?.z,
        display: cell ? xlsx.utils.format_cell(cell) : '',
      }
    })
  )
  const columnWidths = columns.map((_column, index) => sheet['!cols']?.[index]?.wch)
  const rowHeights = rows.map((_row, index) => sheet['!rows']?.[index]?.hpt)
  return { rows, columns, columnWidths, rowHeights, merges: sheet['!merges'] || [] }
}
/** 校验明确输入的 Excel 范围并转换为行列坐标。 */
export const parseCellRange = async (start, end) => {
  if (!/^[A-Z]+[1-9]\d*$/i.test(start) || !/^[A-Z]+[1-9]\d*$/i.test(end))
    throw new Error('范围需使用 A1、B2 等单元格地址')
  const { default: xlsx } = await import('xlsx-js-style')
  const first = xlsx.utils.decode_cell(start.toUpperCase()),
    last = xlsx.utils.decode_cell(end.toUpperCase())
  if ([first, last].some(cell => cell.r >= 1048576 || cell.c >= 16384)) throw new Error('地址超出 Excel 最大行列范围')
  return {
    s: { r: Math.min(first.r, last.r), c: Math.min(first.c, last.c) },
    e: { r: Math.max(first.r, last.r), c: Math.max(first.c, last.c) },
  }
}
/** 判断当前单元格是否位于同一工作表的额外禁用范围内。 */
export const isCellInRegion = (regions, sheetName, row, column) =>
  regions.some(
    (region) =>
      region.sheetName === sheetName &&
      row >= region.range.s.r &&
      row <= region.range.e.r &&
      column >= region.range.s.c &&
      column <= region.range.e.c
  )
/** 写入单元格实际值，不自动推测数据类型或篡改未修改的单元格属性。 */
export const updateCell = (workbook, sheetName, address, value) => {
  const sheet = workbook.Sheets[sheetName]
  sheet[address] = { ...sheet[address], t: 's', v: value }
  delete sheet[address].f
  delete sheet[address].w
  // 跨工作表公式也可能引用当前填写值，统一清除公式缓存后交由 Excel 重新计算。
  workbook.SheetNames.forEach((name) => {
    Object.values(workbook.Sheets[name]).forEach((cell) => {
      if (cell?.f) {
        delete cell.v
        delete cell.w
      }
    })
  })
  workbook.Workbook ||= {}
  workbook.Workbook.CalcPr = { fullCalcOnLoad: true }
}
/** 将工作簿及权限配置写为 XLSX，保留已读取的样式和合并结构。 */
export const exportWorkbook = async (workbook, regions) => {
  const { default: xlsx } = await import('xlsx-js-style')
  // 当前 XLSX 库的自定义属性存在中文编码问题，使用标准 JSON Unicode 转义保证往返一致。
  const regionJson = JSON.stringify(regions).replace(
    /[^\x00-\x7F]/g,
    (character) => `\\u${character.charCodeAt(0).toString(16).padStart(4, '0')}`
  )
  workbook.Custprops = { ...workbook.Custprops, documentWorkbenchRegions: regionJson }
  return new Blob([xlsx.write(workbook, { bookType: 'xlsx', type: 'array' })], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  })
}

/** 解析电子表格剪贴板的明确行列，保留引号中的换行与前导零。 */
export const parseClipboardGrid = (text) => {
  const rows = [], row = []
  let value = '', quoted = false
  for (let index = 0; index < text.length; index++) {
    const character = text[index]
    if (character === '"') {
      if (quoted && text[index + 1] === '"') { value += '"'; index++ }
      else if (quoted || !value) quoted = !quoted
      else value += character
    } else if (!quoted && (character === '\t' || character === '\n' || character === '\r')) {
      row.push(value); value = ''
      if (character !== '\t') { rows.push(row.splice(0)); if (character === '\r' && text[index + 1] === '\n') index++ }
    } else value += character
  }
  if (quoted) throw new Error('粘贴内容的引号没有闭合')
  if (value || row.length || !rows.length || !/[\r\n]$/.test(text)) { row.push(value); rows.push(row) }
  if (rows.reduce((sum, items) => sum + items.length, 0) > 10000) throw new Error('单次粘贴不能超过 10000 个单元格')
  return rows
}

/** 批量粘贴先校验完整范围，保护、公式、合并或越界时不产生部分写入。 */
export const applyCellGrid = async (workbook, sheetName, address, text, { originals = {}, regions = [], lockOriginal = true } = {}) => {
  const { default: xlsx } = await import('xlsx-js-style'), sheet = workbook.Sheets[sheetName]
  const start = (await parseCellRange(address, address)).s, rows = parseClipboardGrid(text)
  if (!sheet?.['!ref']) throw new Error('当前工作表没有单元格')
  const extent = xlsx.utils.decode_range(sheet['!ref']), changes = []
  rows.forEach((row, rowIndex) => row.forEach((value, columnIndex) => {
    const r = start.r + rowIndex, c = start.c + columnIndex, target = xlsx.utils.encode_cell({ r, c })
    if (r > extent.e.r || c > extent.e.c) throw new Error('粘贴范围超出工作表，请先增加空白行')
    if (sheet[target]?.f || (lockOriginal && originals[target]) || isCellInRegion(regions, sheetName, r, c)) throw new Error(`单元格 ${target} 受保护，未写入任何内容`)
    if ((sheet['!merges'] || []).some(merge => r >= merge.s.r && r <= merge.e.r && c >= merge.s.c && c <= merge.e.c && (rows.length > 1 || row.length > 1 || r !== merge.s.r || c !== merge.s.c))) throw new Error('粘贴范围包含合并单元格，未写入任何内容')
    changes.push({ address: target, value })
  }))
  for (const change of changes) { sheet[change.address] = { ...sheet[change.address], t: 's', v: change.value }; delete sheet[change.address].w }
  // 同一批粘贴只清理一次公式缓存，公式表达式保持不变。
  workbook.SheetNames.forEach(name => Object.values(workbook.Sheets[name]).forEach(cell => { if (cell?.f) { delete cell.v; delete cell.w } }))
  workbook.Workbook ||= {}; workbook.Workbook.CalcPr = { fullCalcOnLoad: true }
  return { count: changes.length, end: changes.at(-1)?.address || address }
}

/** 按合并区域边界规划分页，跨页合并内容不会在后续页面消失。 */
export const getSheetPageRanges = (rowCount, merges = [], pageSize = 50) => {
  const pages = []
  let start = 0
  while (start < rowCount) {
    let end = Math.min(rowCount, start + pageSize), changed = true, extended = false
    while (changed && end < rowCount) {
      changed = false
      for (const merge of merges) {
        if (merge.s.r < end && merge.e.r >= end) {
          // 已包含从本页开始的合并范围时，后续交错范围只能扩展，不能反复收缩。
          if (merge.s.r <= start) extended = true
          const next = extended ? Math.min(rowCount, merge.e.r + 1) : merge.s.r
          if (next !== end) { end = next; changed = true; break }
        }
      }
    }
    pages.push({ start, end }); start = end
  }
  return pages
}
