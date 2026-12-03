import test from 'node:test'
import assert from 'node:assert/strict'
import { spawnSync } from 'node:child_process'
import { createSampleWorkbook, readWorkbook, exportWorkbook, updateCell, parseCellRange, getSheetView } from '../src/components/xlsx/sheetModel.js'

test('XLSX 中文、前导零、合并、样式和权限导出回读', async () => {
  const { workbook } = await createSampleWorkbook({ styles: true, merges: true, multiSheet: true, formulas: true, numbers: true })
  updateCell(workbook, '合同信息', 'B2', '001中文')
  const regions = [{ id: 'region-1', sheetName: '合同信息', start: 'B3', end: 'B3', range: { s: { r: 2, c: 1 }, e: { r: 2, c: 1 } } }]
  const read = await readWorkbook(await exportWorkbook(workbook, regions))
  assert.equal(read.workbook.Sheets['合同信息'].B2.v, '001中文')
  assert.equal(read.workbook.Sheets['合同信息']['!merges'].length, 1)
  assert.equal(read.workbook.Sheets['合同信息'].A1.s.fill.fgColor.rgb, 'E6EFFA')
  assert.equal(read.workbook.Sheets['金额明细'].D2.f, 'B2*C2')
  assert.deepEqual(read.regions, regions)
})

test('范围地址规范化并拒绝非法地址及超出 Excel 最大列', async () => {
  assert.deepEqual(await parseCellRange('c3', 'a1'), { s: { r: 0, c: 0 }, e: { r: 2, c: 2 } })
  await assert.rejects(parseCellRange('A0', 'B2'))
  await assert.rejects(parseCellRange('XFE1', 'XFE2'))
})

test('批量粘贴保留文本、零和带换行的引号字段', async () => {
  const { applyCellGrid } = await import('../src/components/xlsx/sheetModel.js')
  assert.equal(typeof applyCellGrid, 'function')
  const { workbook } = await createSampleWorkbook({})
  await applyCellGrid(workbook, '合同信息', 'B2', '001\t0\r\n"两行\n中文"\t末列', { lockOriginal: false, originals: {}, regions: [] })
  assert.equal(workbook.Sheets['合同信息'].B2.v, '001')
  assert.equal(workbook.Sheets['合同信息'].C2.v, '0')
  assert.equal(workbook.Sheets['合同信息'].B3.v, '两行\n中文')
})

test('批量粘贴遇到保护或公式时不写入任何单元格', async () => {
  const { applyCellGrid } = await import('../src/components/xlsx/sheetModel.js')
  assert.equal(typeof applyCellGrid, 'function')
  const { workbook } = await createSampleWorkbook({ multiSheet: true, formulas: true })
  const before = JSON.stringify(workbook)
  await assert.rejects(applyCellGrid(workbook, '金额明细', 'C2', '123\t456', { lockOriginal: false, originals: {}, regions: [] }))
  assert.equal(JSON.stringify(workbook), before)
})

test('表格分页不拆开跨页合并区域，最后一页可以访问', async () => {
  const { getSheetPageRanges } = await import('../src/components/xlsx/sheetModel.js')
  assert.equal(typeof getSheetPageRanges, 'function')
  assert.deepEqual(getSheetPageRanges(120, [{ s: { r: 48, c: 0 }, e: { r: 52, c: 0 } }]), [{ start: 0, end: 48 }, { start: 48, end: 98 }, { start: 98, end: 120 }])
  assert.equal((await getSheetView({})).rows.length, 0)
})

test('不同列的交错合并范围不会使分页进入循环', () => {
  const result = spawnSync(process.execPath, ['--input-type=module', '-e', "import { getSheetPageRanges } from './src/components/xlsx/sheetModel.js'; console.log(JSON.stringify(getSheetPageRanges(120, [{s:{r:40,c:0},e:{r:70,c:0}},{s:{r:0,c:1},e:{r:45,c:1}}])))"], { encoding: 'utf8', timeout: 1500 })
  assert.equal(result.status, 0, '交错合并范围必须在有限时间内完成分页')
  assert.deepEqual(JSON.parse(result.stdout), [{ start: 0, end: 71 }, { start: 71, end: 120 }])
})

test('XLSX 内嵌权限缺失坐标或引用未知工作表时拒绝载入', async () => {
  const { workbook } = await createSampleWorkbook({})
  for (const region of [{ id: 'r1', sheetName: '合同信息' }, { id: 'r1', sheetName: '不存在', range: { s: { r: 0, c: 0 }, e: { r: 1, c: 1 } } }]) {
    await assert.rejects(readWorkbook(await exportWorkbook(workbook, [region])))
  }
})
