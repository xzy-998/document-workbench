import test from 'node:test'
import assert from 'node:assert/strict'
import { PDFDocument, degrees } from 'pdf-lib'

test('Code 128 B 编码包含正确校验位并拒绝不支持的文本', async () => {
  const { encodeCode128 } = await import('../src/components/pdf/documentOutput/pdfBarcode.js')
  assert.deepEqual(encodeCode128('ABC'), [104, 33, 34, 35, 1, 106])
  assert.throws(() => encodeCode128('中文'))
  assert.throws(() => encodeCode128(''))
})

test('PDF 条形码处理保留页面数量、旋转和元数据', async () => {
  const { stampBarcodeOnPdf } = await import('../src/components/pdf/documentOutput/pdfBarcode.js')
  const input = await PDFDocument.create()
  for (const angle of [0, 90, 180, 270]) input.addPage([595, 842]).setRotation(degrees(angle))
  input.setTitle('原文件标题')
  const output = await PDFDocument.load(await stampBarcodeOnPdf(await input.save(), 'HT-2026-001'))
  assert.equal(output.getPageCount(), 4)
  assert.equal(output.getTitle(), '原文件标题')
  assert.deepEqual(output.getPages().map(page => page.getRotation().angle), [0, 90, 180, 270])
})

test('PDF 分页不拆开文字行，相接的表格行可分页', async () => {
  const { paginateContractPdfBands } = await import('../src/components/pdf/documentOutput/pdfPagination.js')
  assert.deepEqual(paginateContractPdfBands([{ top: 20, bottom: 60 }, { top: 60, bottom: 110 }, { top: 110, bottom: 150 }], { height: 120, paddingTop: 10, paddingBottom: 10 }), [{ start: 0, end: 110, targetY: 0 }, { start: 110, end: 150, targetY: 10 }])
  assert.throws(() => paginateContractPdfBands([{ top: 0, bottom: 200 }], { height: 120, paddingTop: 10, paddingBottom: 10 }))
})

test('批量中途取消保留已完成项并停止后续转换', async () => {
  const { runSequentialPdfBatch } = await import('../src/components/pdf/documentOutput/pdfBatch.js')
  const controller = new AbortController(), completed = []
  await assert.rejects(runSequentialPdfBatch({ count: 4, startAt: 0, signal: controller.signal, checkpoint: async () => {}, convert: async index => { if (index === 2) controller.abort(); return new Blob([String(index)]) }, onComplete: index => completed.push(index) }))
  assert.deepEqual(completed, [1])
})

test('没有浏览器堆统计时仍执行固定文件缓存上限', async () => {
  const { getPdfMemoryStatus } = await import('../src/components/pdf/documentOutput/pdfBatch.js')
  assert.equal(getPdfMemoryStatus(0, 0, null).pauseReason, '')
  assert.ok(getPdfMemoryStatus(128 * 1024 * 1024, 0, null).pauseReason)
})
