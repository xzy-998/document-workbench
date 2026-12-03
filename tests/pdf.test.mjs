import test from 'node:test'
import assert from 'node:assert/strict'
import { PDFDocument, degrees } from 'pdf-lib'
import { createSamplePdf, readPdfDocument, extractPdfPage, exportPdfDocument } from '../src/components/pdf/pdfModel.js'

test('PDF 示例解析保留多页和三类实际表单字段', async () => {
  const file = await createSamplePdf({ textFields: true, checkbox: true, dropdown: true, multiPage: true })
  const read = await readPdfDocument(file)
  assert.equal(read.pages.length, 2)
  assert.deepEqual([...new Set(read.fields.map(field => field.type))].sort(), ['checkbox', 'dropdown', 'text'])
  assert.ok(read.fields.every(field => field.x >= 0 && field.y >= 0 && field.x + field.width <= 1 && field.y + field.height <= 1))
  assert.equal((await readPdfDocument(await extractPdfPage(read.document, 1))).pages.length, 1)
})

test('PDF 标记回读不移除未修改的表单', async () => {
  const read = await readPdfDocument(await createSamplePdf({ textFields: true }))
  const regions = [{ id: 'r1', name: '中文权限', page: 0, x: 0.1, y: 0.1, width: 0.2, height: 0.2, disabled: true }]
  const result = await readPdfDocument(await exportPdfDocument(read.bytes, read.fields, {}, regions))
  assert.deepEqual(result.regions, regions)
  assert.equal(result.fields.length, read.fields.length)
})

test('PDF 原生只读字段保持只读，旋转页字段不开放编辑', async () => {
  const input = await PDFDocument.create(), page = input.addPage([595, 842]), rotated = input.addPage([595, 842])
  rotated.setRotation(degrees(90))
  const locked = input.getForm().createTextField('locked'); locked.addToPage(page); locked.enableReadOnly()
  const unsupported = input.getForm().createTextField('rotated'); unsupported.addToPage(rotated)
  const read = await readPdfDocument(new Blob([await input.save()]))
  assert.equal(read.fields.find(field => field.key === 'locked').readOnly, true)
  assert.equal(read.fields.some(field => field.key === 'rotated'), false)
})

test('PDF 内嵌权限引用不存在页码时拒绝载入', async () => {
  const input = await PDFDocument.create(); input.addPage()
  input.setKeywords(['documentWorkbenchRegions:' + btoa(JSON.stringify([{ id: 'bad', page: 3, x: 0, y: 0, width: 0.1, height: 0.1, disabled: true }]))])
  await assert.rejects(readPdfDocument(new Blob([await input.save()])))
})
