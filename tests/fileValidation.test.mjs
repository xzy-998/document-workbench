import test from 'node:test'
import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'

test('文档校验接受实际 DOCX、XLSX 和 PDF 示例', async () => {
  const { validateDocumentFile } = await import('../src/shared/fileValidation.js')
  for (const [format, path] of [['docx', 'report-template.docx'], ['xlsx', 'table-example.xlsx'], ['pdf', 'form-example.pdf']]) await validateDocumentFile(new File([await readFile(`public/examples/${path}`)], path), { format })
})

test('文档校验拒绝伪装后缀和空文件', async () => {
  const { validateDocumentFile } = await import('../src/shared/fileValidation.js')
  await assert.rejects(validateDocumentFile(new File(['假的 Word'], 'test.docx'), { format: 'docx' }))
  await assert.rejects(validateDocumentFile(new File([], 'test.pdf'), { format: 'pdf' }))
  await assert.rejects(validateDocumentFile(new File(['%PDF-1.7'], 'test.exe'), { format: 'pdf' }))
})
